"""One call, end to end: arguments in, one compact envelope out (the same design as
the PDF editor's surface/dispatch.py; decode_json_text is taken from it verbatim).

    parse {op, args}            BAD_PARAMS for any other shape
    resolve op                  NOT_AVAILABLE (launch settings / read-only),
                                BAD_PARAMS naming the right tool, NOT_FOUND
    decode JSON text            only where the schema admits an array or an
                                object and never a string
    validate args               the op's generated model, extra="forbid"
    run, wall-clock bounded     ONE Deadline per call; the op runs
                                in a worker thread with the deadline active,
                                and the safe-save routine commits against it
                                before touching the disk
    success envelope            {ok: true, file?, ...result}
    output cap                  core/budget.enforce on EVERY result
    refusal                     Word's shape {ok: false, error: {code, message,
                                hint, ...}}; anything unexpected is
                                INTERNAL_ERROR, scrubbed

Word refuses bad arguments with its own code, BAD_PARAMS (the family's
BAD_ARGS); the product's closed vocabulary is kept
(envelope.py "adapted": keep the product's existing refusal shape).

Nothing below this module ever sees an MCP type, and nothing above it ever
sees an exception.
"""

from __future__ import annotations

import asyncio
import contextvars
import functools
import itertools
import json
import os
import threading
from typing import Any

from pydantic import ValidationError

from .. import envelope, registry
from ..core import budget, deadline, folders, protection_gate
from ..core.deadline import Deadline
from ..core.errors import DocumentNotFound, SurfaceRefusal
from ..registry import OpSpec
from . import copy, normalize
from .groups import HELP_TOOL
from .plan import SurfacePlan

#: Extra seconds the backstop waits past the bound before answering.
BACKSTOP_GRACE_S = 5.0

#: Keys the success envelope reads the call's file from (E6; the order of the
#: released _SuccessEnvelope).
FILE_KEYS = ("file_path", "target_path", "template_path", "pdf_path", "old_path")

_TOOL_KEYS = frozenset({"op", "args"})


def _refuse(code: str, message: str, *, details: dict | None = None,
            hint: str | None = None) -> SurfaceRefusal:
    return SurfaceRefusal(code, message, details=details, hint=hint)


# ------------------------------------------------------------------ parsing


def parse(arguments: Any) -> tuple[str, dict[str, Any]]:
    if not isinstance(arguments, dict):
        raise _refuse("BAD_PARAMS", "call a tool with an object: {\"op\": ..., \"args\": {...}}")
    extra = sorted(set(arguments) - _TOOL_KEYS)
    if extra:
        raise _refuse("BAD_PARAMS", f"unknown top-level key(s) {', '.join(extra)}; op arguments "
                      "go inside args", details={"unknown": extra})
    op = arguments.get("op")
    if not isinstance(op, str) or not op:
        raise _refuse("BAD_PARAMS", "op is required and must be an op name")
    args = arguments.get("args")
    if args is None:
        args = {}
    if not isinstance(args, dict):
        raise _refuse("BAD_PARAMS", "args must be an object")
    return op, dict(args)


def resolve(plan: SurfacePlan, tool: str, op: str) -> OpSpec:
    """The op's spec, or the refusal that says exactly why not."""
    specs = registry.public_ops()
    if op in plan.forbidden_ops or plan.op_tool.get(op) in plan.forbidden_tools:
        raise _refuse("NOT_AVAILABLE", f"{op} is turned off by this server's launch settings",
                      details={"op": op, "decided_by": copy.SETTINGS_OWNER})
    if op in plan.hidden_by_read_only:
        raise _refuse("NOT_AVAILABLE", f"{op} changes files and this server runs read-only",
                      details={"op": op, "decided_by": copy.SETTINGS_OWNER})
    if op not in specs or op not in plan.op_tool:
        # (an op this edition leaves off its tool list is not there at all)
        raise unknown_op(plan, op, tool)
    owner = plan.op_tool.get(op)
    if owner != tool and not may_reroute(plan, tool, specs[op]):
        raise _refuse("BAD_PARAMS", f"{op} belongs to the {owner} tool, not {tool}",
                      details={"op": op, "tool": owner})
    return specs[op]


def may_reroute(plan: SurfacePlan, tool: str, spec: OpSpec) -> bool:
    """An op sent to the wrong tool runs anyway (for example
    com_word_status sent to word_app, insert_break to
    word_structure) ONLY when the tool it was sent to promises no less than
    the op does: an op that writes never runs through a read-only tool, and
    an op that edits files in place never runs through a tool that does not
    say so. The call is echoed in normalized_from.tool."""
    sent = plan.tools.get(tool)
    if sent is None or tool == HELP_TOOL:
        return False
    if spec.writes and sent.read_only:
        return False
    if spec.destructive and not sent.destructive:
        return False
    return True


def unknown_op(plan: SurfacePlan, op: str, tool: str | None) -> SurfaceRefusal:
    """NOT_FOUND for an op name that routes nowhere: nothing ran; at most
    three suggestions, each with its tool and one-line purpose, and never a
    destructive op for a name without that verb."""
    from .plan import op_text
    specs = registry.public_ops()
    visible = [n for n in specs if plan.is_visible(n)]
    near = []
    for name in normalize.suggestions(op, visible):
        near.append({"op": name, "tool": plan.op_tool[name], "purpose": op_text(specs[name])})
    details: dict[str, Any] = {"op": op}
    if tool is not None:
        details["tool"] = tool
    if near:
        details["did_you_mean"] = near
    return _refuse("NOT_FOUND", f"there is no op named {op}; nothing was run",
                   details=details, hint=copy.UNKNOWN_OP_HINT)


def shape(plan: SurfacePlan, arguments: Any) -> tuple[str, dict[str, Any], dict[str, Any]]:
    """C1 and C2: (canonical op, args, normalized_from) from what was sent.
    The op name routes by its EXACT folded spelling; an op's own argument
    names sent beside op move into args. Everything else is parse()'s."""
    sent: dict[str, Any] = {}
    if isinstance(arguments, dict) and isinstance(arguments.get("op"), str) and arguments["op"]:
        specs = registry.public_ops()
        canonical = normalize.route_op(arguments["op"], specs)
        if canonical is not None and canonical != arguments["op"]:
            sent["op"] = arguments["op"]
            arguments = {**arguments, "op": canonical}
        if canonical is not None:
            fields = specs[canonical].args.model_fields
            arguments, moved = normalize.flatten(arguments, fields)
            if moved:
                sent["flat_args"] = moved
    op, args = parse(arguments)
    return op, args, sent


# ------------------------------------------------------------ JSON text
# Small models sometimes send a nested array or object as JSON
# TEXT inside args ("edits": "[{...}]"). When that parameter's schema admits
# an array or an object and does NOT admit a string, the text is decoded
# before validation, and the result records it. A parameter that admits a
# string is never decoded; text that is not valid JSON of an admitted kind
# is left alone and refused by validation as before.


@functools.lru_cache(maxsize=512)
def _schema(model: type) -> dict[str, Any]:
    return model.model_json_schema()


def _admits(schema: Any, root: dict[str, Any], seen: frozenset[str] = frozenset()) -> set[str]:
    """The JSON kinds a (sub)schema admits: object, array, string, other, any.
    Follows anyOf, oneOf, allOf and local $ref."""
    if not isinstance(schema, dict) or not schema:
        return {"any"}
    kinds: set[str] = set()
    ref = schema.get("$ref")
    if isinstance(ref, str):
        if not ref.startswith("#/") or ref in seen:
            return {"any"}
        node: Any = root
        for part in ref[2:].split("/"):
            node = node.get(part) if isinstance(node, dict) else None
        kinds |= _admits(node, root, seen | {ref})
    for key in ("anyOf", "oneOf"):
        for sub in schema.get(key) or []:
            kinds |= _admits(sub, root, seen)
    if schema.get("allOf"):
        parts = [_admits(sub, root, seen) for sub in schema["allOf"]]
        inter = set.intersection(*parts) if parts else set()
        if all("any" in p for p in parts):
            inter = {"any"}
        kinds |= inter
    t = schema.get("type")
    if t is not None:
        for one in (t if isinstance(t, list) else [t]):
            kinds.add(one if one in ("object", "array", "string") else "other")
    elif "properties" in schema or "additionalProperties" in schema:
        kinds.add("object")
    elif "items" in schema or "prefixItems" in schema:
        kinds.add("array")
    for key in ("const", "enum"):
        if key in schema:
            vals = schema[key] if key == "enum" else [schema[key]]
            for v in vals:
                kinds.add("string" if isinstance(v, str) else "array" if isinstance(v, list)
                          else "object" if isinstance(v, dict) else "other")
    if not kinds and not ({"$ref", "anyOf", "oneOf", "allOf"} & set(schema)):
        return {"any"}
    return kinds


def decode_json_text(spec: OpSpec, args: dict[str, Any]) -> tuple[dict[str, Any], list[str]]:
    """(args with JSON-text values decoded where the schema calls for it, the
    names decoded). Never touches a parameter that admits a string."""
    root = _schema(spec.args)
    props = root.get("properties") or {}
    decoded: list[str] = []
    out = dict(args)
    for name, value in args.items():
        if not isinstance(value, str) or name not in props:
            continue
        text = value.strip()
        if not text or text[0] not in "[{":
            continue
        kinds = _admits(props[name], root)
        if "any" in kinds or "string" in kinds or not ({"array", "object"} & kinds):
            continue
        try:
            parsed = json.loads(text)
        except (ValueError, RecursionError):
            continue
        if (isinstance(parsed, list) and "array" in kinds) or (isinstance(parsed, dict) and "object" in kinds):
            out[name] = parsed
            decoded.append(name)
    return out, decoded


def validate(spec: OpSpec, args: dict[str, Any]) -> dict[str, Any]:
    """Strict validation against the op's generated model. Returns the keyword
    arguments for the engine function: the validated (coerced) values of the
    arguments the caller gave; the function's own defaults cover the rest."""
    try:
        model = spec.args.model_validate(args)
    except ValidationError as exc:
        raise _refuse("BAD_PARAMS", f"arguments for {spec.name} did not match its schema",
                      details={"op": spec.name,
                               "problems": registry.validation_problems(exc)}) from None
    return {name: getattr(model, name) for name in model.model_fields_set}


# ------------------------------------------------------------------ running


#: Arguments that name a FILE, to read or to write. A
#: folder given for one of them reached the engine and came back as
#: DOCUMENT_LOCKED ("open in Word or locked by another process") on most ops
#: and INTERNAL_ERROR ("the arguments are not the cause") on the rest.
FILE_ARGS = frozenset({"file_path", "dest_path", "source_path", "target_path", "template_path",
                       "reference_path", "image_path", "mapping_path", "pdf_path",
                       "output_path", "old_path", "new_path", "db_path"})
FILE_LIST_ARGS = frozenset({"files"})


def refuse_folders(kwargs: dict[str, Any]) -> None:
    """A file argument naming a folder refuses, BAD_PARAMS, before the op
    runs. Run in the call's worker, under its deadline: asking the file
    system about a network path can wait on the network. A path outside
    the sandbox (KS4W_ALLOWED_ROOTS) is not looked at here; the op's own
    sandbox check refuses it, so nothing is said about what is there."""
    from ..core.sandbox import SandboxViolation, check_path

    for key, value in kwargs.items():
        if key in FILE_ARGS:
            values = [value]
        elif key in FILE_LIST_ARGS and isinstance(value, list):
            values = value
        else:
            continue
        for path in values:
            if not isinstance(path, str) or not path.strip():
                continue
            try:
                check_path(path, f"read {key}")
                is_folder = os.path.isdir(path)
            except (SandboxViolation, OSError, ValueError):
                continue
            if is_folder:
                raise _refuse(
                    "BAD_PARAMS", f"{key} names a folder, not a file: {path}. Nothing was "
                    "changed.", details={"argument": key}, hint=folders.folder_hint(path))


def refuse_missing_beside_folder(kwargs: dict[str, Any], exc: BaseException) -> None:
    """A file that is not there, beside a folder of the same name without the
    extension (q3_reports.docx and a folder q3_reports): NOT_FOUND says so and
    names the Word files the folder holds. Run in the
    call's worker, under its deadline, after the op failed; raises nothing
    when no file argument fits, and the original refusal stands."""
    for key, value in kwargs.items():
        values = (value if key in FILE_LIST_ARGS and isinstance(value, list)
                  else [value] if key in FILE_ARGS else [])
        for path in values:
            found = folders.folder_beside_missing(path)
            if found:
                sentence, hint = found
                raise _refuse("NOT_FOUND", sentence, details={"argument": key},
                              hint=hint) from exc


def execute(spec: OpSpec, kwargs: dict[str, Any], d: Deadline) -> Any:
    """Run one validated call (blocking; the caller bounds it) with the
    call's deadline active, so safe save commits against it."""
    with deadline.active(d):
        refuse_folders(kwargs)
        try:
            return spec.call(kwargs)
        except (DocumentNotFound, FileNotFoundError) as exc:
            refuse_missing_beside_folder(kwargs, exc)
            raise


#: Worker threads are named with this prefix. It starts with "asyncio" on
#: purpose: tests that wait for a call's late work to end look for threads
#: of that name (they used to be asyncio's default-executor threads).
WORKER_PREFIX = "asyncio-ks4w-call"

_worker_seq = itertools.count(1)


def _start_worker(fn) -> "asyncio.Future":
    """Run fn on a NEW daemon thread, under a copy of the caller's context,
    and return a future for its result.

    asyncio.to_thread used the loop's default executor: min(32, cpu + 4)
    threads. A call that timed out keeps its thread (a thread cannot be
    killed), so enough stuck calls filled the executor and from then on
    every call, however trivial, queued behind them and answered TIMEOUT.
    One thread per call means a stuck call holds only its own thread: it is
    never a slot another call waits for. The thread is a daemon, so a stuck
    one cannot hold up the server's exit either."""
    loop = asyncio.get_running_loop()
    fut: asyncio.Future = loop.create_future()
    ctx = contextvars.copy_context()

    def settle(ok: bool, value) -> None:
        if fut.cancelled():
            return
        if ok:
            fut.set_result(value)
        else:
            fut.set_exception(value)

    def worker() -> None:
        try:
            value = ctx.run(fn)
        except BaseException as exc:  # noqa: BLE001 (handed to the awaiting call)
            outcome = (False, exc)
        else:
            outcome = (True, value)
        try:
            loop.call_soon_threadsafe(settle, *outcome)
        except RuntimeError:
            pass  # the loop is gone: nobody is waiting for this answer

    # A call answered TIMEOUT never awaits its future; reading the late
    # outcome here keeps asyncio from logging "exception was never retrieved".
    fut.add_done_callback(lambda f: f.cancelled() or f.exception())
    threading.Thread(target=worker, daemon=True,
                     name=f"{WORKER_PREFIX}-{next(_worker_seq)}").start()
    return fut


async def run_bounded(fn, d: Deadline):
    """Run blocking work in its own thread with an outer wall-clock backstop.

    The backstop answers TIMEOUT only after cancelling the call's deadline,
    and cancelling fails once a save has committed. So a TIMEOUT answer means
    nothing was saved, and a call that did save always reports it: the late
    thread can never publish after TIMEOUT. A committed call is waited for
    up to d.post_commit_wait() more seconds; past that (Word hung inside its
    own Save) the answer is TIMEOUT with saved: null, never "nothing was
    saved" (core/deadline.py)."""
    task = _start_worker(fn)
    try:
        while True:
            left = d.remaining()
            wait = None if left == float("inf") else left + BACKSTOP_GRACE_S
            done, _pending = await asyncio.wait({task}, timeout=wait)
            if done:
                return task.result()
            if d.remaining() > 0:
                continue
            if d.cancel():
                raise d.timeout_error()
            # The save committed before the backstop fired: its answer is the
            # true one, and it is normally moments away (a rename and a
            # return). The wait is still bounded.
            done, _pending = await asyncio.wait({task}, timeout=d.post_commit_wait())
            if done:
                return task.result()
            raise d.timeout_error()
    except asyncio.CancelledError:
        d.cancel()
        task.cancel()  # the late outcome, if any, is dropped (settle checks)
        raise


def success(spec: OpSpec, kwargs: dict[str, Any], result: Any) -> dict[str, Any]:
    """The success shape the released server put on the wire: object
    results gain ok (and file, when the call named one); any other result
    rides under `result` with the same siblings."""
    head: dict[str, Any] = {"ok": True}
    for key in FILE_KEYS:
        value = kwargs.get(key)
        if isinstance(value, str):
            head["file"] = value
            break
    if isinstance(result, dict):
        if "ok" in result:
            return dict(result)
        return {**head, **result}
    return {**head, "result": result}


def _note_email_author(kwargs: dict[str, Any], payload: dict[str, Any]) -> None:
    """A write whose `author` was an email address signed with another name
    (core/authorship.py: an email address is never written into a document);
    its answer says which, in one sentence. Nothing signed (an untracked
    edit), nothing said."""
    from ..core import authorship

    if not authorship.is_email(kwargs.get("author")):
        return
    name = payload.get("tracked_as") or payload.get("author")
    if not (isinstance(name, str) and name) and kwargs.get("track"):
        name = authorship.for_file(None)
    if not (isinstance(name, str) and name):
        return
    note = authorship.email_note(name)
    before = payload.get("author_note")
    if isinstance(before, str) and before:
        if note not in before:
            payload["author_note"] = f"{note} {before}"
    else:
        payload["author_note"] = note


def _requested_timeout(kwargs: dict[str, Any]) -> float | None:
    value = kwargs.get("timeout")
    return float(value) if isinstance(value, (int, float)) and not isinstance(value, bool) else None


async def dispatch(plan: SurfacePlan, tool: str, arguments: Any) -> tuple[dict[str, Any], bool]:
    """The whole pipeline. Returns (payload, is_error); never raises."""
    cap = plan.settings.max_output_chars
    decoded: list[str] = []
    normalized_from: dict[str, Any] = {}
    try:
        op, args, normalized_from = shape(plan, arguments)
        if tool == HELP_TOOL:
            raise _refuse("INTERNAL_ERROR", "word_help is not a group tool")
        spec = resolve(plan, tool, op)
        if plan.op_tool.get(spec.name) != tool:
            normalized_from["tool"] = tool
        args, decoded = decode_json_text(spec, args)
        args, sent = normalize.normalize_args(spec.name, args, spec.args.model_fields)
        args, sent_enum = normalize.enum_fix(_schema(spec.args), args)
        if sent or sent_enum:
            normalized_from["args"] = {**sent, **sent_enum}
        kwargs = validate(spec, args)
        d = Deadline(plan.settings.timeout_for(spec.timeout_s, _requested_timeout(kwargs)))
        step = spec.before_write
        if step is not None:
            # Only an op that writes has this step (registry.register); a read
            # never moves a file. In its own worker, and before the protection
            # check below reads the document it names.
            d.put_back = await run_bounded(lambda: step(kwargs), d)
        with protection_gate.dispatched_call():
            # document protection, before anything runs.
            kwargs = protection_gate.preflight(spec.name, spec.writes, kwargs,
                                               "track" in spec.args.model_fields)
            notes = kwargs.pop("_protection_notes", None)
            result = await run_bounded(lambda: execute(spec, kwargs, d), d)
        payload = success(spec, kwargs, result)
        if notes and isinstance(payload, dict) and payload.get("ok") is not False:
            payload.update(notes)
        if spec.writes and payload.get("ok") is not False:
            _note_email_author(kwargs, payload)
        if payload.get("ok") is False:
            # An engine function that returned a refusal-shaped dict.
            return budget.cap_refusal(payload, cap), True
        if decoded:
            payload["json_text_decoded"] = decoded
        if normalized_from:
            payload["normalized_from"] = normalized_from
        supports_offset = "offset" in spec.args.model_fields
        offset = kwargs.get("offset") if isinstance(kwargs.get("offset"), int) else 0
        payload = budget.enforce(payload, cap, supports_offset=supports_offset,
                                 requested_offset=offset)
        payload = budget.lead_with_totals(payload, supports_offset=supports_offset, offset=offset)
        return payload, False
    except asyncio.CancelledError:
        raise
    except BaseException as exc:  # noqa: BLE001 (every failure becomes an envelope)
        if isinstance(exc, (KeyboardInterrupt, SystemExit)):
            raise
        payload = envelope.refusal(exc)
        if decoded:
            # Recorded on refusals too: these arguments arrived as JSON text.
            payload["error"].setdefault("details", {}).setdefault("json_text_decoded", decoded)
        if normalized_from:
            payload["error"].setdefault("details", {}).setdefault("normalized_from",
                                                                  normalized_from)
        return budget.cap_refusal(payload, cap), True
