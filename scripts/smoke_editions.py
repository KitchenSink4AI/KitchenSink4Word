"""Validate installed edition wheels, MCP wire identity and bundle contents.

Community ships app and policy wheels; Business ships core, policy and launcher
wheels. The properties being proved are the same as before the
split: the two editions expose an identical tool surface, the Business
artifacts carry no Community guidance, the console and stdio entry points
start, and nothing reaches the network.
"""
from __future__ import annotations
import argparse
import asyncio
import hashlib
import json
import os
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
CORE_VERSION = __import__("tomllib").loads(
    (ROOT / "pyproject.toml").read_text("utf-8"))["project"]["version"]

#: A distribution must not ship a wheel granted under the other license.
FORBIDDEN_LICENSE = {"community": "LicenseRef-KitchenSink-Commercial",
                     "business": "AGPL-3.0-only"}

CHECK = r"""
import asyncio, json, os, sys
from pathlib import Path
sys.path.insert(0, sys.argv[1])
edition = sys.argv[2]
root = Path(sys.argv[1]).resolve()

# The launcher injects the policy; nothing else in this process chooses one.
if edition == "community":
    import ks4word_community_launch as launcher
    build_policy = launcher.build_policy
else:
    import ks4word_business_launch as launcher
    build_policy = launcher.build_policy
from word_mcp import license_policy
license_policy.install(build_policy())

from word_mcp import server
from fastmcp import Client
from docx import Document

assert Path(server.__file__).resolve().is_relative_to(root), server.__file__
os.environ["KS4W_UPDATE_CHECK"] = "off"
# Failure is loud if either installed edition attempts a network update.
import urllib.request
def blocked(*a, **k):
    raise AssertionError("Unexpected runtime network request")
urllib.request.urlopen = blocked
path = root / "smoke.docx"
doc = Document()
doc.add_paragraph("original")
doc.save(path)

if edition == "community":
    from ks4_license_community.notices import WARNING_13
else:
    WARNING_13 = None

from word_mcp.settings import Settings
async def check():
    # FAMILY SURFACE: the fixed tool list, one compact JSON block per answer.
    async with Client(server.create_server()) as client:
        init = client.initialize_result
        caps = init.capabilities.tools
        assert not (caps and caps.listChanged), "tools.listChanged is advertised"
        result = await client.call_tool("word_read", {"op": "get_server_info"})
        assert result.structured_content is None and len(result.content) == 1
        info = json.loads(result.content[0].text)
        assert info["ok"] is True, info
        tools = await client.list_tools()
        changed = await client.call_tool("word_edit", {"op": "search_and_replace", "args": {
            "file_path": str(path), "replacements": [{"find": "original", "replace": "changed"}],
            "live": "off"}})
        assert not changed.is_error, changed.content[0].text
        assert Document(path).paragraphs[0].text == "changed"
    # A forbidden op refuses at call time, decided by the launch setting.
    async with Client(server.create_server(Settings(forbid=("word_count",)))) as client:
        refused = await client.call_tool("word_read", {"op": "word_count", "args": {
            "file_path": str(path)}}, raise_on_error=False)
        assert refused.is_error
        assert json.loads(refused.content[0].text)["error"]["code"] == "NOT_AVAILABLE"
        return {"name": init.serverInfo.name, "version": init.serverInfo.version,
                "core_version": info["core_version"],
                "edition": info["edition"], "license": info["licensing"]["license"],
                "status": info["licensing"]["status"],
                "warning_in_instructions": bool(WARNING_13) and WARNING_13 in init.instructions,
                "tools": [[t.name, t.annotations.model_dump(exclude_none=True)] for t in tools],
                # Community reports "state", the Business channel "status"
                "update_state": info["update_check"].get("state") or info["update_check"].get("status"),
                "word_edit": "passed"}
async def served_strings():
    # Owner-test mode: every string the server SERVES (instructions,
    # tool text and schemas, word_help for every op and topic, refusal hints)
    # carries no unfilled copy slot, no em dash and no home folder.
    from word_mcp import envelope
    texts = []
    async with Client(server.create_server()) as client:
        texts.append(client.initialize_result.instructions or "")
        for t in await client.list_tools():
            texts.append(json.dumps(t.model_dump(exclude_none=True), ensure_ascii=False))
        for tool_name, ops in json.loads((await client.call_tool("word_help", {})).content[0].text)["tools"].items():
            for op in ops:
                texts.append((await client.call_tool("word_help", {"op": op})).content[0].text)
        texts.append((await client.call_tool("word_help", {"topic": "location"})).content[0].text)
    texts += list(envelope.HINTS.values())
    blob = json.loads(json.dumps(texts))
    home = str(Path.home())
    bad = []
    for text in blob:
        for marker in ("COPY" "_SLOT:", "COPY PENDING", "FACTS TO CONVEY", "PLACEHOLDER",
                       chr(0x2014)):
            if marker in text:
                bad.append(marker)
        if home.lower() in text.lower() or home.replace(chr(92), "/").lower() in text.lower():
            bad.append("home folder")
    return sorted(set(bad))
result = asyncio.run(check())
if len(sys.argv) > 3 and sys.argv[3] == "owner-test":
    result["served_string_defects"] = asyncio.run(served_strings())
print(json.dumps(result))
"""


def community_needles() -> tuple[str, ...]:
    import importlib.util
    source = (ROOT / "packages/kitchensink4-license-community/src"
              / "ks4_license_community/notices.py")
    spec = importlib.util.spec_from_file_location("_smoke_notices", source)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module.guidance_needles()


def payload_digest(wheel: Path) -> str:
    """Content hash of a wheel's SOURCE members, ignoring zip timestamps.

    Wheels are not byte-reproducible across builds, so comparing wheel bytes
    would be a claim the format cannot support. dist-info is excluded too,
    because the two core wheels are deliberately labelled differently: one
    AGPL at X.Y.Z, one commercial at X.Y.Z+commercial. What must be identical
    is the code, and that is exactly what this digest covers.
    """
    with zipfile.ZipFile(wheel) as archive:
        parts = sorted((name, hashlib.sha256(archive.read(name)).hexdigest())
                       for name in archive.namelist()
                       if name.startswith("word_mcp/"))
    assert parts, f"{wheel.name} has no payload outside dist-info"
    return hashlib.sha256(repr(parts).encode()).hexdigest()


def wheels_for(folder: Path) -> dict:
    found = {}
    for wheel in folder.glob("*.whl"):
        if wheel.name.startswith("kitchensink4word_core-"):
            found["core"] = wheel
        elif wheel.name.startswith("kitchensink4_license_"):
            found["policy"] = wheel
        else:
            found["launcher"] = wheel
    expected = ({"core", "policy", "launcher"} if folder.name == "business"
                else {"policy", "launcher"})
    assert not set(found) - expected, f"{folder} has unexpected wheels"
    missing = expected - set(found)
    assert not missing, f"{folder} is missing {sorted(missing)}"
    return found


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("artifacts", type=Path)
    parser.add_argument("--owner-test", action="store_true",
                        help="Owner-test mode: also scan every served string for copy slots, em dashes "
                             "and home folders")
    args = parser.parse_args()
    needles = community_needles()
    reports = {}
    for name in ("community", "business"):
        folder = args.artifacts.resolve() / name
        wheels = wheels_for(folder)
        bundle, = folder.glob("*.mcpb")
        licenses = {}
        for role, wheel in wheels.items():
            with zipfile.ZipFile(wheel) as z:
                names = z.namelist()
                assert not any(n.endswith((".pem", ".docx", ".env")) or "/tests/" in n
                               for n in names)
                meta, = [n for n in names if n.endswith(".dist-info/METADATA")]
                declared = ""
                for line in z.read(meta).decode("utf-8").splitlines():
                    if line.startswith("License-Expression:"):
                        declared = line.split(":", 1)[1].strip()
                        break
                # No conflicting grant anywhere in a shipped distribution.
                assert declared, f"{wheel.name} declares no license"
                assert FORBIDDEN_LICENSE[name] not in declared, (
                    f"{wheel.name} declares {declared} in a {name} distribution")
                licenses[role] = declared
                if name == "business":
                    for member in names:
                        if Path(member).suffix in {".png", ".pyc"}:
                            continue
                        text = z.read(member).decode("utf-8", errors="replace")
                        for needle in needles:
                            assert needle not in text, f"{wheel.name}::{member}"
        with zipfile.ZipFile(wheels["policy"]) as z:
            names = z.namelist()
            if name == "community":
                source = z.read("ks4_license_community/notices.py")
                assert bytes.fromhex("c2a7") + b"13" in source
                assert b"?13" not in source
            # The shared adapter wheel is product-neutral: no generated
            # metadata, no product name, identical for every editor.
            assert not [n for n in names if n.endswith("_edition.json")]
            meta, = [n for n in names if n.endswith(".dist-info/METADATA")]
            if name == "business":
                assert "Requires-Dist: cryptography>=42" in z.read(meta).decode()
        with zipfile.ZipFile(wheels["launcher"]) as z:
            names = z.namelist()
            meta, = [n for n in names if n.endswith(".dist-info/METADATA")]
            metadata = z.read(meta).decode()
            expected_license = ("LicenseRef-KitchenSink-Commercial" if name == "business"
                                else "AGPL-3.0-only")
            assert "License-Expression: " + expected_license in metadata
            expected_core_pin = ("kitchensink4word-core==" + CORE_VERSION
                                 + ("+commercial" if name == "business" else ""))
            if name == "business":
                assert "Requires-Dist: " + expected_core_pin in metadata
            else:
                assert "Requires-Dist: kitchensink4word-core" not in metadata
                assert "Requires-Dist: kitchensink4-license-community==0.2.0" in metadata
                assert "word_mcp/__init__.py" in names and "word_mcp/server.py" in names
            ep, = [n for n in names if n.endswith("/entry_points.txt")]
            entry_points = z.read(ep).decode()
            if name == "business":
                assert "kitchensink4word-business" in entry_points
                assert "ks4word_business_launch/_edition.json" in names
            else:
                assert "word-mcp" in entry_points and "kitchensink4word" in entry_points
        module = f"ks4word_{name}_launch"
        with zipfile.ZipFile(bundle) as z:
            guide = z.read("INSTALL.md").decode("utf-8")
            if name == "community":
                assert "§13" in guide
            else:
                for needle in needles:
                    assert needle not in guide
            manifest = json.loads(z.read("manifest.json"))
            assert manifest["display_name"].endswith(name.title())
            assert manifest["server"]["mcp_config"]["args"] == ["-m", module]
            assert manifest["server"]["mcp_config"]["command"] == "${user_config.python_path}"
            for wheel in wheels.values():
                assert z.read(wheel.name) == wheel.read_bytes()
            assert {"LICENSE", "INSTALL.md", "icon.png"} <= set(z.namelist())
        with tempfile.TemporaryDirectory(prefix="ks4w-installed-smoke-") as scratch:
            subprocess.run([sys.executable, "-m", "pip", "install", "--no-deps",
                            "--no-compile", "--target", scratch,
                            *[str(w) for w in wheels.values()]],
                           check=True, capture_output=True, text=True,
                           stdin=subprocess.DEVNULL)
            child_env = {**os.environ, "KS4W_UPDATE_CHECK": "off", "PYTHONDONTWRITEBYTECODE": "1"}
            child_env.pop("KS4W_LICENSE_FILE", None)
            result = subprocess.run([sys.executable, "-I", "-c", CHECK, scratch, name,
                                     "owner-test" if args.owner_test else ""],
                                    check=True, capture_output=True, text=True,
                                    encoding="utf-8", env=child_env,
                                    stdin=subprocess.DEVNULL)
            info = json.loads(result.stdout)
            if args.owner_test:
                assert info["served_string_defects"] == [], (
                    f"{name}: served strings carry {info['served_string_defects']}")
            from fastmcp import Client
            from fastmcp.client.transports import StdioTransport

            async def stdio_check():
                transport = StdioTransport(
                    command=sys.executable,
                    args=["-m", module],
                    env={"PYTHONPATH": scratch, "PYTHONDONTWRITEBYTECODE": "1",
                         "KS4W_UPDATE_CHECK": "off", "KS4W_LICENSE_FILE": "",
                         # the retired settings that did not limit the tools
                         # (what released bundles write) still start
                         "KS4W_ALL_TOOLS": "false", "KS4W_LOCK_TOOLS": "false"},
                    cwd=scratch, keep_alive=False)
                async with Client(transport) as client:
                    init = client.initialize_result
                    assert init.serverInfo.name == info["name"]
                    assert init.serverInfo.version == info["version"]
                    assert not (init.capabilities.tools and init.capabilities.tools.listChanged)
                    response = await client.call_tool("word_read", {"op": "get_server_info"})
                    assert json.loads(response.content[0].text)["edition"] == name
                    tools = await client.list_tools()
                    # the legacy start-up settings above changed nothing
                    assert [[t.name, t.annotations.model_dump(exclude_none=True)]
                            for t in tools] == info["tools"]
                    return len(tools)

            info["stdio_startup_tools"] = asyncio.run(
                asyncio.wait_for(stdio_check(), timeout=60))
            # a retired setting that LIMITED the
            # tools stops the shipped server instead of starting everything.
            locked = subprocess.run(
                [sys.executable, "-m", module], cwd=scratch, stdin=subprocess.DEVNULL,
                capture_output=True, text=True, timeout=60,
                env={**child_env, "PYTHONPATH": scratch, "KS4W_PACK_POLICY": "locked"},
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            assert locked.returncode == 2 and "KS4W_FORBID" in locked.stderr, (
                f"{name}: KS4W_PACK_POLICY=locked did not stop the server: "
                f"{locked.returncode} {locked.stderr[-300:]}")
            info["retired_lock_stops_start"] = True
            assert info["stdio_startup_tools"] == 10
            assert info["edition"] == name
            assert info["warning_in_instructions"] == (name == "community")
            assert ("+business" in info["version"]) == (name == "business")
            info["wheel_sha256"] = {role: hashlib.sha256(w.read_bytes()).hexdigest()
                                    for role, w in wheels.items()}
            core_wheel = wheels["core"] if name == "business" else wheels["launcher"]
            info["core_payload_digest"] = payload_digest(core_wheel)
            info["licenses"] = licenses
            info["core_wheel"] = core_wheel.name
            reports[name] = info
    community_tools = {name: dict(annotations)
                       for name, annotations in reports["community"]["tools"]}
    business_tools = {name: dict(annotations)
                      for name, annotations in reports["business"]["tools"]}
    # Community's update check can reach PyPI; Business verifies offline.
    assert community_tools["word_app"].pop("openWorldHint") is True
    assert business_tools["word_app"].pop("openWorldHint") is False
    assert community_tools == business_tools
    # One shared core under both editions: same members, same content.
    assert (reports["community"]["core_payload_digest"]
            == reports["business"]["core_payload_digest"])
    for info in reports.values():
        info["tool_count"] = len(info.pop("tools"))
    print(json.dumps(reports, indent=2))


if __name__ == "__main__":
    main()
