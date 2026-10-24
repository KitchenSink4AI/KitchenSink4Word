# KitchenSink4Word .mcpb Bundle

This directory builds the MCP Bundle (`.mcpb`) for one-click Claude Desktop
installs and Smithery's Local (MCPB Bundle) listing.

**Design: thin uvx launcher.** The archive carries only `manifest.json` and
`icon.png` (~4 kB). The manifest's `mcp_config` tells the client to run
`uvx kitchensink4word==<version>`, so the actual server is fetched from PyPI
at first launch. Nothing from `src/` is bundled: bundling the server was
excluded because pywin32's `.pth` bootstrap and pydantic-core's compiled
wheels are not portable under `server/lib` bundling. End users need uv installed (`uvx` ships with uv);
this is the standard arrangement for Python MCP servers.

## Files

| File | Role | In the archive? |
|---|---|---|
| `manifest.json` | The bundle manifest (binary/uvx shape, manifest_version 0.3) | yes |
| `icon.png` | 512x512 icon: the KitchenSink4AI app icon (ringed symbol on the dark tile), the same file in every product bundle | yes |
| `smoke_test.py` | Post-build verification | no |
| `.mcpbignore` | Keeps everything but manifest + icon out of the archive | no |
| `kitchensink4word.mcpb` | The packed bundle | output |

## Rebuild per release

The pinned version appears in `manifest.json` **twice** and must match the
version just published to PyPI:

- `"version": "X.Y.Z"`
- `"args": ["kitchensink4word==X.Y.Z"]`

The pin is deliberate: uvx caches resolved environments, and an unpinned spec
can serve a stale cached version. **Every PyPI release therefore needs a
manifest bump and a repack.** After editing the two version strings:

```
mcpb pack bundle bundle/kitchensink4word.mcpb
.venv\Scripts\python.exe -X utf8 bundle\smoke_test.py
.venv\Scripts\python.exe -X utf8 scripts\bundle_release.py bundle\kitchensink4word.mcpb
```

`scripts/bundle_release.py` runs the same check the server runs before it opens a
downloaded bundle, then writes `kitchensink4word-X.Y.Z.mcpb` (the same bytes) and
`kitchensink4word-X.Y.Z.mcpb.sha256` beside the packed file.

(`mcpb` comes from `npm install -g @anthropic-ai/mcpb`. The smoke test
verifies archive contents, manifest shape, the version pin, and performs a
live stdio initialize handshake through uvx against the published package,
so run it only after the new version is actually on PyPI.)

The icon is the KitchenSink4AI brand app icon, replaced as a file when the brand art changes.

## Claude Desktop install (manual test / direct distribution)

Double-click `kitchensink4word.mcpb`, or drag it into the Claude Desktop
window, or Settings → Extensions → Advanced settings → Install Extension.
Desktop writes the manifest's `mcp_config` into its config; the first launch
resolves the package from PyPI (needs network + uv on the machine).

## Settings (`user_config`)

Version 3.0 has no install-screen settings. The manifest's `user_config` is empty
and `mcp_config.env` passes one fixed setting, `KS4W_INSTALL_ROUTE=mcpb`, which tells
the server it runs from this bundle, so `update_now` offers the new bundle rather
than a `uvx` refresh. Earlier bundles offered two
checkboxes, "Load every tool at startup" and "Lock the tool set at startup"; they
belonged to the capability packs, which 3.0 removed, because every operation is
available from the first message. A bundle from before 3.0 that still writes
`KS4W_ALL_TOOLS`, `KS4W_LOCK_TOOLS=false` or `KS4W_MODE=lite` keeps working: the
server ignores them and names the settings in one line on stderr. A setting that
locked the tools (`KS4W_LOCK_TOOLS` switched on, `KS4W_PACK_POLICY=locked` or a
`KS4W_MODE` list of packs) stops the server at start, with a line that names
`KS4W_READ_ONLY` and `KS4W_FORBID` as the replacements. Administrators who want a narrower server set those two
variables in the server's configuration (see the README).

Tip worth repeating in install docs: in Claude Desktop's Tool permissions,
set the Read-only tools group to Always Allow. Those tools cannot change
anything, and it stops most permission prompts.

## Publish to Smithery (Local / MCPB Bundle listing)

Authentication is yours, not an agent's: log in yourself with the Smithery
CLI (`smithery login`, or `npx @smithery/cli login`) before publishing.

```
smithery mcp publish bundle/kitchensink4word.mcpb -n <your-org>/kitchensink4word
```

**Tools-array constraint (a smithery-ai/cli bug):** the Smithery registry
rejects (HTTP 400) any bundle whose manifest declares a `tools` array,
because the MCPB tools schema is incompatible with the registry's Tool
schema. This bundle's manifest deliberately carries **no** `tools` array, so
it publishes as-is. If a `tools` array is ever added for Claude Desktop
display purposes, maintain two variants: one with `tools` for direct
distribution, one stripped for Smithery. `smoke_test.py` fails if `tools`
sneaks into the packed manifest.

## Attach to a GitHub release

Attach the `.mcpb` as a release asset (do not commit the binary):

```
gh release upload vX.Y.Z bundle/kitchensink4word.mcpb bundle/kitchensink4word-X.Y.Z.mcpb bundle/kitchensink4word-X.Y.Z.mcpb.sha256 --repo KitchenSink4AI/KitchenSink4Word
```

All three files go on every release from 3.0.0 on: `update_now` downloads the
versioned bundle and its `.sha256` from the release of the new version, and the
unversioned file keeps the site's `releases/latest/download` link working.

or include it in `gh release create vX.Y.Z ... bundle/kitchensink4word.mcpb`.
Because the manifest pins the PyPI version, each release's asset is specific
to that release; never re-upload an old `.mcpb` to a new tag.

## Platform note

`compatibility.platforms` is declared `["win32"]`: the live-COM tier needs
Windows with Word installed, and this release is tested on Windows only.

## Signing

`mcpb sign` is optional and currently skipped; unsigned bundles install
with a warning. Revisit if a directory submission requires a signature.


## Field notes (validated on the Microsoft Store Desktop build)
- End users need uv on PATH (pip install uv); without it Desktop shows a
  generic "Server disconnected". First launch after installing uv may need
  a full Desktop restart (running processes hold a stale environment).
- The Store build has no .mcpb file association and no drag-drop install;
  the working path is Settings > Extensions > Advanced settings > Install
  extension. Dropping the file on the window attaches it to the chat.
