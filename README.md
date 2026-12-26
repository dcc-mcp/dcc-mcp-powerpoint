# DCC Buddy for PowerPoint

<picture>
  <source media="(max-width: 540px) and (prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/powerpoint/icon-dark.svg" width="32" height="32">
  <source media="(max-width: 540px)" srcset="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/powerpoint/icon-light.svg" width="32" height="32">
  <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/powerpoint/lockup-dark.svg">
  <img src="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/powerpoint/lockup-light.svg" alt="DCC Buddy for PowerPoint" width="600">
</picture>

PowerPoint adapter for the DCC-MCP ecosystem — the **application layer** over
[dcc-mcp-office](https://github.com/dcc-mcp/dcc-mcp-office): deck generation
from structured content, slide composition, review decks from DCC renders,
batch PDF conversion and text replacement (via the shared core), previews and
visual validation.

**Status:** M1 + M2 authoring live. The designed pipeline runs end-to-end:
Deck IR (`office-ir/1.0`) → Open XML compile (python-pptx) → desktop COM
render (PowerPoint `DispatchEx`, dedicated instance) → PDF + per-slide PNG
previews → structural validation. On top of generation, M2 adds structured
deck modification (ppt-patch/1.0), smart semantic layers and a plugin
registry — see the skill packs below. Skill scripts are executable through
the dcc-mcp gateway (`DCC_MCP_POWERPOINT_SKILL_PATHS`). The shared C# host
in `dcc-mcp-office` remains the production COM path (M1 there).

<!-- dcc-mcp-coverage-pointer:start -->
<!-- Generated from dcc-mcp-catalog.yml by scripts/generate_adapter_pointer.py in dcc-mcp/dcc-mcp-core. Do not edit by hand. -->
## Part of the DCC Buddy host matrix

**dcc-mcp-PowerPoint** — PowerPoint adapter for DCC Buddy — deck generation (Deck IR →
Open XML compile → COM render), slide composition and review decks.

It is one of **51 host adapters** in the DCC Buddy catalog. Every adapter speaks the
same MCP protocol and builds on the same core runtime contract; each one exposes the
tools its own host needs on top of that.

- [All host adapters and install metadata](https://dcc-mcp.github.io/ecosystem)
- [Host matrix on the core README](https://github.com/dcc-mcp/dcc-mcp-core#readme)
- [Showcase](https://dcc-mcp.github.io/showcase)

This block is generated from the catalog entry in
[`dcc-mcp-catalog.yml`](https://github.com/dcc-mcp/dcc-mcp-core/blob/main/dcc-mcp-catalog.yml).
Re-run the generator after changing the catalog.
<!-- dcc-mcp-coverage-pointer:end -->

## Install and enable

Install or update the official `dccmcp` CLI first. It is the standard control
plane for DCC-MCP adapters and skills; `dcc-mcp-cli` remains the compatibility
name for existing automation. Do not use a hand-written gateway configuration
as the primary installation path.

Linux and macOS:

```bash
curl -fL https://raw.githubusercontent.com/dcc-mcp/dcc-mcp-cli/main/scripts/install-cli.sh -o install-cli.sh
cat install-cli.sh
sh ./install-cli.sh
```

Windows PowerShell:

```powershell
Invoke-WebRequest https://raw.githubusercontent.com/dcc-mcp/dcc-mcp-cli/main/scripts/install-cli.ps1 -OutFile .\install-cli.ps1
Get-Content -Raw .\install-cli.ps1
& .\install-cli.ps1
```

Install the adapter wheel with its `sidecar` extra. The extra provides the
official `dcc-mcp-server` binary that the launcher needs; without it,
`dcc-mcp-powerpoint serve` cannot find a server. Alternatively, install
`dcc-mcp-server` yourself and set `DCC_MCP_SERVER` to its absolute path:

```powershell
python -m pip install "dcc-mcp-powerpoint[sidecar]"
```

In one terminal, start the standalone service and leave it running. This
command is blocking and does not return until the service stops:

```powershell
dcc-mcp-powerpoint serve
```

In a second terminal, verify that the CLI discovers the PowerPoint skills:

```powershell
dccmcp doctor
dccmcp wait-ready --dcc-type powerpoint
dccmcp search --dcc-type powerpoint --query "generate a PowerPoint deck"
```

The `serve`, `doctor`, `wait-ready` and `search` commands above need only the
`sidecar` extra. Deck authoring and rendering need more:

- **Generate decks** (`powerpoint-deck / generate_deck`): install the optional
  `authoring` extra, which supplies the Open XML compiler dependencies:

  ```powershell
  python -m pip install "dcc-mcp-powerpoint[sidecar,authoring]"
  ```

  These libraries stay out of the base stdlib-only runtime and are opt-in.
- **Render PDF and slide previews** on Windows: the `authoring` extra also
  installs `pywin32`; desktop Microsoft PowerPoint must be present for the
  COM render step. Without it, compilation still succeeds and the render
  step reports an explicit reason instead of producing fake artifacts.
- **`compile` / `inspect` only**: these host-backed CLI subcommands need
  `dcc-office-host` on `PATH` or `DCC_OFFICE_HOST` set to its absolute path.
  The pip `[sidecar]` route does not bundle the host; the Windows standalone
  bundle does. If you use the pip route, either install `dcc-office-host` or
  use the standalone bundle for these two subcommands. None of `serve`,
  `doctor`, `wait-ready`, `search` or skill-script deck generation depend on
  the host.

Use `dcc-mcp-cli` only when maintaining an existing script. See the
[installation guide](install.md) for the Windows host requirement, the
standalone bundle checksum flow and source checkout setup.

## Design (two-layer sidecar)

```text
Agent → dcc-mcp-gateway (Rust, dcc-mcp-core)
          → dcc-mcp-server sidecar  (lifecycle: RFC #998)
              → office-host.exe --app=powerpoint  (C#, dcc-mcp-office)
                  → POWERPNT.EXE (COM, interactive user session)
```

- Gateway + sidecar lifecycle: existing `dcc-mcp-core` machinery.
- `dcc-office-host`: shared C# runtime from `dcc-mcp-office`. The Windows
  standalone bundle includes the host; the Python client resolves it from
  `DCC_OFFICE_HOST`, the executable's `lib` directory, or `PATH`, in that order.
  It does not automatically download or verify the host. See the
  [installation guide](install.md) for bundle verification and setup.
- This repo owns: PowerPoint IR semantics, `powerpoint.deck.generate` /
  `powerpoint.slide.compose` / `powerpoint.slide.render`, template
  registry entries, and the PowerPoint skill packs.

## Skill packs

- `powerpoint-deck` — generate an editable deck from structured content
  (template → semantic layouts → IR → Open XML → COM finalize → previews →
  validation loop; proposal §15.3/§15.4). Generated decks are tagged with
  six semantic layers (background/decoration/header/content/accent/footer).
- `powerpoint-edit` — modify existing decks with a structured patch
  document (ppt-patch/1.0): text, notes, pictures, fills/lines, visibility,
  shape deletion, slide add/delete/move (new slides compile from Deck IR
  layouts) and layer assignment. All-or-nothing saves.
- `powerpoint-layers` — smart semantic layers over shapes (native
  `::layer=<name>` name tags): list, show/hide, restack z-order
  (front/back/above/below) and recolor per layer.
- `powerpoint-plugins` — discover and invoke user-installed plugins
  (plugin.json manifest + stdin-JSON script contract, subprocess isolation,
  timeout caps).
- `powerpoint-review` — `dcc.review-deck-from-renders`: build review decks
  from Maya/Houdini/Blender/Unreal renders + shot/asset metadata
  (proposal §15.7).

## Capability-boundary showcase

`examples/capability_boundary_showcase.json` is a 17-slide deck that walks
every semantic layout and the M2 capability surfaces: generation (IR → Open
XML → COM render → validation), smart layers (list / visibility / recolor /
reorder / assign), the patch engine (7-operation ppt-patch/1.0 with
all-or-nothing saves) and the plugin registry (deck-stats demo plugin in
`examples/plugins/`). See
`examples/output/capability-boundary/README.md` for the full runbook and
artifact map.

## Agent usage (via dcc-mcp-cli / gateway)

1. Start the registered adapter (the launcher binds the bundled skill packs
   and script runtime to the official `dcc-mcp-server`):
   `dcc-mcp-powerpoint serve`
2. Run a skill script directly (gateway `execute_script` contract —
   stdin JSON or CLI flags):
   ```bash
   python src/dcc_mcp_powerpoint/skills/powerpoint-deck/scripts/generate_deck.py \
     --input examples/dcc_mcp_framework_intro.json --out out
   ```
3. Validate the packs with the official linter:
   ```bash
   dcc-mcp-cli lint src/dcc_mcp_powerpoint/skills --warnings-as-errors --non-interactive
   ```

## Development

```bash
pip install -e .[dev,sidecar]
pytest
```

## License

MIT
