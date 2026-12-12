# Studio presentation assets

DCC-MCP artwork, Studio `0.2.0-rc.1` (candidate, 2026-12-12, sRGB).
The source snapshot is identified by SHA-256 because the Studio files were
local at export time. No artwork checkout is required at runtime.

Studio filenames identify the **background**. Packaged filenames identify
the **foreground**. The light master produces `dcc-mcp-logo-dark.png`,
and the dark master produces `dcc-mcp-logo-light.png`.

The Hatch wheel and source distribution include the two assets under
`src/dcc_mcp_powerpoint/brand/assets/`. PyOxidizer consumes the package
as filesystem-relative resources. The compiler currently paints dark cover
and closing backgrounds, so both request the light foreground. The light
canvas variant is available through `resolve_logo(..., dark_background=False)`.
The `brand://dcc-mcp` registration, decoration layer and picture positions
remain unchanged.

The compiler maps background, soft background, panel, accents, text,
muted, ghost and column heading ink to Studio dark `canvas`, `inset`,
`panel`, `action`, `success`, `text`, `secondary`, `line` and `onAction`.
The example outputs are historical captures.

## Reproduce the export

Use the artwork checkout's `@resvg/resvg-js` 2.6.2. Keep the original
`0 0 361 96` viewBox, paths and colors. Center the whole design on a
transparent 900 × 400 canvas. Run from this repository's root in PowerShell
with `$artwork` set to the source checkout.

```powershell
@'
const fs = require('node:fs');
const path = require('node:path');
const root = path.resolve(process.argv[2]);
const { Resvg } = require('node:module').createRequire(path.join(root, 'package.json'))('@resvg/resvg-js');
for (const [canvas, ink] of [['light', 'dark'], ['dark', 'light']]) {
  const source = path.join(root, 'studio/brand/family/dcc-mcp-wordmark-' + canvas + '.svg');
  const svg = fs.readFileSync(source, 'utf8').replace('width="361" height="96"',
    'width="900" height="400" preserveAspectRatio="xMidYMid meet"');
  const png = new Resvg(svg, {font: {loadSystemFonts: false}}).render();
  if (png.width !== 900 || png.height !== 400) throw Error('Check master registration');
  fs.writeFileSync('src/dcc_mcp_powerpoint/brand/assets/dcc-mcp-logo-' + ink + '.png', png.asPng());
}
'@ | node - $artwork
```

## Source and export checksums

| File | SHA-256 |
| --- | --- |
| `studio/system.json` | `4eabbf54ad9cc758b91e0524cc709a6cc261ec1eef07ad50be9ffad635d2aa5d` |
| `studio/brand/family/dcc-mcp-wordmark-light.svg` | `2723442c48e3275de73e3fcbfd59103cc1592cddebe963fe47af4d95b0ea7fd1` |
| `studio/brand/family/dcc-mcp-wordmark-dark.svg` | `d21dd3e0d2a85cd50b347a368309bffb54909a38f5a6fe6b83d1979cc473bea1` |
| `src/dcc_mcp_powerpoint/brand/assets/dcc-mcp-logo-dark.png` | `ddf673a1f2bfb0a7c9969f18d73b0a06675ea2e7135ecc845e7c8dadb0b959b5` |
| `src/dcc_mcp_powerpoint/brand/assets/dcc-mcp-logo-light.png` | `afbc488f1710e8f2b68830ede2fa5bffa263ed5a0f8ff47ae47dd17fd344de43` |
