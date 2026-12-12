# DCC Buddy for PowerPoint

<picture>
  <source media="(max-width: 540px) and (prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/powerpoint/icon-dark.svg" width="32" height="32">
  <source media="(max-width: 540px)" srcset="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/powerpoint/icon-light.svg" width="32" height="32">
  <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/powerpoint/lockup-dark.svg">
  <img src="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/powerpoint/lockup-light.svg" alt="DCC Buddy for PowerPoint" width="600">
</picture>

DCC-MCP 生态的 PowerPoint 适配器 —— 作为
[dcc-mcp-office](https://github.com/dcc-mcp/dcc-mcp-office) 之上的
**应用适配层**：从结构化内容生成 Deck、Slide 编排、DCC 渲染产物评审 Deck、
批量转 PDF、批量替换文字、逐页预览与视觉校验。

使用 `dcc-mcp-powerpoint` 生成和检查演示文稿，安装与验证步骤见[安装指南](install.md)。
Open XML 编译无需启动 PowerPoint，桌面渲染需要 Windows 和本机 PowerPoint。

## 设计（两层 Sidecar）

```text
Agent → dcc-mcp-gateway (Rust, dcc-mcp-core)
          → dcc-mcp-server sidecar  (生命周期：RFC #998)
              → office-host.exe --app=powerpoint  (C#, dcc-mcp-office)
                  → POWERPNT.EXE (COM, 当前登录用户会话)
```

## Skill Pack

- `powerpoint-deck` — 从结构化内容生成可编辑 Deck（模板 → 语义布局 →
  IR → Open XML → COM 终稿 → 预览 → 校验循环）。
- `powerpoint-review` — `dcc.review-deck-from-renders`：从
  Maya/Houdini/Blender/Unreal 渲染与 Shot/Asset 元数据生成评审 Deck。

详见 [AGENTS.md](./AGENTS.md)。

## 许可

MIT
