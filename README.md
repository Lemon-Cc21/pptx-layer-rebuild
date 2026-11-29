# PPTX Layer Rebuild

一个 Codex 技能，用于把图片型 PPTX 或幻灯片截图还原为可编辑的 PowerPoint。适合需要保留原稿版式，又要修改文案、数字、表格或图形的场景。

- 背景重建，卡片、图标、插画与文字可分层选择。
- 一个标题或连续正文块用一个原生文本框，支持框内多行和混合格式。
- 数据表使用原生单元格，已知数据的图表可在 PowerPoint 中编辑。
- 附带源文件检查、版式构建与 Windows 桌面 PowerPoint 渲染脚本。

### 安装

把仓库克隆到 Codex 可发现的技能目录。已设置 `CODEX_HOME` 时，使用该目录下的 `skills`。默认安装示例如下。

```powershell
git clone https://github.com/Lemon-Cc21/pptx-layer-rebuild.git "$env:USERPROFILE\.codex\skills\pptx-layer-rebuild"
```

在 Codex 中附上源文件，并发送下面的请求。

> 用 $pptx-layer-rebuild 把附件还原成可编辑 PPTX，按原稿逐页验收。每个连续文字块用一个文本框。

### 本地构建示例

构建脚本需要 Python 3.10 或更新版本及 `python-pptx`。示例使用虚构数据与自制插图。

```shell
python -m pip install -r requirements.txt
python scripts/build_pptx.py examples/demo.json demo.pptx
python scripts/inspect_pptx.py demo.pptx --expect-slides 1 --require-text-slide 1 --require-table-slide 1 --require-chart-slide 1
```

Windows 安装了桌面 PowerPoint 时，可在登录桌面的 PowerShell 中导出预览。环境中已有 `$pptx-win` 时，优先使用它的预检和渲染流程。

```powershell
.\scripts\render-powerpoint.ps1 -InputPptx .\demo.pptx -OutputDir .\demo-preview
```

版式清单由 Codex 根据原稿识别和撰写，构建脚本将清单写成原生 PowerPoint 对象。图片素材可使用原稿裁切或用户授权的资源。复杂光效和不可得的原字体通常需要近似匹配。见 [版式清单格式](references/manifest.md)。

### 许可

[MIT License](LICENSE)
