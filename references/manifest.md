# 版式清单

`scripts/build_pptx.py` 将 JSON 版式清单写成可编辑的 PPTX。清单应保存实际选择的版式和文字，背景与图片文件放在相对于该清单可定位的位置。演示样例见 [demo.json](../examples/demo.json)。

- 根级 `width` 和 `height` 对应同一个源画布的像素尺寸。所有坐标与尺寸用同一画布的像素。原点在左上，`box` 的四个值依次为左、上、宽、高。
- `slides` 按页序排列。每页的 `background` 可以是 `#RRGGBB` 或 `{"path":"image.png"}`。图片底图是可选中的图片对象。
- 每页的 `objects` 按从底层到顶层排列。给经常编辑的对象提供 `name`，方便在选择窗格定位。

| 对象 `type` | 字段 |
| --- | --- |
| `text` | `box` 与 `text`，或同一个框内的 `paragraphs`。段落可为字符串或 `{"runs":[...]}`，各文字片段用 `text`、`font`、`size`、`color`、`bold`、`italic` 指定。框可设 `align`、`valign`、`wrap` 与 `margin`。 |
| `shape` | `box`、`geometry`（`rect`、`roundRect`、`ellipse`）、`fill`、`stroke`、`stroke_width`。可带文字。 |
| `line` | `from`、`to` 两个坐标点，`stroke` 和 `stroke_width` 控制线条，可以用 `arrow: true` 指定终点箭头。 |
| `image` | `box`、`path` 和可选 `alt`。先在资产准备阶段裁切、对比例，或在 PowerPoint 中调整。 |
| `table` | `box` 和 `rows`。可设置 `column_widths`、`row_heights`、`header_fill`、`header_color`。`merge` 形如 `[[起始行,起始列,结束行,结束列]]`，索引从零开始。 |
| `chart` | `box`、`chart_type`（`column` 或 `line`）、`categories` 和 `series`。每个系列有 `name`、`values` 和可选 `fill`，长度应与分类一致。可传入 `title`。 |

文字字号 `size` 和图形边宽 `stroke_width` 同样以源画布像素表示。颜色使用十六进制 RGB 字符串。多段版式中，先设置大致的边界，再打开导出文件对照检查。渲染器和本机字体会影响字宽、字重及行高。

如果原图使用的阴影、渐变、蒙版或自由形状超过清单所表达的范围，可在 PowerPoint 中追加可编辑效果。整组文字仍要保留在同一个原生文本框内。
