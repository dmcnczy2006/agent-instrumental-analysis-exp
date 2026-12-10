# 图与表

## 通用

- 编号按正文**首次引用顺序**连续编号；新增/删除后全文重排编号和引用。
  避免“图 6 出现在图 5 前”。
- 编号直接写数字，**不用 Word 自动编号/交叉引用域**。
  重排用 `python scripts/docx_patch.py FILE renumber --dry-run` 看映射，再实跑。
- 题注格式全文统一：`图1. 名称` / `表1. 名称`（编号与名称之间一个英文句点 + 空格）。
- 图/表放在首次提及的段落之后，不堆在文末；正文先引用再出现。
- 同一 docx 含两个实验时，图表各自从 1 重新编号。

## 表

- Word 三线表，不贴 Excel 截图：顶线、底线 sz 8；表头下一条 sz 4；无竖线、无内横线。
- **表题、表内文字（含表头）、表注一律小四 12 pt**：
  表题加粗居中、表头行加粗、数据行不加粗（数字居中或按小数点对齐）、表注不加粗。
  这一条优先于绪论“表头比正文小一号”，不要改回五号/小五。
- 表题在表上方，与表 `keepNext`；表行 `cantSplit`；长表跨页时重复表头（`tblHeader`）。
- 表头写“量/单位”：`E/mV`、`c(F⁻)/(mol/L)`、`v/(V/s)`。
- 同一列有效数字一致；缺测写“—”，不写 0。
- 表注写清组别、温度、单位、取绝对值等。
- 过宽/列多时调列宽、压缩文字，**不降字号**。

`docx_kit.Builder.table(header, rows, widths, caption=None, note=None)` 已按上述规则生成
（widths 单位 twips）。已有 docx 用 `docx_patch.py insert-table` / `set-widths` 就地改。

## 图

- 图题在图下方，五号 10.5 pt 加粗居中；图与图题 `keepNext`。
- 图宽一般 12~14 cm；小图/多面板 9~12 cm；清晰度 ≥ 300 dpi。
- 坐标轴标签和单位齐全；多面板标 `(a)(b)` 并在图题说明。
- 图题写清曲线顺序、温度、浓度、扫描速率。
- 显微/电镜图加比例尺；仪器截图裁掉无关界面，不拉伸变形。
- 有多组平行/重复时加误差棒，图注注明 n 和误差类型（SD/RSD）。
- 截图分辨率不足时重新导出，**不放大**。

### 数据图风格（`scripts/figstyle.py`）

- Times New Roman + 宋体，300 dpi，无右上边框，坐标轴刻度向外。
- 刻度字号约 11 pt、标注约 10 pt；**宁可放大画布，不要缩小字号**。
- 英文标签（论文/报告通用）；中文正文报告的图内文字也可用宋体。

可用函数：`apply_style()`、`new_fig(w_cm, h_cm)`、`save(fig, path, w_cm, h_cm)`、
`calibration_curve(x, y, xlabel, ylabel, width_cm, sig)`（返回 `(fig, ax, reg)`）、
`residual_plot`、`bar_with_error`、`line_series`。

## 分页

- 图/表题与其对象必须同页；小节标题与首段 `keepNext`。
- 交稿前用 `python scripts/page_preview.py FILE` 估算分页
  （脚本会先去掉 `w:docGrid` 再交给 LibreOffice，否则 LO 会把行距翻倍）。
