# 改已有报告（就地编辑）

用户可能随时在 Word 里手改 docx（改措辞、删段、调编号、加空节、改表格）。
**凡是已经存在的 docx 一律就地续写，不重新生成整篇，不跑旧的整篇生成脚本**——
整篇重建会覆盖用户的手改。

## 1. 动手前

1. 重新读取当前文件，以当前文件为准（不要凭记忆里的段落序号或旧脚本）。
2. 备份：`python scripts/docx_patch.py FILE <op> --backup-tag <改动>`，
   生成 `<原名>_备份_<改动>前.docx`。例：`E21OCT_备份_加CV前.docx`、`E21OCT_备份_修表7前.docx`。
   不覆盖唯一副本。
3. 只用 `--dry-run` 先看将要发生什么。

## 2. 定位方式

- 用**锚点文字**定位，不依赖块序号（序号在用户手改后会漂）。
- `docx_inspect.py FILE --grep "关键词"` 先找到段落序号和原文。
- 需要克隆段落/表格骨架时用 `docx_kit.Docx`（`clean_para` / `rpr_of` / `clone_table`），
  沿用原有段落样式，不手动改样式。

## 3. 常见操作

定位一律用 `--anchor`（锚点文字）+ 可选 `--nth`（同文中第几次出现，默认 0）。

```bash
# 整段换文字（保留首个 run 的格式）
python scripts/docx_patch.py FILE replace --anchor "旧文字" --text "新文字" --backup-tag 修措辞

# 删除锚点段
python scripts/docx_patch.py FILE delete --anchor "要删的段" --backup-tag 删段

# 在锚点后插一段（--template 指定继承样式的段落；--keep-next 与下段同页）
python scripts/docx_patch.py FILE insert-para --anchor "锚点" --text "新段落" \
        --template "锚点" --keep-next --backup-tag 加讨论

# 插三线表（--rows-file 是 {"header": [...], "rows": [[...]]} 或二维数组；--widths 单位 twips）
python scripts/docx_patch.py FILE insert-table --anchor "锚点" --rows-file rows.json \
        --widths 2400,2400,2400 --caption "表3. 名称" --note "注：……" --backup-tag 加表

# 插图（图题自动加在图下方，五号加粗居中）
python scripts/docx_patch.py FILE insert-picture --anchor "锚点" --image fig1.png \
        --width-cm 13 --caption "图1. 名称" --backup-tag 加图

# 改列宽（--table 是第几张表，从 1 起）
python scripts/docx_patch.py FILE set-widths --table 2 --widths 2400,2400,2400 --backup-tag 调列宽

# 增删图表后重排编号与正文引用
python scripts/docx_patch.py FILE renumber --dry-run
python scripts/docx_patch.py FILE renumber --backup-tag 重排编号
```

多个操作写成一个 JSON 数组一次执行（只备份一次）：

```bash
python scripts/docx_patch.py FILE --ops ops.json --backup-tag 加数据处理
```

`ops.json` 是数组，每个元素的 `op` 取 `replace` / `delete` / `insert-para` / `insert-table` /
`insert-picture` / `set-widths` / `renumber`，其余字段与子命令参数同名（下划线写法）：
`anchor`、`nth`、`text`、`bold`、`highlight`、`template`、`keep_next`、`size_pt`、
`header`、`rows`、`widths`（数组）、`caption`、`note`、`template_table`、`image`、`width_cm`、
`table`、`dry_run`。

不加 `--backup-tag` 必须显式写 `--no-backup`。

## 4. 动手后

必须核对只出现预期改动：

```bash
python scripts/docx_diff.py <原名>_备份_<改动>前.docx FILE
```

diff 会打印统一文本 diff，并给出 `段落 a→b、表格 a→b、图片 a→b` 的计数。
确认段落/表格/图片数按预期增减，且没有多余的文本变化。

## 5. 分页检查

```bash
python scripts/page_preview.py FILE
```

脚本会先去掉所有 `w:docGrid` 再交给 LibreOffice 转 PDF（带网格时 LO 会把行距翻倍），
然后报告总页数、末页非空行数（≤2 行提示孤页）和末页文本。
需要看图时加 `--png`，保留中间文件加 `--keep`。

## 6. 交稿

1. `python scripts/docx_inspect.py FILE --check --final`（预习稿用 `--pre`）：
   残留标记 `^{`/`_{`/`[EQ]`/`**`/`{{`、必备章节、题注编号连续性、图表首次引用顺序与编号是否一致。
   有问题脚本以非零码退出。
2. `python scripts/page_preview.py FILE` 确认分页。
3. 另存为提交名 `学号+姓名+实验.docx`（PDF 优先用 Word 导出），不加日期、不加“最终”。
