---
name: agent-instrumental-analysis-exp
description: 撰写和修改《仪器分析实验》课程报告的 Word 文档（预习报告、最终报告），包括排版、图表、数据处理与交稿检查。当用户要求写/改实验报告、把数据整理成报告、补数据处理或结果讨论、检查报告格式与分页、生成报告用图表时使用。
---

# 仪器分析实验报告（docx）

课程报告有固定的九部分结构、严格的排版和有效数字约定，还要求“数据可追溯、不编造”。
本 skill 把这些约定和可复用的 Python 脚本打包在一起。

**课程讲义是内部资料，不在本 skill 内。** 需要讲义内容时用 `scripts/handout_extract.py`
从 `config.paths.handout_txt` / `handout_pdf` 现场读取。

## 目录

```
agent-instrumental-analysis-exp/
├── SKILL.md
├── config.json            路径、作者、版式参数（用户可指定，agent 也可改）
├── assets/report_template.docx   示例母版（占位符文字，不含真实内容）
├── scripts/               见下方「脚本速查」
└── references/            按需读取，每次只读用得上的
    ├── report-spec.md         绪论课要求、成绩、提交、报告结构、版式覆盖
    ├── writing-rules.md       间距、斜体、上下标、单位、有效数字、句式
    ├── data-processing.md     数据处理：计算、标准曲线、标准加入、平行样、回收率
    ├── discussion-conclusion.md  结果与讨论、结论、思考题
    ├── figures-tables.md      三线表、图题、编号、图表风格
    ├── by-method.md           色谱/光谱/电分析/荧光/NMR/SEM-EDS 专属要点
    └── editing-existing.md    改已有 docx 的纪律与命令
```

## 配置

`config.json` 里的路径、作者、字号、边框、页面参数都可以直接改。
所有脚本接受 `--config`；也可用环境变量 `LABREPORT_CONFIG` 指定。
相对路径相对 `base_dir` 解析，`base_dir` 相对 `config.json` 所在目录。

常用键：`paths.handout_txt` / `paths.handout_pdf`（讲义）、`paths.template_docx`（母版）、
`paths.render_dir`（临时渲染）、`paths.soffice` / `paths.pdftoppm` / `paths.pdftotext`、
`author.student_id` / `author.name`、`style.*`（字号、缩进、边框、页面）。

当然，这个 skill / plugin 里面的所有写作规定及相关配置都可以按照用户的要求进行修改。

## 三条铁律

1. **数据不猜**：缺称样量、浓度、仪器参数、平行样份数、标准曲线点、谱图时先问用户。
   不补点、不改数、不把模拟值写成实测值。
2. **已有 docx 只就地改**：先备份，按锚点定位，改完 diff 核对。**绝不重新生成整篇**
   （会覆盖用户在 Word 里的手改）。详见 `references/editing-existing.md`。
3. **每个数字可追溯**：图表里的每个数都能回到原始数据或明确的计算式；
   原始仪器文件不覆盖，处理结果另存。

## 流程 A：新建报告（从无到有）

1. **读要求**：`references/report-spec.md`（结构与版式）＋`references/writing-rules.md`。
2. **读讲义**：
   ```bash
   python scripts/handout_extract.py --list
   python scripts/handout_extract.py --exp <关键词> --sections
   python scripts/handout_extract.py --exp <关键词>
   ```
   目的逐字照抄讲义；实验内容按讲义骨架改成实际发生的情况。
3. **清点数据**：称样量、浓度、仪器型号与参数、平行样份数、标准曲线点、谱图/图像。
   不齐就停下来问。
4. **算数据**：`scripts/stats.py`（均值/RSD、回归、标准加入、有效数字），保留脚本与中间 CSV。
5. **出图**：`scripts/figstyle.py` 生成 300 dpi 数据图；仪器谱图用原始导出。
6. **生成 docx**：`scripts/docx_kit.py` 的 `new_document` + `Builder`（示例见下）。
7. **检查**：`docx_inspect.py --check --final`、`page_preview.py`，再另存提交名。

预习报告和最终报告需要的内容有所不同，请见 `references\report-spec.md`。

### 生成示例

```python
import sys; sys.path.insert(0, "scripts")
from _common import load_config
from docx_kit import new_document

cfg = load_config()
doc, b = new_document(cfg, title="【实验名称】",
                      author="XXXX", date="【实验日期】")

b.section("【实验目的】")
n = b.num()                      # 每个编号块各取一个 num，编号才从 1 开始
for t in ["【逐字照抄讲义，不改写】", "【第二条】"]:
    b.item(t, n)

b.section("【实验原理】")
b.para("【原理正文，100~200 字，只留核心公式与关键条件】")
b.formula("*i*_{p} = 0.4463 *z*^{3/2} *F*^{3/2} *A* *D*_{0}^{1/2} *c* *v*^{1/2} / (*R* *T*)^{1/2}")
b.para("式中，*A* 为电极面积，*D*_{0} 为扩散系数，*v* 为扫描速率。")

b.section("【仪器和试剂】")
b.para("仪器：【型号与关键部件】。试剂：【浓度、配方、称样量照抄讲义】，"
       "如 5×10^{-3} mol/L K_{3}Fe(CN)_{6}（上标、下标写法示例）。")

b.section("【实验内容】")
n = b.num(); s = b.num()         # 小节的二级编号也要单独取 num
b.item("【小节 1】", n)
b.sub("【步骤，关键参数写实际值】", s)
b.sub("【步骤】", s)

b.section("【数据处理】")
b.para("实验实际【称样量、配制、仪器条件】，结果见表1。")
b.table(["v/(V/s)", "*i*_{pa}/(μA)", "Δ*E*_{p}/mV"],
        [["0.02", "12.4", "62"], ["0.05", "19.8", "65"]],
        widths=[2400, 2400, 2400], caption="表1. 【表题】",
        note="注：【组别、温度、单位、取绝对值等】")
b.para("如图1所示，【1~2 句解读】。")
b.picture("cv_assets/fig1.png", width_cm=13, caption="图1. 【图题】")

b.section("【结果与讨论】")
b.para("由表1可见，【先数据、再原因、再证据，最后改进或边界】。")

b.section("【结论】")
b.para("本实验采用【方法】测定【待测物】，得到【结果】（RSD【】，n=【】）。")

b.section("【预习思考题】")
q = b.num()
b.item("【讲义原题】", q, keep=True)   # 题号由编号自动给出，文字里不要再写“1.”
b.answer("答：【答案】。")

b.section("【课后思考题】")
q2 = b.num()
b.item("【讲义原题】", q2, keep=True)
b.answer("答：【答案】。")

doc.save("E21OCT.docx")
```

标记写法：`*斜体*`、`^{上标}`、`_{下标}`，构建时统一转换。

## 流程 B：改已有报告

```bash
python scripts/docx_inspect.py E21OCT.docx --grep "数据处理"
python scripts/docx_patch.py E21OCT.docx insert-table --anchor "结果见表2" \
        --rows-file rows.json --widths 2400,2400,2400 --caption "表3. 名称" --backup-tag 加表
python scripts/docx_diff.py E21OCT_备份_加表前.docx E21OCT.docx
python scripts/page_preview.py E21OCT.docx
```

完整命令与要求可见 `references/editing-existing.md`。

## 流程 C：只做数据处理或配图

- `scripts/stats.py`：均值/SD/RSD、线性回归（含残差、R²、LOD/LOQ）、标准加入法（逐点体积修正）、有效数字修约。
- `scripts/figstyle.py`：统一风格（Times New Roman + 宋体、300 dpi、无右上边框、刻度向外），
  提供 `calibration_curve` / `residual_plot` / `bar_with_error` / `line_series`。
- 图片/数据放实验子目录（如 `cv_assets/`、`FM_images/`），脚本用相对路径引用。

## 脚本速查

| 脚本 | 作用 |
|---|---|
| `_common.py` | 配置与路径解析、docx 遍历、备份命名（被其它脚本 import） |
| `docx_kit.py` | 核心库：`Builder` 从无到有生成（段落、编号、三线表、图、题注、公式）；`Docx` 就地改 |
| `make_template.py` | 生成示例母版 `assets/report_template.docx`；`--from-master` 复制现有 docx 并清空正文 |
| `docx_inspect.py` | 只读：块清单、`--grep`、`--para N`（run 属性）、`--tables`、`--check [--final|--pre]` |
| `docx_diff.py` | 两个 docx 的文本 diff + 段落/表格/图片计数 |
| `docx_patch.py` | 就地改：replace / delete / insert-para / insert-table / insert-picture / set-widths / renumber |
| `page_preview.py` | 去 `w:docGrid` 后用 LibreOffice 估算分页，报告页数与孤页 |
| `stats.py` | 数据处理常用计算（库 + CLI） |
| `figstyle.py` | matplotlib 报告图风格与常用图型 |
| `handout_extract.py` | 运行时从讲义抽取某实验的各节 |

所有脚本都支持 `--config`；CLI 都用 UTF-8 输出。

## 交稿前检查

```bash
python scripts/docx_inspect.py FILE --check --final   # 预习稿用 --pre
python scripts/page_preview.py FILE
```

`--check` 查：残留标记（`^{`、`_{`、`[EQ]`、`**`、`{{`）、必备章节、题注编号连续性、
图表首次引用顺序与编号是否一致；有问题以非零码退出。
`page_preview.py` 报总页数、末页非空行数（≤2 行提示孤页）与末页文本。

另存为提交名 `学号+姓名+实验.docx`（PDF 优先用 Word 导出），不加日期、不加“最终”。
