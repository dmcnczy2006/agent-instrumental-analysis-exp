# Agent Skill/Plugin for Instrumental Analysis Experiment Reports

English | [中文](README.zh.md)

---

### 🧪 Overview

This project provides an agent skill/plugin specifically designed for composing and editing reports for the Instrumental Analysis Experiment Class. Once installed, it enables your AI agent to help produce clear, scientifically worded reports with a complete and well-organized layout, making the report easier to read, review, and grade.

I have used [DeepSeek Harness](https://www.deepseek.com/en/harness/) repeatedly to assist with experiment data analysis and report composing. Through this practice, I gradually developed the workflow into a modular skill/plugin, with assistance from [Qoder](https://qoder.com/) + [MiniMax M4](https://www.minimax.cn/blog/m4), and it is now released as an open-source project. The modular design makes the skill/plugin easier to install, reuse, modify and extend, so that it can be adapted to different report-writing needs while keeping the writing process transparent and controllable.

### ⚙️ Installation

Talk directly to your AI agent to install the skill/plugin:

```
https://github.com/dmcnczy2006/agent-instrumental-analysis-exp
```

### 📚 Usage

After the skill is installed, talk to the agent in plain language. Paths, student ID, and name live in `config.json`. Asking the agent to change a setting is enough; it edits that file for you. You can also edit `config.json` yourself. Relative paths are resolved from `base_dir`.

1. Point the agent at your course materials

The handout and the introduction-course slides are issued at the start of each semester. They are course materials and are not shipped with this project. Put the files anywhere you like, then tell the agent where they are and who the report is for:

```
The handout PDF is at D:/lab/2026年仪器分析实验讲义.pdf,
the handout text is at D:/lab/讲义.txt,
and the introduction slides are at D:/lab/仪器分析实验绪论课.pdf.
Set the author to student ID 2400012345, name 张三.
Keep working files in D:/lab/reports.
Update config.json.
```

That fills in `paths.handout_pdf`, `paths.handout_txt`, `paths.intro_pdf`, `author.student_id`, `author.name`, and `paths.work_dir`. A text extract of the handout lets the agent look up an experiment quickly; formulas and subscripts still have to be checked against the PDF, because plain-text extraction drops them.

2. Ask for a preview report

Name the experiment and the file you want written:

```
Write a preview report for 循环伏安法.
Save it as D:/lab/reports/E21OCT.docx.
```

A preview report has five sections, in this order: 【实验目的】, 【实验原理】, 【仪器和试剂】, 【实验内容】, and 【预习思考题】. 【实验目的】 is copied from the handout verbatim. The principle stays short (about 100–200 words per subsection, core equations only). Instrument, reagent, and procedure text follow the handout, including the concentrations and operating conditions it specifies. Preview questions use the handout wording, and each answer begins with 「答：」. If the handout path is missing or the experiment cannot be found, the agent stops and asks.

Read the draft before you hand it in. Check that the purpose matches the handout, the steps match what you will actually do, and the answers are yours. The body, excluding the preview questions, should stay within about three A4 pages.

3. Ask for the final report

After the experiment, give the agent the measurements and say which file to continue:

```
Continue D:/lab/reports/E21OCT.docx into the final report for 循环伏安法.
Raw data are in D:/lab/reports/cv_data.csv.
The instrument was a CHI 660E. Scan rates were 0.02, 0.05, and 0.10 V/s.
Three replicates were run. Sample mass was 0.2013 g.
Save the submission copy as D:/lab/reports/2400012345张三EC1.docx.
```

The final report has nine sections, in this order: 【实验目的】, 【实验原理】, 【仪器和试剂】, 【实验内容】, 【数据处理】, 【结果与讨论】, 【结论】, 【预习思考题】, 【课后思考题】. 【数据处理】, 【结果与讨论】, 【结论】, and 【课后思考题】 are new; 【预习思考题】 stays and moves to just before the post-lab questions. 【实验内容】 is rewritten to what actually happened: real sample masses, volumes, concentrations, and instrument settings replace the handout defaults, and anything that differed from the handout is stated as such. Figures and three-line tables are numbered, captioned, and referred to in the text. Every number traces back to your raw data or to an explicit calculation; if a mass, concentration, replicate count, calibration point, or spectrum is missing, the agent stops and asks instead of filling it in.

A date-style name such as `E21OCT.docx` is fine for the working file. The file you submit is named `学号+姓名+实验` (for example `2400012345张三EC1.docx`), with no date and no “最终” in the name. Word and PDF are both accepted; when you submit a PDF, export it from Word.

You can also ask for a smaller job: process a data table, redraw a figure, or revise one section of a report you already have. When a `.docx` already exists, the agent edits it in place and keeps a backup, so revisions you made in Word stay in the file.

### ⚠️ NOTICE

Please keep this firmly in mind: the experiment is *your* experiment, not the AI agent's. An AI agent is only an agent, and it may well make mistakes in *your* experiment report—mistakes that could cause *you* to lose points.

Agents can help ease the burden of repetitive calculations or drafting content, but they can never replace you in previewing the experiment and reaching conclusions. You are responsible for the entire process of your experiment, and you must not commit any form of plagiarism.

---

License: Apache 2.0
