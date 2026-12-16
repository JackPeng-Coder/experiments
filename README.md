# 高中理科实验全解 · 高考实验复习全书（配套习题册）

依据人民教育出版社 2019 年版普通高中教科书编写的物理、化学、生物学实验复习资料与配套习题册。公式与化学方程式均采用 LaTeX 排版管线转换为 Word 原生公式（OMML）渲染。

## 成品

### 1. 复习全书
- `高中理化生实验复习全书.docx`：可编辑 Word 文档（A4，138 页，含目录、页眉页脚）
- `高中理化生实验复习全书.pdf`：PDF 预览版

### 2. 配套习题册
- `高中理化生实验配套习题册.docx`：可编辑 Word 文档（A4，58 页，含目录、答案与解析）
- `高中理化生实验配套习题册.pdf`：PDF 预览版

## 内容概览

### 复习全书
- **16 册教材**：物理 6 册、化学 5 册、生物学 5 册
- **85 个核心实验**：每个实验独立成页，按“教材位置—实验类型—核心方法—高考指数—实验原理—器材/试剂与装置—操作流程—现象·数据·结论—易错·注意—高考延伸”编排
  - 物理 24 个、化学 34 个、生物学 27 个
- **9 项模型·调查·实践**：覆盖生物学“探究·实践”中的模型建构、调查与实践类活动
- **16 篇本册速查表**：覆盖各册演示实验、做一做、拓展学习与科学史经典实验
- **总论**：实验探究流程、变量控制与对照、误差与数据处理、物理仪器读数、化学基本操作、生物实验技能
- **附录**：实验安全与意外处置、高频现象与试剂速查、高考实验规范答题模板、教材插图来源索引
- **不含例题与习题**，只梳理实验知识、方法、现象、结论与规范答题要点

### 配套习题册
- **16 个教材模块、128 道题**：物理 48 题、化学 40 题、生物学 40 题
- 每模块 8 题：选择题 3 道、填空与简答 3 道、实验探究或综合应用 2 道
- 每题标注“对应复习”实验编号，可与《复习全书》同步使用
- 答案与解析独立成篇：选择题答案速查 + 逐题答案 + 解析
- 书末附“错题记录与二次巩固”表

## 公式渲染

- 数据源中使用 Unicode 公式/化学方程式，构建时由 `scripts/mathify.py` 自动识别并转换为 LaTeX；
- 通过 `latex2mathml` 转为 MathML，再用 Word 自带 `MML2OMML.XSL` 转为 OMML 原生公式嵌入 DOCX；
- 支持上下标、分式、根号、希腊字母、箭头、可逆号、反应条件（如 `\xrightarrow[\Delta]{\mathrm{浓硫酸}}`）等；
- 行内离子符号与化学式采用 Unicode 上下标规范显示；其余公式、方程式与计算式均为 Word 原生公式。

## 插图来源

正文所有 67 幅插图（复习全书）与习题册少量配图均直接截取自所附人教版教材 PDF，仅裁去周围正文、保留图表本体，未重绘、未替换、未使用网络图片；每幅图下与附录四均标注教材、页码与图号/栏目。原始教材 PDF 因版权与体积原因不入库。

## 目录结构

```
├── 高中理化生实验复习全书.docx
├── 高中理化生实验复习全书.pdf
├── 高中理化生实验配套习题册.docx
├── 高中理化生实验配套习题册.pdf
├── assets/figs/                  # 教材插图（PNG）
├── data/
│   ├── physics_data.py           # 复习全书：物理
│   ├── chemistry_data.py         # 复习全书：化学
│   ├── biology_data.py           # 复习全书：生物学
│   ├── biology_extra.py          # 生物学速查与模型/实践归属
│   ├── general_content.py        # 总论与附录
│   ├── workbook_physics.py       # 习题册：物理
│   ├── workbook_chemistry.py     # 习题册：化学
│   └── workbook_biology.py       # 习题册：生物学
├── scripts/
│   ├── make_figs.py              # 按坐标从教材 PDF 裁图
│   ├── mathify.py                # 公式识别、LaTeX→MathML→OMML
│   ├── docx_helpers.py           # DOCX 样式、表格、OMML 富文本
│   ├── build_doc.py              # 生成复习全书 DOCX
│   ├── build_workbook.py         # 生成习题册 DOCX
│   ├── finalize_docx.py          # Word COM 更新目录/页码并导出 PDF
│   ├── finalize_workbook.py      # 习题册更新目录并导出 PDF
│   ├── validate_data.py
│   ├── validate_workbook.py
│   ├── qa_pdf.py
│   └── qa_workbook.py
├── requirements.txt
└── README.md
```

## 重新生成

环境：Windows、Python 3.10+、Microsoft Word（更新目录域、导出 PDF）、Office 自带的 `MML2OMML.XSL`。原始 16 册教材 PDF 需放在项目根目录。

```bash
pip install -r requirements.txt
python scripts/make_figs.py
python scripts/build_doc.py
python scripts/finalize_docx.py
python scripts/build_workbook.py
python scripts/finalize_workbook.py
```

## 说明

- 对教材未明确给出、但高考常作拓展的内容（误差方向、替代方案、定量计算等）以“高考延伸”标出。
- 目录页码由 Word 更新域生成；如在 Word 中修改正文，请右键目录 → “更新域” → “更新整个目录”。
