# ST26 Sequence Listing XML Generator
# ST.26 序列表 XML 生成器

> A desktop tool for generating WIPO ST.26-compliant sequence listing XML files from Excel input.
> 基于 Excel 输入，生成符合 WIPO ST.26 标准的序列表 XML 文件的桌面工具。

---

## Introduction | 简介

**English**

This tool provides a graphical interface for patent attorneys, IP agents, and biotechnology researchers to generate sequence listing XML files that comply with [WIPO Standard ST.26](https://www.wipo.int/export/sites/www/standards/en/pdf/03-26-01.pdf). Users fill in sequence data in a structured Excel template, and the program validates and converts the data into a properly formatted ST.26 XML file ready for patent submission.

**中文**

本工具为专利代理人、律师及生物技术研究人员提供图形界面，用于生成符合 [WIPO ST.26 标准](https://www.wipo.int/export/sites/www/standards/en/pdf/03-26-01.pdf) 的序列表 XML 文件。用户在结构化的 Excel 模板中填写序列数据，程序自动完成验证与格式转换，输出可直接用于专利申请提交的 XML 文件。

---

## Features | 功能特性

- ✅ Supports nucleotide (DNA/RNA) and amino acid sequences | 支持核苷酸（DNA/RNA）及氨基酸序列
- ✅ Auto-detects molecule type from sequence content | 自动识别分子类型
- ✅ Correct `mol_type` qualifier logic per ST.26 (`genomic DNA` vs `other DNA`) | 正确区分 `genomic DNA` / `other DNA` 等 ST.26 规定的分子类型
- ✅ Supports `misc_feature` and `modified_base` feature annotations | 支持 `misc_feature` 与 `modified_base` 标注
- ✅ Multi-position feature entry via semicolon separator | 支持分号分隔的多位置 Feature 输入
- ✅ Preview and edit data before generating XML | 生成前可预览并编辑数据
- ✅ Auto-fills `Artificial sequence` note for synthetic constructs | 合成序列自动补全 note
- ✅ Auto-calculates sequence length | 自动计算序列长度

---

## Requirements | 环境要求

- Python 3.8+
- [openpyxl](https://pypi.org/project/openpyxl/)

```bash
pip install openpyxl
```

---

## Usage | 使用方法

**1. Download the Excel template | 下载 Excel 模板**

Download `ST26_序列表模板.xlsx` from this repository and fill in your sequence data starting from row 3 (rows 1–2 are the header and section labels).

下载本仓库中的 `ST26_序列表模板.xlsx`，从第 3 行开始填写序列数据（第 1 行为列标题，第 2 行为分区说明，勿删除）。

**2. Run the program | 运行程序**

```bash
python seq_xml_generator_v1_2.py
```

**3. Generate XML | 生成 XML**

- Select your filled Excel file | 选择填写好的 Excel 文件
- Set the output XML path | 设置输出 XML 路径
- (Optional) Fill in application metadata | （可选）填写申请信息
- Click **预览并编辑数据** to review before generating | 点击"预览并编辑数据"确认无误
- Click **生成XML** | 点击"生成XML"

---

## Excel Column Reference | Excel 列说明

| Column | Required | Description |
|--------|----------|-------------|
| Sequence ID Number | ✅ | Integer, starting from 1 |
| Sequence | ✅ | Nucleotide or amino acid sequence string |
| Organism | ✅ | Species name (e.g. *Homo sapiens*); use `synthetic construct` for artificial sequences |
| Molecule Type | — | Auto-detected if blank. Accepts full ST.26 values: `genomic DNA`, `mRNA`, `tRNA`, `rRNA`, `other DNA`, `other RNA`, `transcribed RNA`, `viral cRNA`, `unassigned DNA`, `unassigned RNA` |
| Length | — | Auto-calculated if blank |
| note | — | `source` feature note; defaults to `Artificial sequence` for synthetic constructs |
| misc_feature_location | — | Location(s) for `misc_feature`, semicolon-separated (e.g. `1..5;10..15`) |
| misc_feature_note | — | Corresponding note(s); one value broadcasts to all locations |
| modified_base_location | — | Location(s) for `modified_base`, semicolon-separated (e.g. `3;7;15`) |
| modified_base_note | — | Corresponding note(s); one value broadcasts to all locations |

---

## ST.26 mol_type Logic | 分子类型判断逻辑

| Condition | `mol_type` value |
|-----------|-----------------|
| Organism = *species name*, sequence is DNA | `genomic DNA` |
| Organism = `synthetic construct`, sequence is DNA | `other DNA` |
| Organism = `synthetic construct`, sequence is RNA | `other RNA` |
| Organism = *species name*, Molecule Type = `mRNA` | `mRNA` |
| Molecule type unknown | `unassigned DNA` / `unassigned RNA` |

---

## License | 许可证

MIT License — Copyright (c) 2026 Angela

---

## Contributing | 贡献

Issues and pull requests are welcome.
欢迎提交 Issue 和 Pull Request。
