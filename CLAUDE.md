# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Bachelor's thesis at Shanghai Health Medical College (上海健康医学院), Student ID: B22110101015. Analyzes 3,388 elderly health consultation records from China's 12320 hotline (2015–2019) using DeepSeek LLM classification and statistical text mining.

- Thesis guidelines: `requirement/上海健康医学院本科生毕业论文（设计）撰写基本规范.pdf`
- Thesis documents: `paper/`
- Revision workflow: `论文修改工作流程.docx`

## Dependencies

```bash
pip install openpyxl openai pandas scipy matplotlib python-docx
```

## Script Pipeline

Run scripts in this order for a full analysis:

```bash
python classify_v2.py          # 1. Dual-dimension E/R classification (main)
python classify_e4.py          # 2. Sub-classify E4 records into a–g
python analyze_labels.py       # 3. Statistical analysis + chi-square + charts
python extract_r3_r6.py        # 4. Extract R3/R6 subsets for focused analysis
python write_full_thesis.py    # 5. Generate complete thesis Word document
python write_conclusion.py     # 6. Regenerate conclusion chapter only
```

**Architecture notes:**
- All classification scripts checkpoint every 20 rows to `data/*_分类.xlsx` or `data/*_再分类.xlsx`. If interrupted, re-run the same command—it will detect existing output and resume from the last checkpoint.
- Classification scripts make 150–200+ API calls each. At temperature=0.1, results are deterministic but resume may produce slight variations at boundary rows.
- `analyze_labels.py` expects comma-separated labels in columns (e.g., "E1, E4, R3"). It parses these, groups by season (春/夏/秋/冬), runs chi-square tests via `scipy.stats.chi2_contingency`, and generates 4 PNG charts.
- Document generation scripts (`write_*_thesis.py`) use `python-docx` with custom font styling (黑体/宋体/Times New Roman). They read analysis results from `data/` and embed charts as images.

## Active Classification Framework (E/R System)

The current dual-dimension system used in `classify_v2.py` and `classify_e4.py`:

**E类 — 健康教育角度 (knowledge gaps):**
- E1: 就医相关医学知识缺乏 (treatment knowledge)
- E2: 一级预防知识缺乏 (primary prevention)
- E3: 三级预防知识缺乏 (tertiary prevention)
- E4: 卫生政策与福利知识缺乏 (policy/welfare — 59.8% of records)
- E5: 医院规章与信息知识缺乏 (hospital rules)

**R类 — 卫生资源提供角度 (service gaps):**
- R1: 医患沟通不足 (communication)
- R2: 诊疗质量问题 (diagnostic quality)
- R3: 上门医疗服务不足 (home medical services — 13.5%)
- R4: 一级预防服务不足 (primary prevention services — 12.6%)
- R5: 三级医院资源不足 (tertiary hospital resources)
- R6: 基层医院资源不足 (primary hospital resources)

**E4 sub-classes** (classified by `classify_e4.py`): a–g, where sub-class b (计划生育补贴政策) dominates at 89.1%.

## Key Data Files

| File | Description |
|------|-------------|
| `data/老年人数据(1).xlsx` | Primary dataset, 3,388 records (column 3 = complaint text) |
| `data/老年人数据(1)_分类.xlsx` | Output of `classify_v2.py` — adds E-label and R-label columns |
| `data/分类体系表1_updated.xlsx` | Current E/R classification scheme (5 E-categories + 6 R-categories) |
| `data/E4记录.xlsx` | Extracted E4 records (2,026 rows), input for `classify_e4.py` |
| `data/E4分类表.xlsx` | E4 sub-class scheme (a–g), dynamically loaded by `classify_e4.py` |
| `data/E4记录_再分类.xlsx` | Output of `classify_e4.py` — adds sub-class label |
| `data/E4记录_无匹配.xlsx` | Unclassifiable E4 records (144 rows) from `classify_e4.py` |
| `data/分类分析结果.xlsx` | Statistical summary + chi-square results from `analyze_labels.py` |
| `data/E4子类_分析结果.xlsx` | E4 sub-class frequency analysis |
| `data/老年人数据_R3.xlsx` / `_R6.xlsx` | Subsets extracted by `extract_r3_r6.py` |
| `data/*.png` | Charts: `分类分析图表.png`, `分类构成饼图.png`, `E4子类_条形图.png`, `季节变化折线图.png` |

**Data flow:** Primary dataset → `classify_v2.py` → E/R labels → `classify_e4.py` (E4 subset only) → sub-class labels → `analyze_labels.py` → frequency tables + chi-square + visualizations.

## API Configuration

All classification scripts use DeepSeek via OpenAI-compatible client:
- `BASE_URL = "https://api.deepseek.com"`, `MODEL = "deepseek-chat"`, `temperature=0.1`
- **Security issue:** `API_KEY` is hardcoded at line 7 in `classify_v2.py`, `classify_e4.py`. Use environment variables before sharing code.
- Each script builds a task-specific system prompt and expects JSON output: `classify_v2.py` returns `{"E_labels": [...], "R_labels": [...]}`, `classify_e4.py` returns `{"sub_class": "a"|"b"|...|"g"}`.
- No retry logic—API errors write "ERROR" to output cells. Check logs at `data/classify_v2_log.txt` and `data/classify_e4_log.txt` for diagnostics.

## Deprecated Scripts

- `classify_hotline.py` — uses the old A/B system (7+10 categories); superseded by `classify_v2.py`
- `make_classification_scheme.py` — generates `data/分类体系说明.xlsx` for the old A/B framework

## Common Development Tasks

**Modify classification framework:**
1. Edit scheme in `data/分类体系表1_updated.xlsx` (for E/R) or `data/E4分类表.xlsx` (for E4 sub-classes)
2. Update system prompt in the respective classification script (`classify_v2.py` or `classify_e4.py`)
3. Delete existing output file to force full re-classification, or manually edit checkpoint rows

**Regenerate analysis after data changes:**
```bash
python analyze_labels.py  # Reads from data/老年人数据(1)_分类.xlsx
```

**Debug LLM classification errors:**
- Check logs: `data/classify_v2_log.txt`, `data/classify_e4_log.txt`
- Look for "ERROR" cells in output Excel files
- Cells with "ERROR" indicate API failures or malformed JSON responses

**Modify thesis formatting:**
- Edit `write_full_thesis.py` or `write_conclusion.py` directly
- Font styling functions: `set_font()` at top of each script
- Table generation: `add_table()` helper in `write_full_thesis.py:393`
- Follow thesis guidelines in `requirement/上海健康医学院本科生毕业论文（设计）撰写基本规范.pdf`

## Reference Literature

- `reference1/` — 13 general papers on elderly health needs
- `reference2/筛选文献必读/` — essential reading by theme
- `reference2/筛选文件有参考价值/` — secondary references by theme

Themes: 12320热线数据分析研究 / 健康教育内容分类理论框架 / 老年人健康需求分类框架
