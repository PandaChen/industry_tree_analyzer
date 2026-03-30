---
name: industry-tree-analyzer
description: This skill should be used when the user wants to analyze an Excel spreadsheet containing unit/parent/top-level hierarchy columns (单位、父级、顶级) and expand it into a tree structure. It classifies each unit as provincial (省级), municipal (市级), or district-level (区级) based on path keywords, and outputs a formatted Excel file with color-coded tree view and summary statistics.
---

# Industry Tree Analyzer

## Purpose

To process Excel files containing organizational hierarchy data (columns: 单位、父级、顶级) and produce a color-coded, tree-structured Excel output with unit-level classification.

## When to Use

Use this skill when the user provides an `.xlsx` file where:
- Column **单位** contains full path strings (e.g., `广东省/地市/珠海市/珠海市群团机关/珠海市总工会`)
- Column **父级** contains the parent unit's full path
- Column **顶级** contains the root/top-level unit's full path
- The goal is to expand the flat list into a 3-level tree and classify units by administrative level

## Tree Structure Rules

| Node Level | Condition |
|---|---|
| **一级（顶级节点）** | Unique values from the `顶级` column |
| **二级（父级节点）** | Rows where `顶级` == `父级` (parent differs from top-level) |
| **三级（单位节点）** | All individual `单位` values under their respective parent |

## Unit Level Classification

Classification is based on path components (split by `/`):

| Level | Condition |
|---|---|
| **省级** | Path does **not** contain `地市`, `区`, or `区县` as path segments |
| **市级** | Path contains `地市` but does **not** contain `区` or `区县` as path segments |
| **区级** | Path contains `区` or `区县` as path segments |

## Execution

To run the analysis, execute the bundled script:

```bash
python scripts/analyze.py <excel_path> [output_path] [--sheet SHEET_NAME_OR_INDEX]
```

**Arguments:**
- `excel_path` — (required) Path to the input `.xlsx` file
- `output_path` — (optional) Path for the output file; defaults to `<input>_树状结果.xlsx` in the same directory
- `--sheet` — (optional) Sheet name or zero-based index; defaults to the first sheet (`0`)

**Example:**
```bash
python scripts/analyze.py "/Users/maclaw/Desktop/20260313.xlsx"
python scripts/analyze.py "/Users/maclaw/Desktop/20260313.xlsx" "/Users/maclaw/Desktop/result.xlsx"
python scripts/analyze.py "/Users/maclaw/Desktop/20260313.xlsx" --sheet "Sheet1"
```

## Output

The script produces an `.xlsx` file with two sheets:

### Sheet 1: 树状结构
| Column | Description |
|---|---|
| 层级 | Node level: 1 / 2 / 3 |
| 单位（树状展示） | Indented display name with tree prefix symbols (`▶`, `├─`, `└──`) |
| 顶级路径 | Full path of the top-level unit |
| 父级路径 | Full path of the parent unit |
| 单位路径 | Full path of the unit |
| 单位级别 | Classification: 省级 / 市级 / 区级 |

**Color coding:**
- Level 1 rows: dark blue background, white bold text
- Level 2 rows: medium blue background, white bold text
- Level 3 rows: light blue background, dark text
- 单位级别 column: green (省级), orange (市级), brown (区级)

### Sheet 2: 统计汇总
Summary counts for total rows, each level, and each administrative classification.

## Required Python Packages

- `pandas` — for reading Excel files
- `openpyxl` — for writing formatted Excel output

Install if missing:
```bash
pip install pandas openpyxl
```

## Column Name Flexibility

The script auto-maps common column aliases:
- `单位` / `unit` → `单位`
- `父级` / `parent` → `父级`
- `顶级` / `top` → `顶级`

If the file uses non-standard column names, inform the user and ask them to clarify the mapping before running the script.
