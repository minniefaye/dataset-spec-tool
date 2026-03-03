# Dataset Spec Project

A standard Python project to generate dataset specification tables from CSV files.

This tool outputs:
- `*_spec.csv` (column-level summary)
- `*_spec_distinct_detail.csv` (value-level distribution)
- `*_spec_readable.html` (interactive readable report)
- `*_spec.xlsx` (if `openpyxl` is installed)

## Why this project
This project is designed for CSC408-style data understanding workflows:
- quick data dictionary/spec generation
- missing value review
- categorical distribution review
- reusable for future ML projects

## Project structure
```text
dataset_spec_project/
  src/metabric_spec/
    __init__.py
    cli.py
    spec_builder.py
  examples/
  output/
  pyproject.toml
  README.md
```

## Install (editable)
```bash
cd dataset_spec_project
python3 -m pip install -e .
```

## Usage
```bash
dataset-spec \
  --input "/path/to/METABRIC_Week8Subset.csv" \
  --outdir "/path/to/output" \
  --name "dataset_spec"
```

## Example (this workspace)
```bash
dataset-spec \
  --input "/Users/linw24/Desktop/CSC408_Machine Learning/week 8/material/METABRIC_Week8Subset.csv" \
  --outdir "/Users/linw24/Desktop/CSC408_Machine Learning/dataset_spec_project/output" \
  --name "dataset_spec"
```

## Output notes
- `distinct preview` in HTML lists full non-numeric distinct values (not truncated).
- Parenthetical parts in preview are styled gray for readability.
- `Top 10 Columns by Missingness` is rendered as compact horizontal bars.
- The HTML table intentionally removes `mode` and `mode%` columns for cleaner layout.
- `Range (min-median-max)` is displayed as a compact triplet: `min | median | max`.
- Table supports:
  - column-name search
  - datatype filter
  - click-to-sort on each header

## Optional dependency
For XLSX output:
```bash
python3 -m pip install openpyxl
```

## Publish to GitHub (quick steps)
```bash
cd dataset_spec_project
git init
git add .
git commit -m "Initial commit: dataset spec generator"
# create your GitHub repo first, then:
git remote add origin <YOUR_GITHUB_REPO_URL>
git branch -M main
git push -u origin main
```

## License
MIT (you can add a `LICENSE` file if needed).
