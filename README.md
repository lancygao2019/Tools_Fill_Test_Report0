# Tools Fill Test Report

Auto-fill WiFi test Excel cases from a **pytest log** and generate a **Word test report** (.docx).

Supports **GUI** (upload Log + Excel) and **command line**.

---

## Features

- Parse pytest log (`PASSED` / `FAILED` / `SKIPPED` / `NOT RUN`)
- Fill results and failure reasons into Excel (`Stage3 Tests` / `Non Stgae Tests` sheets)
- Append a new run column per execution (e.g. `3rd Time run`)
- Generate a structured test report (`.docx` or `.md`)

---

## Requirements

- Python 3.10+
- Dependencies:

```bash
pip install -r requirements.txt
```

(`openpyxl`, `python-docx`)

---

## Quick Start — GUI (recommended)

### macOS / Linux

```bash
./fill_test_results_gui.sh
```

### Windows

Double-click `fill_test_results_gui.bat`, or:

```cmd
fill_test_results_gui.bat
```

### Steps

1. Select **Log file** (pytest output, `.txt` / `.log`)
2. Select **Case Excel** (`.xlsx` template)
3. Click **Run**
4. Open the filled Excel and generated report when done

**Chinese UI:** `python fill_test_results_gui_zh.py`

---

## Command Line

```bash
python fill_test_results.py -l WPS_3rd.txt -e WLGitHubTests_drop44_06160.xlsx
```

With options:

```bash
python fill_test_results.py \
  -l run.log \
  -e template.xlsx \
  -o filled.xlsx \
  -r report.docx \
  --run-name 3rd
```

| Option | Description |
|--------|-------------|
| `-l`, `--log` | pytest log file |
| `-e`, `--excel` | Case Excel template |
| `-o`, `--output-excel` | Output Excel (default: overwrite input) |
| `-r`, `--output-report` | Output report (default: `<log>_<run>_Test_Report.docx`) |
| `--run-name` | Run label for Excel column header (e.g. `3rd`) |
| `--no-backup` | Skip `.bak` when overwriting Excel |

---

## Project Files

| File | Purpose |
|------|---------|
| `fill_test_results.py` | Core logic + CLI |
| `fill_test_results_gui.py` | English GUI |
| `fill_test_results_gui_zh.py` | Chinese GUI |
| `fill_test_results_gui.bat` / `.sh` | GUI launchers |
| `fill_test_results.bat` / `.ps1` | CLI launchers (Windows) |
| `run_and_report.sh` | Remote test run + local report (optional) |
| `requirements.txt` | Python dependencies |

---

## Output

- **Excel:** new `Result` + `Reason` columns for the current run; Stage3 summary updated
- **Report:** environment, session stats, failure summary, detailed failure reasons, recommendations

---

## 中文说明

1. 安装依赖：`pip install -r requirements.txt`
2. 启动界面：macOS/Linux 运行 `./fill_test_results_gui.sh`，Windows 双击 `fill_test_results_gui.bat`
3. 选择 **Log 文件** 和 **Case Excel**，点击 **Run**（或中文版 `fill_test_results_gui_zh.py`）
4. 程序自动填写 Excel 并生成 Word 测试报告

---

## License

Internal test tooling — use within your team/project.
