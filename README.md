# DOE Planning and Analysis Tool

Version **0.1.0**

A Windows CMD-friendly Python tool for planning, generating, analyzing, and reviewing Design of Experiments projects.

The project is general-purpose. CMC content is provided only as an optional example.

## Workflow principle

- User-edited inputs are JSON.
- Python-generated run tables and reports are Excel.
- Generated Excel files are output-only and do not need to be edited or reused as inputs.
- This separation reduces problems with corporate DRM-protected Excel files.

## Features

- JSON-based DOE setup
- Full/fractional factorial, Plackett-Burman, CCD, and Box-Behnken generation support
- Excel run-table and JSON result-template generation
- Main effects, effect ranking, best run, report text, and Pareto-style plots
- Interactive DOE wizard
- Factor suggestions from previous observations
- DOE design recommendation
- File-based historical DOE project database

## Requirements

- Python 3.10 or newer
- Windows CMD

Install:

```cmd
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

Check the installed project version:

```cmd
python main.py --version
```

## Quick start

Generate an eight-run example DOE:

```cmd
python main.py generate examples\doe_setup.json output\doe_run_table.xlsx
```

Analyze the matching example results:

```cmd
python main.py analyze output\doe_run_table.xlsx examples\results_example.json
```

The primary report is:

```text
results\doe_analysis_results.xlsx
```

It contains:

- `Merged_Data`
- `Main_Effects`
- `Effect_Ranking`
- `Best_Run`
- `Summary`
- `Report_Text`

## Commands

### Interactive wizard

```cmd
python main.py wizard
```

Prompts for project information, factors, low/center/high values, and responses. It creates `input\doe_setup.json` and can immediately generate the DOE.

### Generate DOE

```cmd
python main.py generate input\doe_setup.json output\doe_run_table.xlsx
```

With no file arguments, the same input and output paths are used by default:

```cmd
python main.py generate
```

Generated files:

- `output\doe_run_table.xlsx`
- `input\results_template.json`
- `input\results_template.xlsx` for viewing

### Analyze results

Enter numeric response values in the JSON result file, then run:

```cmd
python main.py analyze output\doe_run_table.xlsx input\results_template.json
```

Or use the defaults:

```cmd
python main.py analyze
```

Additional plots are written to `plots\`.

### Suggest candidate factors

```cmd
python main.py suggest-factors examples\history_general_enzyme.json
```

Outputs:

- `results\factor_suggestions.xlsx`
- `results\factor_suggestions.json`

The Excel report contains `Factor_Candidates`, `Suggested_Responses`, and `Notes`.

### Recommend a DOE design

```cmd
python main.py recommend-design examples\project_goal_screening.json
```

Outputs:

- `results\design_recommendation.xlsx`
- `results\design_recommendation.json`

Compared designs include Full Factorial, Fractional Factorial, Plackett-Burman, CCD, Box-Behnken, and Definitive Screening Design.

### Historical project database

```cmd
python main.py history
```

The interactive menu can save, list, search, and compare projects. Archived JSON data is stored under `history\`, and the review report is written to:

```text
results\history_report.xlsx
```

## JSON setup format

```json
{
  "design": {
    "design_type": "full_factorial",
    "design_name": "General DOE"
  },
  "factors": [
    {
      "factor_name": "Temperature",
      "factor_type": "continuous",
      "low": 20,
      "center": 25,
      "high": 30,
      "unit": "C",
      "note": ""
    }
  ],
  "responses": [
    {
      "response_name": "Yield",
      "goal": "maximize",
      "unit": "%"
    }
  ]
}
```

Required fields:

- `design.design_type`
- each factor's `factor_name`, `low`, and `high`
- each response's `response_name`

## Repository structure

```text
.
├── examples/                 Sample JSON workflows
├── history/                  Local archived projects
├── input/                    Active JSON inputs
├── output/                   Generated run tables
├── plots/                    Generated charts
├── results/                  Generated reports
├── main.py                   Command-line entry point
├── doe_design.py             DOE generation
├── doe_analysis.py           DOE analysis and reporting
├── doe_wizard.py             Interactive setup wizard
├── factor_suggestion.py      Historical factor suggestions
├── design_recommendation.py  Design recommendation
└── history_database.py       Historical project database
```

## Examples

- `examples\doe_setup.json`
- `examples\results_example.json`
- `examples\history_general_enzyme.json`
- `examples\history_purification_hic.json`
- `examples\project_goal_screening.json`

See [examples/README.md](examples/README.md) for commands.

## Limitations

- Main-effect reporting is exploratory and does not replace a complete statistical review.
- Add replication and error estimation where appropriate.
- Review aliasing, interaction assumptions, center points, and blocks before execution.
- Definitive Screening Design is currently recommended by the planning assistant but is not generated by `DOEGenerator`.

## Release files

- [CHANGELOG.md](CHANGELOG.md)
- [CHECKLIST.md](CHECKLIST.md)
- [VERSION](VERSION)

## License

No license has been selected yet. Choose and add a license before public distribution.
