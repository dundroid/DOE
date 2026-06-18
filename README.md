# DOE Planning and Analysis Tool

Version **0.1.0**

A Windows CMD-friendly Python tool for planning, generating, analyzing, and reviewing Design of Experiments projects.

The project is general-purpose. CMC content is provided only as an optional example.

사용자 인터페이스의 기본 언어는 한국어입니다. 변수명, JSON 키, 파일명 및 명령어는 기존 호환성을 위해 영어를 유지합니다.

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

### Run 무작위화

DOE 생성 시 `Run` 추적 ID와 `Standard_Order` 표준 설계 순서를 그대로 유지하고, 별도의 `Randomized_Order` 컬럼에 무작위 실행 순서를 저장합니다.

생성된 Excel에는 두 가지 실행표가 포함됩니다.

- `Run_Table`: `Run`, `Standard_Order`, 각 Run에 배정된 `Randomized_Order`
- `Randomized_Run_Table`: 실제 무작위 실행 순서로 정렬된 실행표

실험은 `Randomized_Order` 순서로 수행하고, 결과 기록과 분석에는 기존 `Run` 값을 사용하세요. `Standard_Order`와 `Randomized_Order`는 추적용 메타데이터이며 분석 시 DOE factor로 계산되지 않습니다.

### Analyze results

Enter numeric response values in the JSON result file, then run:

```cmd
python main.py analyze output\doe_run_table.xlsx input\results_template.json
```

Or use the defaults:

```cmd
python main.py analyze
```

결과 파일은 `.json`, `.xlsx`, `.csv` 외에 `.txt`도 사용할 수 있습니다.
TXT 파일은 탭, 쉼표 또는 공백 구분자를 자동으로 감지합니다. 첫 번째 컬럼에는
반드시 `Run`을 사용하고, 나머지 컬럼 이름은 실행표의 `Response_Config`
시트에 있는 `response_name`과 같아야 합니다.

```text
Run Purity Recovery
1 88.2 72.5
2 91.4 68.1
```

다음처럼 쉼표로 구분해도 됩니다.

```text
Run,Purity,Recovery
1,88.2,72.5
2,91.4,68.1
```

```cmd
python main.py analyze output\doe_hic_run_table.xlsx input\results_hic.txt
```

설정된 response 일부가 없으면 경고 후 입력된 response만 분석합니다.
`Response_Config`에 없는 추가 컬럼은 경고 후 무시합니다. 읽은 결과는 표준
Excel 형식으로 `results\normalized_results_input.xlsx`에도 저장됩니다.

Additional plots are written to `plots\`.

### JSON 결과 템플릿만 생성

대화형 결과 입력 기능은 제공하지 않습니다. 사용자가 직접 편집할 JSON 템플릿만 생성합니다.

```cmd
python main.py enter-results output\doe_run_table.xlsx input\results.json
```

생성된 JSON에 response 값을 입력한 뒤 `analyze` 명령을 실행하세요.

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
