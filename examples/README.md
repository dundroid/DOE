# Examples

- `doe_setup.json`: general three-factor DOE setup
- `results_example.json`: numeric results matching the eight-run setup
- `history_general_enzyme.json`: general factor-suggestion example
- `history_purification_hic.json`: optional CMC purification example
- `project_goal_screening.json`: design-recommendation example

Run from the repository root:

```cmd
python main.py generate examples\doe_setup.json output\doe_run_table.xlsx
python main.py analyze output\doe_run_table.xlsx examples\results_example.json
python main.py suggest-factors examples\history_general_enzyme.json
python main.py recommend-design examples\project_goal_screening.json
```
