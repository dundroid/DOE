# GitHub Release Checklist

## Repository

- [x] Version set to `0.1.0`
- [x] `README.md` updated
- [x] `CHANGELOG.md` added
- [x] `requirements.txt` reviewed
- [x] `.gitignore` reviewed
- [x] Example JSON files added under `examples/`
- [x] Generated Excel files and caches removed from the release tree
- [x] JSON examples validated

## Manual verification

- [ ] Create and activate a clean Windows virtual environment
- [ ] Run `pip install -r requirements.txt`
- [ ] Run `python main.py --version`
- [ ] Run `python main.py generate examples\doe_setup.json output\doe_run_table.xlsx`
- [ ] Copy `examples\results_example.json` to `input\results_template.json`
- [ ] Run `python main.py analyze output\doe_run_table.xlsx input\results_template.json`
- [ ] Confirm the six analysis workbook sheets
- [ ] Run `python main.py suggest-factors examples\history_general_enzyme.json`
- [ ] Run `python main.py recommend-design examples\project_goal_screening.json`
- [ ] Run `python main.py wizard`
- [ ] Run `python main.py history`

## GitHub release

- [ ] Review repository diff
- [ ] Confirm no confidential or DRM-protected files are included
- [ ] Create tag `v0.1.0`
- [ ] Publish release notes from `CHANGELOG.md`
