import json
import re
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter


class DOEHistoryDatabase:
    """JSON 기반 DOE 프로젝트 이력 저장소와 CMD 메뉴를 제공합니다."""

    HISTORY_DIR = Path("history")
    REPORT_PATH = Path("results") / "history_report.xlsx"

    def __init__(self):
        self.HISTORY_DIR.mkdir(parents=True, exist_ok=True)
        self.REPORT_PATH.parent.mkdir(parents=True, exist_ok=True)

    def run_interactive(self):
        while True:
            print("\nDOE Historical Database")
            print("-----------------------")
            print("1. Save current project")
            print("2. List projects")
            print("3. Search projects")
            print("4. Compare projects")
            print("0. Exit")

            choice = input("Select an option: ").strip()
            if choice == "0":
                print("History database closed.")
                return
            if choice not in {"1", "2", "3", "4"}:
                print("Please select 0, 1, 2, 3, or 4.")
                continue

            try:
                if choice == "1":
                    self._interactive_save()
                elif choice == "2":
                    projects = self.list_projects()
                    self._print_projects(projects)
                    self._write_report(projects=projects)
                elif choice == "3":
                    query = input("Search text: ").strip()
                    projects = self.search_projects(query)
                    self._print_projects(projects)
                    self._write_report(
                        search_results=projects,
                        query=query,
                    )
                elif choice == "4":
                    projects = self.list_projects()
                    self._print_projects(projects)
                    if not projects:
                        continue
                    value = input(
                        "Project IDs to compare (comma-separated): "
                    ).strip()
                    project_ids = [
                        project_id.strip()
                        for project_id in value.split(",")
                        if project_id.strip()
                    ]
                    comparison = self.compare_projects(project_ids)
                    self._write_report(comparison=comparison)
                    print(
                        f"History comparison saved: {self.REPORT_PATH}"
                    )
            except (FileNotFoundError, ValueError, OSError) as exc:
                print(f"History operation failed: {exc}")

    def _interactive_save(self):
        project_name = self._prompt(
            "Project name",
            required=True,
        )
        setup_path = self._prompt(
            "Setup JSON path",
            default="input\\doe_setup.json",
        )
        results_path = self._prompt(
            "Results JSON path",
            default="input\\results_template.json",
        )
        analysis_path = self._prompt(
            "Analysis Excel path",
            default="results\\doe_analysis_results.xlsx",
        )

        project_id = self.save_project(
            project_name,
            setup_path,
            results_path,
            analysis_path,
        )
        print(f"Project saved to history: {project_id}")
        self._write_report(projects=self.list_projects())
        print(f"History report saved: {self.REPORT_PATH}")

    def save_project(
        self,
        project_name,
        setup_path,
        results_path,
        analysis_path,
    ):
        setup_path = Path(setup_path)
        results_path = Path(results_path)
        analysis_path = Path(analysis_path)

        setup = self._read_json(setup_path, "Setup")
        results = self._read_json(results_path, "Results")
        analysis_summary = self._read_analysis_summary(analysis_path)

        project_id = self._create_project_id(project_name)
        project_dir = self.HISTORY_DIR / project_id
        project_dir.mkdir(parents=True, exist_ok=False)

        metadata = self._build_metadata(
            project_id,
            project_name,
            setup,
            results,
            analysis_summary,
        )
        self._write_json(project_dir / "metadata.json", metadata)
        self._write_json(project_dir / "setup.json", setup)
        self._write_json(project_dir / "results.json", results)
        self._write_json(
            project_dir / "analysis_summary.json",
            analysis_summary,
        )
        return project_id

    def list_projects(self):
        projects = []
        for project_dir in sorted(self.HISTORY_DIR.iterdir()):
            if not project_dir.is_dir():
                continue
            metadata_path = project_dir / "metadata.json"
            if not metadata_path.is_file():
                continue
            try:
                metadata = self._read_json(metadata_path, "Metadata")
            except (ValueError, FileNotFoundError):
                continue
            projects.append(metadata)

        return sorted(
            projects,
            key=lambda item: item.get("saved_at", ""),
            reverse=True,
        )

    def search_projects(self, query):
        query = query.strip().lower()
        if not query:
            return self.list_projects()

        matches = []
        for metadata in self.list_projects():
            searchable = json.dumps(
                metadata,
                ensure_ascii=False,
                sort_keys=True,
            ).lower()
            if query in searchable:
                matches.append(metadata)
        return matches

    def compare_projects(self, project_ids):
        if len(project_ids) < 2:
            raise ValueError("Select at least two project IDs to compare.")

        comparison = {
            "projects": [],
            "best_runs": [],
            "effect_rankings": [],
        }
        for project_id in project_ids:
            project_dir = self.HISTORY_DIR / project_id
            if not project_dir.is_dir():
                raise FileNotFoundError(
                    f"History project not found: {project_id}"
                )

            metadata = self._read_json(
                project_dir / "metadata.json",
                "Metadata",
            )
            summary = self._read_json(
                project_dir / "analysis_summary.json",
                "Analysis summary",
            )
            comparison["projects"].append(metadata)

            for row in summary.get("Best_Run", []):
                comparison["best_runs"].append(
                    {"project_id": project_id, **row}
                )
            for row in summary.get("Effect_Ranking", []):
                comparison["effect_rankings"].append(
                    {"project_id": project_id, **row}
                )

        return comparison

    def _write_report(
        self,
        projects=None,
        search_results=None,
        comparison=None,
        query="",
    ):
        notes = [
            {
                "item": "History folder",
                "value": str(self.HISTORY_DIR),
            },
            {
                "item": "Input policy",
                "value": (
                    "Archived setup and results are stored as JSON. "
                    "This Excel file is generated for review."
                ),
            },
        ]
        if query:
            notes.append({"item": "Search query", "value": query})

        with pd.ExcelWriter(self.REPORT_PATH, engine="openpyxl") as writer:
            if projects is not None:
                self._metadata_frame(projects).to_excel(
                    writer,
                    sheet_name="Projects",
                    index=False,
                )
            if search_results is not None:
                self._metadata_frame(search_results).to_excel(
                    writer,
                    sheet_name="Search_Results",
                    index=False,
                )
            if comparison is not None:
                self._metadata_frame(comparison["projects"]).to_excel(
                    writer,
                    sheet_name="Comparison",
                    index=False,
                )
                pd.DataFrame(comparison["best_runs"]).to_excel(
                    writer,
                    sheet_name="Best_Run_Comparison",
                    index=False,
                )
                pd.DataFrame(comparison["effect_rankings"]).to_excel(
                    writer,
                    sheet_name="Effect_Comparison",
                    index=False,
                )

            pd.DataFrame(notes).to_excel(
                writer,
                sheet_name="Notes",
                index=False,
            )

            for worksheet in writer.sheets.values():
                self._format_sheet(worksheet)

        print(f"History report saved: {self.REPORT_PATH}")

    @staticmethod
    def _metadata_frame(projects):
        columns = [
            "project_id",
            "project_name",
            "saved_at",
            "objective",
            "stage",
            "design_type",
            "factor_count",
            "factors",
            "responses",
            "run_count",
        ]
        rows = []
        for metadata in projects:
            row = dict(metadata)
            row["factors"] = ", ".join(metadata.get("factors", []))
            row["responses"] = ", ".join(metadata.get("responses", []))
            rows.append(row)
        return pd.DataFrame(rows, columns=columns)

    @staticmethod
    def _build_metadata(
        project_id,
        project_name,
        setup,
        results,
        analysis_summary,
    ):
        design = setup.get("design", {}) if isinstance(setup, dict) else {}
        factors = setup.get("factors", []) if isinstance(setup, dict) else []
        responses = (
            setup.get("responses", []) if isinstance(setup, dict) else []
        )
        factor_names = [
            str(factor.get("factor_name", ""))
            for factor in factors
            if isinstance(factor, dict) and factor.get("factor_name")
        ]
        response_names = [
            str(response.get("response_name", ""))
            for response in responses
            if isinstance(response, dict) and response.get("response_name")
        ]
        run_count = len(results) if isinstance(results, list) else 1

        return {
            "project_id": project_id,
            "project_name": project_name,
            "saved_at": datetime.now().isoformat(timespec="seconds"),
            "objective": design.get("objective", ""),
            "stage": design.get("stage", ""),
            "design_type": design.get("design_type", ""),
            "factor_count": len(factor_names),
            "factors": factor_names,
            "responses": response_names,
            "run_count": run_count,
            "summary_sections": sorted(analysis_summary.keys()),
        }

    @staticmethod
    def _read_analysis_summary(path):
        if not path.is_file():
            raise FileNotFoundError(f"Analysis Excel file not found: {path}")

        summary = {}
        sheet_names = [
            "Main_Effects",
            "Effect_Ranking",
            "Best_Run",
            "Summary",
            "Report_Text",
        ]
        try:
            with pd.ExcelFile(path, engine="openpyxl") as workbook:
                available = set(workbook.sheet_names)
                for sheet_name in sheet_names:
                    if sheet_name not in available:
                        continue
                    frame = pd.read_excel(
                        path,
                        sheet_name=sheet_name,
                        engine="openpyxl",
                    )
                    summary[sheet_name] = (
                        frame.astype(object)
                        .where(pd.notna(frame), None)
                        .to_dict("records")
                    )
        except Exception as exc:
            raise ValueError(
                f"Failed to read analysis summary from '{path}': {exc}"
            ) from exc

        if not summary:
            raise ValueError(
                f"No supported analysis summary sheets found in: {path}"
            )
        return summary

    @staticmethod
    def _read_json(path, label):
        if not path.is_file():
            raise FileNotFoundError(f"{label} JSON file not found: {path}")
        try:
            with path.open("r", encoding="utf-8-sig") as file:
                return json.load(file)
        except json.JSONDecodeError as exc:
            raise ValueError(f"Invalid JSON in '{path}': {exc}") from exc

    @staticmethod
    def _write_json(path, data):
        with path.open("w", encoding="utf-8") as file:
            json.dump(data, file, indent=2, ensure_ascii=False)

    def _create_project_id(self, project_name):
        slug = re.sub(
            r"[^A-Za-z0-9가-힣_-]+",
            "_",
            project_name.strip(),
        ).strip("_")
        if not slug:
            slug = "doe_project"
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        project_id = f"{timestamp}_{slug}"
        counter = 2
        while (self.HISTORY_DIR / project_id).exists():
            project_id = f"{timestamp}_{slug}_{counter}"
            counter += 1
        return project_id

    @staticmethod
    def _prompt(label, default=None, required=False):
        suffix = f" [{default}]" if default else ""
        while True:
            value = input(f"{label}{suffix}: ").strip()
            if value:
                return value
            if default is not None:
                return default
            if not required:
                return ""
            print(f"{label} cannot be empty.")

    @staticmethod
    def _print_projects(projects):
        if not projects:
            print("No history projects found.")
            return
        print("\nSaved projects:")
        for project in projects:
            print(
                f"- {project.get('project_id')}: "
                f"{project.get('project_name')} "
                f"({project.get('design_type')}, "
                f"{project.get('run_count')} runs)"
            )

    @staticmethod
    def _format_sheet(worksheet):
        worksheet.freeze_panes = "A2"
        if worksheet.max_row >= 1 and worksheet.max_column >= 1:
            worksheet.auto_filter.ref = worksheet.dimensions

        for cell in worksheet[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True,
            )

        for column_index in range(1, worksheet.max_column + 1):
            max_length = 0
            for row_index in range(1, worksheet.max_row + 1):
                cell = worksheet.cell(row=row_index, column=column_index)
                text = "" if cell.value is None else str(cell.value)
                max_length = max(max_length, len(text))
                if row_index > 1:
                    cell.alignment = Alignment(
                        vertical="top",
                        wrap_text=len(text) > 40,
                    )
            worksheet.column_dimensions[
                get_column_letter(column_index)
            ].width = min(max(max_length + 2, 10), 70)
