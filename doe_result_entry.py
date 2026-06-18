import json
from pathlib import Path

import pandas as pd


class DOEResultEntry:
    """Run 번호만 포함한 사용자 편집용 JSON 결과 템플릿을 생성합니다."""

    @staticmethod
    def create_sample_json(run_table_path: str, output_path: str):
        run_table_path = Path(run_table_path)
        output_path = Path(output_path)

        if not run_table_path.is_file():
            raise FileNotFoundError(
                f"DOE 실행표를 찾을 수 없습니다: {run_table_path}"
            )

        run_table = pd.read_excel(
            run_table_path,
            sheet_name="Run_Table",
            engine="openpyxl",
        )
        if "Run" not in run_table.columns:
            raise ValueError("Run_Table 시트에 'Run' 컬럼이 없습니다.")

        results = [
            {"Run": int(run_number)}
            for run_number in run_table["Run"].tolist()
        ]

        output_path.parent.mkdir(parents=True, exist_ok=True)
        with output_path.open("w", encoding="utf-8") as file:
            json.dump(results, file, indent=2, ensure_ascii=False)

        print(f"[ResultEntry] JSON 결과 템플릿 생성 완료: {output_path}")
        return str(output_path)
