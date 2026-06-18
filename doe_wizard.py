import json
from pathlib import Path

from doe_design import DOEGenerator


class DOEWizard:
    """Windows CMD에서 DOE JSON 설정을 만드는 대화형 도우미입니다."""

    SETUP_PATH = Path("input") / "doe_setup.json"
    RUN_TABLE_PATH = Path("output") / "doe_run_table.xlsx"

    def run(self):
        print("DOE 대화형 설정 도우미")
        print("----------------------")

        project_name = self._prompt_text("프로젝트 이름")
        objective = self._prompt_text("실험 목적")
        stage = self._prompt_text("실험 단계")
        factor_count = self._prompt_positive_int("인자(Factor) 개수")

        factors = []
        for index in range(1, factor_count + 1):
            print(f"\n인자 {index}/{factor_count}")
            factor_name = self._prompt_text("인자 이름")

            while True:
                low = self._prompt_number("최소값")
                center = self._prompt_number("중심값")
                high = self._prompt_number("최대값")
                if low <= center <= high:
                    break
                print(
                    "값은 최소값 <= 중심값 <= 최대값 순서여야 합니다. "
                    "이 인자의 값을 다시 입력하세요."
                )

            factors.append(
                {
                    "factor_name": factor_name,
                    "factor_type": "continuous",
                    "low": low,
                    "center": center,
                    "high": high,
                    "unit": "",
                    "note": "",
                }
            )

        response_names = self._prompt_responses()
        responses = [
            {
                "response_name": response_name,
                "goal": "maximize",
                "unit": "",
            }
            for response_name in response_names
        ]

        setup = {
            "design": {
                "design_type": "full_factorial",
                "design_name": project_name,
                "objective": objective,
                "stage": stage,
            },
            "factors": factors,
            "responses": responses,
        }

        self.SETUP_PATH.parent.mkdir(parents=True, exist_ok=True)
        with self.SETUP_PATH.open("w", encoding="utf-8") as file:
            json.dump(setup, file, indent=2, ensure_ascii=False)

        print(f"\nDOE 설정 JSON 생성 완료: {self.SETUP_PATH}")

        if self._prompt_yes_no("DOE를 생성할까요? (Y/N)"):
            generator = DOEGenerator(
                str(self.SETUP_PATH),
                str(self.RUN_TABLE_PATH),
            )
            output_path = generator.create_run_table()
            print(f"DOE 실행표 생성 완료: {output_path}")
        else:
            print(
                "DOE 생성을 건너뛰었습니다. 나중에 다음 명령을 실행하세요:\n"
                "  python main.py generate input\\doe_setup.json "
                "output\\doe_run_table.xlsx"
            )

        return str(self.SETUP_PATH)

    @staticmethod
    def _prompt_text(label):
        while True:
            value = input(f"{label}: ").strip()
            if value:
                return value
            print(f"{label} 항목은 비워둘 수 없습니다.")

    @staticmethod
    def _prompt_positive_int(label):
        while True:
            value = input(f"{label}: ").strip()
            try:
                number = int(value)
            except ValueError:
                print("정수를 입력하세요.")
                continue
            if number > 0:
                return number
            print("0보다 큰 숫자를 입력하세요.")

    @staticmethod
    def _prompt_number(label):
        while True:
            value = input(f"{label}: ").strip()
            try:
                number = float(value)
            except ValueError:
                print("숫자 값을 입력하세요.")
                continue
            return int(number) if number.is_integer() else number

    @staticmethod
    def _prompt_responses():
        while True:
            value = input("결과(Response, 쉼표로 구분): ").strip()
            responses = [
                response.strip()
                for response in value.split(",")
                if response.strip()
            ]
            responses = list(dict.fromkeys(responses))
            if responses:
                return responses
            print("결과(Response) 이름을 하나 이상 입력하세요.")

    @staticmethod
    def _prompt_yes_no(label):
        while True:
            value = input(f"{label}: ").strip().lower()
            if value in {"y", "yes"}:
                return True
            if value in {"n", "no"}:
                return False
            print("Y 또는 N을 입력하세요.")
