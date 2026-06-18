import json
from pathlib import Path

from doe_design import DOEGenerator


class DOEWizard:
    """Windows CMD에서 DOE JSON 설정을 만드는 대화형 도우미입니다."""

    SETUP_PATH = Path("input") / "doe_setup.json"
    RUN_TABLE_PATH = Path("output") / "doe_run_table.xlsx"

    def run(self):
        print("DOE Interactive Wizard")
        print("----------------------")

        project_name = self._prompt_text("Project name")
        objective = self._prompt_text("Objective")
        stage = self._prompt_text("Stage")
        factor_count = self._prompt_positive_int("Number of factors")

        factors = []
        for index in range(1, factor_count + 1):
            print(f"\nFactor {index} of {factor_count}")
            factor_name = self._prompt_text("Factor name")

            while True:
                low = self._prompt_number("Low value")
                center = self._prompt_number("Center value")
                high = self._prompt_number("High value")
                if low <= center <= high:
                    break
                print(
                    "Values must satisfy: low <= center <= high. "
                    "Please enter this factor again."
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

        print(f"\nDOE setup JSON created: {self.SETUP_PATH}")

        if self._prompt_yes_no("Generate DOE now? (Y/N)"):
            generator = DOEGenerator(
                str(self.SETUP_PATH),
                str(self.RUN_TABLE_PATH),
            )
            output_path = generator.create_run_table()
            print(f"DOE run table generated: {output_path}")
        else:
            print(
                "DOE generation skipped. Run later with:\n"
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
            print(f"{label} cannot be empty.")

    @staticmethod
    def _prompt_positive_int(label):
        while True:
            value = input(f"{label}: ").strip()
            try:
                number = int(value)
            except ValueError:
                print("Please enter a whole number.")
                continue
            if number > 0:
                return number
            print("Please enter a number greater than zero.")

    @staticmethod
    def _prompt_number(label):
        while True:
            value = input(f"{label}: ").strip()
            try:
                number = float(value)
            except ValueError:
                print("Please enter a numeric value.")
                continue
            return int(number) if number.is_integer() else number

    @staticmethod
    def _prompt_responses():
        while True:
            value = input("Responses (comma-separated): ").strip()
            responses = [
                response.strip()
                for response in value.split(",")
                if response.strip()
            ]
            responses = list(dict.fromkeys(responses))
            if responses:
                return responses
            print("Enter at least one response name.")

    @staticmethod
    def _prompt_yes_no(label):
        while True:
            value = input(f"{label}: ").strip().lower()
            if value in {"y", "yes"}:
                return True
            if value in {"n", "no"}:
                return False
            print("Please enter Y or N.")
