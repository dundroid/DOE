import argparse
from version import __version__
from doe_design import DOEGenerator
from doe_analysis import DOEAnalyzer
from doe_result_entry import DOEResultEntry
from factor_suggestion import FactorSuggester
from design_recommendation import DesignRecommender
from doe_wizard import DOEWizard
from history_database import DOEHistoryDatabase

"""DOE 워크북 생성 및 분석 도구
Windows CMD에서 실행할 수 있도록 argparse 사용
"""


def main():
    parser = argparse.ArgumentParser(description="DOE 생성, 분석 및 계획 도구")
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )
    parser.add_argument(
        "mode",
        choices=[
            "generate",
            "analyze",
            "enter-results",
            "suggest-factors",
            "recommend-design",
            "wizard",
            "history",
        ],
        help=(
            "모드 선택: generate, analyze, enter-results, "
            "suggest-factors, recommend-design, wizard, history"
        ),
    )
    parser.add_argument("arg1", default=None, nargs="?", help="모드별 첫 번째 파일 인자")
    parser.add_argument("arg2", default=None, nargs="?", help="generate/analyze 모드의 두 번째 인자")
    args = parser.parse_args()

    if args.mode == "generate":
        # generate 모드: python main.py generate [setup_file] [output_file]
        setup_file = args.arg1 if args.arg1 else "input/doe_setup.json"
        output_file = args.arg2 if args.arg2 else "output/doe_run_table.xlsx"
        generator = DOEGenerator(setup_file, output_file)
        generator.create_run_table()
        print(f"DOE 실행표 생성 완료: {output_file}")
        print("JSON 결과 입력 템플릿: input/results_template.json")
        print("Excel 조회용 템플릿: input/results_template.xlsx")
    elif args.mode == "analyze":
        # analyze 모드: python main.py analyze [run_table_file] [results_file]
        run_table_path = args.arg1 if args.arg1 else "output/doe_run_table.xlsx"
        results_path = args.arg2 if args.arg2 else "input/results_template.json"
        analyzer = DOEAnalyzer(run_table_path, results_path)
        output_path = analyzer.analyze_results()
        print(f"분석 완료. 결과 저장 경로: {output_path}")
    elif args.mode == "enter-results":
        # 대화형 입력 없이 Run 기반 JSON 템플릿만 생성합니다.
        run_table_path = args.arg1 if args.arg1 else "output/doe_run_table.xlsx"
        output_file = args.arg2 if args.arg2 else "input/results.json"

        DOEResultEntry.create_sample_json(run_table_path, output_file)
        print(f"JSON 결과 템플릿 생성 완료: {output_file}")
        print("JSON 파일에 실험 결과를 입력한 후 다음 명령을 실행하세요:")
        print(f"  python main.py analyze {run_table_path} {output_file}")
    elif args.mode == "suggest-factors":
        if not args.arg1:
            parser.error(
                "suggest-factors 모드에는 history JSON 파일 경로가 필요합니다."
            )
        suggester = FactorSuggester(args.arg1)
        excel_path, json_path = suggester.save()
        print("추천 인자 분석 완료.")
        print(f"Excel 보고서: {excel_path}")
        print(f"JSON 데이터: {json_path}")
    elif args.mode == "recommend-design":
        if not args.arg1:
            parser.error(
                "recommend-design 모드에는 project goal JSON 파일 경로가 필요합니다."
            )
        recommender = DesignRecommender(args.arg1)
        excel_path, json_path = recommender.save()
        print("추천 DOE 설계 분석 완료.")
        print(f"Excel 보고서: {excel_path}")
        print(f"JSON 데이터: {json_path}")
    elif args.mode == "wizard":
        wizard = DOEWizard()
        wizard.run()
    elif args.mode == "history":
        database = DOEHistoryDatabase()
        database.run_interactive()


if __name__ == "__main__":
    main()
