import pandas as pd

"""CMC preset templates for DOE setup"""


def get_cmc_presets():
    presets = [
        {
            "preset_name": "Purification DOE",
            "description": "정제 공정 DOE 예제",
            "notes": "필터, pH, 용매 조성 등을 설정하세요.",
        },
        {
            "preset_name": "Formulation DOE",
            "description": "제형 개발 DOE 예제",
            "notes": "수분, pH, 분산제 등 변수를 포함하세요.",
        },
        {
            "preset_name": "Analytical DOE",
            "description": "분석법 최적화 DOE 예제",
            "notes": "검출기 파라미터, 이동상, 온도 등을 포함하세요.",
        },
        {
            "preset_name": "UFDF DOE",
            "description": "UFDF 공정 DOE 예제",
            "notes": "유량, 압력, 필터 면적 등을 설정하세요.",
        },
    ]
    return pd.DataFrame(presets)
