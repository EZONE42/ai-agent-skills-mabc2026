# MABC 2026 AI 스킬 2종

> *Two evidence-first AI agent skills (SKILL.md): a sea-fishing go/no-go advisor and a paper synthesis-condition extractor. No evidence, no claim — unknowns are marked "확인 필요".*

Upstage 주최 **MABC 2026(Making AI Beneficial Challenge)** 예선에 참가하며 만든 AI 에이전트 스킬 두 개입니다.
두 스킬 모두 같은 원칙으로 설계했습니다. **근거가 없으면 단정하지 않고, 모르는 것은 "확인 필요"로 남깁니다.**

| 스킬 | 하는 일 | 핵심 규칙 |
|---|---|---|
| [`fishing-recommend`](fishing-recommend/SKILL.md) | 기상특보·날씨·물때·금어기와 사용자 프로필(숙련도·건강·동행)을 종합해 바다낚시 출조를 **권장 / 조건부 권장 / 보류 / 정보 부족** 중 하나로 판단하고 카드로 답합니다. | 예보가 엇갈리면 더 위험한 값을 기준으로 판단합니다. 특보가 있으면 보류합니다. 시·도 고시 금어기처럼 확인이 안 된 조건은 "확인 필요"로 표시합니다. |
| [`paper-synthesis-extractor`](paper-synthesis-extractor/SKILL.md) | 화학·재료·배터리·반도체 논문 PDF의 합성·공정 조건을 연구실 표준 기록 양식(45개 항목) 엑셀로 옮깁니다. | 값마다 원문 위치와 근거 문장을 붙입니다. 원문에 없는 값은 추측하지 않고 `[원본 확인 필요]`로 둡니다. 정확도는 사람이 대조한 뒤에만 입력합니다. |

## 왜 만들었나
- **fishing-recommend**: 매주 주말 출조를 나가시는 아버지는 날씨 앱, 물때표, 금어기 정보를 따로 찾아 머릿속으로 종합해 왔습니다. 이 판단을 한 번에 정리해 드리려고 만들었습니다.
- **paper-synthesis-extractor**: 연구실에서 실험을 준비할 때 논문 속 시약 비율·온도·시간을 손으로 표에 옮겼습니다. 단위와 약어가 논문마다 달라 옮겨 적다 틀리기 쉬웠고, 어느 문장에서 가져온 값인지도 남지 않았습니다.

## 시험 결과 (paper-synthesis-extractor)
논문 한 편(GeSb₈Te ALD 박막)으로 시험했습니다. 45개 항목 중:
- 21개는 근거 문장과 함께 옮겼습니다.
- 원문에 없는 15개는 `[원본 확인 필요]`로 표시했습니다.
- 공정상 해당 없는 9개는 따로 구분했습니다.

이 값은 AI의 1차 추출 결과이며, 사람이 대조해 확인한 정확도가 아닙니다.
결과 파일은 [`paper-synthesis-extractor/scripts/`](paper-synthesis-extractor/scripts/)에 있습니다.

## 구조
```
fishing-recommend/
├── SKILL.md                       # 판단 규칙, 출력 형식, 안전 규칙
├── references/                    # 웹 검색 실패 시 쓰는 기준표 (기상 임계값, 금어기, 안전 규칙, 지역 용어)
└── assets/                        # 사용자 프로필 양식, 추천 카드·준비물 JSON 템플릿
paper-synthesis-extractor/
├── SKILL.md                       # 절대 규칙 8개, 45개 항목 정의, 단위·약어 처리 규칙
└── scripts/
    ├── build_gst.py               # 9개 시트 엑셀 구성과 스타일 참고 코드 (openpyxl)
    └── Song2015_..._표준기록양식.xlsx  # 시험 논문 1편 추출 결과
```

## 사용 방법
`SKILL.md`를 지원하는 AI 에이전트 환경(예: Upstage TimelyAI, Claude Skills)에 각 폴더를 스킬로 등록하면 됩니다.
엑셀 예시를 다시 만들려면 다음을 실행합니다.
```bash
pip install openpyxl
python paper-synthesis-extractor/scripts/build_gst.py
```

## 한계
- 낚시 추천은 실시간 조황, 배 운항 여부, 예약을 다루지 않습니다. 의료 판단도 하지 않습니다.
- `references/`의 금어기·임계값은 작성 시점 기준입니다. 법령과 시·도 고시는 바뀔 수 있으니, 실제 판단은 웹 검색 결과를 우선합니다.
- 추출 스킬의 근거 문장은 원 논문의 짧은 인용입니다. 원문은 출처 논문에서 확인해야 합니다.
- 두 스킬은 예선 제출 후 직접 재검토해 보완했습니다(규칙 정합성, 단위 환산, 약어 해석 순서 등).

## 만든 사람
이지원 · 개인 프로젝트(기획, 규칙 설계, 제작)

## License
MIT
