# Ethylbenzene Process Design & Techno-Economic Analysis

**580,000 t/yr 에틸벤젠(EB) 생산 공정 설계: Aspen Plus 모사 + Python 경제성 평가**

충남대학교 응용화학공학과 「요소기술설계」 2026 팀 프로젝트(9조)의 Task C 결과물입니다.
Aspen Plus로 공정을 구현하고 단계별 개선안(I1 ~ I8)을 적용하면서, 각 설계 변경의 **trade-off를 NPV 하나로 정량화**했습니다.

![NPV waterfall](results/figures/npv_waterfall.png)

## 핵심 결과

| 지표 | 기준안 F1 | 최종안 | 변화 |
|---|---|---|---|
| NPV (i = 10 %, 30년) | −2,176.9 M$ | **−467.4 M$** | **+1,709.5 M$** |
| TPEC (장치 구입비) | 41.3 M$ | 16.7 M$ | −60 % |
| TCI (총투자) | 226.9 M$ | 89.1 M$ | −61 % |
| GOM (매출 − 원료 − 유틸리티) | −29.0 M$/yr | 87.9 M$/yr | +116.8 M$/yr |
| 손익분기 EB 가격 (NPV = 0) | – | 1.0175 $/kg | 조 파라미터 0.93 $/kg |

- NPV에는 Turton COM 일반비 19 %(로열티·판매·R&D)를 포함했습니다. 주어진 가격 세트에서는 원료비/0.81(564.8 M$/yr)이 매출(554.4 M$/yr)보다 커서, 어떤 설계로도 NPV를 양수로 만들 수 없는 구조입니다. 그래서 설계 평가는 **ΔNPV**로 했습니다. 자세한 내용은 [docs/npv_method.md](docs/npv_method.md)에 있습니다.
- 가장 큰 개선은 **I2, T-301 단수 11 → 20** 입니다. 최소 단수 근처에서 운전하던 탑의 환류비가 5.96에서 0.27로 떨어지면서 리보일러가 1,656에서 350 GJ/h로 줄었습니다(ΔNPV +1,078 M$).

## 설계 개선 단계

| 단계 | 변경 | ΔNPV (M$) |
|---|---|---|
| I1 | T-301 부분 응축기 + 경가스 벤트 | +189.0 |
| I2 | T-301 단수 11 → 20, 원료단 최적화 | +1,077.9 |
| I3 | 폐열 보일러 E-301을 감압 밸브 앞(20 bar)으로 이동 → 응축열을 MPS로 회수 | +133.9 |
| I4 | 에틸렌 전환율 99.9 → 98.7 % (반응기 −29 %) | +31.2 |
| I5 | 중복 기액 분리 드럼 V-301 제거 | +1.5 |
| I6 | 벤젠/에틸렌 몰비 11 → 6 (반응기 출구 ≤ 500 °C 제약) | +207.6 |
| I7 | T-301 원료 예열 유지(E-301C 제거, 45 → 156 °C) | +67.5 |
| I8 | 벤트 냉각을 냉각수 + 냉수 2단으로 분리 | +2.9 |
| – | T-301 tray sizing 반영 | −1.9 |

단계별로 얻은 것과 내준 것, 단계 안 최적점 근거는 [docs/design_decisions.md](docs/design_decisions.md)에 정리했습니다.

## 방법

```
Aspen Plus (.bkp)
   │  bkp_to_input.py : .bkp 내부 결과 DB를 풀어 스트림·블록·탑 단별 값과 열곡선(HCurves) 추출
   ▼
입력 양식 (.xlsx)  ── 모든 입력값에 출처·상태(확정/추정/가정) 기록
   │  eb_tea.py
   ▼
① 장치 sizing   열교환기(HCurves 구간 적분, 상별 U), 증류탑(O'Connell 효율, Seider 두께), 드럼, 펌프
② 장치비        ECO-ANA 6개 상관식(Turton·Seider·Smith·Towler·Peters·Guthrie) 동시 계산 → 장치별 중앙값
③ CAPEX         FCI = TPEC × 4.83 (Peters & Timmerhaus), 운전자본 5 %, 촉매
④ OPEX          원료·유틸리티(스팀 판매 크레딧 포함) + Turton 고정비 + 일반비
⑤ 현금흐름      30년, 할인율 10 %, MACRS 7년, 세율 21 % (NREL/TP-5100-71949)
   ▼
NPV · ΔNPV 분해 · 민감도
```

- 같은 코드로 모든 케이스를 다시 계산해서, 케이스 간 비교가 계산 방법 차이에 흔들리지 않게 했습니다.
- `test_eb_tea.py`는 46개 항목을 자동 검증합니다. 단위 환산, LMTD·적분 일치, NPV·MACRS 손계산 대조, 이전 단계 GOM 재현 등이 포함됩니다.

## 저장소 구성

```
├── src/
│   ├── eb_tea.py           # sizing → 장치비 → FCI → OPEX → 현금흐름·NPV (메인 엔진)
│   ├── bkp_to_input.py     # Aspen .bkp → eb_tea 입력 양식 자동 채우기
│   ├── turton_ge.py        # Turton 일반비(COM 19 %) 반영 NPV 재계산
│   ├── test_eb_tea.py      # 검증 테스트
│   ├── sweep_I2.py         # I2: T-301 단수 스캔
│   ├── robust_I3.py        # I3: 가정 변경에 대한 견고성 확인
│   ├── run_I4_sweep.py     # I4: 반응기 전환율 스캔 일괄 계산
│   ├── npv_parts.py        # NPV를 현금흐름 성분별 현재가치로 분해
│   ├── decompose.py        # ΔNPV 순차 치환 분해 (GOM 효과 / 투자 효과)
│   └── plot_waterfall.py   # 폭포 그래프 생성
├── results/
│   ├── stage_npv_turton19.csv   # 단계별 TPEC·TCI·GOM·COM·NPV·ΔNPV 분해
│   ├── final_npv_breakdown.csv  # 최종안 CAPEX·OPEX·NPV 항목
│   └── figures/npv_waterfall.png
├── docs/
│   ├── design_decisions.md # 개선안별 trade-off와 최적점 근거
│   └── npv_method.md       # NPV 계산 과정과 가정 출처
└── aspen/                  # Aspen Plus 시뮬레이션 파일
```

## 실행

```bash
pip install -r requirements.txt
cd src
pip install -r requirements.txt
python eb_tea.py --template 입력양식.xlsx                    # 빈 입력 양식
python bkp_to_input.py final.bkp 입력양식.xlsx 입력_final.xlsx  # Aspen 결과로 채우기
python eb_tea.py 입력_final.xlsx 결과_final.xlsx              # 경제성 계산 (결과 13개 시트)
python test_eb_tea.py                                        # 검증
python plot_waterfall.py                                     # 그래프
```

> `eb_tea.py`와 `test_eb_tea.py`는 수업에서 제공된 장치비 상관식 패키지인 **ECO-ANA** (`ecoana`)가 있어야 실행됩니다. 이 패키지는 저장소에 포함하지 않았습니다. `turton_ge.py`와 `plot_waterfall.py`는 ECO-ANA 없이 실행됩니다.

## 설계 조건 (조별 파라미터)

| 항목 | 값 |
|---|---|
| EB 생산량 | 580,000 t/yr (8,000 h/yr) |
| 에틸렌 원료 중 에탄 | 6.0 mol % |
| 벤젠 / 에틸렌 가격 | 0.80 / 0.52 $/kg |
| EB / DEB 판매가 | 0.93 / 0.37 $/kg |
| 생산 스팀 판매가 | 구매가의 90 % |

## 한계

- R-301은 탄소강으로 계산했습니다. 설계 온도가 약 515 °C라 실제로는 Cr-Mo강이 필요합니다.
- 압력 강하, DEB 트랜스알킬화 공정, 반응기 압력·입구 온도 최적화는 다루지 않았습니다.
- 장치비 상관식 간 편차(특히 대형 반응기·가열로)가 주요 불확실성입니다. 결과 파일의 '민감도' 시트에서 범위를 확인할 수 있습니다.

---
*Tools: Aspen Plus · Python (pandas, numpy, openpyxl, matplotlib) · ECO-ANA*
