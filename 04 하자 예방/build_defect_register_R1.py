import openpyxl, datetime as dt, sys, re, collections
sys.path.insert(0, '/tmp/claude-0')
from goldF import SF, OLD2F, OVR_F
from gold_data import ITEMS as ITEMS0
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

D = lambda s: dt.datetime.strptime(s, "%d-%b-%y")

# FEED L3 activity reference (ID: (name, finish))
ACT = {
 "MMCMCO0020": ("Kick-off Meeting", "11-Dec-26"),
 "MMCMCO0022": ("OEM Vendor information Lot 1", "21-Dec-26"),
 "MMCMCO0060": ("OEM Vendor information Lot 2", "22-Feb-27"),
 "MMCMCO0070": ("Plot Plan Freeze & P&ID issue for Review", "26-Feb-27"),
 "MMCMCO0072": ("OEM Vendor information Lot 3", "15-Mar-27"),
 "MMCMCO0074": ("FEED Final Estimate (Class 3 AACE)", "31-Mar-27"),
 "MMCMCO0080": ("HAZOP Review Complete (Preliminary)", "16-Apr-27"),
 "MMCMCO0110": ("3D Model Review Complete (MR0)", "16-Apr-27"),
 "MMCMCO0910": ("FEED Completion", "17-May-27"),
 "MMCFOB0010": ("Preliminary MTO", "08-Jan-27"),
 "MMCFOB0040": ("1st BM", "12-Feb-27"),
 "MMCFOB0070": ("2nd BM", "11-Mar-27"),
 "MMCFOB0120": ("Final BM", "30-Apr-27"),
 "MMCFOB0210": ("MMGP As-Built Data & Datasheet Development", "15-Jan-27"),
 "MMCFOB0220": ("MR Issue", "29-Jan-27"),
 "MMCFOC0020": ("ARCH-BM/BOQ Take-up for RFQ", "05-Feb-27"),
 "MMCFOP1010": ("ARCH-MR Preparation & Issue", "29-Jan-27"),
 "MMCFOP1160": ("CBE/TBE for Manufacturer's Proposal (전 공종)", "24-Mar-27"),
 "MMCFPM0020A": ("Codes, Standards and Specifications Register - IFA", "24-Dec-26"),
 "MMCFPM0100A": ("Project Risk Register - IFA", "15-Apr-27"),
 "MMCFPM0120A": ("Adequacy Check Report for Existing Facilities (Tie-in Verification) - IFA", "03-Mar-27"),
 "MMCFPM0150A": ("Value Engineering Study Report - IFA", "16-Apr-27"),
 "MMCFPM0160A": ("Turnover Packaging Philosophy & MC Procedure - IFA", "31-Mar-27"),
 "MMCFPM0210A": ("Project Quality Plan - IFA", "29-Jan-27"),
 "MMCFPM0310A": ("Inspection and Testing Surveillance Plan - IFR", "24-Dec-26"),
 "MMCFPM0320A": ("Equipment Inspection Level Definition - IFA", "24-Dec-26"),
 "MMCFPM0340A": ("Vendor ITPs - IFA", "24-Dec-26"),
 "MMCFPM0530A": ("Temporary Construction Facilities & Lifting/Rigging Plans - IFA", "16-Apr-27"),
 "MMCFPM0540A": ("Constructability Study Report - IFA", "16-Apr-27"),
 "MMCFPM0550A": ("Construction Risk Register - IFA", "15-Apr-27"),
 "MMCFPM0560A": ("Heavy Haul Study Report - IFR", "15-Apr-27"),
 "MMCFPM0620A": ("Transportation and Logistics Plan - IFR", "16-Apr-27"),
 "MMCFPM0630A": ("Sourcing / Procurement Strategy Report - IFA", "24-Dec-26"),
 "MMCFPM0650A": ("Pre-commissioning & Commissioning Execution Plan - IFA", "31-Mar-27"),
 "MMCFPM0660A": ("Material Selection Diagrams (MSDs) - IFA", "15-Mar-27"),
 "MMCFPC0020A": ("Basic Engineering Design Data (BEDD) - IFA", "24-Dec-26"),
 "MMCFPC0030A": ("Utilities Design Basis - IFA", "24-Dec-26"),
 "MMCFPC0130A": ("P&IDs - IFA", "26-Feb-27"),
 "MMCFPC0150A": ("Utility Summary and Balances - IFA", "15-Feb-27"),
 "MMCFPC0170A": ("Design Specifications and Datasheets - IFA", "05-Feb-27"),
 "MMCFPC0200A": ("Performance Test Procedures & Acceptance Criteria - IFA", "15-Mar-27"),
 "MMCFPC0310A": ("Design HSE Plan - IFA", "24-Dec-26"),
 "MMCFPC0320A": ("Preliminary HAZOP Report - IFA", "16-Apr-27"),
 "MMCFPC0330A": ("SIL Assessment Report - IFA", "15-Apr-27"),
 "MMCFPC0440A": ("Sanitary System Design Report - IFR", "29-Jan-27"),
 "MMCFPP0020A": ("Overall Plot Plan and Unit Plot Plans - IFA", "26-Feb-27"),
 "MMCFPP0030A": ("Piping Material Specifications - IFA", "31-Mar-27"),
 "MMCFPP0040A": ("Insulation and Heat Tracing Specifications - IFA", "15-Feb-27"),
 "MMCFPP0050A": ("Painting Specification - IFA", "15-Feb-27"),
 "MMCFPP0060A": ("Line List - IFA", "15-Apr-27"),
 "MMCFPP0070A": ("Piping Calculations - IFA", "31-Mar-27"),
 "MMCFPP0090A": ("Escape Route & Safety Shower/Eye Wash Location Plans - IFR", "15-Apr-27"),
 "MMCFPP0100A": ("Tie-in Schedule and Tie-in Details - IFA", "26-Feb-27"),
 "MMCFRO0010A": ("Mechanical & Material Handling Basis of Design - IFA", "15-Apr-27"),
 "MMCFRO0030A": ("Spare Parts and Special Tools Lists - IFR", "15-Apr-27"),
 "MMCFST0010A": ("Mechanical Basis of Design - IFA", "15-Apr-27"),
 "MMCFST0020A": ("Long Lead Item Definition, List & Delivery Approach - IFA", "15-Apr-27"),
 "MMCFEL0010A": ("Electrical Design Basis and Philosophies - IFA", "15-Feb-27"),
 "MMCFEL0040A": ("Electrical Load List - IFR", "15-Apr-27"),
 "MMCFEL0060A": ("Electrical Equipment Sizing Calculations - IFR", "16-Apr-27"),
 "MMCFEL0070A": ("Electrical Cable Sizing Calculations - IFR", "15-Mar-27"),
 "MMCFEL0080A": ("Grounding System Calculations - IFR", "15-Mar-27"),
 "MMCFEL0090A": ("Electrical Single Line Diagrams - IFR", "15-Apr-27"),
 "MMCFEL0110A": ("Hazardous Area Classification (Drawings) - IFR", "15-Apr-27"),
 "MMCFEL0130A": ("Electrical Tie-ins Table and Termination List - IFA", "26-Feb-27"),
 "MMCFIN0010A": ("Instrumentation & Process Control Design Criteria - IFA", "15-Feb-27"),
 "MMCFIN0040A": ("Cause and Effect Charts (incl. F&G) - IFA", "15-Apr-27"),
 "MMCFIN0060A": ("Instrument and Valve Specifications - IFA", "15-Feb-27"),
 "MMCFIN0080A": ("Control System Architecture & Network Diagrams - IFR", "26-Feb-27"),
 "MMCFIN0120A": ("Instrument Power & Air Consumption Calculations - IFR", "15-Apr-27"),
 "MMCFFH0010A": ("Fire Protection, F&G and Life Safety Design Basis - IFA", "26-Feb-27"),
 "MMCFFH0020A": ("Fire Protection and Fireproofing Specifications - IFA", "26-Feb-27"),
 "MMCFFH0040A": ("Fire Protection, Detection & Fire Envelope Drawings - IFR", "31-Mar-27"),
 "MMCFFH0050A": ("HVAC Design Basis - IFA", "26-Feb-27"),
 "MMCFFH0070A": ("HVAC Calculations - IFR", "15-Apr-27"),
 "MMCFFH0090A": ("Plumbing Drawings - IFR", "15-Apr-27"),
 "MMCFCV0001C": ("Civil 3D Official Model Review", "16-Apr-27"),
 "MMCFCV0010A": ("Civil Design Basis / Criteria - IFA", "29-Jan-27"),
 "MMCFCV0020A": ("Conceptual Drainage, Road & Paving Plan - IFR", "15-Apr-27"),
 "MMCFCV0030A": ("Site Grading Plan - IFR", "15-Apr-27"),
 "MMCFCV0040A": ("Conceptual Underground Composite Plan - IFR", "15-Apr-27"),
 "MMCFCV0050A": ("Civil Standard Drawing - IFR", "15-Apr-27"),
 "MMCFCV0060A": ("Civil MTO - IFR", "15-Apr-27"),
 "MMCFAR0001C": ("Arch/Structure 3D Official Model Review", "16-Apr-27"),
 "MMCFAR0010A": ("Structural Design Basis / Criteria - IFA", "26-Feb-27"),
 "MMCFAR0020A": ("Structural Design Calculation Report - IFR", "15-Apr-27"),
 "MMCFAR0040A": ("Structural Steel MTO - IFR", "15-Apr-27"),
 "MMCFAR0050A": ("Architectural Design Basis / Criteria - IFA", "26-Feb-27"),
 "MMCFAR0060A": ("Architectural FEED Drawings - IFR", "15-Apr-27"),
}

# Annex E Phase 2 milestones (계약 원안, Award 11/8 기준)
EPC = {
 "B1": "Detailed Design Commence 4-Jul-27",
 "B3": "ECI all available 26-Sep-27",
 "B4": "60% Model Review 17-Oct-27",
 "B5": "90% Model Review 21-Nov-27",
 "B6": "First Concrete Drawings 28-Nov-27",
 "B7": "Engineering & Design Complete 28-May-28",
 "C11": "Structural Steel 1st batch 9-Apr-28",
 "C13": "Mech. Equipment last delivery 30-Apr-28",
 "C14": "Elec. Equipment last delivery 30-Jul-28",
 "D7": "Permanent Village LOA (EPC 제시)",
 "E5": "Concrete Works Commencement 2-Jan-28",
 "E8": "Ready for Energization Main S/S (EPC 제시)",
 "E11": "Pre-commissioning Commence (EPC 제시)",
 "E14": "DCS Energized (EPC 제시)",
 "E15": "MC Crushing 12-Nov-28",
 "E21": "MC Whole Plant 7-Jan-29",
 "E22": "First Gold 28-Jan-29",
}

# Core Process (사업관리 프로세스 R4, 90개) 중 사용 항목
CP = {12:"LL VOC 공유회의",13:"VE Workshop",43:"Project Vendor List 작성",44:"LLI·Critical PO Issue",20:"BM Review Meeting",21:"Big Room II(공사)",26:"Big Room III(Risk)",41:"KOM",42:"FEED Verification",
45:"설계 외주계약",46:"지반조사 업체 계약",49:"Site Survey(Project)",55:"P&ID Review",56:"CRM-I",57:"초기 공사도면 Review",58:"Plot Plan Review",
59:"발주전략회의",60:"Pile 공사 착수",61:"30% 3D Model Review",64:"Building 공사 시작",65:"HAZOP/SIL Review",66:"60% 3D Model Review",67:"CRM-II",
68:"철골 PO",69:"90% 3D Model Review",70:"CRM-III",72:"기배철 설치공사 착수",73:"System Handover 준비회의",74:"Power Energizing",75:"Piping Hydro Test",
76:"Pre-Comm 완료",77:"Mechanical Completion",78:"Comm 완료",80:"Performance Test",81:"PAC",84:"Warranty 관리",88:"긴급 점검회의",90:"SIMOP"}

S_INT = {
 "GS": "지반구조설계팀 하자 415건 분석(INTERCON·TC2C·Baltic·NKNH) – EngineeringProcessMap/지반구조설계 문제점 개선_20261204",
 "AMP4": "Ma'aden Ammonia-4 & Urea HCIS 2017 Impact 검토 – MM-GOLD2/[AMP-4] HCIS 2017 관련 주요 Impact 사항.xlsx",
 "SBC": "[MMC] SBC·HCIS 토목검토(MM GOLD 적용성) – MM-GOLD2/[MMC] SBC 토목검토_20261203.xlsx",
 "Q": "MMGP 기존공장 운전원 질문지 – MM-GOLD2/MMCGP_현장운전원_질문지_261119",
 "DLC": "DLC 설계검토 의견 – MM-GOLD2/MMCGP 설계 검토에 대한 DLC 의견 및 향후 방향.docx",
 "VIL": "Permanent Village 역무 분석 – project-files/village/…_2612041414.pptx",
 "RDI": "RDI Pegaz 상세설계 문제점 Summary – RDI/RDI Pegaz 문제점 Summary_상세설계.xlsx",
 "AE": "Annex E 마일스톤 / OEM Lot – MM-GOLD2/Annex E …, MM Cluster GOLD Annex E 마일스톤_261119.html",
 "MMCAL": "MMGP 기존 설계계산서(Crusher·Screen 동적해석, 지지구조 Modification) – MM-Cluster-GOLD-Cal",
 "AB": "사내 앵커볼트 계산 표준·도구 – Anchorbolt/PD-ECV-0030, ACI318 AnchorBolt",
}
S_EXT = {
 "KFUPM": "KFUPM, Durability of RC in Sulfate-Chloride Sabkha Media (Al-Amoudi) – eprints.kfupm.edu.sa/id/eprint/1740",
 "KFUPM2": "KFUPM, Waterproofing of roofs of residential buildings in Saudi Arabia – eprints.kfupm.edu.sa/id/eprint/9710",
 "KSU": "HVAC maintainability risks in Saudi healthcare facilities (Facilities, Emerald) – doi 10.1108/F-09-2022-0121",
 "POX": "911Metallurgist, Types of Pressure Oxidation Autoclave Lining / Barrick Goldstrike POX Linings (onemine.org)",
 "CIL": "Engineering News 2013, Freda Rebecca CIL leach tank rupture",
 "NH3": "CRU Nitrogen+Syngas, Learning from successful plant commissioning (2020); AIChE NH3 Safety Symposium 2024 report",
 "GEN": "업계 일반 EPC 경험(공개 표준: ACI 305/318, ASME B31.3, NFPA, ICMI Cyanide Code, CGA G-4.4 등) – 추론",
}

# rows: (공종, 하자, 원인, MMC 해당성, 출처keys, 구분, 위험도, 단계, CP list, ACT ids, EPC keys, 예방조치)
R = [
# ---------------- 토목
("토목","기존 매설물(UG 배관·Ductbank·OS Pipe) 실제 위치 상이 → Route·기초 변경, 재시공","사업주 As-built UG 도면을 그대로 사용, 착수 전 GPR·Slit Trench 미실시","MMGP 인접 확장 + Tie-in 다수, MMGP Register 35,804건 중 As-built 의존","GS","내부",'상',"FEED→상세설계",[49,57,88],["MMCFOB0210","MMCFPM0120A","MMCFCV0040A"],["B1","B6"],"FEED: As-built UG DB 구축·불일치 목록화 / EPC 착수 즉시 GPR·Slit Trench 후 UG Composite 확정, 지장물 DB 관리"),
("토목","지반조건 상이 → 기초형식·말뚝길이·물량 변경 (시험말뚝 +1.4~2.7m 연장 사례)","지반조사 범위 부족, 현장 지반고 미확인, Pile Cut-off 미결정","Ammonia-III 지지력 자료·기존 MM 자료 외 신규 Area 지반 정보 부족","GS","내부",'상',"FEED→상세설계",[46,20,56,60],["MMCFCV0010A","MMCFOB0040","MMCFOB0120"],["B1","E5"],"FEED: 지지력/말뚝 가정 Risk 등록·BM 할증 / EPC: 상세설계 착수 전 추가 지반조사 발주(CP46), CRM-I에서 시험말뚝 방법 확정"),
("토목","우수배수 설계빈도 기준 충돌(Ma'aden 10·50·100년 vs HCIS 100년) → 침수·Wadi Flash flood","사업주 Criteria(CV-CRT-0001 11.3)와 법정 HCIS SAF-05 상충, 미해결 상태로 설계 진행","SBC·HCIS 검토에서 MM GOLD '적용' 판정, 사업주 기준 충돌 ★ 표기","SBC,AMP4","내부",'상',"FEED",[42],["MMCFPM0020A","MMCFCV0010A","MMCFCV0020A"],["B1"],"Codes Register IFA(12/24) 전 TQ로 적용 빈도 확정, Drainage Plan에 반영"),
("토목","Oily·Storm·Sanitary 계통 혼합, Septic 분리 미흡 → 인허가 지적·재시공","HCIS SAF-03/05 분리 원칙 미반영, Septic 최소화 U/G 설계 부재","AMP-4에서 동일 지적, Village·Plant Septic 다수","AMP4,SBC","내부",'중',"FEED",[42,58],["MMCFPC0440A","MMCFCV0040A"],["B5"],"Sanitary Report(1/29)에서 계통 분리·Septic 통합 배치 확정"),
("토목","Manhole·Sump Vent 높이(+3.7m)·Trap·Cleanout·최소관경 6\" 누락 → 완공검사 지적","HCIS SAF-05 세부기준 미숙지, VP Setting EL 미고려","AMP-4·SBC 검토 항목, MMGP 기존 최소관경 비교 필요","AMP4,SBC","내부",'중',"FEED→90% Model",[69,77],["MMCFCV0050A"],["B5"],"Civil Standard Drawing에 HCIS 상세 반영, 90% Model Review Check List에 Vent·Trap 항목"),
("토목","Tank Dike 인허가 요건 미반영(램프 6m·경사 14%·Stile·3h 내화 Sealant·Water stop·높이 2m·이중다이크) → 완공검사 재시공","위험물·소방 인허가 Checklist 부재, 설계·시공 교차검토 미흡","INTERCON B-1 Dike(계단간격·이중다이크 누락), TC2C 이중벽 Dike, HCIS SAF-08","GS,AMP4","내부",'상',"FEED",[42,58,77],["MMCMCO0070","MMCFPP0020A","MMCFFH0010A"],["B4","E21"],"Plot Plan Freeze(2/26) 전 Dike 배치·램프 공간 확보, 인허가 Checklist로 IFC 전 확인"),
("토목","도로폭·이격(7m+1.5m, 배관 5m, 고위험설비 7.5m, Accessway 6m, 유효고 5.5m) 미준수 → Plot Plan 재배치","HCIS SAF-06을 Plot Plan에 늦게 반영","AMP-4 'Plot Plan 반영 사항'으로 분류, MM에 LPG Bullet 등 고위험설비","AMP4,SBC","내부",'상',"FEED",[58],["MMCFPP0020A","MMCMCO0070"],[],"Plot Plan Review(CP58)에서 HCIS 이격 Check, Freeze 전 확정"),
("토목","Access Way(지게차·보행)·Ladder Cage·첫 Rung 높이 누락 → 사용성 하자","Operator 동선·Paving 경사·시공오차를 설계에서 미검토","TC2C 9건, 운전원 질문지 B-05/T-09(동선·접근성)","GS,Q","내부",'중',"FEED 3D→60% Model",[61,66],["MMCFCV0001C","MMCMCO0110"],["B4"],"30% Model(4/16)·60% Model에서 Access Way 표기 Plot Plan 대조"),
("토목","2D 도면 오류(좌표·EL·관경·Plan-Profile 불일치)","도면 간 수기 대조, Drawing Checker 미활용","Baltic 115건(최다), NKNH 2건","GS","내부",'상',"상세설계(IFC)",[57],[],["B6"],"IFC 출도 전 Drawing Checker 0건, Plan·Profile·Coordinate 대사 근거 첨부(★IFC)"),
("토목","Coordination·VP 미반영(Pedestal·Anchor 위치, Skid 하부 배수, Sump Nozzle 상이)","타 부서·Vendor 변경 Data가 IFC 이후 전달","TC2C 4건, Baltic 81건 / MMC는 OEM Lot 1·2·3 분할 접수","GS,AE","내부",'상',"FEED→상세설계",[59,69,72],["MMCMCO0022","MMCMCO0060","MMCMCO0072"],["B3","B5"],"OEM Lot 미접수분 HOLD 표기, Final VP·Support Load 접수 후 IFC(ECI 9/26 이후)"),
("토목","BM 물량 누락·할증 미반영·도면-물량표 불일치","Local 산출기준 미인지, 도면 변경 시 BM Table 미갱신, Spec 누락","NKNH 할증 7건, TC2C Funnel 127→462EA, Baltic 64건","GS","내부",'상',"FEED(견적)",[20,26],["MMCFOB0040","MMCFOB0070","MMCFOB0120","MMCMCO0074"],[],"1st BM(2/12)·2nd(3/11)·Final(4/30) 각 회차 BM Review Check List, 할증계수 명시"),
("토목","ITB·FEED Spec 요구사항 누락(타 부서 Spec 미공유)","FEED Verification에서 유관부서 Spec 확인 누락","TC2C 5건, MM Gold Criteria 비교 검토 진행 중","GS","내부",'중',"FEED",[42],["MMCFPM0020A"],["B1"],"Codes·Spec Register(IFA 12/24)에 공종별 Spec 교차 확인 항목, 모호조항 TQ"),
("토목","시공성 미검토(장비 진입, 거푸집·Sheet Pile 이격, 공법 Sequence 미확정) → 물량 증가","시공팀 협의 없이 설계 확정, Rigging Plan 미확정","NKNH 4건, TC2C Module→Stick +401m³, INTERCON 5건","GS","내부",'중',"FEED→CRM",[21,56,67,70],["MMCFPM0540A","MMCFPM0530A"],["B4","B5"],"Constructability Report(4/16)에 최소 이격·장비 동선, 미확정 구간 HOLD"),
("토목","콘크리트 황산염·염화물 열화(철근부식·박리)","사브카·염분 토양, 낮은 피복, 부적합 시멘트","사우디 내륙 사막 – 토양 화학시험 결과에 따라 노출등급 결정 필요","KFUPM","산업",'상',"FEED",[42,46],["MMCFCV0010A"],["E5"],"Civil Design Basis에 노출등급·SRC/Blended Cement·피복·w/c 명시, 지반조사에 토양·지하수 화학시험 포함"),
("토목","고온 타설 균열(소성수축·온도균열)·Joint 균열","하절기 50℃ 내외 타설, 양생·줄눈 Cutting 시기 관리 부재","INTERCON Dike Joint 균열(내부) + 사우디 하절기","GS,GEN","혼합",'중',"FEED(Spec)→시공",[60,64],["MMCFPM0310A","MMCFPM0210A"],["E5"],"ITSP·PQP에 Hot-weather concreting(ACI 305) 조건, 착공 전 Trial Mix·Mock-up"),
("토목","Grade Slab·Heavy duty slab 균열·부등침하","다짐 불량, 붕괴성(Collapsible) 사질토, 하중 과소평가","MMGP 1000 Heavy Duty Grade Slab 계산서 존재(재사용 시 하중조건 재확인)","MMCAL,GEN","혼합",'중',"FEED",[42],["MMCFCV0030A","MMCFCV0010A"],["E5"],"Grading Plan에 다짐 기준·Proof roll, 장비 하중 재검토"),
("토목","인허가 요건(Civil Defense·HCIS·Balady) 미반영 → 완공검사 지적","인허가 도서 별도 검토체계 부재","INTERCON 4건, TC2C 7건 / MM은 HCIS·SBC 동시 적용","GS,SBC","내부",'상',"FEED→MC",[42,77],["MMCFPC0310A","MMCFPM0020A"],["E21"],"Design HSE Plan(12/24)에 인허가 Matrix, IFC 전 QC 검토"),
# ---------------- 구조
("구조","진동기기(Crusher·Mill·Screen) 지지구조 공진·피로균열","OEM 동하중 미확정 상태 설계, 동적해석 누락","MMGP에서 Crusher 지지구조 Modification·Screen Bldg 동적해석 이력","MMCAL,AE","내부",'상',"FEED→상세설계",[59,69],["MMCFAR0010A","MMCFAR0020A","MMCMCO0060"],["B3"],"Structural Basis에 동적해석 기준(주파수비) 명시, OEM Lot2(2/22) 동하중 접수 확인"),
("구조","앵커볼트 설계·시공 오류(연단거리, 매입장, 위치오차, 진동 풀림)","Vendor 하중 변경, 템플릿 미사용, ACI 318 Ch.17 검토 누락","사내 앵커 계산 표준(PD-ECV-0030)·도구 보유, 대형 회전기기 다수","AB,GS","내부",'상',"상세설계→기계설치",[69,72],["MMCFAR0010A"],["B3","B6"],"ECI(9/26) 후 앵커 계산 일괄 재검증, 설치 전 Template·Survey Check"),
("구조","철골 도장·아연도 조기 부식(POX 산성 분위기, 분진, 고온)","Painting System이 환경 등급(C4/C5) 미반영","POX·Acid 취급 Area 존재","GEN","산업",'중',"FEED",[42],["MMCFPP0050A","MMCFPM0660A"],["C11"],"Painting Spec(2/15)에 Area별 부식등급, MSD와 연계"),
("구조","철골 물량 증가·접합상세 누락 → 제작 지연","FEED MTO 과소, 도면-SPE 불일치","Baltic 물량 불일치, Annex E 철골 1st batch 2028-04","GS","내부",'중',"FEED→철골 PO",[20,68],["MMCFAR0040A","MMCFOB0120"],["C11"],"Steel MTO에 Connection 할증, 철골 PO 전 물량 확정"),
("구조","Conveyor Gallery·Transfer Tower 처짐·진동, 분진 누적하중 미반영","Material handling 하중조건 미정의","Crushing·Conveyor 다수(3110·3120 계산서)","MMCAL,GEN","혼합",'중',"FEED",[42],["MMCFRO0010A","MMCFAR0010A"],["B3"],"Material Handling Basis(4/15)에 분진·Build-up 하중 정의"),
("구조","Overbridge·Pipe rack 하부 유효고 5.5m 미확보","HCIS SAF-06 수직 Clearance 늦게 반영","AMP-4 건축 Comment로 기 지적","AMP4","내부",'중',"FEED",[58],["MMCMCO0070"],[],"Plot Plan Freeze 전 횡단 구조물 EL 확인"),
# ---------------- 건축
("건축","지붕 방수 누수(열팽창·시공불량)","고온 열화, 디테일·시공품질 불량","사우디 주택 지붕 36% 주요 하자 조사, MMGP 질문지 B-07(누수)","KFUPM2,Q","혼합",'상',"FEED(Spec)→Building 시공",[64],["MMCFAR0050A","MMCFOP1010"],["D7"],"Arch Basis·MR(1/29)에 방수 시스템·보증기간, Building 착공(CP64) 전 Mock-up"),
("건축","모래·분진 유입(문·창호·HVAC 흡입구)","사막 분진 대응 기밀·Sand trap 미적용","MMGP 질문지 B-07(모래 유입)·A-09/O-15(필터 막힘)","Q,GEN","혼합",'중',"FEED",[42],["MMCFAR0050A","MMCFFH0050A"],[],"Arch·HVAC Basis에 Sand trap louver, 전실(Air lock) 기준"),
("건축","Village 마감·설비 BM 누락(DL BM Code 부재로 Others 1식)","Plant 기준 BM Code, 건물 마감·설비 Code 없음","Village 38동, 153개 Code 중 25개 Others","VIL","내부",'상',"FEED(견적)",[20],["MMCFOC0020","MMCFOB0120"],["D7"],"ARCH BM Take-up(2/5) 전 건축 BM Code 보완, 주택사업본부 협업"),
("건축","Village Utility Interface(FW·음용수·오수·13.8kV) Battery Limit 누락·중복","Village와 Plant 계통 연결, 책임 주체 불명확","Village 역무 분석 Interface·Risk 항목","VIL","내부",'상',"FEED",[42,58],["MMCFPM0120A","MMCFPP0100A","MMCFEL0130A"],["D7"],"Tie-in Schedule(2/26)에 Village BL 명기, R&R 확정"),
("건축","SBC 2018→2024 개정 요구(에너지·화재) 미반영 → 허가 지연","적용 Code 버전 불명확","SBC 2018/2024 비교 검토 진행 중","SBC","내부",'중',"FEED",[42],["MMCFPM0020A"],["B1"],"Codes Register(12/24)에 SBC 버전 확정"),
("건축","전기실·Control Room 누수·결로, Cable Trench 침수","지붕·바닥 Detail, 배수 미흡","업계 일반","GEN","산업",'중',"상세설계",[69],["MMCFAR0060A"],["B5"],"90% Model에서 Trench 배수·방수 Detail 확인"),
("건축","피난·내화(Escape route, 보행거리) 미준수","SBC 801·HCIS 요구 늦게 반영","업계 일반 + HCIS","GEN,AMP4","혼합",'중',"FEED",[58],["MMCFPP0090A","MMCFFH0010A"],["B4"],"Escape Route Plan(4/15)과 Arch 도면 교차검토"),
# ---------------- 배관
("배관","U/G Fire water·배수 비금속관 FM 인증·금속 Transition·Thrust Block 누락","HCIS SAF-04 세부요건 미반영","AMP-4 지적, MM GOLD 적용 판정","AMP4,SBC","내부",'상',"FEED",[42,75],["MMCFPP0030A","MMCFFH0020A"],["E11"],"Piping Material·FP Spec에 FM 인증·Joint Type 명시"),
("배관","Slurry 배관 마모(엘보·펌프 토출부)·라이닝 선정 오류","유속·입도 미반영, 재질 과소","Gold Ore 처리(Grinding·Flotation·CIL) 전 구간","GEN","산업",'상',"FEED",[42],["MMCFPM0660A","MMCFPP0030A","MMCFPP0060A"],["B3"],"MSD(3/15)에 Slurry Wear Class, 마모부 교체 Spool 설계"),
("배관","산소 배관 청정도·재질 부적합 → 산소 화재","Oxygen compatibility(유속·재질), 탈지 관리 부재","POX용 ASU 산소 계통, 질문지 O-12(산소 안전사고 여부)","Q,GEN","혼합",'상',"FEED→Pre-comm",[42,76],["MMCFPM0660A","MMCFPP0030A"],["E11"],"MSD·Piping Spec에 CGA G-4.4 유속·재질, Pre-comm 탈지 검사 ITP"),
("배관","POX(Autoclave) 고온 산성 배관·Flash 계통 부식·마모","Ti·Lined 재질 Interface, OEM-EPC 경계","POX Equipment Package(OEM) + EPC 연결배관","AE,GEN","혼합",'상',"FEED",[59],["MMCFPM0660A","MMCMCO0072"],["B3"],"OEM Lot3(3/15) 접수 시 재질 경계·Spec Break 확정"),
("배관","Scaling(석고·탄산칼슘)·Strainer 막힘","수질·온도 조건, Flushing 연결부 부재","질문지 W-12·W-18(Scaling·열교환기 막힘)","Q","내부",'중',"FEED",[55],["MMCFPP0060A","MMCFPC0130A"],["B4"],"P&ID Review에서 Flushing·Bypass·Cleanout 반영"),
("배관","기존 MMGP Tie-in 조건(위치·압력·재질) 불일치 → Shutdown 작업 실패","Tie-in 실사 부족","Adequacy Check(Tie-in Verification) 활동 존재, 질문지 F-14","Q","내부",'상',"FEED→시공(SIMOP)",[49,90],["MMCFPM0120A","MMCFPP0100A"],["E11"],"Tie-in Schedule(2/26) 전 현장 Walkdown, SIMOP 계획"),
("배관","Cyanide 배관 누설·2차 격납 미흡","ICMI Code 요건 미반영","CIL·Cyanide 저장(질문지 T-16·T-20)","Q,GEN","혼합",'상',"FEED",[55,65],["MMCFPC0130A","MMCFPM0660A"],["B4"],"P&ID에 이중관·Bund·누설감지, HAZOP에서 확인"),
("배관","열팽창(고온 외기+일사) 지지 파손·보온 손상","설계온도에 일사 미반영","질문지 W-01(고온 외기 배관 기준)","Q,GEN","혼합",'중',"FEED",[42],["MMCFPP0070A","MMCFPP0040A"],["B4"],"Piping Calc·Insulation Spec에 Solar Gain 설계온도"),
# ---------------- 기계
("기계","하절기 고온으로 Compressor·ASU·발전기 출력저하·Trip","설계 외기온도 과소","질문지 A-10·O-05·E-05, DLC 의견","Q,DLC","내부",'상',"FEED(BEDD·MR)",[42],["MMCFPC0020A","MMCFPC0170A","MMCFOB0220"],[],"BEDD(12/24)에 최고 외기·Derating 기준, MR(1/29) 반영"),
("기계","흡입 Filter 분진 막힘(Compressor·ASU·Gen)","사막 분진 대응 Filter 미적용","질문지 A-09·O-15","Q","내부",'중',"FEED(MR)",[42],["MMCFPC0170A","MMCFOB0220"],[],"Datasheet에 Pulse-jet/2단 Filter 요구"),
("기계","펌프 Seal·Bearing 고장, Cavitation","NPSH 여유·Seal Plan 부적정, Slurry","질문지 W-11·W-29","Q","내부",'중',"FEED(TBE)",[59],["MMCFST0010A","MMCFOP1160","MMCFRO0030A"],["C13"],"TBE(3/24)에서 Seal Plan·NPSH 마진 확인, Spare List"),
("기계","Autoclave Brick Lining 손상·Agitator 마모","열충격, Heat-up 절차 미준수, Brick 품질","POX Package(OEM 공급, EPC 설치·시운전)","POX,AE","산업",'상',"FEED→Comm",[73,76,78],["MMCFPM0650A","MMCMCO0072"],["E11"],"Pre-comm/Comm Plan(3/31)에 Lining Curing·Heat-up 절차, OEM 책임경계"),
("기계","CIL/Leach Tank 파손·누설(용접·바닥부식·기초침하)","Tank 용접 검사 부족, 기초 부등침하","Freda Rebecca 2013 CIL Tank 붕괴 사례, MMC CIL Package","CIL,GEN","산업",'상',"FEED→Hydro test",[60,75],["MMCFAR0010A","MMCFPM0310A"],["E11"],"Tank 기초 침하 기준·Settlement Monitoring, 수압시험 ITP"),
("기계","Mill·Crusher 기초 Grout 불량·정렬 불량","Grout 고온 시공, 양생 부족","대형 Mill(SAG·Ball) 2027-09 납품","GEN,AB","혼합",'중',"기계설치",[72],["MMCFPM0340A"],["C13"],"Vendor ITP에 Grout·Alignment Hold Point"),
("기계","Lube oil Flushing 지연·청정도 미달","Flushing 계획·장비 부족","암모니아 시운전 사례(Lube oil 세정 약 9개월)","NH3","산업",'중',"FEED(Plan)→Pre-comm",[76],["MMCFPM0650A"],["E11"],"Comm Plan에 Flushing 기간·장비 확보"),
("기계","Long lead 기자재 지연 → 공정 압박·품질 저하","LLI 정의·발주 지연","Annex E OEM Package 2027 납품 일정 고정(Metso 조정 불가)","AE,GEN","혼합",'상',"FEED",[44,59],["MMCFST0020A","MMCFPM0630A"],["C13"],"LLI List(4/15) 확정, Procurement Strategy"),
("기계","Vendor 품질(Shop inspection 누락) → 현장 수정","검사등급·ITP 미정의, 협력사 구매역량 부족","RDI Pegaz: 구매역량 부족→추가 구매·설계변경","RDI,GEN","혼합",'중',"FEED",[43],["MMCFPM0320A","MMCFPM0340A"],["C13"],"Inspection Level·Vendor ITP(12/24) 확정"),
# ---------------- 전기
("전기","대형 Motor 기동 전압강하·발전기 Trip","기동방식·발전기 용량 검토 부족","질문지 E-10, DLC 의견(대형 Motor 기동 이력 확인)","Q,DLC","내부",'상',"FEED",[42],["MMCFEL0010A","MMCFEL0040A","MMCFEL0060A"],["E8"],"Load List·Sizing Calc에 Motor Starting Study"),
("전기","Harmonic(VFD 다수) 과열·오동작","보상설비 미검토","질문지 E-11","Q","내부",'중',"FEED",[42],["MMCFEL0010A","MMCFEL0090A"],["E8"],"SLD에 Harmonic Filter 반영"),
("전기","Substation·MCC Room HVAC 고장 → 과열 Trip","HVAC 이중화 부재","질문지 E-14","Q","내부",'상',"FEED",[42],["MMCFFH0050A","MMCFFH0070A"],["E8"],"HVAC Basis에 N+1 이중화"),
("전기","Cable 과열(고온 토양 열저항 Derating 미반영)","Derating 과소","업계 일반","GEN","산업",'중',"FEED",[42],["MMCFEL0070A"],["B3"],"Cable Sizing(3/15)에 토양 열저항·외기 Derating"),
("전기","접지저항 미달(건조 사막토)","대지저항률 미측정","업계 일반","GEN","산업",'중',"FEED→상세설계",[46],["MMCFEL0080A"],["B1"],"지반조사에 대지저항률 측정 포함"),
("전기","위험지역 구분 오류 → 방폭기기 재구매","HAC 늦은 확정","연료 Tank·LPG 등","GEN","산업",'중',"FEED",[65],["MMCFEL0110A"],["C14"],"HAC(4/15)를 HAZOP과 동기화"),
("전기","Village 조명·소전력 설계 Interface 누락(건축 Consultant 설계)","설계 주체 분리","Village LAD-1020 표제란 분석","VIL","내부",'중',"FEED",[42],["MMCFEL0130A"],["D7"],"Village 전기 R&R 확정"),
("전기","Emergency DG·UPS·Load Shedding 미작동","시험 부족, 우선순위 미정의","질문지 E-15·E-21","Q","내부",'중',"FEED→Energizing",[74,78],["MMCFEL0010A"],["E8"],"Elec Basis에 Load Shedding 정의, Energizing 전 시험"),
# ---------------- 계장
("계장","F&G 오경보(분진·고온)","감지기 선정·위치 부적정","질문지 F-08","Q","내부",'중',"FEED",[65],["MMCFFH0010A","MMCFIN0040A"],["E14"],"F&G Basis에 분진환경 감지기 선정"),
("계장","Level 계측 신뢰성(Slurry·Overfill)","계기 Type 부적정","질문지 T-08","Q","내부",'중',"FEED",[55],["MMCFIN0060A"],["E14"],"Instrument Spec에 Slurry용 Type 지정"),
("계장","직사광·고온 계기·Analyzer 고장","Sunshade·Shelter 누락","업계 일반","GEN","산업",'중',"FEED",[42],["MMCFIN0010A"],["B5"],"Instrument Criteria에 Sunshade·최고온도"),
("계장","OEM PLC ↔ DCS 통신 Interface 불일치","OEM Package 다수, 프로토콜 미통일","Annex E OEM Package 10개","AE,GEN","혼합",'상',"FEED",[59],["MMCFIN0080A"],["E14"],"Control Architecture(2/26)에 프로토콜 표준화, OEM MR 반영"),
("계장","SIS/SIL 요구 미반영 → 상세설계 변경","HAZOP·SIL 지연","FEED HAZOP 4/16","GEN","산업",'중',"FEED",[65],["MMCFPC0320A","MMCFPC0330A"],["B4"],"HAZOP/SIL Action 추적 Close-out"),
("계장","Instrument Air 압력강하 → 공정 영향","Receiver 용량 부족","질문지 A-11","Q","내부",'중',"FEED",[42],["MMCFIN0120A","MMCFPC0150A"],[],"Air Consumption Calc에 Receiver 용량"),
# ---------------- 소방·HVAC·설비
("소방","Hydrant·Monitor 사각지대, 접근 불가","3D·배치 검토 부족","질문지 F-05·F-17","Q","내부",'중',"FEED 3D",[61,66],["MMCFFH0040A","MMCFCV0001C"],["B4"],"FP 도면(3/31)과 3D Review 연계"),
("소방","Diesel Fire Pump 고온 기동 실패","냉각·연료 관리 미흡","질문지 F-04","Q","내부",'중',"FEED",[42],["MMCFFH0020A"],[],"FP Spec에 고온 Rating"),
("소방","Fire Main 부식·누설","재질 선정(Lined CS vs PE) 부적정","질문지 F-07","Q","내부",'중',"FEED",[42],["MMCFFH0020A","MMCFPP0030A"],["E11"],"재질 확정·CP 보호"),
("HVAC","냉방 용량 부족(설계외기 과소, Chiller 결함)","Chiller 설계결함, 외기 50℃ 미반영","질문지 B-03, 사우디 Chiller 설계결함 최다 연구","Q,KSU","혼합",'상',"FEED",[42],["MMCFFH0050A","MMCFFH0070A"],[],"HVAC Basis(2/26)에 설계외기·여유율"),
("설비","음용수·소방수 Tank 수질(Algae·침전)","Tank 형식·순환 미흡","질문지 T-06","Q","내부",'하',"FEED",[42],["MMCFFH0090A","MMCFPC0440A"],[],"Plumbing에 차광·순환"),
# ---------------- 공통
("공통","OEM 정보 지연·변경 → 기초·배치 재설계","OEM Lot 분할, Cut-off 1월 중순","Annex E OEM Lot1 12/21·Lot2 2/22·Lot3 3/15","AE","내부",'상',"FEED",[59],["MMCMCO0022","MMCMCO0060","MMCMCO0072"],["B3"],"미접수 시 대체자료(MD-231·MD-216) 적용 + Risk 등록"),
("공통","Utility 용량 과대·과소(기존공장 공용 미반영)","실제 운전자료 미확인","DLC 의견 5대 항목","DLC,Q","내부",'중',"FEED",[42,13],["MMCFPC0030A","MMCFPC0150A","MMCFPM0150A"],[],"Utility Basis(12/24)·VE Study 반영"),
("공통","HAZOP Action 후속 미반영","Close-out 추적 부재","업계 일반","GEN","산업",'중',"FEED→상세설계",[65],["MMCMCO0080"],["B4"],"Action Register로 60% Model 전 Close"),
("공통","MC·Turnover 기준 불명확 → Punch 누적","System 경계·Punch 기준 미정","INTERCON 완공검사 Comment","GS,GEN","혼합",'중',"FEED→MC",[73,77],["MMCFPM0160A"],["E15","E21"],"MC Procedure(3/31) 확정"),
("공통","설계 협력사·RDI 품질(QA/QC 부재) → 반복 오류","인력 부족, QA/QC 체계 부재","RDI Pegaz 문제점, MMC 설계협력사 계약 체크리스트 작성 중","RDI","내부",'상',"FEED→상세설계",[45],["MMCFPM0210A"],["B1"],"상세설계 외주계약(7/4 전)에 QC·인력 조건"),
("공통","Performance Test 보증치 미달","시험조건 불명확","업계 일반","GEN","산업",'중',"FEED",[80],["MMCFPC0200A"],["E22"],"PT Procedure(3/15)에 조건 명확화"),
("공통","운송 중 손상·Heavy haul 경로 제약","경로 조사 부족","업계 일반","GEN","산업",'중',"FEED",[59],["MMCFPM0560A","MMCFPM0620A"],["C13"],"Heavy Haul Study(4/15)"),
]

wb = openpyxl.Workbook()
thin = Side(style="thin", color="BBBBBB")
B = Border(left=thin, right=thin, top=thin, bottom=thin)
HF = PatternFill("solid", fgColor="1F3864"); HFont = Font(color="FFFFFF", bold=True)
fills = {'상': "F8CBAD", '중': "FFE699", '하': "E2EFDA"}
gfill = {"내부": "DDEBF7", "산업": "F2F2F2", "혼합": "EDE7F6"}

def hdr(ws, cols, widths):
    ws.append(cols)
    for i, w in enumerate(widths, 1):
        c = ws.cell(1, i); c.fill = HF; c.font = HFont; c.alignment = Alignment(wrap_text=True, vertical="center"); c.border = B
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

def src_txt(keys):
    out = []
    for k in keys.split(","):
        k = k.strip()
        out.append(S_INT.get(k) or S_EXT.get(k))
    return "\n".join(out)

ID2STEP = {}
for k_, ids_ in {8:"MMCFOB0210 MMCFPM0120A", 2:"MMCFPM0020A MMCFPC0020A MMCFPC0030A MMCFPC0310A", 5:"MMCMCO0022", 16:"MMCMCO0060", 22:"MMCMCO0072",
    11:"MMCFCV0010A", 13:"MMCFOB0040", 20:"MMCFOB0070", 27:"MMCFOB0120", 23:"MMCMCO0074", 14:"MMCFPC0440A MMCFCV0040A MMCFPC0150A", 15:"MMCFCV0030A",
    17:"MMCMCO0070 MMCFPP0020A MMCFPP0100A MMCFPC0130A MMCFEL0130A", 19:"MMCFAR0010A MMCFAR0020A MMCFAR0050A MMCFAR0060A MMCFAR0040A",
    21:"MMCFPM0660A MMCFPP0050A MMCFFH0020A MMCFPP0040A", 24:"MMCFPM0560A MMCFPM0620A MMCFCV0020A", 25:"MMCFCV0050A MMCFCV0060A",
    26:"MMCFCV0001C MMCMCO0110 MMCFPP0060A MMCMCO0080 MMCFPC0320A MMCFPC0330A", 28:"MMCFPM0540A MMCFPM0530A MMCFPM0160A MMCFPM0650A MMCFPC0200A",
    6:"MMCFPM0150A", 7:"MMCFPM0310A MMCFPM0210A MMCFPM0340A MMCFPM0320A"}.items():
    for x_ in ids_.split(): ID2STEP[x_] = k_
SDATE = [dt.datetime.fromisoformat(x[3]) for x in SF]
def step_of(acts):
    for a in acts:
        if a in ID2STEP: return ID2STEP[a]
    if not acts: return 28
    due = min(D(ACT[a][1]) for a in acts)
    cands = [k for k in range(1, 30) if SDATE[k-1] >= due]
    return min(cands, key=lambda k: SDATE[k-1]) if cands else 29
def slab(k): return f"{k:02d} {SF[k-1][0]} ({SF[k-1][2]})"
CP[61] = "3D Model Review (MR0)"
def fix_act(t):
    t = re.sub(r"\s*/\s*EPC[^/]*", "", t)
    return t.replace("60% Model", "MR0").replace("90% Model", "MR0").replace("30% Model", "MR0")

# Sheet 1 register
ws = wb.active; ws.title = "하자 Register"
cols = ["No","공종","예상 하자","원인·메커니즘","MMC GOLD 해당 근거","참조 출처","근거 구분","위험도","예방 단계","예방 Activity (Core Process)","FEED L3 Activity (ID: 명칭)","FEED 예방 기한","GOLD FEED 점검 단계 (Review Meeting·Activity)","예방 조치 (FEED)"]
hdr(ws, cols, [5,7,40,34,34,44,8,7,14,26,48,12,30,44])
rows_out = []
for i, r in enumerate(R, 1):
    g, d, c, m, s, kind, lv, st, cps, acts, epcs, act = r
    no = f"{g[:2]}-{i:02d}"
    cpt = "\n".join(f"{n:02d} {CP.get(n,'')}" for n in cps)
    at = "\n".join(f"{a}: {ACT[a][0]} ({ACT[a][1]})" for a in acts)
    cps = [61 if n in (66, 69) else n for n in cps]; cps = list(dict.fromkeys(cps))
    cpt = "\n".join(f"{n:02d} {CP.get(n,'')}" for n in cps)
    k = step_of(acts)
    due = SDATE[k-1]
    st = "FEED"
    et = slab(k)
    row = [i, g, d, c, m, src_txt(s), kind, lv, st, cpt, at, due, et, fix_act(act)]
    ws.append(row); rows_out.append((row, acts, k))
    rr = ws.max_row
    for j in range(1, len(cols)+1):
        cc = ws.cell(rr, j); cc.alignment = Alignment(wrap_text=True, vertical="top"); cc.border = B
    ws.cell(rr, 8).fill = PatternFill("solid", fgColor=fills[lv])
    ws.cell(rr, 7).fill = PatternFill("solid", fgColor=gfill[kind])
    if due: ws.cell(rr, 12).number_format = "yyyy-mm-dd"
ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{ws.max_row}"

# Sheet 2: schedule checklist (by FEED activity date)
ws2 = wb.create_sheet("FEED 일정별 점검표")
hdr(ws2, ["기한","FEED L3 Activity ID","Activity 명칭","점검할 하자 No","공종","예상 하자(요약)","위험도"], [12,14,46,8,7,60,7])
lines = []
for row, acts, kstep in rows_out:
    for a in acts:
        lines.append((D(ACT[a][1]), a, ACT[a][0], row[0], row[1], row[2], row[7]))
lines.sort(key=lambda x: (x[0], x[1], x[3]))
for l in lines:
    ws2.append(list(l)); rr = ws2.max_row
    ws2.cell(rr,1).number_format = "yyyy-mm-dd"
    for j in range(1,8): ws2.cell(rr,j).alignment = Alignment(wrap_text=True, vertical="top"); ws2.cell(rr,j).border = B
    ws2.cell(rr,7).fill = PatternFill("solid", fgColor=fills[l[6]])
ws2.auto_filter.ref = f"A1:G{ws2.max_row}"

# Sheet 3: Core process view
ws3 = wb.create_sheet("Core Process별 점검표")
hdr(ws3, ["Core Process No","Activity","하자 건수","상 위험","점검할 하자 No"], [10,30,9,8,60])
cpmap = {}
for row, acts, kstep in rows_out:
    for n in R[row[0]-1][8]:
        cpmap.setdefault(n, []).append(row)
for n in sorted(cpmap):
    rs = cpmap[n]
    ws3.append([n, CP.get(n,""), len(rs), sum(1 for x in rs if x[7]=='상'), ", ".join(str(x[0]) for x in rs)])
    for j in range(1,6): ws3.cell(ws3.max_row,j).alignment = Alignment(wrap_text=True, vertical="top"); ws3.cell(ws3.max_row,j).border = B

# Sheet 4: GOLD FEED step view
ws4 = wb.create_sheet("GOLD FEED 단계별 점검표")
hdr(ws4, ["단계","Review Meeting / Activity","시점","하자 건수","상 위험","점검할 하자 No","참조 하자·L&L (PPT)"], [6,30,11,9,8,40,40])
smap = collections.defaultdict(list)
for row, acts, kstep in rows_out: smap[kstep].append(row)
pmap = collections.defaultdict(list)
for it in ITEMS0: pmap[OVR_F.get(it[0], OLD2F[it[9]])].append(it[0])
for k in range(1, 30):
    rs = smap.get(k, [])
    ws4.append([k, SF[k-1][0], SF[k-1][2], len(rs), sum(1 for x in rs if x[7]=='상'), ", ".join(str(x[0]) for x in rs), ", ".join(sorted(pmap.get(k, [])))])
    for jj in range(1,8): ws4.cell(ws4.max_row,jj).alignment = Alignment(wrap_text=True, vertical="top"); ws4.cell(ws4.max_row,jj).border = B
ws4.append([]); ws4.append(["주의","GOLD는 FEED 단독 수행 (26.11.27~27.05.31). EPC·Annex E 단계와 60/90% Model Review는 대상 아님 (MR0 4/16 1회). 시점은 FEED L3 Draft(26.12.03)·OBE Plan R1(26.12.04) 기준."])

# Sheet 4b: 참조 하자·L&L 59건
ws7 = wb.create_sheet("참조 하자·L&L 59건")
hdr(ws7, ["No","구분","출처 그룹","출처 PJT (DB No.)","제목","현상","원인","조치·재발방지","GOLD FEED 점검 단계","업데이트 Check List"], [6,6,9,26,28,40,32,40,30,22])
for it in sorted(ITEMS0, key=lambda x: (OVR_F.get(x[0], OLD2F[x[9]]), x[0])):
    k = OVR_F.get(it[0], OLD2F[it[9]])
    ws7.append([it[0], it[1], it[2], f"{it[4]} ({it[3]})", it[5], it[6], it[7], it[8], slab(k), it[10]])
    for jj in range(1,11): ws7.cell(ws7.max_row,jj).alignment = Alignment(wrap_text=True, vertical="top"); ws7.cell(ws7.max_row,jj).border = B
ws7.auto_filter.ref = f"A1:J{ws7.max_row}"

# Sheet 5: summary
ws5 = wb.create_sheet("요약", 0)
ws5.column_dimensions["A"].width = 28; ws5.column_dimensions["B"].width = 100
from collections import Counter
cnt_g = Counter(r[0] for r in R); cnt_k = Counter(r[5] for r in R); cnt_l = Counter(r[6] for r in R)
info = [
 ("문서","MMC GOLD 예상 하자 및 예방 시점 조사 (R1, 2026-12-04, 지반구조설계팀) – FEED 실제 일정·Review Meeting 기준"),
 ("기준 Activity","① GOLD FEED Review Meeting·Activity 29개 (설계관리 타임라인 R5와 동일) ② FEED Level 3 Schedule(2026-12-03 draft·OBE R1 12-04) ③ 사업관리 Core Process 90개(260708 R4) – EPC/Annex E 제외"),
 ("참조 경험","사내: 지반구조설계팀 4개 PJT 하자 415건(INTERCON·TC2C·Baltic·NKNH), Ma'aden Ammonia-4 HCIS 검토(사우디·암모니아), MMGP 운전원 질문지·DLC 의견(기존 공장), RDI Pegaz 상세설계 문제점, Village 역무 분석 / 외부: KFUPM 사브카·지붕방수 연구, POX Lining·CIL Tank 사례, 암모니아 시운전 사례"),
 ("총 하자 항목", f"{len(R)}건  (위험도 상 {cnt_l['상']} · 중 {cnt_l['중']} · 하 {cnt_l['하']})"),
 ("근거 구분", f"내부 자료 {cnt_k['내부']} · 내부+산업 혼합 {cnt_k['혼합']} · 산업 일반 추론 {cnt_k['산업']}"),
 ("공종별", " · ".join(f"{k} {v}" for k, v in cnt_g.items())),
 ("핵심 메시지 1","사내 하자 415건 중 78%(324건)는 현장에서 인지되지만 원인은 설계 단계(30% Model·BM 검토 누락, 현장조건 미확인, IFC 도면 오류)에 있음 → 예방은 FEED·상세설계 Activity에 걸어야 함"),
 ("핵심 메시지 2","FEED 중 가장 많은 하자를 걸러야 하는 시점: Codes/BEDD/Utility Basis IFA(12/24), OEM Lot1(12/21)·MR Issue(1/29), Civil Design Basis(1/29), 1st BM(2/12), Plot Plan Freeze(2/26)·Structural/Arch/FP/HVAC Basis(2/26), Tie-in·Adequacy Check(2/26~3/3), MSD(3/15), 3D Model Review·HAZOP(4/16), Final BM(4/30)"),
 ("핵심 메시지 3","Review Meeting 기준 차단 포인트: 02 Code·Criteria 분석(12/24), 08 제공데이터 검증(1/15), 11 Criteria IFA(1/29), 14 U/G 설계 협의(2/15), 17 Plot Plan Freeze(2/26), 19 구조자문(3월), 21 Special Protection 검토(3/15), 26 3D Model Review MR0(4/16), 28 EPC Rollover(5/17) – EPC 이후 점검 사항은 Rollover Hold List로 전달"),
 ("한계","내부 하자 DB는 토목(지반구조설계팀) 중심. 배관·기계·전기·계장은 MMGP 운전원 질문지(답변 미기입) 및 산업 일반 추론 비중이 큼 → 사우디·암모니아 프로젝트의 타 공종 하자 List 확보 시 보완 필요"),
 ("시트 안내","하자 Register(전체) / FEED 일정별 점검표 / Core Process별 점검표 / GOLD FEED 단계별 점검표 / 참조 하자·L&L 59건 / 출처"),
]
for k, v in info:
    ws5.append([k, v]); ws5.cell(ws5.max_row,1).font = Font(bold=True)
    ws5.cell(ws5.max_row,2).alignment = Alignment(wrap_text=True, vertical="top")

ws6 = wb.create_sheet("출처")
hdr(ws6, ["Key","구분","출처"], [8,8,120])
for k, v in S_INT.items(): ws6.append([k, "내부", v])
for k, v in S_EXT.items(): ws6.append([k, "외부/일반", v])

out = sys.argv[1]
wb.save(out)
print("saved", out, len(R))
