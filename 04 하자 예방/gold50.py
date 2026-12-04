# -*- coding: utf-8 -*-
# rev.50 29 steps -> GOLD: (subtitle, GOLD date, IFA, IFC, GOLD 연계 Activity)
G50 = [
 ("BEDD·Codes IFA 12/24", "26.11~12", "-", "-", "MMCFPM0020A (12/24)"),
 ("FEED KOM 12/11|EPC 외주 27.07", "26.12 / 27.07", "-", "-", "MMCMCO0020 (12/11)\nAnnex E B1 (7/4)"),
 ("제공자료 검증→EPC 조사", "26.12~27.09", "-", "-", "MMCFOB0210 (~1/15)\nEPC L3 (7~9월)"),
 ("Risk·VE WS 연계|시공성 검토", "27.01", "-", "-", "MMCFPM0140A (12/24)\nMMCFPM0100A (~4/15)"),
 ("Criteria IFA 1/29|Std Dwg 4/15", "27.01~04", "Civil Criteria 27.01.29\nStd Dwg 27.04.15", "Civil Spec IFC\n27.07~08 (EPC)", "MMCFCV0010A (1/29)\nMMCFCV0050A (~4/15)"),
 ("Deliverable List 7/18|KEY PRODUCT", "27.07", "-", "-", "Annex E B2 (7/18)"),
 ("Conceptual UG 4/15", "27.01~04", "Pre-U/G Composite\n27.04.15 (FEED)", "-", "MMCFCV0040A (~4/15)\nMMCFPC0440A (1/29)"),
 ("EPC L3 Issue 7/18", "27.07", "-", "-", "Annex E B2 (7/18)"),
 ("Site Grading 4/15", "27.02~04", "부지정지 (FEED)\n27.04.15", "부지정지 IFC\n27.08~09", "MMCFCV0030A (~4/15)"),
 ("Plot Plan Freeze|2/26", "27.02.26", "-", "-", "MMCMCO0070 (2/26)"),
 ("지지력·침하·암선", "27.09~10", "-", "-", "EPC L3"),
 ("FEED 2~3월|EPC 10월", "27.02~03 / 27.10", "-", "-", "MMCFAR0010A (2/26)\nEPC L3"),
 ("ECI 9/26 이후 IFA|First Concrete 11/28", "27.09~12", "Equip.·UG·E&I\n27.09~10", "First Concrete IFC\n27.11.28", "Annex E B3 (9/26)\nAnnex E B6 (11/28)"),
 ("MR0 4/16", "27.04.16", "30% Review Report", "-", "MMCMCO0110 (4/16)"),
 ("Test Pile·Cut-off", "27.10~11", "Pile Loc. 27.10\n※ Test Pile 27.10", "Pile Loc. IFC\n27.11", "EPC L3"),
 ("1st 2/12 · 2nd 3/11|Class 3 3/31", "27.02~03", "-", "-", "MMCFOB0040 (2/12)\nMMCFOB0070 (3/11)"),
 ("EPC U/G Composite", "27.10~12", "Hydraulic Cal.·U/G\n27.10", "U/G Composite IFC\n27.12", "EPC L3"),
 ("Final BM 4/30|LSTK 5/31", "27.05", "-", "-", "MMCFOB0120 (4/30)\nMMCMCO0920 (5/31)"),
 ("60% Review 10/17", "27.10.17", "60% Review Report", "-", "Annex E B4 (10/17)"),
 ("기초공사 착수 대비", "27.12", "-", "-", "EPC L3"),
 ("FEED DRP 4/15|Eng. Complete 28.05", "28.01~05", "DRP 28.01~02", "DRP IFC\n28.03~05", "MMCFCV0020A (~4/15)\nAnnex E B7 (28.05.28)"),
 ("Concrete Works|28.01.02", "27.12~28.01", "-", "-", "Annex E E5 (28.01.02)"),
 ("60% 기준 BM", "27.10~11", "-", "-", "EPC L3"),
 ("90% Review 11/21", "27.11.21", "90% Review Report", "-", "Annex E B5 (11/21)"),
 ("90% 기준 BM", "27.12~28.01", "-", "-", "EPC L3"),
 ("Eng. Complete 28.05", "28.01~05", "Local & Misc.\n28.01~03", "Local & Misc. IFC\n28.03~05", "Annex E B7 (28.05.28)"),
 ("현장 적용성 최종", "28.05", "-", "-", "EPC L3"),
 ("Eng. Complete 28.05.28", "28.05", "-", "-", "Annex E B7 (28.05.28)"),
 ("MC 29.01.07|First Gold 1/28", "29.01", "-", "-", "Annex E MC (29.01.07)"),
]
# old GOLD step (FEED01-16+EPC17-29) -> rev.50 step
OLD2NEW = {1:1,2:2,3:3,4:4,5:5,6:16,7:7,8:10,9:12,10:9,11:16,12:5,13:21,14:14,15:18,16:3,17:2,18:6,19:3,20:4,
           21:11,22:13,23:19,24:15,25:24,26:13,27:27,28:21,29:29}
ITEM_OVR = {'H09':11, 'H13':22, 'H24':6, 'H12':1, 'L14':1, 'H23':9}

def is_feed(date):
    return date.startswith('26.') or date[:5] in ('27.01','27.02','27.03','27.04','27.05')
