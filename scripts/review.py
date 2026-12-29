"""Personnel review sheet. The thresholds below are shared by display and lookup."""
RANKS = [
    ("인턴", 0), ("사원", 30000), ("주임", 100000), ("대리", 300000),
    ("과장", 500000), ("차장", 1000000), ("부장", 2000000),
    ("이사", 3000000), ("대표이사", 5000000),
]


def add_review(book, weekly):
    sheet = book.add_worksheet("인사평가")
    sheet.set_vba_name("Sheet3")
    sheet.hide_gridlines(2)
    sheet.set_zoom(85)
    sheet.set_landscape()
    sheet.fit_to_pages(1, 1)
    sheet.print_area("B2:J22")
    sheet.set_tab_color("#517E75")
    sheet.set_default_row(24)
    for i, width in enumerate([3, 22, 26, 17, 16, 14, 3, 15, 17, 13]):
        sheet.set_column(i, i, width)
    sheet.set_column("L:L", 10, None, {"hidden": True})
    sheet.set_row(1, 32)
    sheet.freeze_panes(8, 0)
    weekly.write_url("R3", "internal:'인사평가'!B2", string="인사평가")

    def style(bg="#FFFFFF", fg="#2B4659", size=10, bold=False, align="center", **opts):
        return book.add_format(dict(font_name="Malgun Gothic", font_size=size,
            bg_color=bg, font_color=fg, bold=bold, align=align, valign="vcenter", **opts))

    navy, light = "#284761", "#E9F0F4"
    title = style(navy, "#FFFFFF", 13, True, "left", indent=1)
    head = style(light, bold=True)
    note = style("#F2F6F8", "#536D7C", align="left", indent=1)
    won = '#,##0"원"'
    sheet.merge_range("B2:F2", "인사평가     /     누적 실적", title)
    sheet.merge_range("H2:J2", "직급별 승진 기준", title)
    sheet.write_row("B4", ["현재 직급", "누적 실적", "차기 직급", "남은 금액", "달성률"], head)
    sheet.write_row("H4", ["직급", "기준 금액", "구분"], head)
    sheet.write_formula("L1", "=MATCH(C5,I5:I13,1)", None, 1)
    for col, formula, num, cached in [
        ("B", "INDEX(H5:H13,L1)", "General", "인턴"),
        ("C", "'주간 현황'!Q27", won, 0),
        ("D", 'IF(L1=9,"최고 직급",INDEX(H5:H13,L1+1))', "General", "사원"),
        ("E", 'IF(L1=9,0,INDEX(I5:I13,L1+1)-C5)', won, 30000),
        ("F", 'IF(L1=9,1,C5/(C5+E5))', "0.0%", 0),
    ]:
        sheet.write_formula(col+"5", "="+formula, style("#F1F7F5", "#18584C", 12, True, num_format=num), cached)
    sheet.set_row(4, 32)
    for index, (rank, amount) in enumerate(RANKS):
        r = index + 5
        sheet.write(f"H{r}", rank, style())
        sheet.write_number(f"I{r}", amount, style(num_format=won))
        sheet.write_formula(f"J{r}", f'=IF(L1={index+1},"현재",IF(L1>{index+1},"통과","예정"))',
                            style(), "현재" if not index else "예정")
    current = book.add_format({"bg_color": "#D6EBE5", "font_color": "#145848", "bold": True})
    sheet.conditional_format("H5:J13", {"type":"formula","criteria":'=$J5="현재"',"format":current})
    sheet.merge_range("B7:E7", "평가 항목     /     역대 최고 실적 기준", title)
    sheet.write_formula("F7", '=COUNTIF(F9:F18,"달성")&" / 10"', style(navy,"#FFFFFF",11,True), "0 / 10")
    sheet.write_row("B8", ["항목", "평가 기준", "실적", "진행률", "상태"], head)
    peak = "MAX('주간 현황'!C36:C20000)"
    rows = [
        ("첫 출근", "첫 플레이", "IF(OR('주간 현황'!Q26>0,COUNTA('주간 현황'!W2:W1048576)>0),1,0)", 1, '0"회"'),
        ("커피값 방어", "하루 5,000원", peak, 5000, won),
        ("점심값 방어", "하루 10,000원", peak, 10000, won),
        ("야근은 없다", "하루 30,000원", peak, 30000, won),
        ("성실한 불성실", "5일 연속 참여", None, 5, '0"일"'),
        ("업무 효율화", "한 번에 3줄 이상 삭제", "MAX('주간 현황'!AD:AD)", 3, '0"줄"'),
        ("장기근속자", "누적 100시간", "'주간 현황'!Q26*24", 100, '0.0"시간"'),
        ("연봉 협상", "누적 100만 원", "C5", 1000000, won),
        ("위기관리 전문가", "Q로 100회 복귀", "SUM('주간 현황'!AC:AC)", 100, '0"회"'),
        ("이 회사는 내 것이다", "대표이사 승진", "C5", 5000000, won),
    ]
    for r, (label, goal, formula, target, unit) in enumerate(rows, 9):
        bg = "#F6F9FA" if r % 2 else "#FFFFFF"
        sheet.write(f"B{r}", label, style(bg,bold=True,align="left",indent=1))
        sheet.write(f"C{r}", goal, style(bg,align="left",indent=1))
        metric = style(bg,num_format=unit)
        if formula:
            sheet.write_formula(f"D{r}", "="+formula, metric)
        else:
            sheet.write_number(f"D{r}", 0, metric)
        sheet.write_formula(f"E{r}", f"=MIN(1,D{r}/{target})", style(bg,num_format="0%"))
        sheet.write_formula(f"F{r}", f'=IF(E{r}>=1,"달성","진행 중")', style(bg), "진행 중")
    sheet.conditional_format("E9:E18", dict(type="data_bar",bar_color="#A7CEC5",min_type="num",min_value=0,max_type="num",max_value=1))
    sheet.conditional_format("F9:F18", dict(type="formula",criteria='=F9="달성"',format=current))
    sheet.merge_range("H15:J15","평가 기준 안내",head)
    sheet.merge_range("H16:J16","승진 달성률은 다음 기준액 대비 누적 실적입니다.",note)
    sheet.merge_range("H17:J17","연속 일수는 주말을 포함한 최장 기록입니다.",note)
    sheet.merge_range("H18:J18","Q 복귀와 동시 삭제는 1.1.0부터 집계합니다.",note)
    sheet.write_url("B20","internal:'주간 현황'!D2",string="주간 현황으로")
    sheet.write_url("C20","internal:'월별 집계'!B2",string="월별 집계로")
