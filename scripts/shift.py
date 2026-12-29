"""Shift clock and rotating daily targets on the weekly sheet."""


def add_shift(book, sheet):
    def style(bg='#E9EFF4', fg='#284761', number='General'):
        return book.add_format(dict(font_name='Malgun Gothic', font_size=10,
            align='center', valign='vcenter', bg_color=bg, font_color=fg,
            num_format=number, bold=True))

    label = style()
    sheet.set_row(0, 23)
    sheet.write('A1', '근무 시간', label)
    for addr, name, hour in [('B1', '출근', 9), ('C1', '퇴근', 18)]:
        sheet.write_number(addr, hour / 24, style('#DEF0FC', '#20567E', f'"{name} "hh:mm'))
        sheet.data_validation(addr, dict(validate='custom',
            value=f'=AND(ISNUMBER({addr}),{addr}>=0,{addr}<1,B1<>C1)',
            ignore_blank=False, input_title=f'{name} 시간',
            input_message='24시간제로 입력하세요. 예) 08:30',
            error_message='출퇴근 시간을 서로 다른 시각으로 입력하세요.'))

    sheet.set_column('AG:AG', 14, None, {'hidden': True})
    sheet.write('AG10', 'Shift1')
    # Use integer seconds so an exact boundary such as 06:00 is unambiguous.
    helpers = [
        'ROUND(MOD(NOW(),1)*86400,0)',
        'IFERROR(ROUND(B1*86400,0),0)',
        'IFERROR(ROUND(C1*86400,0),0)',
        'IFERROR(AND(COUNT(B1:C1)=2,MIN(B1:C1)>=0,MAX(B1:C1)<1,AG2<>AG3),FALSE)',
        'MOD(AG3-AG2,86400)',
        'MOD(AG1-AG2,86400)',
        'IF(NOT(AG4),0,IF(AG6<AG5,1,IF(AND(AG2<AG3,AG1<AG2),2,3)))',
        'WEEKDAY(TODAY(),2)',
        'CHOOSE(AG8,5,3,3000,10,5,5000,7)',
    ]
    for i, formula in enumerate(helpers, 1):
        sheet.write_formula(f'AG{i}', '=' + formula)

    def field(area, formula, cell_style, cached=''):
        if ':' in area:
            sheet.merge_range(area, '', cell_style)
        sheet.write_formula(area.split(':')[0], '='+formula, cell_style, cached)

    field('D1','CHOOSE(AG7+1,"시간 확인","근무 중","출근 전","근무 종료")',label)
    field('E1:G1','IF(AG7=0,"",IF(AG7=2,AG3-AG1,MAX(0,AG5-AG6))/86400)',
          style(number='"잔여 "hh:mm:ss'))
    field('H1:J1','IF(AG7=0,"",IF(AG7=2,0,MIN(1,AG6/AG5)))',
          style(number='"진행 "0%'))
    goals = ['투입 5분','처리 3줄','실적 3천 원','투입 10분','처리 5줄','실적 5천 원','투입 7분']
    field('K1:O1','CHOOSE(AG8,'+','.join(f'"{g}"' for g in goals)+')',style('#E5F1ED','#275E52'))
    field('P1','IF(OR(AG8=2,AG8=5),SUMIF(X:X,TODAY(),AE:AE),IF(OR(AG8=3,AG8=6),K2,INT(ROUND(H2*86400,0)/60)))',label,0)
    for days, unit in [([1,4,7],'분'),([2,5],'줄'),([3,6],'원')]:
        sheet.conditional_format('P1', dict(type='formula',
            criteria='=OR('+','.join(f'$AG$8={d}' for d in days)+')',
            format=book.add_format({'num_format':f'#,##0"{unit}"'})))
    field('Q1','MIN(1,P1/AG9)',style(number='0%'),0)
    field('R1','IF(P1>=AG9,"금일 목표 달성","금일 목표 진행")',label,'금일 목표 진행')
    sheet.conditional_format('R1', dict(type='formula',criteria='=$Q$1=1',
        format=book.add_format(dict(bg_color='#C9E7D9',font_color='#145848'))))
