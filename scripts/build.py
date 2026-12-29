from pathlib import Path
from io import BytesIO
root = Path(__file__).resolve().parents[1]
srcdir = root / "src"
out = root / "dist"
out.mkdir(exist_ok=True)
import struct,uuid,olefile,pycfb,xlsxwriter
from oletools.olevba import VBA_Project,decompress_stream
# Project metadata from XlsxWriter examples/vbaProject.bin
def pack(data):
    out=bytearray(b'\x01')
    # Keep each source stream in one compressed chunk.
    if len(data)>3600:
        raise ValueError('Split large modules before packing')
    raw=b''.join(b'\0'+data[i:i+8] for i in range(0,len(data),8))
    return bytes(out)+struct.pack('<H',0xb000+len(raw)-1)+raw
o=olefile.OleFileIO(str(root / 'vendor/base.bin'))
def read(s):return o.openstream(s).read()
p=VBA_Project(o,'','PROJECT','VBA/dir')
list(p.parse_modules())
d=decompress_stream(read('VBA/dir'))
d=d[:d.index(b'ThisWorkbook1')-6]+d[d.index(b'Sheet2')-6:]
d=d.replace(bytes.fromhex('0f00020000000500'),bytes.fromhex('0f00020000000900'))
streams={'PROJECT':b''.join(l for l in read('PROJECT').splitlines(True) if b'ThisWorkbook1' not in l),'PROJECTwm':read('PROJECTwm').split(b'ThisWorkbook1')[0]+b'Sheet2'+read('PROJECTwm').split(b'Sheet2')[1],'VBA/_VBA_PROJECT':bytes.fromhex('cc61ffff000000')}
for m in p.modules[:3]+[p.modules[4]]:
    d=d.replace(struct.pack('<HII',49,4,m.textoffset),struct.pack('<HII',49,4,0))
    src=m.code
    if m.name=='Sheet2':
        # Give the review worksheet its own document module and event handler.
        record3=d[d.index(b'Sheet2')-6:-6]
        for enc in ('ascii','utf-16le'):
            record3=record3.replace('Sheet2'.encode(enc),'Sheet3'.encode(enc))
        d=d[:-6]+record3[:-14]+struct.pack('<H',1703)+record3[-12:]+d[-6:]
        streams['PROJECT']=streams['PROJECT'].replace(b'Document=Sheet2',b'Document=Sheet3/&H00000000\r\nDocument=Sheet2')
        streams['PROJECTwm']=streams['PROJECTwm'][:-2]+b'Sheet3\0'+'Sheet3'.encode('utf-16le')+b'\0'*4
        review=src.replace('Sheet2','Sheet3')+'\r\n'+(srcdir/'review.vba').read_text().replace('\n','\r\n')
        streams['VBA/Sheet3']=pack(review.encode())
    if m.name=='Sheet2':src+='\r\n'+(srcdir/'import.vba').read_text().replace('\n','\r\n')
    if m.name=='Sheet1':src=src.replace('00020819','00020820')
    if m.name=='Sheet1':src+='\r\n'+(srcdir/'controls.vba').read_text().replace('\n','\r\n')
    if m.name=='ThisWorkbook':
        src+='\r\n'+(srcdir/'workbook.vba').read_text().replace('\n','\r\n')
    if m.name in ('Sheet1','ThisWorkbook'):(out/(m.name+'.cls')).write_bytes(src.encode())
    if m.name=='Module1':src=(srcdir/'Bloom.bas').read_text().replace('\n','\r\n')
    print(m.name,len(src))
    streams['VBA/'+m.name]=pack(src.encode())
# Clone the standard module record, assigning a separate stream and cookie.
record=d[d.index(b'Module1')-6:d.index(b'Sheet2')-6]
for i,file in enumerate(['ledger.bas','merge.bas','gameplay.bas','shift.bas'],2):
    name='Module'+str(i)
    rec=record.replace(b'Module1',name.encode()).replace('Module1'.encode('utf-16le'),name.encode('utf-16le'))
    rec=rec.replace(bytes.fromhex('d0db'),struct.pack('<H',1700+i))
    d=d[:-6]+rec+d[-6:]
    streams['PROJECT']=streams['PROJECT'].replace(b'Module=Module1',b'Module=Module1\r\nModule='+name.encode())
    streams['PROJECTwm']=streams['PROJECTwm'][:-2]+name.encode()+b'\0'+name.encode('utf-16le')+b'\0'*4
    streams['VBA/'+name]=pack((srcdir/file).read_text().replace('\n','\r\n').encode())
streams['VBA/dir']=pack(d)
streams={'VBA':None,**streams}
project = BytesIO(pycfb.CFBWriter(list(streams),list(streams.values()),uuid.UUID(int=0)).data)
w=xlsxwriter.Workbook(out / 'Salary-Lupin-v1.3.0.xlsm')
w.add_vba_project(project, is_stream=True)
w.set_vba_name('ThisWorkbook')
s=w.add_worksheet('주간 현황')
s.set_vba_name('Sheet1')
for col,width in [('A:A',47),('B:B',103),('C:C',170),('D:D',85),('E:O',25),('P:P',94),('Q:Q',88),('R:R',138)]:
    s.set_column_pixels(col,width)
s.set_default_row(16.5)
s.set_zoom(85)
def fmt(align='center',color='#384857',**opts):
    return w.add_format(dict(font_name='Malgun Gothic',font_size=10,font_color=color,align=align,valign='vcenter',**opts))
head=fmt(bg_color='#E8EEF3',bold=True,bottom=1,bottom_color='#B1C1CC')
body=fmt()
left=fmt('left',indent=1)
status=fmt(color='#375B78',underline=1)
s.merge_range('A2:C2','주간 업무 현황',fmt('left',bold=True,indent=1))
s.write('D2','Ready',status)
s.write('P2','완료 건수',body)
s.write('Q2',0,body)
s.write_row('A4',['No.','구분','업무명','담당']+[str(i) for i in range(1,12)]+['상태','진행률','비고'],head)
tile=fmt(border=1,border_color='#E1E5E9',num_format=';;;')
pct=fmt(num_format='0%')
items=['기초 자료 취합','항목별 내역 대조','누락 건 확인','증빙 자료 정리','정산 내역 검토','수요 조사','발주 내역 취합','입고 일정 확인','비용 내역 대조','월별 실적 집계','기존 양식 검토','변경 사항 정리','부서 의견 수렴','수정안 검토','최종본 배포','이슈 취합','조치 사항 확인','결과 보고','자료 이관']
for i,item in enumerate(items):
    r=i+4
    s.write_row(r,0,[i+1,['정산','구매','기획','관리'][i//5]],body)
    s.write(r,2,item,left)
    s.write(r,3,['운영팀','지원팀','관리팀'][i%3],body)
    for j in range(11):
        s.write_number(r,4+j,1+i%3 if i%8<=j<i%8+2+(i+1)%2 else 0,tile)
    rate=[1,.85,.55,.25,0][i%5]
    s.write(r,15,'완료' if rate==1 else '진행 중' if rate else '예정',body)
    s.write_number(r,16,rate,pct)
    s.write(r,17,['공유 완료','회신 대기','','내부 검토',''][i%5],left)
for i,color in enumerate(['#B6CDDC','#BCCFC7','#C6C5D7','#779BB5','#7CA295','#918EB0','#E2E8EE'],1):
    s.conditional_format('E5:O23',dict(type='cell',criteria='==',value=i,format=w.add_format(dict(bg_color=color))))
s.set_selection('C5')
s.set_column_pixels('Q:Q',115)
s.write('P3','최대 실적',body)
s.write('Q3',0,body)
s.write('A3','처리 현황',head)
s.write('B3',0,fmt(num_format='"연속 "0"건"'))
s.write('C3',0,fmt(num_format='"평가점수 "#,##0'))
s.write('P28','최고 점수',body)
s.write('Q28',0,fmt(num_format='#,##0'))
s.set_column('AF:AF',12,None,{'hidden':True})
s.write_column('AF1',['여유','표준','집중'])
s.write('D3','표준',fmt(color='#375B78',bg_color='#EFF6FA'))
s.data_validation('D3',dict(validate='list',source='=$AF$1:$AF$3',ignore_blank=False))
s.write_comment('D3','업무 강도 선택. 여유는 2초에 1칸, 표준은 초당 1칸, 집중은 초당 최대 2칸입니다.')
s.merge_range('A25:C25','투입 현황',head)
s.merge_range('E25:G25','차주 일정',head)
s.merge_range('M25:O25','보류 항목',head)
s.merge_range('P25:Q25','누적 집계',head)
for region in ['E26:G28','M26:O28']:
    for i,color in enumerate(['#B6CDDC','#BCCFC7','#C6C5D7'],1):
        s.conditional_format(region,dict(type='cell',criteria='==',value=i,format=w.add_format(dict(bg_color=color))))
for col in (4,5,6,12,13,14):
    for row in range(25,28):s.write_blank(row,col,None,tile)
money=fmt(num_format='#,##0"원"')
hours=fmt(num_format='[h]:mm:ss')
s.write('B26','목표액',body)
s.write('B27','달성률',body)
s.write_formula('C26','=C32',money,15000)
s.write_formula('C27','=IFERROR(Q27/C26,0)',pct,0)
for row,title,col,style in [(26,'투입 시간','B',hours),(27,'인건비','C',money)]:
    s.write('P'+str(row),title,body)
    s.write_formula('Q'+str(row),f'=SUM({col}36:{col}20000)+U{row-25}',style,0)
    s.merge_range(f'E{row-24}:G{row-24}',['금일','당월'][row-26],head)
    s.merge_range(f'H{row-24}:J{row-24}','',hours)
    s.merge_range(f'K{row-24}:O{row-24}','',money)
for col,source,style in [('H','B',hours),('K','C',money)]:
    rng=f'{source}36:{source}20000'
    s.write_formula(col+'2',f'=SUMIF(A36:A20000,TODAY(),{rng})',style,0)
    s.write_formula(col+'3',f'=SUMIFS({rng},A36:A20000,">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1),A36:A20000,"<"&DATE(YEAR(TODAY()),MONTH(TODAY())+1,1))',style,0)
s.merge_range('A29:C29','산정 기준',head)
for row,label,value in [(30,'월 급여',3500000),(31,'월 기준 시간',209),(32,'목표액',15000)]:
    s.write('B'+str(row),label,body)
    s.write('C'+str(row),value,fmt(color='#24639A',bg_color='#EFF6FA',num_format='0.0"시간"' if row==31 else '#,##0"원"'))
    s.data_validation('C'+str(row),dict(validate='decimal',criteria='>',value=0,ignore_blank=False))
for r in range(28,32):s.set_row(r,18,None,{'level':1,'hidden':True})
s.set_row(32,18,None,{'collapsed':True})
s.merge_range('A34:C34','일자별 투입 내역',head)
s.write_row('A35',['기준일','투입 시간','인건비'],head)
s.set_column_pixels('A:A',112,fmt(num_format='yyyy-mm-dd'))
s.set_column_pixels('B:B',116,hours)
s.set_column_pixels('C:C',170,money)
s.set_column_pixels('D:D',85,fmt(num_format=';;;'))
s.freeze_panes(4,0)
cal=w.add_worksheet('월별 집계')
cal.set_vba_name('Sheet2')
cal.hide_gridlines(2)
cal.set_zoom(85)
cal.set_column('A:A',2)
cal.set_column('B:H',17)
cal.set_column('J:J',15,None,{'hidden':True})
cal.set_default_row(19)
cal.set_landscape()
cal.fit_to_pages(1,1)
cal.print_area('B2:H27')
cal.set_tab_color('#7595AB')
navy='#284761'
soft='#EDF3F7'
title=fmt('left','white',bg_color=navy,bold=True,indent=1)
cal.merge_range('B2:D2','월별 인건비 현황',title)
cal.merge_range('E2:F2','',fmt(color='white',bg_color=navy,num_format='yyyy"년 "m"월"',bold=True))
cal.write_formula('E2','=J1',fmt(color='white',bg_color=navy,num_format='yyyy"년 "m"월"',bold=True),'')
cal.write('G2','조회 기준일',head)
cal.write_blank('H2',None,fmt(color='#21578B',bg_color='#DEF0FC',num_format='yyyy-mm-dd',bottom=1))
from datetime import datetime
cal.data_validation('H2',dict(validate='date',criteria='between',minimum=datetime(1901,1,1),maximum=datetime(9998,12,31)))
cal.merge_range('B3:H3','다른 달을 보려면 파란 칸에 해당 월의 날짜를 입력하세요. 값을 지우면 이번 달로 돌아옵니다.',fmt('left',indent=1))
# Selected month, previous month, next month and common comparison length
for i,f in enumerate(['IF(H2="",DATE(YEAR(TODAY()),MONTH(TODAY()),1),DATE(YEAR(H2),MONTH(H2),1))','DATE(YEAR(J1),MONTH(J1)-1,1)','DATE(YEAR(J1),MONTH(J1)+1,1)','MAX(0,MIN(TODAY()-J1+1,J3-J1,J1-J2))','J1-WEEKDAY(J1,1)+1'],1):
    cal.write_formula(f'J{i}','='+f)
dates="'주간 현황'!$A$36:$A$20000"
cost="'주간 현황'!$C$36:$C$20000"
def total(start,end):
    return f'SUMIFS({cost},{dates},">="&{start},{dates},"<"&({end}))'
cal.write_row('B5',['비교 기준','조회월','전월','증감액','증감률','조회월 시간','전월 시간'],head)
cal.write('B6','월 합계',body)
cal.write_formula('B7','=IF(J4=0,"동일 기간","1~"&J4&"일")',body,'동일 기간')
delta=fmt(num_format='+#,##0"원";-#,##0"원";0"원"',bold=True)
for row,end1,end2 in [(6,'J3','J1'),(7,'J1+J4','J2+J4')]:
    for col,start,end in [('C','J1',end1),('D','J2',end2)]:
        f=total(start,end)
        cal.write_formula(col+str(row),'='+f,money)
        cal.write_formula(('G' if col=='C' else 'H')+str(row),'='+f.replace('$C','$B'),hours)
    cal.write_formula(f'E{row}',f'=C{row}-D{row}',delta)
    cal.write_formula(f'F{row}',f'=IF(D{row}=0,"—",E{row}/D{row})',fmt(num_format='+0.0%;-0.0%;0.0%'),'—')
cal.merge_range('B8:H8','월 합계는 각 달에 기록된 전체 금액입니다. 동일 기간은 두 달에 공통으로 있는 날짜까지만 비교합니다.',fmt('left',indent=1))
cal.write_row('B10',list('일월화수목금토'),head)
todayfmt=w.add_format({'bg_color':navy,'font_color':'#FFFFFF','bold':True})
paid=w.add_format({'bg_color':'#E0F0EB','font_color':'#155F51','bold':True})
for i in range(42):
    col=i%7
    r=11+2*(i//7)
    ref=chr(66+col)+str(r)
    day=f'($J$5+{i})'
    cal.write_formula(ref,f'=IF(AND({day}>=$J$1,{day}<$J$3),{day},"")',fmt('left',('#A75151' if col==0 else '#396C98' if col==6 else navy),indent=1,bg_color=soft,num_format='d',right=1,right_color='white'),'')
    cal.conditional_format(ref,dict(type='formula',criteria=f'={ref}=TODAY()',format=todayfmt))
    cal.set_row(r,27)
    cal.write_formula(r,col+1,f'=IF(OR({ref}="",{ref}>TODAY()),"",SUMIF({dates},{ref},{cost}))',fmt('right',indent=1,num_format='#,##0"원";-#,##0"원";"·"',right=1,right_color=soft),'')
    cal.conditional_format(r,col+1,r,col+1,dict(type='formula',criteria=f'=AND(ISNUMBER({ref[:-2]}{r+1}),{ref[:-2]}{r+1}>0)',format=paid))
cal.merge_range('B24:H24','남색은 오늘, 연녹색은 인건비가 기록된 날입니다. 전월 금액이 0원이면 증감률은 —로 표시합니다.',fmt('left',indent=1))
cal.write_url('B26',"internal:'주간 현황'!A35",string='일자별 내역')
s.write_url('R2',"internal:'월별 집계'!B2",string='월별 집계')
s.set_column('U:U',14,None,{'hidden':True})
s.write_number('U1',0)
s.write_number('U2',0)
cal.set_column('K:K',16,None,{'hidden':True})
cal.write('K1','이전 설정과 최대 실적을 반영했습니다. 저장하면 기록이 유지됩니다. 추가·갱신한 기록 수')
cal.write('K2','이전 파일을 닫고 다시 선택하세요. 현재 파일과 이름이 같다면 파일명을 바꿔 주세요.')
cal.write('K3','이전 파일을 읽지 못했습니다. Salary-Lupin 원본 파일인지 확인하세요.')
cal.write('B28','이전 자료 반영',fmt(color='#20567E',bg_color='#DEF0FC',underline=1,bold=True))
cal.merge_range('C28:H28','왼쪽 셀을 더블클릭해 이전 파일을 선택하세요. 급여와 목표액, 저장된 근무 시간을 반영합니다.',left)
cal.merge_range('B29:H29','같은 날의 별도 내역은 합산합니다. 구버전 간 중복 여부가 불분명하면 날짜별로 확인합니다.',left)
cal.write('K4','가져올 금액(원)  ')
cal.write('K5','이 날짜에 다른 구버전 내역이 있습니다. 별도 기록이면 예, 이미 포함된 금액이면 아니요를 선택하세요. 취소하면 전체 반영을 중단합니다.')
cal.write('K6','가져오기를 취소했습니다.')
s.set_column('W:AE',16,None,{'hidden':True})
s.write('W1','Ledger8')
from review import add_review
add_review(w, s)
from shift import add_shift
add_shift(w, s)
w.close()
