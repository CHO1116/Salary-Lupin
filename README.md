# Salary-Lupin

Excel 셀에서 즐기는 블록 퍼즐입니다. 한 줄을 채우면 지워지고, 플레이한 시간은 설정한 급여 기준으로 환산해 달력에 기록됩니다.

## 시작하기

[Releases](https://github.com/CHO1116/Salary-Lupin/releases)에서 배포 버전의 Assets 아래 .xlsm을 받아 데스크톱 Excel로 엽니다. VBA 매크로 실행이 필요합니다. 개인 기록이 담긴 사본은 프로젝트 밖에 저장하세요.

| 조작 | 기능 |
| --- | --- |
| 주간 현황 D2 더블클릭 | 시작, 일시 정지, 이어하기 |
| ← → ↑ ↓ | 이동, 회전, 한 칸 내리기 |
| Space / C / Q | 즉시 낙하 / 보관 및 교환 / 일정표 복귀 |
| 주간 현황 C30~C32 | 33행 옆 +를 누르고 월 급여, 월 기준 시간, 목표액 설정 |
| 월별 집계 H2 | 조회할 달의 날짜 입력. 비우면 이번 달 표시 |
| 월별 집계 B28 더블클릭 | 저장하고 닫은 이전 파일의 기록과 설정 가져오기 |

파일을 저장하면 누적 기록과 최고 기록이 유지됩니다. 금액은 플레이 시간 × 월 급여 ÷ 월 기준 시간으로 추정합니다. 첫 공개 버전은 플레이 구간별로 기록을 구분합니다. 공개 전 개발본(v5~v7)의 같은 버전에서 나온 사본은 날짜별로 같은 출처로 처리하므로 독립적으로 사용한 사본을 완전히 구별할 수 없습니다.

## 직접 만들기

Python 3.11 이상 환경에서 저장소 최상위 폴더를 열고 실행합니다.

~~~sh
python -m pip install -r requirements.txt
python scripts/build.py
~~~

dist 폴더에 기본 설정과 빈 기록으로 새 파일이 생성됩니다. 같은 이름의 출력은 다시 만들 때 덮어씁니다. src 폴더의 Bloom.bas와 controls.vba는 퍼즐과 조작, workbook.vba는 시간 계산, import.vba와 ledger.bas 및 merge.bas는 기록 이전을 담당합니다.

[버전 관리 따라 하기](docs/version-control.md) · [변경 이력](CHANGELOG.md)

vendor/base.bin은 [XlsxWriter의 예제 VBA 프로젝트](https://github.com/jmcnamara/XlsxWriter/blob/main/examples/vbaProject.bin)에서 가져온 서식입니다. [라이선스](vendor/LICENSE.txt)를 포함했습니다.
