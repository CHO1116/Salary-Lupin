# 첫 변경부터 배포까지

Git은 파일의 변경 이력을 저장하고 GitHub는 그 이력을 온라인에서 공유합니다. 처음에는 README에 조작 팁 한 줄을 추가해 보세요.

## 1. 내 컴퓨터에 복사하기

GitHub Desktop의 File → Clone repository에서 CHO1116/Salary-Lupin을 선택합니다. 처음 한 번이면 됩니다. 다음 작업부터는 main에서 Fetch origin을 누르고 새 변경이 있다면 Pull origin을 누릅니다.

## 2. 수정할 공간 만들기

Current branch → New branch에서 docs/controls를 만들고 Create branch를 누릅니다. main을 유지하면서 편집할 수 있는 작업 공간입니다.

## 3. 변경 한 묶음을 커밋하기

README.md에 ‘C 키는 블록 하나당 한 번 사용할 수 있습니다.’를 추가합니다. GitHub Desktop의 Changes에서 바뀐 줄을 읽고 README.md만 선택합니다. Summary에 ‘블록 보관 횟수 설명 추가’를 쓰고 Commit to docs/controls를 누릅니다. 이 시점에는 내 컴퓨터에만 기록됩니다.

## 4. GitHub에 올려 합치기

Publish branch를 누릅니다. 같은 브랜치에 다음 커밋을 올릴 때는 Push origin입니다. Create Pull Request에서 base가 main인지 확인하고 Files changed를 읽습니다. Merge pull request → Confirm merge로 반영합니다. Desktop에서 main으로 돌아가 Fetch origin → Pull origin을 누릅니다.

## 5. 변경 이력 보기와 복구

History에서 커밋을 선택하면 변경된 줄을 볼 수 있습니다. 방금 만든 커밋을 선택해 README에 추가한 한 줄을 찾아보세요. 이미 공유한 커밋을 되돌릴 때는 새 브랜치에서 해당 일반 커밋을 우클릭하고 Revert Changes in Commit을 선택합니다. 복구 내역도 새 커밋으로 남습니다.

## 6. 실행 파일 배포하기

문서만 고칠 때는 릴리스가 필요 없습니다. 기능을 추가하면 v1.1.0, 오류만 수정하면 v1.0.1처럼 새 번호를 정합니다. scripts/build.py의 출력 파일명과 CHANGELOG.md를 함께 바꾸세요. README의 명령으로 빌드하고 사본을 데스크톱 Excel에서 실행해 변경한 기능을 확인합니다.

main에 반영한 뒤 GitHub의 Releases → Draft a new release에서 새 태그를 만들고 대상 커밋을 선택합니다. 변경 사항을 적고 개인 기록을 넣기 전의 dist 파일을 첨부해 Publish release를 누릅니다. 태그는 코드의 특정 시점을 표시하고 릴리스는 그 시점의 설명과 다운로드를 제공합니다.

## 버전 번호 정하기

이 프로젝트에서는 [유의적 버전 규칙](https://semver.org/lang/ko/)을 조작법과 저장 기록 호환성에 적용합니다. 커밋은 작업을 기록하는 단위이고, 릴리스는 사용자에게 배포하는 단위입니다. 여러 커밋을 모아 한 번에 릴리스할 수 있습니다.

| v1.0.0에서 변경한 내용 | 다음 버전 |
| --- | --- |
| 사용법 문구만 다듬음 | 커밋만 해도 충분 |
| 일별 합산 오차 수정 | v1.0.1 |
| 기존 기록을 유지하며 주간 통계 추가 | v1.1.0 |
| 이전 저장 파일을 지원하지 않는 기록 형식으로 변경 | v2.0.0 |

여러 변경을 함께 배포하면 영향이 가장 큰 항목을 기준으로 정합니다. v1.0.1에서 기능을 추가하면 v1.1.0입니다. 이미 공개한 태그는 그대로 두고 다음 릴리스에 새 태그를 붙입니다.
