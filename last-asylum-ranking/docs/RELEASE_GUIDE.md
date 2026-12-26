# GitHub 게시 방법 (저장소 소유자용)

이 파일들은 아직 GitHub에 올라가지 않았습니다. 아래 순서로 직접 게시하세요.

## 1. 저장소 만들기
1. GitHub → **New repository** → 이름 예: `last-asylum-ranking`, **Public**
2. 이 폴더(`release_repo`)의 내용 전체(`.gitignore` 포함)를 저장소 루트에 올립니다.
   - 웹에서: *Add file → Upload files* 로 끌어 놓기 (`.gitignore`가 숨김 파일이라 보이지 않으면 폴더째 선택)
   - 또는 Git: `git init && git add . && git commit -m "v3.0.0" && git branch -M main && git remote add origin <저장소주소> && git push -u origin main`
3. 올리기 전 확인: `분석_결과*.json`, `랭킹_분석*.xlsx`, `진단/`, `web/bg.jpg`, 토큰·계정 정보가 **없어야** 합니다.
4. `LICENSE` 파일을 추가합니다(*Add file → Create new file → LICENSE* 입력 시 템플릿 선택 가능).

## 2. 릴리스 ZIP 만들기
준비된 `Last-Asylum-Ranking-v3.0.0-windows.zip`을 그대로 쓰거나, 직접 만들 때는 앱 파일을 `last-asylum-ranking/` 폴더에 넣어 압축합니다(`.venv`, `__pycache__`, 결과 파일 제외).

## 3. Release 게시
1. 저장소 → **Releases → Draft a new release**
2. Tag: `v3.0.0` (새 태그 생성), Title: `v3.0.0`
3. 설명에 `CHANGELOG.md`의 3.0.0 내용과 “Windows PC 전용, 미검증 사항은 README 참고”를 적습니다.
4. ZIP을 *Attach binaries*에 올리고 **Publish release**
5. 게시 후 다른 폴더에서 ZIP을 내려받아 압축 해제 → `실행.bat` 실행까지 직접 확인합니다.

## 4. 업데이트 배포
`VERSION`, `CHANGELOG.md`를 올리고 새 태그(`v3.0.1` 등)와 새 ZIP으로 같은 절차를 반복합니다.

## 주의
- GitHub Pages는 쓰지 않습니다. 수집은 Python·Chrome이 필요해 각자의 PC에서만 실행됩니다.
- 게임 이미지 등 권리가 불확실한 자료를 올리지 마세요.
