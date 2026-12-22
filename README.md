# Claude Conjectures 미팅 자료

Claude Conjectures(Anthropic) 전체 가설과 추천 후보를 한 화면에서 보고, ☆로 후보를 담아 메모·요약 텍스트를 만들 수 있는 정적 웹사이트입니다. GitHub Pages로 게시되어 있습니다.

- 사이트 주소: https://jmleetpl.github.io/claude-conjectures/
- 저장소: https://github.com/jmleetpl/claude-conjectures
- 기준 데이터: 2026-12-22

## 폴더 구조

```
claude-conjectures/
├── index.html                    # 화면(HTML·CSS·JS 한 파일). GitHub Pages 첫 페이지
├── data.js                       # 사이트가 읽는 전체 가설 데이터 (window.CONJECTURES)
├── data/
│   ├── attachments/2026-12-22/
│   │   └── Claude Conjectures 전체 가설 및 추천 후보(2026-12-22).xlsx
│   └── scratch/claude_conjectures/
│       ├── dataset_raw.json      # Anthropic 공개 데이터에서 받은 원본 가설 데이터
│       └── translations.json     # 영문 원문의 한국어 번역
├── scripts/
│   ├── classification.py         # 적합도(상/중/하/제외)·추천 후보·파트너 분류 규칙
│   └── build_workbook.py         # 분류 결과를 엑셀(.xlsx)로 만드는 스크립트
├── .gitignore
└── README.md
```

## 화면 구성

- **전체 가설**: 섹션별로 모든 가설을 상태(Open / Being tested / Solved)와 함께 표시
- **추천 후보**: 적합도 상·중으로 분류된 후보를 우선순위대로 표시
- **파트너·미팅**: 파트너 후보, 12/23(수) 15:00 Zoom 미팅 안건
- **내 후보 목록**: ☆로 담은 후보와 자유 메모가 모이고, 요약 텍스트를 복사할 수 있음

☆와 회의 메모는 브라우저의 `localStorage`에 저장되므로 서버나 계정이 필요 없고, 방문자마다 자기 브라우저에만 남습니다.

## GitHub Pages

- `main` 브랜치의 루트(`/`)를 그대로 게시합니다. 빌드 과정이 없어 `main`에 push하면 1~2분 안에 사이트가 자동으로 갱신됩니다.
- `index.html`과 `data.js`만 사이트 동작에 필요하고, `data/`와 `scripts/`는 자료 보관·재생성용입니다.

## VS Code로 수정하기

1. 저장소를 내려받습니다.
   ```
   git clone https://github.com/jmleetpl/claude-conjectures.git
   ```
2. VS Code에서 폴더를 엽니다. `index.html`은 확장 프로그램 **Live Server**로 열면 로컬에서 바로 확인할 수 있습니다.
3. 고친 뒤 커밋하고 push합니다.
   ```
   git add -A
   git commit -m "수정 내용"
   git push
   ```
4. 1~2분 뒤 https://jmleetpl.github.io/claude-conjectures/ 를 새로고침해 반영을 확인합니다.

## Claude Code로 수정하기

저장소 폴더에서 Claude Code를 실행하고 원하는 변경을 말하면 됩니다.

```
cd claude-conjectures
claude
```

예: "`index.html`의 추천 후보 탭에서 섹션별로 묶어 보여 줘", "`data.js`에 새 가설 3건을 추가해 줘", "미팅 안건 문구를 고쳐 줘".

Claude Code가 파일을 고친 뒤 커밋·push까지 하면 GitHub Pages가 자동으로 다시 게시됩니다. push 전에는 `git diff`로 바뀐 내용을 확인하세요.

## 데이터 갱신하기

- **번역만 고칠 때**: `data/scratch/claude_conjectures/translations.json`을 고친 뒤 `data.js`를 다시 만듭니다.
- **분류·추천 후보를 바꿀 때**: `scripts/classification.py`의 `RECOMMENDED`(추천 후보), `EXCLUDED`(제외 목록)를 수정합니다.
- **엑셀 다시 만들기**: `scripts/build_workbook.py`는 같은 폴더에 `dataset_raw.json`, `translations.json`이 있다고 가정하고, 결과를 `../../documents/claude_conjectures/`에 저장합니다.

  ```
  cp data/scratch/claude_conjectures/*.json scripts/
  pip install openpyxl
  python scripts/build_workbook.py
  ```

  만든 엑셀을 `data/attachments/`의 해당 날짜 폴더에 넣습니다.

## 주의

- 이 저장소는 **공개**입니다. 개인 연락처, 메일 원문, 토큰 같은 비공개 정보는 올리지 마세요.
- `__pycache__/`, `*.pyc`, `.DS_Store`는 `.gitignore`로 제외되어 있습니다.
