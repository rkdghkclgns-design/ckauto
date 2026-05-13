# 씨케이오토(주) 결산자동화 (웹 버전)

> 일일마감(보령·본사) 엑셀 파일을 첨부하면 **월마감 자료**와 **결산보고**를 브라우저에서 즉시 생성하는 웹 앱입니다.
> 모든 처리는 **클라이언트(브라우저) 측에서만 수행**되며, 파일은 서버로 전송되지 않습니다.

## 🌐 접속

GitHub Pages 배포 시: **`https://<your-github-id>.github.io/ckauto/`**

## ✨ 기능

- **월마감 자료 생성**: 보령 22개 일일시트 + 본사 시트를 통합 → 보령월·본사월·요약 3시트 xlsx
- **결산보고 생성**: 라벨 기반 매핑으로 계정항목을 자동 분류 → 매출/지출/결산금액 산출
- **양식 자동 적응**: 템플릿 파일의 행/열이 바뀌어도 라벨로 자동 추적
- **사용자 템플릿 지정**: 기본 내장 템플릿 외에 사용자 정의 양식 업로드 가능
- **100% 클라이언트 처리**: 파일은 브라우저 메모리에서만 처리, 외부 전송 없음

## 🚀 GitHub Pages 배포 방법

### 1. GitHub 레포지토리 생성

1. GitHub에서 새 레포지토리 생성 (이름: **`ckauto`**)
2. **Public**으로 설정 (Pages 무료 사용을 위해)

### 2. 로컬 코드 푸시

```bash
cd ckauto
git init
git add .
git commit -m "Initial commit: 씨케이오토(주) 결산자동화 웹 버전"
git branch -M main
git remote add origin https://github.com/<your-id>/ckauto.git
git push -u origin main
```

### 3. GitHub Pages 활성화

레포지토리 **Settings → Pages** 에서:
- **Source**: `GitHub Actions` 선택

### 4. 자동 배포

`main` 브랜치에 push할 때마다 `.github/workflows/deploy.yml` 워크플로우가 자동으로:
1. Node.js 20 환경 설정
2. `npm ci`로 의존성 설치
3. `npm run build`로 빌드 (BASE_URL=`/ckauto/`)
4. `dist/` 결과물을 GitHub Pages로 배포

배포 완료 후 `https://<your-id>.github.io/ckauto/` 접속 가능.

## 💻 로컬 개발

```bash
# 의존성 설치
npm install

# 개발 서버 (http://localhost:5173)
npm run dev

# 프로덕션 빌드
npm run build

# 빌드 결과 미리보기
npm run preview
```

## 📂 프로젝트 구조

```
ckauto/
├── .github/workflows/deploy.yml   # GitHub Actions 배포 워크플로우
├── public/templates/              # 정적 템플릿 (브라우저에서 fetch)
│   ├── 월마감_템플릿.xlsx
│   └── 결산보고_템플릿.xlsx
├── src/
│   ├── main.js                    # UI 이벤트 핸들러
│   ├── style.css                  # 스타일
│   ├── monthlyClosing.js          # 월마감 생성 로직
│   └── settlement.js              # 결산보고 생성 로직 (매핑 포함)
├── index.html                     # 메인 페이지
├── package.json
├── vite.config.js                 # Vite 설정 (BASE_URL 환경변수 지원)
└── README.md
```

## 🛠 기술 스택

| 영역 | 기술 |
|---|---|
| 빌드 도구 | Vite 5 |
| 언어 | Vanilla JavaScript (ESM) |
| Excel 처리 | [exceljs](https://github.com/exceljs/exceljs) 4.4 |
| 파일 다운로드 | [file-saver](https://github.com/eligrey/FileSaver.js) |
| 배포 | GitHub Pages + GitHub Actions |

## 🎯 사용 방법

1. **보령 일일마감.xlsx** / **본사 일일마감.xlsx** 각각 파일 선택
2. **대상 월** 선택 (기본 4월)
3. **[월마감 다운로드]** 또는 **[결산보고 다운로드]** 클릭
4. 브라우저 다운로드 폴더에 결과 xlsx 저장됨

## 🗺 결산보고 매핑 규칙

| 결산 행 (E열) | 분류 | 매칭 계정항목 |
|---|---|---|
| 보령 매출 차량매각 | 차량매각 | 폐차매각대금, 폐차매각예치금, 이전매각대금, 이전매각예치금 |
| 보령 매출 부품매각 | 부품매각 | 차량부품대 (입금) |
| 보령 매출 기타 | 기타 | 잡수익, 이자소득, 환입, 환급 |
| 보령 지출 차량매입비 | 차량매입비 | 폐차매입, 이전매입 |
| 보령 지출 급여 | 급여 | 급여 |
| 보령 지출 복리후생 | 복리후생 | 보험료, 복리후생비 |
| 보령 지출 지급수수료 | 지급수수료 | 지급수수료 |
| 보령 지출 운반비 | 운반비 | 운반비 |
| 보령 지출 세금과공과 | 세금과공과 | 세금과공과, 사업소득세 |
| 보령 지출 부품매입비 | 부품매입비 | 차량부품대, 단품매입비 (출금) |
| 보령 지출 차량수리비 | 차량수리비 | 차량유지비 |
| 보령 지출 통신비 | 통신비 | 통신비, 수도광열비 |
| 본사 (유사) | ... | ... |

매핑 변경은 `src/settlement.js`의 `LABEL_MAP` 객체를 수정 후 다시 push하면 자동 재배포됩니다.

## 🔒 개인정보 / 보안

- 업로드한 일일마감 파일은 **브라우저 메모리에서만 처리**됩니다 (서버 전송 없음)
- 결과 파일은 **클라이언트에서 직접 생성**되어 즉시 다운로드
- GitHub Pages 호스팅이지만 백엔드 서버가 전혀 없는 정적 사이트
- 새 탭/창을 닫으면 모든 데이터가 메모리에서 제거됨

## 📝 라이선스

내부 사용용. 외부 배포 시 별도 협의.
