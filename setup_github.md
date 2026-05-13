# GitHub 레포지토리 첫 설정 가이드

## ⚡ 빠른 실행 (3단계)

### 1단계: GitHub에서 빈 레포지토리 만들기

1. https://github.com/new 접속
2. **Repository name**: `ckauto`
3. **Description**: `씨케이오토(주) 결산자동화 - 웹 버전`
4. **Public** 선택 (GitHub Pages 무료)
5. ❌ "Add a README", "Add .gitignore", "Choose a license" 모두 **체크 안함** (이미 있음)
6. **Create repository** 클릭

### 2단계: 로컬 폴더를 푸시

PowerShell에서:

```powershell
cd "C:\Users\KGA-유치훈\OneDrive\바탕 화면\유치훈\서유진\ckauto"

git init
git add .
git commit -m "Initial: 씨케이오토(주) 결산자동화 웹 버전"
git branch -M main

# 자신의 GitHub ID로 변경
git remote add origin https://github.com/<your-github-id>/ckauto.git

git push -u origin main
```

### 3단계: GitHub Pages 활성화

1. GitHub 레포 페이지 → **Settings** → 왼쪽 메뉴 **Pages**
2. **Source**: `GitHub Actions` 선택 (Branch가 아닌 Actions)
3. 자동으로 Actions 워크플로우가 실행됨

**Actions 탭**에서 빌드 진행 상황 확인:
- 🟢 녹색 체크 = 배포 완료
- 🟡 노란색 = 진행 중
- 🔴 빨간색 = 실패 (로그 확인)

배포 성공 후 접속:
**`https://<your-github-id>.github.io/ckauto/`**

## 🔄 코드 수정 후 재배포

수정 → 커밋 → 푸시만 하면 자동 재배포됩니다:

```powershell
git add .
git commit -m "수정 내용 설명"
git push
```

푸시 1~2분 후 사이트에 반영됨.

## 🌐 사용자 정의 도메인 (선택사항)

회사 도메인 (예: `ckauto.com`) 연결 시:
1. **Settings → Pages → Custom domain**에 도메인 입력
2. DNS에 CNAME 레코드 추가 (`<your-github-id>.github.io` 가리키도록)
3. `.github/workflows/deploy.yml`의 `BASE_URL`을 `/`로 변경 (또는 환경변수 삭제)

## 🚨 트러블슈팅

### Actions가 실행 안됨
- Settings → Actions → General → "Allow all actions and reusable workflows" 선택

### 404 오류
- Pages의 Source가 "GitHub Actions"인지 확인
- 첫 배포는 1~2분 소요

### 빌드 실패
- Actions 로그에서 오류 확인
- 보통 `npm ci` 단계에서 발생 → `package-lock.json` 커밋되어 있는지 확인
