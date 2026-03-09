# 사주 택일

url 에서 택일 데이터를 자동으로 추출하여 Excel 파일로 변환하는 GUI 애플리케이션입니다.

## 기능

- **배치 URL 처리**: 여러 사주 URL을 한 번에 처리
- **자동 데이터 추출**: 웹사이트에서 사주 정보 자동 파싱
- **Excel 변환**: 미리 정의된 템플릿 기반 Excel 파일 생성
- **출력 경로 설정**: 사용자가 원하는 위치에 파일 저장
- **설정 자동 저장**: 마지막 사용한 출력 폴더 기억
- **크로스 플랫폼**: macOS와 Windows 모두 지원

## 설치 및 실행

### 초기 설정 (처음 한 번만)

```bash
make install
```

이 명령어는 다음을 자동으로 수행합니다:

- Python 가상환경 생성 (`.venv`)
- 프로젝트 의존성 설치 (dev 도구 포함)

### GUI 애플리케이션 실행

```bash
make run
```

또는 직접 실행:

```bash
source .venv/bin/activate  # Windows: .venv\Scripts\activate
selectSaju
```

GUI 창이 열리면:

1. URL 입력 영역에 사주 URL을 입력합니다 (한 줄에 하나씩)
2. "저장 폴더" 버튼으로 Excel 파일 저장 위치를 지정합니다
3. "실행" 버튼을 클릭하면 자동으로 데이터를 추출하여 Excel로 변환합니다
4. 완료 메시지가 표시되면 지정한 폴더에서 파일을 확인할 수 있습니다

## 빌드 및 배포

### 실행파일 빌드

```bash
make build
```

**macOS**: `dist/saju_app.app` 생성
**Windows**: `dist/saju_app.exe` 생성

## 프로젝트 구조

```
.
├── Makefile              # 개발 자동화 스크립트
├── README.md             # 프로젝트 문서
├── pyproject.toml        # 패키지 설정 및 의존성
├── src/
│   └── selectSaju/
│       ├── __init__.py
│       ├── main.py       # 진입점
│       ├── saju_app.py   # GUI 애플리케이션
│       ├── fill_saju.py  # 데이터 추출 및 Excel 변환 로직
│       └── templates/
│           └── template.xlsx  # Excel 템플릿 파일
└── tests/
    └── test_main.py      # 테스트 코드
```

## 주요 파일 설명

### saju_app.py

- **tkinter 기반 GUI**: 사용자 친화적 인터페이스
- **설정 저장**: `~/.saju_app_config.json`에 마지막 출력 폴더 경로 저장
- **멀티스레딩**: UI 응답성 유지하며 배치 처리

### fill_saju.py

- **HTML 파싱**: 사주 웹사이트에서 데이터 추출
- **Excel 생성**: 템플릿 기반으로 데이터 채우기
- **importlib.resources**: 패키지에 포함된 템플릿 파일 동적 로드

### pyproject.toml

- **패키지 설정**: setuptools 기반 Python 패키지 관리
- **데이터 포함**: `package-data`로 Excel 템플릿 자동 포함
- **의존성**: openpyxl, requests 등

## 개발 워크플로우

```bash
make test       # 테스트 실행
make lint       # 코드 린팅
make type-check # 타입 체크
make build      # 실행파일 빌드
make clean      # 빌드 파일 정리
```

## 개발 도구

- **패키지 관리**: pip, setuptools, venv
- **빌드**: PyInstaller (크로스 플랫폼 실행파일 생성)
- **코드 품질**: ruff (린팅), mypy (타입 체크)
- **테스트**: pytest
- **스크립트 자동화**: Makefile

## 라이센스

이 프로젝트는 개인용 도구입니다.
