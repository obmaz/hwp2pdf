# HWP to PDF 일괄 변환기

[![Build EXE](https://github.com/obmaz/hwp2pdf/actions/workflows/build.yml/badge.svg?branch=main)](https://github.com/obmaz/hwp2pdf/actions/workflows/build.yml)

Windows에서 한컴오피스 한글의 Automation 기능으로 HWP 및 HWPX 문서를 PDF로 변환합니다.

## 요구 사항

- Windows 10 또는 11
- 변환할 문서를 열고 PDF로 저장할 수 있는 한컴오피스 한글
- 소스 실행 및 빌드에는 Python 3.11 또는 3.12 사용을 권장합니다. GitHub Actions는 Python 3.11을 사용합니다.

## 사용 방법

1. **파일 추가**로 문서를 선택하거나, 파일 및 폴더를 앱 목록에 끌어 놓습니다. 폴더를 추가하면 하위 문서도 검색합니다.
2. **저장 경로 지정**으로 PDF를 저장할 폴더를 선택합니다. 기본 경로는 Windows에 설정된 바탕 화면입니다.
3. **PDF로 일괄 변환 시작**을 누릅니다. 변환 중 한글에서 파일 접근이나 암호 입력을 요청하면 해당 창에서 응답합니다.

폴더로 추가한 문서는 추가한 폴더 이름과 하위 구조를 저장 위치에 유지합니다. 개별 추가한 문서는 저장 위치 바로 아래에 저장됩니다. 같은 파일을 여러 방식으로 추가하면 처음 등록한 위치를 사용합니다.

같은 이름의 PDF가 이미 있으면 `문서 (2).pdf`, `문서 (3).pdf`처럼 번호를 붙여 저장합니다.

**변환 중단하기**를 누르면 다음 문서부터 건너뜁니다. 원본을 여는 중이었다면 열린 뒤 PDF 저장을 시작하기 전에 멈춥니다. PDF 저장이 이미 시작됐거나 한글 확인 창이 열려 있으면 해당 작업이 끝나거나 확인 창에 응답할 때까지 기다립니다. 변환 중 앱 창을 닫을 때도 같은 방식으로 멈춘 후 종료됩니다.

## 실행 및 빌드

빌드된 `HWP_to_PDF.exe`는 [GitHub Actions의 성공한 빌드](https://github.com/obmaz/hwp2pdf/actions/workflows/build.yml)에서 `HWP_to_PDF_Executable` 아티팩트로 내려받을 수 있습니다. `main` 푸시와 `main` 대상 풀 리퀘스트에서 테스트와 빌드가 실행됩니다.

소스 실행은 저장소 루트에서 다음 명령을 사용합니다.

```powershell
python -m pip install -r requirements.txt
python src/main.py
```

로컬에서 빌드할 때는 터미널에서 `./build_exe.bat`을 실행합니다. 의존성을 이미 설치했다면 `python -m PyInstaller --noconfirm HWP_to_PDF.spec`로도 빌드할 수 있습니다. 결과물은 `dist/HWP_to_PDF.exe`에 생성됩니다.

회귀 테스트에는 한글 설치가 필요하지 않습니다.

```powershell
python -m unittest discover -s tests -v
```

## 문제 해결

- **한글 자동화 초기화 실패**: 한컴오피스 한글을 직접 실행해 초기 설정이나 설치 문제를 확인한 뒤 다시 시도합니다.
- **변환이 멈춘 것처럼 보임**: 작업 표시줄에서 한글의 파일 접근 승인, 암호 입력 또는 문서 오류 창이 열려 있는지 확인합니다. 설치된 버전과 문서 상태에 따라 한글이 파일을 열거나 저장하는 동안 응답을 기다릴 수 있습니다.
- **끌어 놓기가 되지 않음**: 앱과 파일 탐색기를 같은 권한으로 실행하거나 **파일 추가** 버튼을 사용합니다.
