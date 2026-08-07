# indd2hwp

Windows에서 InDesign 관련 산출물(PDF, IDML, HTML, RTF, TXT, 이미지)을 한/글 문서(HWP/HWPX)로 변환하는 Tkinter GUI 도구입니다.

## 요구 환경

- Windows
- Python 3.x
- 한컴오피스 한/글 설치
- Python 패키지
  - `PyMuPDF`
  - `pywin32`

```bash
pip install PyMuPDF pywin32
```

## 실행 방법

```bash
python indd2hwp.py
```

또는 `InDesign to HWP 변환기.bat`를 더블클릭해서 실행할 수 있습니다.

## 입력 형식

- PDF
- IDML
- HTML / HTM
- RTF
- TXT
- JPG / JPEG / PNG / BMP / TIFF / GIF

## 변환 방식

- **PDF**: 페이지를 이미지로 렌더링한 뒤 HWP/HWPX에 삽입합니다.
- **IDML**: 텍스트와 일부 서식을 추출해 한/글 문서로 작성합니다.
- **HTML/RTF/TXT**: 한/글에서 직접 열고 다시 저장합니다.
- **이미지**: 이미지를 페이지에 맞춰 삽입합니다.

## 현재 한계

- PDF 변환 결과는 이미지 기반이라 한/글에서 본문 편집이 어렵습니다.
- IDML은 텍스트 중심 추출이라 원본 레이아웃을 완전히 보존하지 않습니다.
- HTML/RTF/TXT 변환 품질은 설치된 한/글 버전과 문서 구조에 영향을 받습니다.

## 후속 저장소

위 한계 중 1번과 2번, 그러니까 레이아웃 보존과 편집 가능한 텍스트가 배타적으로 갈리는 문제를 [pdf2hwpx](https://github.com/YujunOh/pdf2hwpx)에서 다시 풀었습니다.

PDF를 이미지로 굽지 않고 벡터 도형의 좌표를 읽어 HWPX 네이티브 도형으로 옮기고, 그 위에 진짜 텍스트와 수식을 앉힙니다. 한/글을 띄우지 않고 zip과 xml만으로 만들기 때문에 무인 실행도 됩니다.

## 문제 해결

- 한/글 자동화가 처음이면 한/글을 한 번 직접 실행한 뒤 다시 시도하세요.
- 변환 실패 시 오류 로그가 `%TEMP%\indd2hwp_error_*.log`로 저장됩니다.
- 저장 파일이 비어 있거나 생성되지 않으면 한/글 보안 모듈 등록 또는 파일 접근 권한을 확인하세요.
