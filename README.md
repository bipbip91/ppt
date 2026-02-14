# PPTX 자동 변환기 (폴더 감시)

`convert_to_picture_presentation.py`는 **파일명을 직접 입력하지 않아도**,
지정한 `input` 폴더에 `.pptx` 파일을 넣으면 자동으로
PowerPoint **그림 프레젠테이션(Picture Presentation)** 형식으로 변환해 `output` 폴더에 저장합니다.

## 필요 환경

- Windows
- Microsoft PowerPoint 설치
- Python 3.9+
- `pywin32`

```bash
pip install pywin32
```

## 기본 사용법 (자동 감시 모드)

```bash
python convert_to_picture_presentation.py
```

실행하면 다음 폴더를 자동 생성합니다.

- `./input` : 여기에 `.pptx` 파일 넣기
- `./output` : 변환 결과 저장

## 1회 일괄 변환 후 종료

```bash
python convert_to_picture_presentation.py --once
```

## 옵션

- `--input-dir` : 입력 폴더 경로 (기본 `./input`)
- `--output-dir` : 출력 폴더 경로 (기본 `./output`)
- `--recursive` : 입력 폴더 하위 폴더까지 검색
- `--suffix` : 출력 파일명 접미사 (기본 `_picture`)
- `--overwrite` : 기존 출력 파일 덮어쓰기
- `--interval` : 감시 주기(초, 기본 `2.0`)

예시:

```bash
python convert_to_picture_presentation.py --input-dir "D:/ppt/in" --output-dir "D:/ppt/out" --recursive
```
