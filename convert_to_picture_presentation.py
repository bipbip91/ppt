#!/usr/bin/env python3
"""PPTX 파일을 폴더에 넣으면 자동으로 Picture Presentation으로 변환.

주의:
- Windows + Microsoft PowerPoint 설치 환경에서만 동작합니다.
- COM 자동화를 위해 pywin32가 필요합니다.
"""

from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

PP_SAVE_AS_OPENXML_PICTURE_PRESENTATION = 36


def get_output_path(src: Path, output_dir: Path, suffix: str) -> Path:
    return output_dir / f"{src.stem}{suffix}.pptx"


def list_pptx_files(input_dir: Path, recursive: bool) -> list[Path]:
    pattern = "**/*.pptx" if recursive else "*.pptx"
    return sorted(x.resolve() for x in input_dir.glob(pattern) if x.is_file())


def convert_single_file(app, src: Path, out: Path, overwrite: bool) -> bool:
    if out.exists() and not overwrite:
        print(f"[건너뜀] 이미 변환된 파일: {out.name}")
        return True

    presentation = None
    try:
        print(f"[변환] {src.name} -> {out.name}")
        presentation = app.Presentations.Open(str(src), WithWindow=False)
        presentation.SaveAs(str(out), PP_SAVE_AS_OPENXML_PICTURE_PRESENTATION)
        return True
    except Exception as exc:
        print(f"[실패] {src.name} ({exc})", file=sys.stderr)
        return False
    finally:
        if presentation is not None:
            presentation.Close()


def process_once(app, input_dir: Path, output_dir: Path, suffix: str, recursive: bool, overwrite: bool) -> tuple[int, int]:
    success = 0
    fail = 0

    for src in list_pptx_files(input_dir, recursive=recursive):
        out = get_output_path(src, output_dir, suffix)
        if convert_single_file(app, src, out, overwrite=overwrite):
            success += 1
        else:
            fail += 1

    return success, fail


def watch_and_convert(
    app,
    input_dir: Path,
    output_dir: Path,
    suffix: str,
    recursive: bool,
    overwrite: bool,
    interval: float,
) -> int:
    known_files: dict[Path, float] = {}
    success = 0
    fail = 0

    print(f"[대기] 폴더 감시 시작: {input_dir}")
    print("[대기] PPTX 파일을 넣으면 자동으로 변환합니다. 종료하려면 Ctrl+C")

    try:
        while True:
            for src in list_pptx_files(input_dir, recursive=recursive):
                mtime = src.stat().st_mtime
                previous = known_files.get(src)

                if previous is not None and mtime <= previous:
                    continue

                known_files[src] = mtime
                out = get_output_path(src, output_dir, suffix)
                if convert_single_file(app, src, out, overwrite=overwrite):
                    success += 1
                else:
                    fail += 1

            time.sleep(interval)

    except KeyboardInterrupt:
        print("\n[종료] 감시를 중단합니다.")

    print(f"완료: 성공 {success}건, 실패 {fail}건")
    return 0 if fail == 0 else 2


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="input 폴더에 넣은 PPTX를 Picture Presentation으로 자동 변환합니다.",
    )
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=Path("./input"),
        help="감시/처리할 입력 폴더 (기본값: ./input)",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("./output"),
        help="출력 폴더 (기본값: ./output)",
    )
    parser.add_argument(
        "--recursive",
        action="store_true",
        help="입력 폴더 하위 폴더까지 검색",
    )
    parser.add_argument(
        "--suffix",
        default="_picture",
        help="출력 파일명 접미사 (기본값: _picture)",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="동일 출력 파일이 있으면 덮어쓰기",
    )
    parser.add_argument(
        "--once",
        action="store_true",
        help="감시 모드 대신 1회 일괄 처리 후 종료",
    )
    parser.add_argument(
        "--interval",
        type=float,
        default=2.0,
        help="감시 주기(초), 기본값 2.0",
    )
    return parser


def main() -> int:
    args = build_parser().parse_args()

    input_dir = args.input_dir.expanduser().resolve()
    output_dir = args.output_dir.expanduser().resolve()

    input_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    try:
        import pythoncom
        import win32com.client  # type: ignore
    except ImportError:
        print("[오류] pywin32가 필요합니다. `pip install pywin32` 후 다시 실행하세요.", file=sys.stderr)
        return 1

    pythoncom.CoInitialize()
    app = None

    try:
        app = win32com.client.Dispatch("PowerPoint.Application")
        app.Visible = 1

        if args.once:
            success, fail = process_once(
                app=app,
                input_dir=input_dir,
                output_dir=output_dir,
                suffix=args.suffix,
                recursive=args.recursive,
                overwrite=args.overwrite,
            )
            print(f"완료: 성공 {success}건, 실패 {fail}건")
            return 0 if fail == 0 else 2

        return watch_and_convert(
            app=app,
            input_dir=input_dir,
            output_dir=output_dir,
            suffix=args.suffix,
            recursive=args.recursive,
            overwrite=args.overwrite,
            interval=max(args.interval, 0.5),
        )

    finally:
        if app is not None:
            app.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    raise SystemExit(main())
