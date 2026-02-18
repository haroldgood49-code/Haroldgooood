"""
엑셀 파일 병합 스크립트
여러 엑셀 파일을 하나로 합칩니다.

사용 방법:
    python merge_excel.py                          # 현재 폴더의 모든 .xlsx 파일 병합
    python merge_excel.py file1.xlsx file2.xlsx    # 특정 파일만 병합
    python merge_excel.py --folder ./data          # 특정 폴더의 엑셀 파일 병합
    python merge_excel.py --sheet-per-file         # 파일별로 시트 분리하여 저장
"""

import argparse
import glob
import os
import sys

import pandas as pd


def get_excel_files(folder: str) -> list[str]:
    """폴더에서 엑셀 파일 목록 반환."""
    xlsx_files = glob.glob(os.path.join(folder, "*.xlsx"))
    xls_files = glob.glob(os.path.join(folder, "*.xls"))
    return sorted(xlsx_files + xls_files)


def merge_into_one_sheet(files: list[str], output_path: str) -> None:
    """모든 파일의 데이터를 하나의 시트로 합칩니다."""
    all_dfs = []

    for file in files:
        print(f"  읽는 중: {file}")
        xl = pd.ExcelFile(file)
        for sheet_name in xl.sheet_names:
            df = xl.parse(sheet_name)
            if df.empty:
                continue
            # 어느 파일/시트에서 왔는지 추적 컬럼 추가 (원하지 않으면 삭제 가능)
            df.insert(0, "_출처파일", os.path.basename(file))
            df.insert(1, "_출처시트", sheet_name)
            all_dfs.append(df)

    if not all_dfs:
        print("데이터가 없습니다.")
        return

    merged = pd.concat(all_dfs, ignore_index=True)
    merged.to_excel(output_path, index=False)
    print(f"\n완료: {output_path} ({len(merged):,}행)")


def merge_into_separate_sheets(files: list[str], output_path: str) -> None:
    """파일별로 시트를 분리하여 하나의 엑셀 파일로 저장합니다."""
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for file in files:
            print(f"  읽는 중: {file}")
            xl = pd.ExcelFile(file)
            base_name = os.path.splitext(os.path.basename(file))[0]

            for sheet_name in xl.sheet_names:
                df = xl.parse(sheet_name)
                if df.empty:
                    continue

                # 시트 이름이 겹치지 않도록 파일명 접두사 추가
                if len(xl.sheet_names) == 1:
                    new_sheet = base_name[:31]  # 엑셀 시트명 최대 31자
                else:
                    new_sheet = f"{base_name[:20]}_{sheet_name}"[:31]

                df.to_excel(writer, sheet_name=new_sheet, index=False)

    print(f"\n완료: {output_path}")


def main():
    parser = argparse.ArgumentParser(description="엑셀 파일 병합 도구")
    parser.add_argument(
        "files",
        nargs="*",
        help="병합할 엑셀 파일 경로 (생략 시 현재 폴더의 모든 엑셀 파일)",
    )
    parser.add_argument(
        "--folder",
        default=".",
        help="엑셀 파일을 찾을 폴더 (기본값: 현재 폴더)",
    )
    parser.add_argument(
        "--output",
        default="merged.xlsx",
        help="출력 파일명 (기본값: merged.xlsx)",
    )
    parser.add_argument(
        "--sheet-per-file",
        action="store_true",
        help="파일별로 시트를 분리하여 저장",
    )
    args = parser.parse_args()

    # 병합할 파일 목록 결정
    if args.files:
        files = args.files
    else:
        files = get_excel_files(args.folder)

    if not files:
        print("엑셀 파일을 찾을 수 없습니다.")
        sys.exit(1)

    print(f"병합할 파일 {len(files)}개:")
    for f in files:
        print(f"  - {f}")
    print()

    if args.sheet_per_file:
        merge_into_separate_sheets(files, args.output)
    else:
        merge_into_one_sheet(files, args.output)


if __name__ == "__main__":
    main()
