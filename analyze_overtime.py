#!/usr/bin/env python3
"""
초과근무 분석 도구
엑셀 파일을 읽어 직원별 초과근무 일수 및 시간을 분석합니다.
"""

import sys
import argparse
import pandas as pd
from tabulate import tabulate


COLUMN_MAP = {
    "순번": "순번",
    "초과근무일지": "초과근무일지",
    "현부서": "현부서",
    "신청당시부서": "신청당시부서",
    "성명": "성명",
    "종별": "종별",
    "시작시간": "시작시간",
    "종료시간": "종료시간",
    "신청 시간합": "신청시간합",
    "확인 시간합": "확인시간합",
    "사유": "사유",
    "신청상태": "신청상태",
    "승인상태": "승인상태",
    "결재상태": "결재상태",
    "삭제여부": "삭제여부",
    "연가 전환여부": "연가전환여부",
}


def load_excel(filepath: str) -> pd.DataFrame:
    """엑셀 파일을 로드하고 컬럼명을 정규화합니다."""
    try:
        df = pd.read_excel(filepath, dtype=str)
    except FileNotFoundError:
        print(f"[오류] 파일을 찾을 수 없습니다: {filepath}")
        sys.exit(1)
    except Exception as e:
        print(f"[오류] 파일을 읽는 중 오류가 발생했습니다: {e}")
        sys.exit(1)

    # 컬럼명 공백 제거 후 매핑
    df.columns = df.columns.str.strip()
    rename = {k: v for k, v in COLUMN_MAP.items() if k in df.columns}
    df = df.rename(columns=rename)
    return df


def preprocess(df: pd.DataFrame, include_deleted: bool, approved_only: bool) -> pd.DataFrame:
    """데이터 전처리 및 필터링."""

    # 삭제 여부 필터
    if not include_deleted and "삭제여부" in df.columns:
        before = len(df)
        df = df[df["삭제여부"].str.strip().str.upper() != "Y"]
        removed = before - len(df)
        if removed:
            print(f"  ※ 삭제된 레코드 {removed}건 제외")

    # 승인 상태 필터
    if approved_only and "승인상태" in df.columns:
        before = len(df)
        df = df[df["승인상태"].str.strip() == "승인"]
        removed = before - len(df)
        if removed:
            print(f"  ※ 미승인 레코드 {removed}건 제외")

    # 날짜 파싱 (초과근무일지 컬럼)
    if "초과근무일지" in df.columns:
        df["날짜"] = pd.to_datetime(df["초과근무일지"].str.strip(), errors="coerce")
    else:
        print("[경고] '초과근무일지' 컬럼을 찾을 수 없습니다.")
        df["날짜"] = pd.NaT

    # 확인시간합 → 숫자 변환
    for col in ["확인시간합", "신청시간합"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    return df


def analyze(df: pd.DataFrame) -> pd.DataFrame:
    """직원별 초과근무 일수 및 시간 집계."""

    group_cols = ["성명"]
    if "현부서" in df.columns:
        group_cols = ["현부서", "성명"]

    # 시간합 컬럼 선택 (확인시간합 우선)
    hours_col = "확인시간합" if "확인시간합" in df.columns else "신청시간합"

    agg: dict = {
        "초과근무일수": ("날짜", lambda x: x.dropna().dt.date.nunique()),
        "총시간합": (hours_col, "sum"),
        "신청건수": ("날짜", "count"),
    }

    if "연가전환여부" in df.columns:
        agg["연가전환건수"] = ("연가전환여부", lambda x: (x.str.strip() == "Y").sum())

    result = df.groupby(group_cols).agg(**agg).reset_index()
    result = result.sort_values(["초과근무일수", "총시간합"], ascending=False)
    return result


def print_summary(df_raw: pd.DataFrame, result: pd.DataFrame, hours_col_label: str):
    """전체 요약 및 직원별 테이블 출력."""

    total_days = result["초과근무일수"].sum()
    total_hours = result["총시간합"].sum()
    total_people = len(result)

    print("\n" + "=" * 60)
    print("  초과근무 분석 결과")
    print("=" * 60)
    print(f"  분석 대상 인원  : {total_people}명")
    print(f"  전체 초과근무   : {int(total_days)}일 (연인원 기준)")
    print(f"  전체 {hours_col_label}: {total_hours:.1f}시간")
    if "날짜" in df_raw.columns:
        dates = df_raw["날짜"].dropna().dt.date
        if len(dates):
            print(f"  기간            : {dates.min()} ~ {dates.max()}")
    print("=" * 60)

    # 컬럼 한글 헤더
    display = result.copy()
    col_rename = {
        "현부서": "부서",
        "성명": "성명",
        "초과근무일수": "초과근무일수",
        "총시간합": f"{hours_col_label}",
        "신청건수": "신청건수",
        "연가전환건수": "연가전환건수",
    }
    display = display.rename(columns=col_rename)

    # 숫자 포맷
    if f"{hours_col_label}" in display.columns:
        display[f"{hours_col_label}"] = display[f"{hours_col_label}"].map(lambda x: f"{x:.1f}")

    print(tabulate(display, headers="keys", tablefmt="rounded_outline", showindex=False))
    print()


def export_result(result: pd.DataFrame, output_path: str):
    """결과를 엑셀로 저장."""
    try:
        result.to_excel(output_path, index=False)
        print(f"  결과 저장 완료: {output_path}")
    except Exception as e:
        print(f"[오류] 결과 저장 실패: {e}")


def main():
    parser = argparse.ArgumentParser(
        description="초과근무 엑셀 파일 분석 도구",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
사용 예시:
  python analyze_overtime.py overtime.xlsx
  python analyze_overtime.py overtime.xlsx --approved-only
  python analyze_overtime.py overtime.xlsx --include-deleted --output result.xlsx
        """,
    )
    parser.add_argument("filepath", help="분석할 엑셀 파일 경로 (.xlsx, .xls)")
    parser.add_argument(
        "--approved-only",
        action="store_true",
        default=False,
        help="승인된 초과근무만 분석 (승인상태 = '승인')",
    )
    parser.add_argument(
        "--include-deleted",
        action="store_true",
        default=False,
        help="삭제 처리된 레코드도 포함하여 분석",
    )
    parser.add_argument(
        "--output",
        metavar="OUTPUT.xlsx",
        help="분석 결과를 엑셀 파일로 저장",
    )
    parser.add_argument(
        "--sheet",
        metavar="SHEET",
        default=0,
        help="읽을 시트 이름 또는 번호 (기본: 첫 번째 시트)",
    )

    args = parser.parse_args()

    print(f"\n[파일 로드 중] {args.filepath}")
    df = load_excel(args.filepath)
    print(f"  총 {len(df)}건 로드 완료, 컬럼 {len(df.columns)}개")

    print("[데이터 전처리 중]")
    df = preprocess(df, include_deleted=args.include_deleted, approved_only=args.approved_only)
    print(f"  필터 후 {len(df)}건")

    if len(df) == 0:
        print("\n[경고] 분석할 데이터가 없습니다.")
        sys.exit(0)

    result = analyze(df)
    hours_label = "확인시간합" if "확인시간합" in df.columns else "신청시간합"
    print_summary(df, result, hours_label)

    if args.output:
        export_result(result, args.output)


if __name__ == "__main__":
    main()
