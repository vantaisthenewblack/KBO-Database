"""Local administrator menu for the existing KBO collection and loading flow."""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path


WORKSPACE = Path(__file__).resolve().parent


def confirm(message: str) -> bool:
    while True:
        answer = input(f"{message} [y/N]: ").strip().lower()
        if answer in {"y", "yes"}:
            return True
        if answer in {"", "n", "no"}:
            return False
        print("y 또는 n으로 입력하세요.")


def run_script(filename: str, *arguments: str) -> None:
    script = WORKSPACE / filename
    if not script.is_file():
        raise FileNotFoundError(f"실행할 스크립트가 없습니다: {script}")

    result = subprocess.run(
        [sys.executable, str(script), *arguments],
        cwd=WORKSPACE,
        check=False,
    )
    if result.returncode == 0:
        print("작업이 완료되었습니다.")
    else:
        print(f"작업 실패: 종료 코드 {result.returncode}")


def show_sql_workflow() -> None:
    print(
        """
SQL 적재 및 조회 순서
  01~03  스키마 초기 구성. 01은 기존 테이블과 데이터를 삭제하므로 재초기화할 때만 실행.
  04     선택 샘플 데이터. 실제 데이터 보존 환경에서는 실행하지 않음.
  05     21_load_2025_kbo_excel.py가 생성하는 시즌 누적 기록 적재 SQL.
  06~09  경기 결과, 보충 선수 정보, 소속 이력, 특정 경기 상세 자료 적재.
  10~16  조회 및 검증 SQL.
  17     DBA가 실행하는 KBO_DATA_READER 역할 생성 SQL (사용자 계정은 만들지 않음).

05~09 SQL 파일은 SQL Developer에서 내용을 확인한 뒤 Run Script(F5)로 실행하세요.
17번은 CREATE ROLE/권한 부여 권한이 있는 DBA가 실행해야 합니다.
이 메뉴는 SQL 파일을 자동 실행하지 않으며, DB 접속 정보도 저장하지 않습니다.
"""
    )


def show_review_guide() -> None:
    print(
        """
자료 검토 및 수정 안내
  22·23번은 20번 엑셀 생성기와 21번 적재기가 읽는 원본 기록 파일입니다.
  원본을 수정한 뒤 메뉴 3으로 검증하고 적재 SQL을 다시 생성하세요.
  24~26번은 20번이 생성하는 파일이므로 직접 수정해도 다시 생성하면 덮어씁니다.
  27번은 경기 수집 결과 확인용입니다. SQL 06은 이 파일을 자동으로 읽지 않으므로,
  DB 반영은 기존 SQL 적재 절차에 따라 별도로 확인하고 실행해야 합니다.
"""
    )


def show_menu() -> None:
    print(
        """
KBO 관리자 데이터 흐름
  1. KBO 경기 결과 수집 -> 27_kbo_2025_game_results.xlsx
  2. 원본 엑셀로 2025 자료 엑셀 생성 -> 24~26번 파일
  3. 시즌 기록 검증 후 SQL 생성 (DB 변경 없음)
  4. 시즌 누적 기록을 Oracle에 직접 적재
  5. 원본 자료 검토·수정 절차 보기
  6. 나머지 SQL 적재·조회 순서 보기
  0. 종료
"""
    )


def main() -> int:
    while True:
        show_menu()
        choice = input("메뉴 선택: ").strip()

        if choice == "0":
            return 0
        if choice == "1":
            if confirm(
                "KBO에 접속해 경기 결과를 다시 수집하고 "
                "27번 엑셀 파일을 덮어쓸까요?"
            ):
                run_script("19_collect_2025_kbo_games.py")
        elif choice == "2":
            if confirm(
                "KBO 자료를 수집하고 24~26번 엑셀 파일을 생성/덮어쓸까요? "
                "(네트워크 요청이 발생합니다)"
            ):
                run_script("20_build_2025_kbo_excels.py")
        elif choice == "3":
            if confirm(
                "22·23번 원본 엑셀을 검증하고 05번 적재 SQL을 생성/덮어쓸까요?"
            ):
                run_script("21_load_2025_kbo_excel.py", "--sql-only")
        elif choice == "4":
            if confirm(
                "22·23번 원본 엑셀의 시즌 누적 기록을 Oracle에 적재할까요? "
                "기존 적재 스크립트가 검증 후 COMMIT/ROLLBACK을 처리합니다."
            ):
                run_script("21_load_2025_kbo_excel.py")
        elif choice == "5":
            show_review_guide()
        elif choice == "6":
            show_sql_workflow()
        else:
            print("0~6 중에서 선택하세요.")


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (KeyboardInterrupt, EOFError):
        print("\n관리자 메뉴를 종료합니다.")
        raise SystemExit(130)
