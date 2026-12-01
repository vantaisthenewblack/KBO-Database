#!/usr/bin/env python
"""Load 2025 KBO seasonal Excel totals into the Oracle KBO schema."""

from __future__ import annotations

import argparse
import getpass
from importlib import import_module
import math
import os
import re
import sys
from datetime import date, datetime
from pathlib import Path
from typing import Optional

import pandas as pd


SEASON_ID = 202501
SEASON_YEAR = 2025
SEASON_TYPE = "정규시즌"
SEASON_START = date(2025, 3, 22)
GAME_AT = datetime(2025, 9, 30, 18, 30, 0)
GAME_ID_BASE = 20259900
EXPECTED_HITTER_ROWS = 398
EXPECTED_PITCHER_ROWS = 281
EXPECTED_OVERLAP_PLAYERS = 94

TEAM_CODE_TO_ID = {
    "LG": 1,
    "OB": 5,
    "두산": 5,
    "SS": 7,
    "삼성": 7,
    "HT": 6,
    "KIA": 6,
    "KT": 2,
    "SK": 3,
    "SSG": 3,
    "LT": 10,
    "롯데": 10,
    "HH": 8,
    "한화": 8,
    "NC": 4,
    "WO": 9,
    "키움": 9,
}

TEAM_NAMES = {
    1: "LG 트윈스",
    2: "KT 위즈",
    3: "SSG 랜더스",
    4: "NC 다이노스",
    5: "두산 베어스",
    6: "KIA 타이거즈",
    7: "삼성 라이온즈",
    8: "한화 이글스",
    9: "키움 히어로즈",
    10: "롯데 자이언츠",
}

TEAM_ALIASES = {
    1: {"LG", "LG트윈스", "LG TWINS"},
    2: {"KT", "KT위즈", "KT WIZ"},
    3: {"SK", "SSG", "SSG랜더스", "SK와이번스"},
    4: {"NC", "NC다이노스", "NC DINOS"},
    5: {"OB", "두산", "두산베어스", "DOOSAN", "DOOSAN BEARS"},
    6: {"HT", "KIA", "KIA타이거즈", "기아", "기아타이거즈"},
    7: {"SS", "삼성", "삼성라이온즈", "SAMSUNG", "SAMSUNG LIONS"},
    8: {"HH", "한화", "한화이글스", "HANWHA", "HANWHA EAGLES"},
    9: {"WO", "키움", "키움히어로즈", "KIWOOM", "KIWOOM HEROES"},
    10: {"LT", "롯데", "롯데자이언츠", "LOTTE", "LOTTE GIANTS"},
}

BALLPARKS = [
    (1, "잠실야구장", "서울특별시 송파구", 25000),
    (2, "고척스카이돔", "서울특별시 구로구", 16813),
    (3, "인천SSG랜더스필드", "인천광역시 미추홀구", 23000),
    (4, "수원KT위즈파크", "경기도 수원시", 20000),
    (5, "대전한화생명볼파크", "대전광역시 중구", 17000),
    (6, "대구삼성라이온즈파크", "대구광역시 수성구", 24000),
    (7, "광주기아챔피언스필드", "광주광역시 북구", 20500),
    (8, "창원NC파크", "경상남도 창원시", 22000),
    (9, "사직야구장", "부산광역시 동래구", 22000),
]

# (team_id, ballpark_id, home_city, founded_date)
TEAM_SEEDS = [
    (1, 1, "서울", date(1990, 3, 15)),
    (2, 4, "수원", date(2013, 1, 17)),
    (3, 3, "인천", date(2000, 3, 31)),
    (4, 8, "창원", date(2011, 3, 31)),
    (5, 1, "서울", date(1982, 1, 15)),
    (6, 7, "광주", date(1982, 1, 30)),
    (7, 6, "대구", date(1982, 2, 3)),
    (8, 5, "대전", date(1985, 3, 8)),
    (9, 2, "서울", date(2008, 3, 24)),
    (10, 9, "부산", date(1982, 2, 12)),
]

POSITION_SEEDS = [
    (1, "투수", "투수"),
    (10, "야수", "지명타자"),
]

HITTER_VALUE_COLUMNS = [
    "PA",
    "AB",
    "H",
    "DOUBLES",
    "TRIPLES",
    "HR",
    "RBI",
    "RUNS",
    "BB",
    "HBP",
    "SO",
    "SH",
    "SF",
    "SB",
    "CS",
    "GIDP",
    "ERRORS",
]

PITCHER_VALUE_COLUMNS = [
    "OUTS_RECORDED",
    "BATTERS_FACED",
    "PITCH_COUNT",
    "HITS_ALLOWED",
    "HR_ALLOWED",
    "BB_ALLOWED",
    "HBP_ALLOWED",
    "STRIKEOUTS",
    "RUNS_ALLOWED",
    "EARNED_RUNS",
    "DECISION",
]

MIXED_IP_PATTERN = re.compile(r"^(\d+)\s+([12])/3$")
FRACTION_IP_PATTERN = re.compile(r"^([12])/3$")
WHOLE_IP_PATTERN = re.compile(r"^(\d+)(?:\.0+)?$")


def normalize_team_label(value: object) -> str:
    return re.sub(r"\s+", "", str(value)).upper()


def team_id_for_row(row: pd.Series) -> int:
    code = row.get("teamCode")
    if pd.notna(code):
        normalized_code = normalize_team_label(code)
        if normalized_code in TEAM_CODE_TO_ID:
            return TEAM_CODE_TO_ID[normalized_code]

    for column in ("팀명", "teamName"):
        label = row.get(column)
        if pd.notna(label):
            normalized_label = normalize_team_label(label)
            if normalized_label in TEAM_CODE_TO_ID:
                return TEAM_CODE_TO_ID[normalized_label]

    raise ValueError(
        "구단을 매핑할 수 없습니다: "
        f"teamCode={row.get('teamCode')!r}, "
        f"팀명={row.get('팀명')!r}, teamName={row.get('teamName')!r}"
    )


def integer_value(value: object, field: str, default: int = 0) -> int:
    if pd.isna(value):
        return default
    numeric = float(value)
    if not math.isfinite(numeric) or not numeric.is_integer():
        raise ValueError(f"{field} 값은 정수여야 합니다: {value!r}")
    return int(numeric)


def nullable_integer(value: object, field: str) -> Optional[int]:
    if pd.isna(value):
        return None
    return integer_value(value, field)


def outs_from_ip(value: object) -> int:
    if pd.isna(value):
        raise ValueError("IP 값이 NULL입니다.")
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        numeric = float(value)
        if not math.isfinite(numeric) or not numeric.is_integer():
            raise ValueError(f"정수 또는 분수 형식 IP가 아닙니다: {value!r}")
        return int(numeric) * 3

    text = str(value).strip()
    mixed = MIXED_IP_PATTERN.fullmatch(text)
    if mixed:
        return int(mixed.group(1)) * 3 + int(mixed.group(2))
    fraction = FRACTION_IP_PATTERN.fullmatch(text)
    if fraction:
        return int(fraction.group(1))
    whole = WHOLE_IP_PATTERN.fullmatch(text)
    if whole:
        return int(whole.group(1)) * 3
    raise ValueError(f"지원하지 않는 IP 형식입니다: {value!r}")


def find_workbooks(script_dir: Path) -> tuple[Path, Path]:
    filenames = (
        "22_kbo_hitter_stats_2000_2025.xlsx",
        "23_kbo_pitcher_stats_2000_2025.xlsx",
    )
    for directory in (script_dir, script_dir.parent):
        paths = tuple(directory / filename for filename in filenames)
        if all(path.is_file() for path in paths):
            return paths[0], paths[1]
    raise FileNotFoundError(
        "다음 파일을 스크립트 폴더 또는 상위 폴더에 두어야 합니다: "
        + ", ".join(filenames)
    )


def read_2025_frame(path: Path, label: str, expected_rows: int) -> pd.DataFrame:
    frame = pd.read_excel(path, sheet_name="Sheet1", engine="openpyxl")
    required = {"year", "playerId", "선수명"}
    missing = required - set(frame.columns)
    if missing:
        raise ValueError(f"{path.name}에 필수 열이 없습니다: {sorted(missing)}")

    frame["year"] = pd.to_numeric(frame["year"], errors="coerce")
    selected = frame.loc[frame["year"].eq(SEASON_YEAR)].copy()
    if len(selected) != expected_rows:
        raise ValueError(
            f"{label} 2025 행 수가 예상과 다릅니다: "
            f"{len(selected)}행 (기대 {expected_rows}행)"
        )
    if selected["playerId"].isna().any() or selected["선수명"].isna().any():
        raise ValueError(f"{label}에 playerId 또는 선수명이 비어 있는 행이 있습니다.")
    selected["playerId"] = selected["playerId"].map(
        lambda value: integer_value(value, "playerId")
    )
    selected["TEAM_ID"] = selected.apply(team_id_for_row, axis=1)
    if selected["playerId"].duplicated().any():
        duplicate_ids = selected.loc[
            selected["playerId"].duplicated(keep=False), "playerId"
        ].tolist()
        raise ValueError(f"{label} 2025 데이터에 중복 playerId가 있습니다: {duplicate_ids[:20]}")
    return selected


def prepare_hitter_rows(frame: pd.DataFrame) -> list[dict[str, object]]:
    source_columns = {
        "DOUBLES": "2B",
        "TRIPLES": "3B",
        "RUNS": "R",
        "SH": "SAC",
        "ERRORS": "E",
    }
    rows: list[dict[str, object]] = []
    violations: list[str] = []

    for _, source in frame.iterrows():
        values: dict[str, int | None] = {}
        for column in HITTER_VALUE_COLUMNS:
            if column == "GIDP":
                values[column] = None
                continue
            source_column = source_columns.get(column, column)
            values[column] = integer_value(
                source.get(source_column), source_column, default=0
            )

        pa = int(values["PA"] or 0)
        ab = int(values["AB"] or 0)
        hits = int(values["H"] or 0)
        doubles = int(values["DOUBLES"] or 0)
        triples = int(values["TRIPLES"] or 0)
        home_runs = int(values["HR"] or 0)
        player_id = int(source["playerId"])
        team_id = int(source["TEAM_ID"])

        errors: list[str] = []
        if not (home_runs <= hits <= ab <= pa):
            errors.append(f"HR={home_runs}, H={hits}, AB={ab}, PA={pa}")
        if doubles + triples + home_runs > hits:
            errors.append(
                f"2B+3B+HR={doubles + triples + home_runs} > H={hits}"
            )
        for column, value in values.items():
            if value is not None and (value < 0 or value > 999):
                errors.append(f"{column}={value} 범위 초과")
        if errors:
            violations.append(f"playerId={player_id}: " + "; ".join(errors))

        rows.append(
            {
                "GAME_ID": GAME_ID_BASE + team_id,
                "PLAYER_ID": player_id,
                "TEAM_ID": team_id,
                "FIELD_POSITION_ID": None,
                **values,
            }
        )

    print(f"타자 기록 CHECK 사전 검증 위반: {len(violations)}건")
    if violations:
        for violation in violations[:20]:
            print(f"  - {violation}")
        if len(violations) > 20:
            print(f"  - 나머지 {len(violations) - 20}건은 생략")
        raise ValueError("타자 기록이 CHECK 제약을 위반하여 적재를 중단합니다.")
    return rows


def prepare_pitcher_rows(frame: pd.DataFrame) -> list[dict[str, object]]:
    source_columns = {
        "HITS_ALLOWED": "H",
        "HR_ALLOWED": "HR",
        "BB_ALLOWED": "BB",
        "HBP_ALLOWED": "HBP",
        "STRIKEOUTS": "SO",
        "RUNS_ALLOWED": "R",
        "EARNED_RUNS": "ER",
    }
    rows: list[dict[str, object]] = []
    violations: list[str] = []

    for _, source in frame.iterrows():
        outs = outs_from_ip(source["IP"])
        values: dict[str, object] = {
            "OUTS_RECORDED": outs,
            "BATTERS_FACED": nullable_integer(source.get("TBF"), "TBF"),
            "PITCH_COUNT": None,
            "IS_STARTER": "N",
            "DECISION": "없음",
        }
        for target, source_column in source_columns.items():
            values[target] = integer_value(
                source.get(source_column), source_column, default=0
            )

        errors: list[str] = []
        for column, value in values.items():
            if isinstance(value, int) and (value < 0 or value > 999):
                errors.append(f"{column}={value} 범위 초과")
        if int(values["EARNED_RUNS"]) > int(values["RUNS_ALLOWED"]):
            errors.append(
                f"ER={values['EARNED_RUNS']} > R={values['RUNS_ALLOWED']}"
            )
        if errors:
            violations.append(
                f"playerId={int(source['playerId'])}: " + "; ".join(errors)
            )

        team_id = int(source["TEAM_ID"])
        rows.append(
            {
                "GAME_ID": GAME_ID_BASE + team_id,
                "PLAYER_ID": int(source["playerId"]),
                "TEAM_ID": team_id,
                **values,
            }
        )

    print(f"투수 기록 수치 사전 검증 위반: {len(violations)}건")
    if violations:
        for violation in violations[:20]:
            print(f"  - {violation}")
        raise ValueError("투수 기록이 CHECK 제약을 위반하여 적재를 중단합니다.")
    return rows


def prepare_player_rows(
    hitters: pd.DataFrame, pitchers: pd.DataFrame
) -> list[dict[str, object]]:
    hitter_by_id = {
        int(row["playerId"]): row for _, row in hitters.iterrows()
    }
    pitcher_by_id = {
        int(row["playerId"]): row for _, row in pitchers.iterrows()
    }
    overlap = set(hitter_by_id) & set(pitcher_by_id)
    if len(overlap) != EXPECTED_OVERLAP_PLAYERS:
        raise ValueError(
            f"양쪽 파일의 중복 선수 수가 예상과 다릅니다: "
            f"{len(overlap)}명 (기대 {EXPECTED_OVERLAP_PLAYERS}명)"
        )

    for player_id in overlap:
        hitter = hitter_by_id[player_id]
        pitcher = pitcher_by_id[player_id]
        if str(hitter["선수명"]).strip() != str(pitcher["선수명"]).strip():
            raise ValueError(f"playerId={player_id}의 선수명이 두 파일에서 다릅니다.")
        if int(hitter["TEAM_ID"]) != int(pitcher["TEAM_ID"]):
            raise ValueError(f"playerId={player_id}의 구단이 두 파일에서 다릅니다.")

    rows: list[dict[str, object]] = []
    for player_id in sorted(set(hitter_by_id) | set(pitcher_by_id)):
        hitter = hitter_by_id.get(player_id)
        pitcher = pitcher_by_id.get(player_id)
        source = hitter if hitter is not None else pitcher
        assert source is not None
        player_name = str(source["선수명"]).strip()
        if len(player_name) > 50:
            raise ValueError(f"playerId={player_id}의 선수명이 50자를 초과합니다.")

        # A player with zero PA is classified as a pitcher per the import rule.
        is_pitcher = hitter is None or int(hitter["PA"]) == 0
        rows.append(
            {
                "PLAYER_ID": player_id,
                "MAIN_POSITION_ID": 1 if is_pitcher else 10,
                "PLAYER_NAME": player_name,
                "BIRTH_DATE": date(1995, 1, 1),
                "HEIGHT_CM": None,
                "WEIGHT_KG": None,
                "THROW_HAND": None,
                "BAT_HAND": None,
            }
        )
    return rows


def prepare_history_rows(
    hitters: pd.DataFrame, pitchers: pd.DataFrame
) -> list[dict[str, object]]:
    teams: dict[int, int] = {}
    for frame in (hitters, pitchers):
        for _, row in frame.iterrows():
            player_id = int(row["playerId"])
            team_id = int(row["TEAM_ID"])
            previous = teams.get(player_id)
            if previous is not None and previous != team_id:
                raise ValueError(
                    f"playerId={player_id}의 2025 구단이 두 파일에서 다릅니다."
                )
            teams[player_id] = team_id

    return [
        {
            "PLAYER_ID": player_id,
            "START_DATE": SEASON_START,
            "TEAM_ID": team_id,
            "END_DATE": None,
            "UNIFORM_NO": None,
        }
        for player_id, team_id in sorted(teams.items())
    ]


def prepare_game_rows() -> list[dict[str, object]]:
    park_by_team = {team_id: park_id for team_id, park_id, _, _ in TEAM_SEEDS}
    rows = []
    for team_id in range(1, 11):
        away_team_id = 2 if team_id == 1 else 1
        rows.append(
            {
                "GAME_ID": GAME_ID_BASE + team_id,
                "SEASON_ID": SEASON_ID,
                "BALLPARK_ID": park_by_team[team_id],
                "HOME_TEAM_ID": team_id,
                "AWAY_TEAM_ID": away_team_id,
                "GAME_AT": GAME_AT,
                "GAME_STATUS": "종료",
                "ATTENDANCE": None,
                "DURATION_MIN": None,
            }
        )
    return rows


def sql_literal(value: object) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, datetime):
        return "TIMESTAMP '" + value.strftime("%Y-%m-%d %H:%M:%S") + "'"
    if isinstance(value, date):
        return "DATE '" + value.isoformat() + "'"
    if isinstance(value, bool):
        return "'Y'" if value else "'N'"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if not math.isfinite(value):
            return "NULL"
        return format(value, ".15g")
    return "'" + str(value).replace("'", "''") + "'"


def merge_sql(
    table: str,
    columns: list[str],
    key_columns: list[str],
    values: dict[str, object] | tuple[object, ...],
    bind_mode: bool = False,
    update_matched: bool = True,
) -> str:
    if isinstance(values, dict):
        ordered_values = [values[column] for column in columns]
    else:
        ordered_values = list(values)
    aliases = ", ".join(
        f":{column} AS {column}" if bind_mode else
        f"{sql_literal(value)} AS {column}"
        for column, value in zip(columns, ordered_values)
    )
    on_clause = " AND ".join(f"T.{column} = S.{column}" for column in key_columns)
    non_key_columns = [column for column in columns if column not in key_columns]
    matched = ""
    if non_key_columns and update_matched:
        matched = (
            "\nWHEN MATCHED THEN UPDATE SET "
            + ", ".join(f"T.{column} = S.{column}" for column in non_key_columns)
        )
    return (
        f"MERGE INTO {table} T\n"
        f"USING (SELECT {aliases} FROM DUAL) S\n"
        f"ON ({on_clause})"
        f"{matched}\n"
        f"WHEN NOT MATCHED THEN INSERT ({', '.join(columns)})\n"
        f"VALUES ({', '.join('S.' + column for column in columns)})"
    )


def team_name_sql_guard() -> str:
    clauses = []
    normalized = "UPPER(REPLACE(TEAM_NAME, ' ', ''))"
    for team_id, aliases in TEAM_ALIASES.items():
        sql_aliases = ", ".join(
            sql_literal(normalize_team_label(alias)) for alias in sorted(aliases)
        )
        clauses.append(
            f"(TEAM_ID = {team_id} AND {normalized} NOT IN ({sql_aliases}))"
        )
        clauses.append(
            f"({normalized} IN ({sql_aliases}) AND TEAM_ID <> {team_id})"
        )
    return " OR ".join(clauses)


def build_preflight_block(
    player_ids: list[int], games: list[dict[str, object]]
) -> str:
    ids_sql = ", ".join(str(player_id) for player_id in player_ids)
    game_conditions = []
    for game in games:
        game_conditions.append(
            "("
            f"GAME_ID = {game['GAME_ID']} "
            f"AND SEASON_ID = {game['SEASON_ID']} "
            f"AND BALLPARK_ID = {game['BALLPARK_ID']} "
            f"AND HOME_TEAM_ID = {game['HOME_TEAM_ID']} "
            f"AND AWAY_TEAM_ID = {game['AWAY_TEAM_ID']} "
            "AND GAME_AT = TIMESTAMP '2025-09-30 18:30:00' "
            "AND GAME_STATUS = '종료'"
            ")"
        )
    return f"""DECLARE
    L_COUNT PLS_INTEGER;
BEGIN
    SELECT COUNT(*) INTO L_COUNT
      FROM KBO_TEAM
     WHERE {team_name_sql_guard()};
    IF L_COUNT > 0 THEN
        RAISE_APPLICATION_ERROR(-20010,
            'TEAM_ID가 요청 매핑과 충돌합니다. KBO_TEAM 기준정보를 확인하세요.');
    END IF;

    SELECT COUNT(*) INTO L_COUNT
      FROM KBO_SEASON
     WHERE (SEASON_ID = {SEASON_ID}
            AND (SEASON_YEAR <> {SEASON_YEAR}
                 OR SEASON_TYPE <> '{SEASON_TYPE}'))
        OR (SEASON_YEAR = {SEASON_YEAR}
            AND SEASON_TYPE = '{SEASON_TYPE}'
            AND SEASON_ID <> {SEASON_ID});
    IF L_COUNT > 0 THEN
        RAISE_APPLICATION_ERROR(-20011,
            '2025 정규시즌 SEASON_ID가 {SEASON_ID}와 충돌합니다.');
    END IF;

    SELECT COUNT(*) INTO L_COUNT
      FROM KBO_POSITION
     WHERE (POSITION_ID = 1 AND
            (POSITION_TYPE <> '투수' OR POSITION_NAME <> '투수'))
        OR (POSITION_ID = 10 AND
            (POSITION_TYPE <> '야수' OR POSITION_NAME <> '지명타자'));
    IF L_COUNT > 0 THEN
        RAISE_APPLICATION_ERROR(-20012,
            'KBO_POSITION의 ID 1 또는 10이 요청 포지션과 충돌합니다.');
    END IF;

    SELECT COUNT(*) INTO L_COUNT
      FROM KBO_PLAYER_TEAM_HIST
     WHERE PLAYER_ID IN ({ids_sql})
       AND ((START_DATE > DATE '2025-03-22')
         OR (START_DATE < DATE '2025-03-22'
             AND END_DATE IS NOT NULL
             AND END_DATE >= DATE '2025-03-22'));
    IF L_COUNT > 0 THEN
        RAISE_APPLICATION_ERROR(-20013,
            '선수 소속이력에 2025-03-22 이후와 겹치는 기존 기간이 있습니다.');
    END IF;

    SELECT COUNT(*) INTO L_COUNT
      FROM KBO_GAME
     WHERE GAME_ID BETWEEN {GAME_ID_BASE + 1} AND {GAME_ID_BASE + 10}
       AND NOT ({' OR '.join(game_conditions)});
    IF L_COUNT > 0 THEN
        RAISE_APPLICATION_ERROR(-20014,
            '집계용 GAME_ID 범위에 다른 경기 데이터가 이미 존재합니다.');
    END IF;
END;
/
"""


def reference_merge_statements() -> list[str]:
    statements = [
        merge_sql(
            "KBO_SEASON",
            ["SEASON_ID", "SEASON_YEAR", "SEASON_TYPE", "START_DATE", "END_DATE"],
            ["SEASON_ID"],
            {
                "SEASON_ID": SEASON_ID,
                "SEASON_YEAR": SEASON_YEAR,
                "SEASON_TYPE": SEASON_TYPE,
                "START_DATE": SEASON_START,
                "END_DATE": date(2025, 9, 30),
            },
            update_matched=False,
        )
    ]
    for ballpark_id, name, location, capacity in BALLPARKS:
        statements.append(
            merge_sql(
                "KBO_BALLPARK",
                ["BALLPARK_ID", "BALLPARK_NAME", "LOCATION", "CAPACITY"],
                ["BALLPARK_ID"],
                {
                    "BALLPARK_ID": ballpark_id,
                    "BALLPARK_NAME": name,
                    "LOCATION": location,
                    "CAPACITY": capacity,
                },
                update_matched=False,
            )
        )
    for team_id, park_id, city, founded in TEAM_SEEDS:
        statements.append(
            merge_sql(
                "KBO_TEAM",
                [
                    "TEAM_ID",
                    "HOME_BALLPARK_ID",
                    "TEAM_NAME",
                    "HOME_CITY",
                    "FOUNDED_DATE",
                ],
                ["TEAM_ID"],
                {
                    "TEAM_ID": team_id,
                    "HOME_BALLPARK_ID": park_id,
                    "TEAM_NAME": TEAM_NAMES[team_id],
                    "HOME_CITY": city,
                    "FOUNDED_DATE": founded,
                },
                update_matched=False,
            )
        )
    for position_id, position_type, position_name in POSITION_SEEDS:
        statements.append(
            merge_sql(
                "KBO_POSITION",
                ["POSITION_ID", "POSITION_TYPE", "POSITION_NAME"],
                ["POSITION_ID"],
                {
                    "POSITION_ID": position_id,
                    "POSITION_TYPE": position_type,
                    "POSITION_NAME": position_name,
                },
                update_matched=False,
            )
        )
    return statements


def build_verification_block(player_ids: list[int]) -> str:
    ids_sql = ", ".join(str(player_id) for player_id in player_ids)
    return f"""DECLARE
    L_COUNT PLS_INTEGER;
BEGIN
    SELECT COUNT(*) INTO L_COUNT FROM KBO_GAME
     WHERE GAME_ID BETWEEN {GAME_ID_BASE + 1} AND {GAME_ID_BASE + 10};
    IF L_COUNT <> 10 THEN
        RAISE_APPLICATION_ERROR(-20020, '기준 경기 건수가 10건이 아닙니다.');
    END IF;

    SELECT COUNT(*) INTO L_COUNT FROM KBO_BATTER_STATS
     WHERE GAME_ID BETWEEN {GAME_ID_BASE + 1} AND {GAME_ID_BASE + 10};
    IF L_COUNT <> {EXPECTED_HITTER_ROWS} THEN
        RAISE_APPLICATION_ERROR(-20021, '타자 기록 건수가 {EXPECTED_HITTER_ROWS}건이 아닙니다.');
    END IF;

    SELECT COUNT(*) INTO L_COUNT FROM KBO_PITCHER_STATS
     WHERE GAME_ID BETWEEN {GAME_ID_BASE + 1} AND {GAME_ID_BASE + 10};
    IF L_COUNT <> {EXPECTED_PITCHER_ROWS} THEN
        RAISE_APPLICATION_ERROR(-20022, '투수 기록 건수가 {EXPECTED_PITCHER_ROWS}건이 아닙니다.');
    END IF;

    SELECT COUNT(*) INTO L_COUNT FROM KBO_PLAYER_TEAM_HIST
     WHERE PLAYER_ID IN ({ids_sql})
       AND START_DATE = DATE '2025-03-22';
    IF L_COUNT <> {len(player_ids)} THEN
        RAISE_APPLICATION_ERROR(-20023, '2025 선수 소속이력 건수가 예상과 다릅니다.');
    END IF;
END;
/
"""


def build_sql_backup(
    script_dir: Path,
    player_rows: list[dict[str, object]],
    history_rows: list[dict[str, object]],
    game_rows: list[dict[str, object]],
    hitter_rows: list[dict[str, object]],
    pitcher_rows: list[dict[str, object]],
) -> Path:
    lines = [
        "SET DEFINE OFF",
        "SET SERVEROUTPUT ON",
        "WHENEVER SQLERROR EXIT SQL.SQLCODE ROLLBACK",
        "",
        "-- Generated from the provided 2025 rows in Sheet1.",
        "-- Preserve current database TEAM_IDs; existing reference and player rows are not overwritten.",
        "-- Run 03_structure_indexes_and_views.sql before loading so scoreless aggregate games do not affect standings.",
        build_preflight_block(
            [int(row["PLAYER_ID"]) for row in player_rows], game_rows
        ).rstrip(),
        "",
    ]
    lines.extend(statement + ";" for statement in reference_merge_statements())
    lines.extend(
        [
            "",
            "-- Close older open affiliations before inserting the 2025 current-team rows.",
            "UPDATE KBO_PLAYER_TEAM_HIST",
            "   SET END_DATE = DATE '2025-03-21'",
            f" WHERE PLAYER_ID IN ({', '.join(str(int(row['PLAYER_ID'])) for row in player_rows)})",
            "   AND END_DATE IS NULL",
            "   AND START_DATE < DATE '2025-03-22';",
            "",
        ]
    )

    player_columns = [
        "PLAYER_ID",
        "MAIN_POSITION_ID",
        "PLAYER_NAME",
        "BIRTH_DATE",
        "HEIGHT_CM",
        "WEIGHT_KG",
        "THROW_HAND",
        "BAT_HAND",
    ]
    lines.extend(
        merge_sql(
            "KBO_PLAYER",
            player_columns,
            ["PLAYER_ID"],
            row,
            update_matched=False,
        )
        + ";"
        for row in player_rows
    )
    lines.append("")

    history_columns = [
        "PLAYER_ID",
        "START_DATE",
        "TEAM_ID",
        "END_DATE",
        "UNIFORM_NO",
    ]
    lines.extend(
        merge_sql(
            "KBO_PLAYER_TEAM_HIST", history_columns, ["PLAYER_ID", "START_DATE"], row
        )
        + ";"
        for row in history_rows
    )
    lines.append("")

    game_columns = [
        "GAME_ID",
        "SEASON_ID",
        "BALLPARK_ID",
        "HOME_TEAM_ID",
        "AWAY_TEAM_ID",
        "GAME_AT",
        "GAME_STATUS",
        "ATTENDANCE",
        "DURATION_MIN",
    ]
    lines.extend(
        merge_sql("KBO_GAME", game_columns, ["GAME_ID"], row) + ";"
        for row in game_rows
    )
    lines.append("")

    batter_columns = [
        "GAME_ID",
        "PLAYER_ID",
        "TEAM_ID",
        "FIELD_POSITION_ID",
        *HITTER_VALUE_COLUMNS,
    ]
    lines.extend(
        merge_sql(
            "KBO_BATTER_STATS", batter_columns, ["GAME_ID", "PLAYER_ID"], row
        )
        + ";"
        for row in hitter_rows
    )
    lines.append("")

    pitcher_columns = [
        "GAME_ID",
        "PLAYER_ID",
        "TEAM_ID",
        "IS_STARTER",
        *PITCHER_VALUE_COLUMNS,
    ]
    lines.extend(
        merge_sql(
            "KBO_PITCHER_STATS", pitcher_columns, ["GAME_ID", "PLAYER_ID"], row
        )
        + ";"
        for row in pitcher_rows
    )
    lines.extend(
        [
            "",
            build_verification_block(
                [int(row["PLAYER_ID"]) for row in player_rows]
            ).rstrip(),
            "",
            "COMMIT;",
            "",
        ]
    )
    output = script_dir / "05_load_2025_excel_data.sql"
    output.write_text("\n".join(lines), encoding="utf-8")
    return output


def normalize_db_team_name(value: str) -> str:
    return normalize_team_label(value)


def db_team_name_matches(team_id: int, team_name: str) -> bool:
    normalized_aliases = {
        normalize_db_team_name(alias) for alias in TEAM_ALIASES[team_id]
    }
    return normalize_db_team_name(team_name) in normalized_aliases


def database_preflight(cursor: object, player_rows: list[dict[str, object]], game_rows: list[dict[str, object]]) -> None:
    cursor.execute(
        "SELECT SEASON_YEAR, SEASON_TYPE FROM KBO_SEASON WHERE SEASON_ID = :id",
        id=SEASON_ID,
    )
    season = cursor.fetchone()
    if season and (int(season[0]) != SEASON_YEAR or season[1] != SEASON_TYPE):
        raise RuntimeError(f"SEASON_ID={SEASON_ID}가 다른 시즌에 이미 사용 중입니다.")
    cursor.execute(
        "SELECT SEASON_ID FROM KBO_SEASON "
        "WHERE SEASON_YEAR = :year AND SEASON_TYPE = :season_type",
        year=SEASON_YEAR,
        season_type=SEASON_TYPE,
    )
    existing_season_id = cursor.fetchone()
    if existing_season_id and int(existing_season_id[0]) != SEASON_ID:
        raise RuntimeError(
            f"2025 정규시즌이 이미 SEASON_ID={existing_season_id[0]}로 존재합니다."
        )

    cursor.execute("SELECT TEAM_ID, TEAM_NAME FROM KBO_TEAM")
    team_conflicts = []
    for team_id_value, team_name in cursor.fetchall():
        team_id = int(team_id_value)
        expected_id = next(
            (
                expected
                for expected, aliases in TEAM_ALIASES.items()
                if normalize_db_team_name(team_name)
                in {normalize_db_team_name(alias) for alias in aliases}
            ),
            None,
        )
        if team_id in TEAM_ALIASES and not db_team_name_matches(team_id, team_name):
            team_conflicts.append(
                f"TEAM_ID={team_id}, TEAM_NAME={team_name!r}, "
                f"기대 구단={TEAM_NAMES[team_id]}"
            )
        elif expected_id is not None and expected_id != team_id:
            team_conflicts.append(
                f"TEAM_NAME={team_name!r}은 TEAM_ID={expected_id}이어야 하나 "
                f"현재 {team_id}입니다."
            )
    if team_conflicts:
        raise RuntimeError(
            "기존 KBO_TEAM이 요청 매핑과 충돌합니다. 자동으로 팀 ID를 변경하지 않습니다:\n  "
            + "\n  ".join(team_conflicts)
        )

    cursor.execute(
        "SELECT POSITION_ID, POSITION_TYPE, POSITION_NAME FROM KBO_POSITION "
        "WHERE POSITION_ID IN (1, 10)"
    )
    expected_positions = {1: ("투수", "투수"), 10: ("야수", "지명타자")}
    for position_id_value, position_type, position_name in cursor.fetchall():
        position_id = int(position_id_value)
        if (position_type, position_name) != expected_positions[position_id]:
            raise RuntimeError(
                f"POSITION_ID={position_id} 기준정보가 요청값과 충돌합니다."
            )

    player_ids = [int(row["PLAYER_ID"]) for row in player_rows]
    ids_sql = ", ".join(str(player_id) for player_id in player_ids)
    cursor.execute(
        "SELECT PLAYER_ID, START_DATE, END_DATE FROM KBO_PLAYER_TEAM_HIST "
        f"WHERE PLAYER_ID IN ({ids_sql})"
    )
    conflicting_history = []
    for player_id, start_date, end_date in cursor.fetchall():
        start = start_date.date() if isinstance(start_date, datetime) else start_date
        end = end_date.date() if isinstance(end_date, datetime) else end_date
        if start > SEASON_START or (
            start < SEASON_START and end is not None and end >= SEASON_START
        ):
            conflicting_history.append(int(player_id))
    if conflicting_history:
        raise RuntimeError(
            "2025-03-22 소속이력과 겹치는 기존 기간이 있습니다: "
            + ", ".join(map(str, sorted(set(conflicting_history))[:20]))
        )

    expected_games = {int(row["GAME_ID"]): row for row in game_rows}
    cursor.execute(
        "SELECT GAME_ID, SEASON_ID, BALLPARK_ID, HOME_TEAM_ID, AWAY_TEAM_ID, "
        "GAME_AT, GAME_STATUS FROM KBO_GAME "
        "WHERE GAME_ID BETWEEN :first_id AND :last_id",
        first_id=GAME_ID_BASE + 1,
        last_id=GAME_ID_BASE + 10,
    )
    for existing in cursor.fetchall():
        game_id = int(existing[0])
        expected = expected_games[game_id]
        actual_timestamp = existing[5]
        if not isinstance(actual_timestamp, datetime):
            actual_timestamp = actual_timestamp.to_pydatetime()
        values = (
            int(existing[1]),
            int(existing[2]),
            int(existing[3]),
            int(existing[4]),
            actual_timestamp,
            existing[6],
        )
        expected_values = (
            int(expected["SEASON_ID"]),
            int(expected["BALLPARK_ID"]),
            int(expected["HOME_TEAM_ID"]),
            int(expected["AWAY_TEAM_ID"]),
            expected["GAME_AT"],
            expected["GAME_STATUS"],
        )
        if values != expected_values:
            raise RuntimeError(
                f"GAME_ID={game_id}가 다른 경기로 이미 사용 중입니다."
            )


def database_merge_sql(
    table: str,
    columns: list[str],
    key_columns: list[str],
    update_matched: bool = True,
) -> str:
    return merge_sql(
        table,
        columns,
        key_columns,
        {column: None for column in columns},
        bind_mode=True,
        update_matched=update_matched,
    )


def ensure_reference_data(cursor: object) -> None:
    cursor.executemany(
        database_merge_sql(
            "KBO_SEASON",
            ["SEASON_ID", "SEASON_YEAR", "SEASON_TYPE", "START_DATE", "END_DATE"],
            ["SEASON_ID"],
            update_matched=False,
        ),
        [
            {
                "SEASON_ID": SEASON_ID,
                "SEASON_YEAR": SEASON_YEAR,
                "SEASON_TYPE": SEASON_TYPE,
                "START_DATE": SEASON_START,
                "END_DATE": date(2025, 9, 30),
            }
        ],
    )
    cursor.executemany(
        database_merge_sql(
            "KBO_BALLPARK",
            ["BALLPARK_ID", "BALLPARK_NAME", "LOCATION", "CAPACITY"],
            ["BALLPARK_ID"],
            update_matched=False,
        ),
        [
            {
                "BALLPARK_ID": ballpark_id,
                "BALLPARK_NAME": name,
                "LOCATION": location,
                "CAPACITY": capacity,
            }
            for ballpark_id, name, location, capacity in BALLPARKS
        ],
    )
    cursor.executemany(
        database_merge_sql(
            "KBO_TEAM",
            [
                "TEAM_ID",
                "HOME_BALLPARK_ID",
                "TEAM_NAME",
                "HOME_CITY",
                "FOUNDED_DATE",
            ],
            ["TEAM_ID"],
            update_matched=False,
        ),
        [
            {
                "TEAM_ID": team_id,
                "HOME_BALLPARK_ID": park_id,
                "TEAM_NAME": TEAM_NAMES[team_id],
                "HOME_CITY": city,
                "FOUNDED_DATE": founded,
            }
            for team_id, park_id, city, founded in TEAM_SEEDS
        ],
    )
    cursor.executemany(
        database_merge_sql(
            "KBO_POSITION",
            ["POSITION_ID", "POSITION_TYPE", "POSITION_NAME"],
            ["POSITION_ID"],
            update_matched=False,
        ),
        [
            {
                "POSITION_ID": position_id,
                "POSITION_TYPE": position_type,
                "POSITION_NAME": position_name,
            }
            for position_id, position_type, position_name in POSITION_SEEDS
        ],
    )


def load_into_oracle(
    player_rows: list[dict[str, object]],
    history_rows: list[dict[str, object]],
    game_rows: list[dict[str, object]],
    hitter_rows: list[dict[str, object]],
    pitcher_rows: list[dict[str, object]],
) -> None:
    try:
        oracledb = import_module("oracledb")
    except ImportError as exc:
        raise RuntimeError(
            "python-oracledb가 설치되어 있지 않습니다. "
            "pip install oracledb 로 설치한 뒤 다시 실행하세요."
        ) from exc

    password = os.environ.get("KBO_ORACLE_PASSWORD")
    if not password:
        password = getpass.getpass("project_user 비밀번호: ")
    connection = oracledb.connect(
        user="project_user",
        password=password,
        dsn="localhost:1521/FREEPDB1",
    )
    try:
        cursor = connection.cursor()
        database_preflight(cursor, player_rows, game_rows)
        ensure_reference_data(cursor)

        player_columns = [
            "PLAYER_ID",
            "MAIN_POSITION_ID",
            "PLAYER_NAME",
            "BIRTH_DATE",
            "HEIGHT_CM",
            "WEIGHT_KG",
            "THROW_HAND",
            "BAT_HAND",
        ]
        cursor.executemany(
            database_merge_sql(
                "KBO_PLAYER",
                player_columns,
                ["PLAYER_ID"],
                update_matched=False,
            ),
            player_rows,
        )

        player_ids = [int(row["PLAYER_ID"]) for row in player_rows]
        ids_sql = ", ".join(str(player_id) for player_id in player_ids)
        cursor.execute(
            "UPDATE KBO_PLAYER_TEAM_HIST "
            "SET END_DATE = :end_date "
            f"WHERE PLAYER_ID IN ({ids_sql}) "
            "AND END_DATE IS NULL AND START_DATE < :start_date",
            end_date=date(2025, 3, 21),
            start_date=SEASON_START,
        )
        history_columns = [
            "PLAYER_ID",
            "START_DATE",
            "TEAM_ID",
            "END_DATE",
            "UNIFORM_NO",
        ]
        cursor.executemany(
            database_merge_sql(
                "KBO_PLAYER_TEAM_HIST",
                history_columns,
                ["PLAYER_ID", "START_DATE"],
            ),
            history_rows,
        )

        game_columns = [
            "GAME_ID",
            "SEASON_ID",
            "BALLPARK_ID",
            "HOME_TEAM_ID",
            "AWAY_TEAM_ID",
            "GAME_AT",
            "GAME_STATUS",
            "ATTENDANCE",
            "DURATION_MIN",
        ]
        cursor.executemany(
            database_merge_sql("KBO_GAME", game_columns, ["GAME_ID"]),
            game_rows,
        )

        hitter_columns = [
            "GAME_ID",
            "PLAYER_ID",
            "TEAM_ID",
            "FIELD_POSITION_ID",
            *HITTER_VALUE_COLUMNS,
        ]
        cursor.executemany(
            database_merge_sql(
                "KBO_BATTER_STATS", hitter_columns, ["GAME_ID", "PLAYER_ID"]
            ),
            hitter_rows,
        )
        pitcher_columns = [
            "GAME_ID",
            "PLAYER_ID",
            "TEAM_ID",
            "IS_STARTER",
            *PITCHER_VALUE_COLUMNS,
        ]
        cursor.executemany(
            database_merge_sql(
                "KBO_PITCHER_STATS", pitcher_columns, ["GAME_ID", "PLAYER_ID"]
            ),
            pitcher_rows,
        )

        for table, expected in (
            ("KBO_GAME", 10),
            ("KBO_BATTER_STATS", EXPECTED_HITTER_ROWS),
            ("KBO_PITCHER_STATS", EXPECTED_PITCHER_ROWS),
        ):
            cursor.execute(
                f"SELECT COUNT(*) FROM {table} "
                "WHERE GAME_ID BETWEEN :first_id AND :last_id",
                first_id=GAME_ID_BASE + 1,
                last_id=GAME_ID_BASE + 10,
            )
            actual = int(cursor.fetchone()[0])
            if actual != expected:
                raise RuntimeError(
                    f"{table} 검증 건수 불일치: {actual} (기대 {expected})"
                )
        cursor.execute(
            "SELECT COUNT(*) FROM KBO_PLAYER_TEAM_HIST "
            f"WHERE PLAYER_ID IN ({ids_sql}) AND START_DATE = :start_date",
            start_date=SEASON_START,
        )
        history_count = int(cursor.fetchone()[0])
        if history_count != len(history_rows):
            raise RuntimeError(
                f"KBO_PLAYER_TEAM_HIST 검증 건수 불일치: "
                f"{history_count} (기대 {len(history_rows)})"
            )

        connection.commit()
        print(
            "Oracle 적재 및 검증 완료: "
            f"선수 {len(player_rows)}, 소속이력 {len(history_rows)}, "
            f"경기 10, 타자 {len(hitter_rows)}, 투수 {len(pitcher_rows)}"
        )
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--sql-only",
        action="store_true",
        help="Excel을 검증하고 05_load_2025_excel_data.sql만 생성합니다.",
    )
    args = parser.parse_args()

    script_dir = Path(__file__).resolve().parent
    hitter_path, pitcher_path = find_workbooks(script_dir)
    print(f"타자 원본: {hitter_path}")
    print(f"투수 원본: {pitcher_path}")

    hitters = read_2025_frame(hitter_path, "타자", EXPECTED_HITTER_ROWS)
    pitchers = read_2025_frame(pitcher_path, "투수", EXPECTED_PITCHER_ROWS)
    hitter_rows = prepare_hitter_rows(hitters)
    pitcher_rows = prepare_pitcher_rows(pitchers)
    player_rows = prepare_player_rows(hitters, pitchers)
    history_rows = prepare_history_rows(hitters, pitchers)
    game_rows = prepare_game_rows()

    print(
        "추출 결과: "
        f"타자 {len(hitter_rows)}행, 투수 {len(pitcher_rows)}행, "
        f"고유 선수 {len(player_rows)}명, 중복 선수 {EXPECTED_OVERLAP_PLAYERS}명"
    )
    sql_path = build_sql_backup(
        script_dir,
        player_rows,
        history_rows,
        game_rows,
        hitter_rows,
        pitcher_rows,
    )
    print(f"SQL 백업 생성: {sql_path}")
    if args.sql_only:
        return 0

    load_into_oracle(
        player_rows,
        history_rows,
        game_rows,
        hitter_rows,
        pitcher_rows,
    )
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as error:
        print(f"오류: {error}", file=sys.stderr)
        sys.exit(1)
