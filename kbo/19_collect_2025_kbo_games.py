import re
import time
import requests
import pandas as pd
from bs4 import BeautifulSoup

URL = "https://www.koreabaseball.com/ws/Schedule.asmx/GetScheduleList"
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
    "Referer": "https://www.koreabaseball.com/Schedule/Schedule.aspx",
    "X-Requested-With": "XMLHttpRequest",
}

# KBO 공식 시즌 코드 (0: 정규시즌, 6: 포스트시즌)
SEASON_TYPES = {
    "0": ("정규시즌", 202501),
    "6": ("포스트시즌", 202502),
}

# DB 구단 ID 매핑
TEAM_ID_MAP = {
    "LG": 1, "두산": 2, "삼성": 3, "KIA": 4, "KT": 5,
    "SSG": 6, "롯데": 7, "한화": 8, "NC": 9, "키움": 10,
}


def parse_match_cell(td_html: str):
    """경기 컬럼 HTML에서 원정팀, 원정점수, 홈점수, 홈팀 추출"""
    soup = BeautifulSoup(td_html, "html.parser")
    # <em> 바깥의 최상위 <span> 2개가 각각 [원정팀, 홈팀]
    top_spans = [s.get_text(strip=True) for s in soup.find_all("span", recursive=False)]
    if len(top_spans) < 2:
        return None

    away_team, home_team = top_spans[0], top_spans[1]
    em = soup.find("em")
    away_score, home_score = None, None

    if em:
        score_spans = [s.get_text(strip=True) for s in em.find_all("span")]
        # 종료 경기는 ['3', 'vs', '5'] 형태로 3개 span 존재
        if len(score_spans) == 3 and score_spans[0].isdigit() and score_spans[2].isdigit():
            away_score = int(score_spans[0])
            home_score = int(score_spans[2])

    return away_team, away_score, home_score, home_team


def crawl_2025_kbo_games():
    records = []
    daily_seq = {}  # 날짜별 경기 순번 (GAME_ID 생성용)

    for sr_id, (season_label, season_db_id) in SEASON_TYPES.items():
        for month in range(3, 12):  # 3월 ~ 11월
            month_str = f"{month:02d}"
            payload = {
                "leId": "1",
                "srIdList": sr_id,
                "seasonId": "2025",
                "gameMonth": month_str,
                "teamId": "",
            }

            res = requests.post(URL, data=payload, headers=HEADERS, timeout=15)
            res.raise_for_status()
            data = res.json()

            rows = data.get("rows", [])
            current_date_str = None

            for r in rows:
                cells = r.get("row", [])
                if not cells:
                    continue

                # KBO 일정표는 같은 날짜 첫 행만 9열(날짜 포함), 이후 행은 rowspan으로 8열
                if len(cells) == 9:
                    raw_day = BeautifulSoup(cells[0]["Text"], "html.parser").get_text(strip=True)
                    # 예: '03.22(토)' -> '2025-03-22'
                    m = re.search(r"(\d{2})\.(\d{2})", raw_day)
                    if m:
                        current_date_str = f"2025-{m.group(1)}-{m.group(2)}"
                    idx_offset = 1
                elif len(cells) == 8:
                    idx_offset = 0
                else:
                    continue

                if not current_date_str:
                    continue

                game_time = BeautifulSoup(cells[idx_offset]["Text"], "html.parser").get_text(strip=True)
                match_info = parse_match_cell(cells[idx_offset + 1]["Text"])
                ballpark = BeautifulSoup(cells[idx_offset + 6]["Text"], "html.parser").get_text(strip=True)
                note = BeautifulSoup(cells[idx_offset + 7]["Text"], "html.parser").get_text(strip=True)

                if not match_info:
                    continue

                away_team, away_score, home_score, home_team = match_info

                # 경기 상태 및 승/패 판정
                if home_score is not None and away_score is not None:
                    game_status = "종료"
                    if home_score > away_score:
                        winner, loser, result_type = home_team, away_team, "홈승"
                    elif away_score > home_score:
                        winner, loser, result_type = away_team, home_team, "원정승"
                    else:
                        winner, loser, result_type = "무승부", "무승부", "무승부"
                else:
                    game_status = note if note and note != "-" else "취소"
                    winner, loser, result_type = None, None, game_status

                # DB용 GAME_ID (YYYYMMDDNN) 생성
                date_compact = current_date_str.replace("-", "")
                daily_seq[date_compact] = daily_seq.get(date_compact, 0) + 1
                game_id = int(f"{date_compact}{daily_seq[date_compact]:02d}")

                records.append({
                    "GAME_ID": game_id,
                    "SEASON_ID": season_db_id,
                    "시즌구분": season_label,
                    "경기일자": current_date_str,
                    "경기시간": game_time,
                    "GAME_AT": f"{current_date_str} {game_time}:00",
                    "구장": ballpark,
                    "원정팀": away_team,
                    "AWAY_TEAM_ID": TEAM_ID_MAP.get(away_team),
                    "원정득점": away_score,
                    "홈득점": home_score,
                    "홈팀": home_team,
                    "HOME_TEAM_ID": TEAM_ID_MAP.get(home_team),
                    "경기상태": game_status,
                    "결과구분": result_type,
                    "승리팀": winner,
                    "패배팀": loser,
                    "비고": note if note != "-" else "",
                })

            time.sleep(0.3)  # 서버 부하 방지

    df = pd.DataFrame(records)

    # 1) 전체 경기 결과 시트 + 2) 정규시즌만 분리한 시트로 저장
    output_file = "27_kbo_2025_game_results.xlsx"
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="2025_전체경기", index=False)
        df[df["시즌구분"] == "정규시즌"].to_excel(writer, sheet_name="2025_정규시즌", index=False)

    print(f"완료: 총 {len(df)}건 저장됨 -> {output_file}")
    print(df.groupby(["시즌구분", "경기상태"]).size())


if __name__ == "__main__":
    crawl_2025_kbo_games()