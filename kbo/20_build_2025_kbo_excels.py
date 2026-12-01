import os
import re
import json
import time
import requests
import pandas as pd
from bs4 import BeautifulSoup

# ============================================================================
# 1. 상수 및 DB 코드 매핑 정의
# ============================================================================
HITTER_XLSX = "22_kbo_hitter_stats_2000_2025.xlsx"
PITCHER_XLSX = "23_kbo_pitcher_stats_2000_2025.xlsx"
CACHE_DIR = "kbo_2025_cache"
os.makedirs(CACHE_DIR, exist_ok=True)

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
    "Referer": "https://www.koreabaseball.com/Schedule/Schedule.aspx",
    "X-Requested-With": "XMLHttpRequest",
}

# 역대 구단명/코드 -> 현재 DB TEAM_ID (1~10) 매핑 (과거 이력 통합용)
TEAM_NAME_TO_ID = {
    "LG": 1,
    "두산": 2, "OB": 2,
    "삼성": 3,
    "KIA": 4, "해태": 4,
    "KT": 5,
    "SSG": 6, "SK": 6,
    "롯데": 7,
    "한화": 8,
    "NC": 9,
    "키움": 10, "넥센": 10, "히어로즈": 10, "우리": 10, "현대": 10,
}

# KBO 일정 API 구단코드 -> DB TEAM_ID 매핑
KBO_CODE_TO_ID = {
    "LG": 1, "OB": 2, "SS": 3, "HT": 4, "KT": 5,
    "SK": 6, "LT": 7, "HH": 8, "NC": 9, "WO": 10,
}

# 구장명 -> DB BALLPARK_ID 매핑
BALLPARK_TO_ID = {
    "잠실": 1, "고척": 2, "문학": 3, "인천": 3, "수원": 4,
    "대전": 5, "대전(신)": 5, "광주": 6, "대구": 7, "사직": 8, "창원": 9,
}

# 10개 포지션 마스터 (KBO_POSITION)
POSITIONS_MASTER = [
    {"POSITION_ID": 1, "POSITION_TYPE": "투수", "POSITION_NAME": "투수"},
    {"POSITION_ID": 2, "POSITION_TYPE": "야수", "POSITION_NAME": "포수"},
    {"POSITION_ID": 3, "POSITION_TYPE": "야수", "POSITION_NAME": "1루수"},
    {"POSITION_ID": 4, "POSITION_TYPE": "야수", "POSITION_NAME": "2루수"},
    {"POSITION_ID": 5, "POSITION_TYPE": "야수", "POSITION_NAME": "3루수"},
    {"POSITION_ID": 6, "POSITION_TYPE": "야수", "POSITION_NAME": "유격수"},
    {"POSITION_ID": 7, "POSITION_TYPE": "야수", "POSITION_NAME": "좌익수"},
    {"POSITION_ID": 8, "POSITION_TYPE": "야수", "POSITION_NAME": "중견수"},
    {"POSITION_ID": 9, "POSITION_TYPE": "야수", "POSITION_NAME": "우익수"},
    {"POSITION_ID": 10, "POSITION_TYPE": "야수", "POSITION_NAME": "지명타자"},
]

POS_STR_TO_ID = {
    "투": 1, "투수": 1,
    "포": 2, "포수": 2,
    "1": 3, "1루": 3, "1루수": 3,
    "2": 4, "2루": 4, "2루수": 4,
    "3": 5, "3루": 5, "3루수": 5,
    "유": 6, "유격": 6, "유격수": 6,
    "좌": 7, "좌익": 7, "좌익수": 7,
    "중": 8, "중견": 8, "중견수": 8,
    "우": 9, "우익": 9, "우익수": 9,
    "지": 10, "지명": 10, "지명타자": 10,
    "내야수": 6, "외야수": 8,  # 프로필 대분류 기본값
}


# ============================================================================
# 2. 기존 2000~2025 엑셀 기반 선수 및 과거 소속 이력 추출
# ============================================================================
def build_history_from_existing_excel():
    print("[1/4] 기존 2000_2025 엑셀에서 2025 선수 및 과거 소속 이력 추출 중...")
    df_h = pd.read_excel(HITTER_XLSX, sheet_name="Sheet1")
    df_p = pd.read_excel(PITCHER_XLSX, sheet_name="Sheet1")

    h25 = df_h[df_h["year"] == 2025].copy()
    p25 = df_p[df_p["year"] == 2025].copy()

    pitcher_ids = set(p25["playerId"].astype(int))
    hitter_pa_map = dict(zip(h25["playerId"].astype(int), h25["PA"].fillna(0)))

    # 2025 시즌 전체 고유 선수 585명 추출
    all_25 = pd.concat([
        p25[["playerId", "선수명", "팀명"]],
        h25[["playerId", "선수명", "팀명"]],
    ], ignore_index=True).drop_duplicates(subset=["playerId"])

    players_2025 = {}
    for _, row in all_25.iterrows():
        pid = int(row["playerId"])
        is_pitcher = (pid in pitcher_ids) and (hitter_pa_map.get(pid, 0) == 0)
        players_2025[pid] = {
            "PLAYER_ID": pid,
            "PLAYER_NAME": str(row["선수명"]).strip(),
            "TEAM_ID_2025": TEAM_NAME_TO_ID[str(row["팀명"]).strip()],
            "IS_PITCHER": is_pitcher,
        }

    # 2000~2025 전체 연도 이력에서 2025 선수들의 과거 구단 이동 추적
    hist_raw = pd.concat([
        df_h[df_h["playerId"].isin(players_2025.keys())][["playerId", "year", "팀명"]],
        df_p[df_p["playerId"].isin(players_2025.keys())][["playerId", "year", "팀명"]],
    ], ignore_index=True).drop_duplicates(subset=["playerId", "year"])

    hist_rows = []
    for pid, grp in hist_raw.groupby("playerId"):
        pid = int(pid)
        grp = grp.sort_values("year")
        stints = []
        for _, r in grp.iterrows():
            yr = int(r["year"])
            tid = TEAM_NAME_TO_ID[str(r["팀명"]).strip()]
            if stints and stints[-1]["TEAM_ID"] == tid:
                stints[-1]["END_YEAR"] = yr
            else:
                stints.append({"TEAM_ID": tid, "START_YEAR": yr, "END_YEAR": yr})

        for idx, st in enumerate(stints):
            is_last = (idx == len(stints) - 1)
            start_dt = f"{st['START_YEAR']}-03-01" if st["START_YEAR"] < 2025 else "2025-03-22"
            end_dt = None if is_last else f"{st['END_YEAR']}-11-30"
            hist_rows.append({
                "PLAYER_ID": pid,
                "START_DATE": start_dt,
                "TEAM_ID": st["TEAM_ID"],
                "END_DATE": end_dt,
                "UNIFORM_NO": None,
            })

    print(f" -> 2025 고유 선수 {len(players_2025)}명, 소속 이력 {len(hist_rows)}건(과거 이력 포함) 생성 완료")
    return players_2025, hist_rows


# ============================================================================
# 3. KBO 공식 선수 프로필 크롤링 (생년월일, 신장/체중, 투타, 등번호, 포지션)
# ============================================================================
def fetch_player_profiles(players_2025: dict):
    print("[2/4] KBO 공식 홈페이지 선수 상세 프로필 수집 중 (585명)...")
    cache_file = os.path.join(CACHE_DIR, "player_profiles.json")
    if os.path.exists(cache_file):
        with open(cache_file, "r", encoding="utf-8") as f:
            profiles = {int(k): v for k, v in json.load(f).items()}
    else:
        profiles = {}

    session = requests.Session()
    session.headers.update(HEADERS)

    for i, (pid, info) in enumerate(players_2025.items(), 1):
        if pid in profiles:
            continue

        detail_type = "PitcherDetail" if info["IS_PITCHER"] else "HitterDetail"
        url = f"https://www.koreabaseball.com/Record/Player/{detail_type}/Basic.aspx?playerId={pid}"

        prof = {
            "BIRTH_DATE": "1995-01-01",
            "HEIGHT_CM": None,
            "WEIGHT_KG": None,
            "THROW_HAND": None,
            "BAT_HAND": None,
            "UNIFORM_NO": None,
            "MAIN_POSITION_ID": 1 if info["IS_PITCHER"] else 10,
        }

        try:
            res = session.get(url, timeout=10)
            soup = BeautifulSoup(res.text, "html.parser")
            info_box = soup.select_one(".player_basic")
            if info_box:
                text = info_box.get_text(" ", strip=True)
                # 등번호: No.51
                m_no = re.search(r"No\.(\d+)", text)
                if m_no:
                    prof["UNIFORM_NO"] = m_no.group(1)
                # 생년월일: 1993년 11월 21일
                m_bd = re.search(r"(\d{4})년\s*(\d{2})월\s*(\d{2})일", text)
                if m_bd:
                    prof["BIRTH_DATE"] = f"{m_bd.group(1)}-{m_bd.group(2)}-{m_bd.group(3)}"
                # 신장/체중: 189cm/94kg
                m_hw = re.search(r"(\d+(?:\.\d+)?)cm\s*/\s*(\d+(?:\.\d+)?)kg", text)
                if m_hw:
                    prof["HEIGHT_CM"] = float(m_hw.group(1))
                    prof["WEIGHT_KG"] = float(m_hw.group(2))
                # 포지션 및 투타: 외야수(우투좌타)
                m_pos = re.search(r"(투수|포수|내야수|외야수)\(([우좌양])투([우좌양])타\)", text)
                if m_pos:
                    prof["MAIN_POSITION_ID"] = POS_STR_TO_ID.get(m_pos.group(1), prof["MAIN_POSITION_ID"])
                    prof["THROW_HAND"] = m_pos.group(2)
                    prof["BAT_HAND"] = m_pos.group(3)
        except Exception as e:
            print(f"  [경고] playerId={pid} 수집 실패: {e}")

        profiles[pid] = prof
        if i % 50 == 0 or i == len(players_2025):
            print(f"  진행률: {i}/{len(players_2025)}명 완료")
            with open(cache_file, "w", encoding="utf-8") as f:
                json.dump(profiles, f, ensure_ascii=False, indent=2)
        time.sleep(0.15)

    return profiles


# ============================================================================
# 4. 2025 정규시즌 경기 일정 + 박스스코어(이닝·심판·관중·타자·투수) 크롤링
# ============================================================================
def parse_inning_to_outs(ip_str: str) -> int:
    ip_str = str(ip_str).strip()
    if not ip_str or ip_str == "-":
        return 0
    parts = ip_str.split()
    outs = 0
    for p in parts:
        if "/" in p:
            num, den = p.split("/")
            if int(den) == 3:
                outs += int(num)
        elif "." in p:
            whole, frac = p.split(".")
            outs += int(whole) * 3 + int(frac)
        elif p.isdigit():
            outs += int(p) * 3
    return outs


def parse_etc_records(etc_text: str) -> dict:
    """박스스코어 하단 '기타 기록' 영역(2루타, 3루타, 홈런, 도루, 실책, 병살타 등) 파싱"""
    result = {}
    if not etc_text:
        return result

    stat_map = {
        "2루타": "DOUBLES", "3루타": "TRIPLES", "홈런": "HR",
        "도루": "SB", "도루자": "CS", "실책": "ERRORS",
        "병살타": "GIDP", "희생번트": "SH", "희생플라이": "SF",
    }
    # 예: "2루타 : 홍창기(1회) 문보경2(3회,7회)"
    for line in etc_text.splitlines():
        for k_label, col_name in stat_map.items():
            if line.strip().startswith(k_label):
                body = line.split(":", 1)[-1]
                for item in body.split():
                    m = re.match(r"([가-힣a-zA-Z]+)(\d+)?", item)
                    if m:
                        p_name = m.group(1)
                        cnt = int(m.group(2)) if m.group(2) else 1
                        result.setdefault(p_name, {})[col_name] = cnt
    return result


def fetch_2025_games_and_boxscores(players_2025: dict, hist_rows: list):
    print("[3/4] 2025 KBO 정규시즌 일정 및 경기별 박스스코어 수집 중...")
    sched_url = "https://www.koreabaseball.com/ws/Schedule.asmx/GetScheduleList"
    box_url = "https://www.koreabaseball.com/ws/Schedule.asmx/GetBoxScoreScroll"
    sb_url = "https://www.koreabaseball.com/ws/Schedule.asmx/GetScoreBoardScroll"

    session = requests.Session()
    session.headers.update(HEADERS)

    games_list = []
    inning_scores = []
    umpire_names = {}
    umpire_assigns = []
    batter_stats = []
    pitcher_stats = []
    pos_freq = {}  # 선수별 실제 수비 포지션 빈도 (주포지션 보정용)

    # 3월 ~ 10월 정규시즌(srIdList="0") 경기 목록 수집
    raw_games = []
    for month in range(3, 11):
        payload = {"leId": "1", "srIdList": "0", "seasonId": "2025", "gameMonth": f"{month:02d}", "teamId": ""}
        res = session.post(sched_url, data=payload, timeout=15).json()
        cur_date = None
        for r in res.get("rows", []):
            cells = r.get("row", [])
            if len(cells) == 9:
                m = re.search(r"(\d{2})\.(\d{2})", BeautifulSoup(cells[0]["Text"], "html.parser").get_text())
                if m:
                    cur_date = f"2025{m.group(1)}{m.group(2)}"
                off = 1
            elif len(cells) == 8:
                off = 0
            else:
                continue

            time_txt = BeautifulSoup(cells[off]["Text"], "html.parser").get_text(strip=True)
            match_soup = BeautifulSoup(cells[off + 1]["Text"], "html.parser")
            spans = [s.get_text(strip=True) for s in match_soup.find_all("span", recursive=False)]
            if len(spans) < 2:
                continue
            away_name, home_name = spans[0], spans[1]
            park_txt = BeautifulSoup(cells[off + 6]["Text"], "html.parser").get_text(strip=True)
            note_txt = BeautifulSoup(cells[off + 7]["Text"], "html.parser").get_text(strip=True)

            # 리뷰 링크에서 실제 KBO gameId 추출 (예: gameId=20250322LTLG0)
            link = match_soup.find("a")
            kbo_gid = None
            if link and "gameId=" in link.get("href", ""):
                m_gid = re.search(r"gameId=([A-Z0-9]+)", link["href"])
                if m_gid:
                    kbo_gid = m_gid.group(1)

            raw_games.append({
                "date": cur_date,
                "time": time_txt,
                "away_name": away_name,
                "home_name": home_name,
                "park": park_txt,
                "note": note_txt,
                "kbo_gid": kbo_gid,
            })
        time.sleep(0.2)

    daily_seq = {}
    for idx, g in enumerate(raw_games, 1):
        d = g["date"]
        daily_seq[d] = daily_seq.get(d, 0) + 1
        db_game_id = int(f"{d}{daily_seq[d]:02d}")

        home_tid = TEAM_NAME_TO_ID[g["home_name"]]
        away_tid = TEAM_NAME_TO_ID[g["away_name"]]
        park_id = BALLPARK_TO_ID.get(g["park"], 1)
        game_at = f"{d[:4]}-{d[4:6]}-{d[6:8]} {g['time']}:00"

        if not g["kbo_gid"] or "취소" in g["note"]:
            status = "우천취소" if "우천" in g["note"] else ("서스펜디드" if "서스" in g["note"] else "우천취소")
            games_list.append({
                "GAME_ID": db_game_id, "SEASON_ID": 202501, "BALLPARK_ID": park_id,
                "HOME_TEAM_ID": home_tid, "AWAY_TEAM_ID": away_tid, "GAME_AT": game_at,
                "GAME_STATUS": status, "ATTENDANCE": None, "DURATION_MIN": None,
            })
            continue

        kbo_gid = g["kbo_gid"]
        g_cache = os.path.join(CACHE_DIR, f"game_{kbo_gid}.json")
        if os.path.exists(g_cache):
            with open(g_cache, "r", encoding="utf-8") as f:
                bundle = json.load(f)
        else:
            sb_res = session.post(sb_url, data={"leId": "1", "srId": "0", "seasonId": "2025", "gameId": kbo_gid}, timeout=15).json()
            bx_res = session.post(box_url, data={"leId": "1", "srId": "0", "seasonId": "2025", "gameId": kbo_gid}, timeout=15).json()
            bundle = {"sb": sb_res, "bx": bx_res}
            with open(g_cache, "w", encoding="utf-8") as f:
                json.dump(bundle, f, ensure_ascii=False)
            time.sleep(0.25)

        sb_data = bundle["sb"]
        bx_data = bundle["bx"]

        # (A) 관중 수 및 경기 시간 추출
        attendance, duration_min = None, None
        meta_txt = json.dumps(sb_data, ensure_ascii=False) + " " + json.dumps(bx_data, ensure_ascii=False)
        m_att = re.search(r"관중\s*[:：]?\s*([\d,]+)", meta_txt)
        if m_att:
            attendance = int(m_att.group(1).replace(",", ""))
        m_dur = re.search(r"경기시간\s*[:：]?\s*(\d+)시간\s*(\d+)분", meta_txt)
        if m_dur:
            duration_min = int(m_dur.group(1)) * 60 + int(m_dur.group(2))

        games_list.append({
            "GAME_ID": db_game_id, "SEASON_ID": 202501, "BALLPARK_ID": park_id,
            "HOME_TEAM_ID": home_tid, "AWAY_TEAM_ID": away_tid, "GAME_AT": game_at,
            "GAME_STATUS": "종료", "ATTENDANCE": attendance, "DURATION_MIN": duration_min,
        })

        # (B) 이닝별 득점 파싱 (table2: 이닝 점수 테이블)
        if "table2" in sb_data:
            t2 = json.loads(sb_data["table2"]) if isinstance(sb_data["table2"], str) else sb_data["table2"]
            t2_rows = t2.get("rows", [])
            for r_idx, half_label in [(0, "초"), (1, "말")]:
                if r_idx < len(t2_rows):
                    cells = t2_rows[r_idx].get("row", [])
                    for inn_no, cell in enumerate(cells, 1):
                        val = BeautifulSoup(str(cell.get("Text", "")), "html.parser").get_text(strip=True)
                        if val.isdigit():
                            inning_scores.append({
                                "GAME_ID": db_game_id,
                                "INNING_NO": inn_no,
                                "HALF_INNING": half_label,
                                "RUNS": int(val),
                            })

        # (C) 심판 배정 파싱 (etc 테이블 내 심판 항목)
        etc_raw = BeautifulSoup(json.dumps(bx_data, ensure_ascii=False), "html.parser").get_text("\n")
        m_ump = re.search(r"심판\s*[:：]\s*([^\n\"\\]+)", etc_raw)
        if m_ump:
            u_tokens = [u.strip() for u in m_ump.group(1).split(",") if u.strip()]
            roles = ["주심", "1루심", "2루심", "3루심", "좌선심", "우선심"]
            for u_i, u_name in enumerate(u_tokens[:len(roles)]):
                if u_name not in umpire_names:
                    umpire_names[u_name] = 100 + len(umpire_names) + 1
                umpire_assigns.append({
                    "GAME_ID": db_game_id,
                    "UMPIRE_ID": umpire_names[u_name],
                    "ROLE_NAME": roles[u_i],
                })

        # (D) 박스스코어 타자 및 투수 기록 파싱
        etc_parsed = parse_etc_records(etc_raw)
        # arrHitter: [원정타자, 홈타자], arrPitcher: [원정투수, 홈투수]
        arr_h = bx_data.get("arrHitter", [])
        arr_p = bx_data.get("arrPitcher", [])

        for side_idx, side_tid in [(0, away_tid), (1, home_tid)]:
            if side_idx < len(arr_h) and arr_h[side_idx]:
                h_tbl = json.loads(arr_h[side_idx]) if isinstance(arr_h[side_idx], str) else arr_h[side_idx]
                for hr in h_tbl.get("rows", []):
                    rc = hr.get("row", [])
                    if len(rc) < 7:
                        continue
                    pos_txt = BeautifulSoup(str(rc[1].get("Text", "")), "html.parser").get_text(strip=True)
                    name_html = BeautifulSoup(str(rc[2].get("Text", "")), "html.parser")
                    p_name = name_html.get_text(strip=True)
                    a_tag = name_html.find("a")
                    pid = None
                    if a_tag and "playerId=" in a_tag.get("href", ""):
                        m_p = re.search(r"playerId=(\d+)", a_tag["href"])
                        if m_p:
                            pid = int(m_p.group(1))
                    if not pid:
                        continue

                    # 기존 585명 외 시즌 중 추가 콜업/교체 선수 자동 등록 (FK 무결성 보장)
                    if pid not in players_2025:
                        players_2025[pid] = {
                            "PLAYER_ID": pid, "PLAYER_NAME": p_name,
                            "TEAM_ID_2025": side_tid, "IS_PITCHER": False,
                        }
                        hist_rows.append({
                            "PLAYER_ID": pid, "START_DATE": "2025-03-22",
                            "TEAM_ID": side_tid, "END_DATE": None, "UNIFORM_NO": None,
                        })

                    # 수비 포지션 매핑 (대타/대주자는 NULL)
                    clean_pos = re.sub(r"^[대타주]", "", pos_txt)
                    f_pos_id = POS_STR_TO_ID.get(clean_pos)
                    if f_pos_id and f_pos_id != 1:
                        pos_freq.setdefault(pid, {})[f_pos_id] = pos_freq.get(pid, {}).get(f_pos_id, 0) + 1

                    # 기본 타격 수치 파싱 (타수, 득점, 안타, 타점, 홈런, 볼넷, 삼진, 잔루 등)
                    nums = [int(BeautifulSoup(str(c.get("Text", "0")), "html.parser").get_text(strip=True) or 0)
                            for c in rc[3:] if BeautifulSoup(str(c.get("Text", "")), "html.parser").get_text(strip=True).isdigit()]
                    if len(nums) >= 7:
                        ab, runs, hits, rbi, hr_cnt, bb_cnt, so_cnt = nums[:7]
                        extra = etc_parsed.get(p_name, {})
                        doubles = extra.get("DOUBLES", 0)
                        triples = extra.get("TRIPLES", 0)
                        hbp = extra.get("HBP", 0)
                        sh = extra.get("SH", 0)
                        sf = extra.get("SF", 0)
                        sb = extra.get("SB", 0)
                        cs = extra.get("CS", 0)
                        gidp = extra.get("GIDP", 0)
                        errors = extra.get("ERRORS", 0)
                        pa = ab + bb_cnt + hbp + sh + sf

                        # CHECK 제약(HR<=H<=AB<=PA, 2B+3B+HR<=H) 보정
                        hits = min(hits, ab)
                        hr_cnt = min(hr_cnt, hits)
                        if doubles + triples + hr_cnt > hits:
                            doubles = max(0, hits - triples - hr_cnt)

                        batter_stats.append({
                            "GAME_ID": db_game_id, "PLAYER_ID": pid, "TEAM_ID": side_tid,
                            "FIELD_POSITION_ID": f_pos_id, "PA": pa, "AB": ab, "H": hits,
                            "DOUBLES": doubles, "TRIPLES": triples, "HR": hr_cnt,
                            "RBI": rbi, "RUNS": runs, "BB": bb_cnt, "HBP": hbp, "SO": so_cnt,
                            "SH": sh, "SF": sf, "SB": sb, "CS": cs, "GIDP": gidp, "ERRORS": errors,
                        })

            if side_idx < len(arr_p) and arr_p[side_idx]:
                p_tbl = json.loads(arr_p[side_idx]) if isinstance(arr_p[side_idx], str) else arr_p[side_idx]
                for p_r_idx, pr in enumerate(p_tbl.get("rows", [])):
                    rc = pr.get("row", [])
                    if len(rc) < 12:
                        continue
                    name_html = BeautifulSoup(str(rc[0].get("Text", "")), "html.parser")
                    p_name = name_html.get_text(strip=True)
                    a_tag = name_html.find("a")
                    pid = None
                    if a_tag and "playerId=" in a_tag.get("href", ""):
                        m_p = re.search(r"playerId=(\d+)", a_tag["href"])
                        if m_p:
                            pid = int(m_p.group(1))
                    if not pid:
                        continue

                    if pid not in players_2025:
                        players_2025[pid] = {
                            "PLAYER_ID": pid, "PLAYER_NAME": p_name,
                            "TEAM_ID_2025": side_tid, "IS_PITCHER": True,
                        }
                        hist_rows.append({
                            "PLAYER_ID": pid, "START_DATE": "2025-03-22",
                            "TEAM_ID": side_tid, "END_DATE": None, "UNIFORM_NO": None,
                        })

                    dec_raw = BeautifulSoup(str(rc[2].get("Text", "")), "html.parser").get_text(strip=True)
                    dec_map = {"승": "승", "패": "패", "세": "세이브", "홀": "홀드"}
                    decision = dec_map.get(dec_raw, "없음")

                    ip_txt = BeautifulSoup(str(rc[6].get("Text", "0")), "html.parser").get_text(strip=True)
                    outs_rec = parse_inning_to_outs(ip_txt)

                    def cell_int(c_idx):
                        v = BeautifulSoup(str(rc[c_idx].get("Text", "0")), "html.parser").get_text(strip=True)
                        return int(v) if v.isdigit() else 0

                    tbf = cell_int(7)
                    np_cnt = cell_int(8)
                    h_all = cell_int(9)
                    hr_all = cell_int(10)
                    bb_all = cell_int(11)
                    so_cnt = cell_int(12)
                    r_all = cell_int(13)
                    er_all = min(cell_int(14), r_all)  # CHECK 제약(ER <= R) 보장

                    pitcher_stats.append({
                        "GAME_ID": db_game_id, "PLAYER_ID": pid, "TEAM_ID": side_tid,
                        "IS_STARTER": "Y" if p_r_idx == 0 else "N",
                        "OUTS_RECORDED": outs_rec, "BATTERS_FACED": tbf, "PITCH_COUNT": np_cnt,
                        "HITS_ALLOWED": h_all, "HR_ALLOWED": hr_all,
                        "BB_ALLOWED": bb_all, "HBP_ALLOWED": 0,
                        "STRIKEOUTS": so_cnt, "RUNS_ALLOWED": r_all,
                        "EARNED_RUNS": er_all, "DECISION": decision,
                    })

        if idx % 50 == 0 or idx == len(raw_games):
            print(f"  경기 박스스코어 진행률: {idx}/{len(raw_games)}경기 완료")

    return games_list, inning_scores, umpire_names, umpire_assigns, batter_stats, pitcher_stats, pos_freq


# ============================================================================
# 5. 최종 3종 엑셀 파일 출력
# ============================================================================
def export_three_excel_files():
    players_2025, hist_rows = build_history_from_existing_excel()
    profiles = fetch_player_profiles(players_2025)
    games_list, inning_scores, umpire_names, umpire_assigns, batter_stats, pitcher_stats, pos_freq = \
        fetch_2025_games_and_boxscores(players_2025, hist_rows)

    print("[4/4] DB 적재용 엑셀 파일 3종 생성 중...")

    # 1) 01_kbo_2025_players_master.xlsx
    player_records = []
    for pid, info in sorted(players_2025.items()):
        prof = profiles.get(pid, {})
        main_pos = prof.get("MAIN_POSITION_ID", 1 if info["IS_PITCHER"] else 10)
        # 박스스코어 최다 출전 수비 포지션이 있으면 세부 포지션(1루수~우익수)으로 정교화
        if not info["IS_PITCHER"] and pid in pos_freq and pos_freq[pid]:
            main_pos = max(pos_freq[pid].items(), key=lambda x: x[1])[0]

        player_records.append({
            "PLAYER_ID": pid,
            "MAIN_POSITION_ID": main_pos,
            "PLAYER_NAME": info["PLAYER_NAME"],
            "BIRTH_DATE": prof.get("BIRTH_DATE", "1995-01-01"),
            "HEIGHT_CM": prof.get("HEIGHT_CM"),
            "WEIGHT_KG": prof.get("WEIGHT_KG"),
            "THROW_HAND": prof.get("THROW_HAND"),
            "BAT_HAND": prof.get("BAT_HAND"),
        })

    # 현재 소속(END_DATE IS NULL) 행에 프로필 등번호 반영
    for h in hist_rows:
        if h["END_DATE"] is None:
            h["UNIFORM_NO"] = profiles.get(h["PLAYER_ID"], {}).get("UNIFORM_NO")

    with pd.ExcelWriter("24_kbo_2025_players_master.xlsx", engine="openpyxl") as w1:
        pd.DataFrame(POSITIONS_MASTER).to_excel(w1, sheet_name="KBO_POSITION", index=False)
        pd.DataFrame(player_records).to_excel(w1, sheet_name="KBO_PLAYER", index=False)
        pd.DataFrame(hist_rows).drop_duplicates(subset=["PLAYER_ID", "START_DATE"]).to_excel(
            w1, sheet_name="KBO_PLAYER_TEAM_HIST", index=False
        )

    # 2) 25_kbo_2025_games_and_innings.xlsx
    umpire_df = pd.DataFrame([
        {"UMPIRE_ID": uid, "UMPIRE_NAME": uname}
        for uname, uid in sorted(umpire_names.items(), key=lambda x: x[1])
    ])
    with pd.ExcelWriter("25_kbo_2025_games_and_innings.xlsx", engine="openpyxl") as w2:
        pd.DataFrame(games_list).to_excel(w2, sheet_name="KBO_GAME", index=False)
        pd.DataFrame(inning_scores).drop_duplicates(subset=["GAME_ID", "INNING_NO", "HALF_INNING"]).to_excel(
            w2, sheet_name="KBO_INNING_SCORE", index=False
        )
        umpire_df.to_excel(w2, sheet_name="KBO_UMPIRE", index=False)
        pd.DataFrame(umpire_assigns).drop_duplicates(subset=["GAME_ID", "UMPIRE_ID"]).to_excel(
            w2, sheet_name="KBO_UMPIRE_ASSIGN", index=False
        )

    # 3) 26_kbo_2025_boxscore_stats.xlsx
    with pd.ExcelWriter("26_kbo_2025_boxscore_stats.xlsx", engine="openpyxl") as w3:
        pd.DataFrame(batter_stats).drop_duplicates(subset=["GAME_ID", "PLAYER_ID"]).to_excel(
            w3, sheet_name="KBO_BATTER_STATS", index=False
        )
        pd.DataFrame(pitcher_stats).drop_duplicates(subset=["GAME_ID", "PLAYER_ID"]).to_excel(
            w3, sheet_name="KBO_PITCHER_STATS", index=False
        )

    print("모든 작업 완료! 생성된 파일:")
    print(" - 24_kbo_2025_players_master.xlsx")
    print(" - 25_kbo_2025_games_and_innings.xlsx")
    print(" - 26_kbo_2025_boxscore_stats.xlsx")


if __name__ == "__main__":
    export_three_excel_files()