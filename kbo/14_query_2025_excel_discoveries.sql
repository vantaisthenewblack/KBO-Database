-- Read-only checks for the three 2025 workbooks:
-- kbo_2025_boxscore_stats.xlsx
-- kbo_2025_players_master.xlsx
-- kbo_2025_games_and_innings.xlsx
-- Run one SELECT at a time with Ctrl+Enter in SQL Developer.

-- 1) Compare source worksheet row counts with current database table counts.
-- Empty source sheets do not imply that the corresponding database tables are empty.
SELECT 'KBO_POSITION' AS dataset, 10 AS workbook_rows,
       (SELECT COUNT(*) FROM KBO_POSITION) AS database_rows,
       '10 position definitions' AS observation
  FROM DUAL
UNION ALL
SELECT 'KBO_PLAYER', 585,
       (SELECT COUNT(*) FROM KBO_PLAYER),
       'Player master; check missing optional attributes below'
  FROM DUAL
UNION ALL
SELECT 'KBO_PLAYER_TEAM_HIST', 796,
       (SELECT COUNT(*) FROM KBO_PLAYER_TEAM_HIST),
       '585 current and 211 closed history rows in source'
  FROM DUAL
UNION ALL
SELECT 'KBO_GAME', 804,
       (SELECT COUNT(*) FROM KBO_GAME WHERE SEASON_ID = 202501),
       'Workbook games are all marked rain-cancelled; compare sample below'
  FROM DUAL
UNION ALL
SELECT 'KBO_BATTER_STATS', 0,
       (SELECT COUNT(*) FROM KBO_BATTER_STATS),
       'Source worksheet is empty; database has separate existing records'
  FROM DUAL
UNION ALL
SELECT 'KBO_PITCHER_STATS', 0,
       (SELECT COUNT(*) FROM KBO_PITCHER_STATS),
       'Source worksheet is empty; database has separate existing records'
  FROM DUAL
UNION ALL
SELECT 'KBO_INNING_SCORE', 0,
       (SELECT COUNT(*) FROM KBO_INNING_SCORE),
       'Source worksheet is empty'
  FROM DUAL
UNION ALL
SELECT 'KBO_UMPIRE', 0,
       (SELECT COUNT(*) FROM KBO_UMPIRE),
       'Source worksheet is empty'
  FROM DUAL
UNION ALL
SELECT 'KBO_UMPIRE_ASSIGN', 0,
       (SELECT COUNT(*) FROM KBO_UMPIRE_ASSIGN),
       'Source worksheet is empty'
  FROM DUAL
ORDER BY dataset;

-- 2) List the position definitions and player counts by main position.
SELECT P.POSITION_ID,
       P.POSITION_TYPE,
       P.POSITION_NAME,
       COUNT(PL.PLAYER_ID) AS PLAYER_COUNT
  FROM KBO_POSITION P
  LEFT JOIN KBO_PLAYER PL
    ON PL.MAIN_POSITION_ID = P.POSITION_ID
 GROUP BY P.POSITION_ID, P.POSITION_TYPE, P.POSITION_NAME
 ORDER BY P.POSITION_ID;

-- 3) Check player master completeness and the source zero-measurement exception.
-- Player 55013 had 0 cm / 0 kg in the workbook; these violate CHECK (> 0),
-- so the supplemental loader represented them as NULL.
SELECT COUNT(*) AS PLAYER_COUNT,
       COUNT(HEIGHT_CM) AS HEIGHT_PRESENT,
       COUNT(WEIGHT_KG) AS WEIGHT_PRESENT,
       COUNT(THROW_HAND) AS THROW_HAND_PRESENT,
       COUNT(BAT_HAND) AS BAT_HAND_PRESENT,
       COUNT(CASE WHEN BIRTH_DATE = DATE '1995-01-01' THEN 1 END) AS PLACEHOLDER_BIRTH_DATES
  FROM KBO_PLAYER;

SELECT PLAYER_ID, PLAYER_NAME, HEIGHT_CM, WEIGHT_KG, THROW_HAND, BAT_HAND
  FROM KBO_PLAYER
 WHERE PLAYER_ID = 55013;

-- 2025년 기준 선수 한 명의 신체·포지션·투타·소속 팀 정보.
-- 조회할 선수가 다르면 SELECTED_PLAYER의 PLAYER_ID를 변경하세요.
WITH SELECTED_PLAYER AS (
    SELECT 50030 AS PLAYER_ID
      FROM DUAL
)
SELECT P.PLAYER_ID,
       P.PLAYER_NAME,
       P.BIRTH_DATE,
       POS.POSITION_TYPE,
       POS.POSITION_NAME AS MAIN_POSITION,
       P.HEIGHT_CM,
       P.WEIGHT_KG,
       P.THROW_HAND,
       P.BAT_HAND,
       T.TEAM_ID,
       T.TEAM_NAME AS TEAM_AT_2025_END,
       H.START_DATE AS TEAM_START_DATE,
       H.END_DATE AS TEAM_END_DATE,
       H.UNIFORM_NO
  FROM SELECTED_PLAYER S
  JOIN KBO_PLAYER P ON P.PLAYER_ID = S.PLAYER_ID
  JOIN KBO_POSITION POS ON POS.POSITION_ID = P.MAIN_POSITION_ID
  LEFT JOIN KBO_PLAYER_TEAM_HIST H
    ON H.PLAYER_ID = P.PLAYER_ID
   AND H.START_DATE <= DATE '2025-12-31'
   AND (H.END_DATE IS NULL OR H.END_DATE >= DATE '2025-12-31')
  LEFT JOIN KBO_TEAM T ON T.TEAM_ID = H.TEAM_ID;

-- 해당 선수의 전체 소속 이력 (PLAYER_ID는 위 SELECTED_PLAYER와 동일하게 지정).
WITH SELECTED_PLAYER AS (
    SELECT 50030 AS PLAYER_ID
      FROM DUAL
)
SELECT H.PLAYER_ID,
       P.PLAYER_NAME,
       T.TEAM_NAME,
       H.START_DATE,
       H.END_DATE,
       H.UNIFORM_NO
  FROM SELECTED_PLAYER S
  JOIN KBO_PLAYER P ON P.PLAYER_ID = S.PLAYER_ID
  JOIN KBO_PLAYER_TEAM_HIST H ON H.PLAYER_ID = P.PLAYER_ID
  JOIN KBO_TEAM T ON T.TEAM_ID = H.TEAM_ID
 ORDER BY H.START_DATE DESC;

-- 4) Summarize current and closed team-history rows.
SELECT CASE WHEN END_DATE IS NULL THEN 'CURRENT' ELSE 'CLOSED' END AS HISTORY_TYPE,
       COUNT(*) AS ROW_COUNT,
       MIN(START_DATE) AS EARLIEST_START,
       MAX(START_DATE) AS LATEST_START,
       MAX(END_DATE) AS LATEST_END
  FROM KBO_PLAYER_TEAM_HIST
 GROUP BY CASE WHEN END_DATE IS NULL THEN 'CURRENT' ELSE 'CLOSED' END
 ORDER BY HISTORY_TYPE;

-- Current player counts by team.
SELECT T.TEAM_ID,
       T.TEAM_NAME,
       COUNT(H.PLAYER_ID) AS CURRENT_PLAYER_COUNT
  FROM KBO_TEAM T
  LEFT JOIN KBO_PLAYER_TEAM_HIST H
    ON H.TEAM_ID = T.TEAM_ID
   AND H.END_DATE IS NULL
 GROUP BY T.TEAM_ID, T.TEAM_NAME
 ORDER BY T.TEAM_ID;

-- 5) Profile the database's 2025 game rows. The game workbook's 804 rows
-- all say '우천취소'; this query shows what is actually stored in the database.
SELECT GAME_STATUS,
       COUNT(*) AS GAME_COUNT,
       COUNT(ATTENDANCE) AS ATTENDANCE_PRESENT,
       COUNT(DURATION_MIN) AS DURATION_PRESENT
  FROM KBO_GAME
 WHERE SEASON_ID = 202501
 GROUP BY GAME_STATUS
 ORDER BY GAME_STATUS;

-- Example of the source/database conflict: the workbook's first row and
-- database GAME_ID 2025032201 differ. This is one example, not a full diff.
WITH WORKBOOK_SAMPLE AS (
    SELECT 2025032201 AS GAME_ID,
           1 AS SOURCE_HOME_TEAM_ID,
           7 AS SOURCE_AWAY_TEAM_ID,
           '우천취소' AS SOURCE_STATUS,
           TIMESTAMP '2025-03-22 14:00:00' AS SOURCE_GAME_AT
      FROM DUAL
)
SELECT S.GAME_ID,
       S.SOURCE_HOME_TEAM_ID,
       S.SOURCE_AWAY_TEAM_ID,
       S.SOURCE_STATUS,
       S.SOURCE_GAME_AT,
       G.HOME_TEAM_ID AS DATABASE_HOME_TEAM_ID,
       G.AWAY_TEAM_ID AS DATABASE_AWAY_TEAM_ID,
       G.GAME_STATUS AS DATABASE_STATUS,
       G.GAME_AT AS DATABASE_GAME_AT
  FROM WORKBOOK_SAMPLE S
  LEFT JOIN KBO_GAME G
    ON G.GAME_ID = S.GAME_ID;

-- 6) Show the scope of existing game-level batter/pitcher rows.
-- The boxscore workbook sheets are empty; these are already-present DB rows,
-- not rows proven to have come from that workbook.
SELECT 'BATTER' AS STAT_TYPE,
       COUNT(*) AS ROW_COUNT,
       COUNT(DISTINCT PLAYER_ID) AS PLAYER_COUNT,
       COUNT(DISTINCT GAME_ID) AS GAME_COUNT,
       MIN(GAME_ID) AS MIN_GAME_ID,
       MAX(GAME_ID) AS MAX_GAME_ID
  FROM KBO_BATTER_STATS
UNION ALL
SELECT 'PITCHER',
       COUNT(*),
       COUNT(DISTINCT PLAYER_ID),
       COUNT(DISTINCT GAME_ID),
       MIN(GAME_ID),
       MAX(GAME_ID)
  FROM KBO_PITCHER_STATS
ORDER BY STAT_TYPE;

-- 7) Check whether inning scores and umpire data exist in the database.
SELECT 'KBO_INNING_SCORE' AS DATASET, COUNT(*) AS DATABASE_ROWS
  FROM KBO_INNING_SCORE
UNION ALL
SELECT 'KBO_UMPIRE', COUNT(*)
  FROM KBO_UMPIRE
UNION ALL
SELECT 'KBO_UMPIRE_ASSIGN', COUNT(*)
  FROM KBO_UMPIRE_ASSIGN
ORDER BY DATASET;
