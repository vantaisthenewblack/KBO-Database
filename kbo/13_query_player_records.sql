-- Change TEAM_ID to select a team, then run this SELECT with Ctrl+Enter.
-- TEAM_ID: 1=LG, 2=KT, 3=SSG, 4=NC, 5=DOOSAN, 6=KIA, 7=SAMSUNG, 8=HANWHA, 9=KIWOOM, 10=LOTTE
WITH SELECTED_TEAM AS (
    SELECT 1 AS TEAM_ID
      FROM DUAL
)
SELECT B.PLAYER_ID,
       P.PLAYER_NAME,
       T.TEAM_ID,
       T.TEAM_NAME,
       B.PA,
       B.AB,
       B.H,
       B.DOUBLES,
       B.TRIPLES,
       B.HR,
       B.RBI,
       B.RUNS,
       B.BB,
       B.HBP,
       B.SO,
       B.SH,
       B.SF,
       B.SB,
       B.CS,
       B.GIDP,
       B.ERRORS,
       ROUND(B.H / NULLIF(B.AB, 0), 3) AS BA,
       ROUND((B.H + B.BB + B.HBP)
             / NULLIF(B.AB + B.BB + B.HBP + B.SF, 0), 3) AS OBP,
       ROUND((B.H + B.DOUBLES + 2 * B.TRIPLES + 3 * B.HR)
             / NULLIF(B.AB, 0), 3) AS SLG,
       ROUND((B.H + B.BB + B.HBP)
             / NULLIF(B.AB + B.BB + B.HBP + B.SF, 0)
             + (B.H + B.DOUBLES + 2 * B.TRIPLES + 3 * B.HR)
             / NULLIF(B.AB, 0), 3) AS OPS,
       ROUND(B.SB / NULLIF(B.SB + B.CS, 0), 3) AS SB_PCT
  FROM KBO_BATTER_STATS B
  JOIN KBO_GAME G ON G.GAME_ID = B.GAME_ID
  JOIN KBO_PLAYER P ON P.PLAYER_ID = B.PLAYER_ID
  JOIN KBO_TEAM T ON T.TEAM_ID = B.TEAM_ID
 CROSS JOIN SELECTED_TEAM S
 WHERE G.SEASON_ID = 202501
   AND G.GAME_ID = 20259900 + B.TEAM_ID
   AND B.TEAM_ID = S.TEAM_ID
 ORDER BY B.PA DESC, B.H DESC, P.PLAYER_NAME, B.PLAYER_ID;

-- All 2025 Excel-loaded batter records (398 rows).
-- Run this SELECT with Ctrl+Enter.
SELECT B.PLAYER_ID,
       P.PLAYER_NAME,
       T.TEAM_ID,
       T.TEAM_NAME,
       B.PA,
       B.AB,
       B.H,
       B.DOUBLES,
       B.TRIPLES,
       B.HR,
       B.RBI,
       B.RUNS,
       B.BB,
       B.HBP,
       B.SO,
       B.SH,
       B.SF,
       B.SB,
       B.CS,
       B.GIDP,
       B.ERRORS,
       ROUND(B.H / NULLIF(B.AB, 0), 3) AS BA,
       ROUND((B.H + B.BB + B.HBP)
             / NULLIF(B.AB + B.BB + B.HBP + B.SF, 0), 3) AS OBP,
       ROUND((B.H + B.DOUBLES + 2 * B.TRIPLES + 3 * B.HR)
             / NULLIF(B.AB, 0), 3) AS SLG,
       ROUND((B.H + B.BB + B.HBP)
             / NULLIF(B.AB + B.BB + B.HBP + B.SF, 0)
             + (B.H + B.DOUBLES + 2 * B.TRIPLES + 3 * B.HR)
             / NULLIF(B.AB, 0), 3) AS OPS,
       ROUND(B.SB / NULLIF(B.SB + B.CS, 0), 3) AS SB_PCT
  FROM KBO_BATTER_STATS B
  JOIN KBO_GAME G ON G.GAME_ID = B.GAME_ID
  JOIN KBO_PLAYER P ON P.PLAYER_ID = B.PLAYER_ID
  JOIN KBO_TEAM T ON T.TEAM_ID = B.TEAM_ID
 WHERE G.SEASON_ID = 202501
   AND G.GAME_ID = 20259900 + B.TEAM_ID
 ORDER BY T.TEAM_ID, B.PA DESC, B.H DESC, P.PLAYER_NAME, B.PLAYER_ID;

-- All 2025 Excel-loaded pitcher records (281 rows).
-- IP_DISPLAY converts the stored outs back to baseball innings.
SELECT P.PLAYER_ID,
       PL.PLAYER_NAME,
       T.TEAM_ID,
       T.TEAM_NAME,
       P.OUTS_RECORDED,
       TO_CHAR(TRUNC(P.OUTS_RECORDED / 3), 'FM999990')
           || CASE MOD(P.OUTS_RECORDED, 3)
                  WHEN 1 THEN ' 1/3'
                  WHEN 2 THEN ' 2/3'
                  ELSE ''
              END AS IP_DISPLAY,
      
       P.HITS_ALLOWED,
       P.HR_ALLOWED,
       P.BB_ALLOWED,
       P.HBP_ALLOWED,
       P.STRIKEOUTS,
       P.RUNS_ALLOWED,
       P.EARNED_RUNS,
       P.DECISION,
       ROUND(P.EARNED_RUNS * 27 / NULLIF(P.OUTS_RECORDED, 0), 2) AS ERA,
       ROUND((P.HITS_ALLOWED + P.BB_ALLOWED) * 3
             / NULLIF(P.OUTS_RECORDED, 0), 3) AS WHIP
  FROM KBO_PITCHER_STATS P
  JOIN KBO_GAME G ON G.GAME_ID = P.GAME_ID
  JOIN KBO_PLAYER PL ON PL.PLAYER_ID = P.PLAYER_ID
  JOIN KBO_TEAM T ON T.TEAM_ID = P.TEAM_ID
 WHERE G.SEASON_ID = 202501
   AND G.GAME_ID = 20259900 + P.TEAM_ID
 ORDER BY T.TEAM_ID, P.OUTS_RECORDED DESC, PL.PLAYER_NAME, P.PLAYER_ID;

-- Verify that both 2025 Excel season-stat files are loaded.
-- Run this SELECT with Ctrl+Enter.
SELECT 'BATTER' AS STAT_TYPE,
       COUNT(*) AS LOADED_ROWS,
       398 AS EXPECTED_ROWS,
       COUNT(DISTINCT B.PLAYER_ID) AS PLAYER_COUNT,
       COUNT(DISTINCT B.TEAM_ID) AS TEAM_COUNT,
       CASE WHEN COUNT(*) = 398 THEN 'OK' ELSE 'CHECK' END AS LOAD_STATUS
  FROM KBO_BATTER_STATS B
  JOIN KBO_GAME G ON G.GAME_ID = B.GAME_ID
 WHERE G.SEASON_ID = 202501
   AND G.GAME_ID = 20259900 + B.TEAM_ID
UNION ALL
SELECT 'PITCHER' AS STAT_TYPE,
       COUNT(*) AS LOADED_ROWS,
       281 AS EXPECTED_ROWS,
       COUNT(DISTINCT P.PLAYER_ID) AS PLAYER_COUNT,
       COUNT(DISTINCT P.TEAM_ID) AS TEAM_COUNT,
       CASE WHEN COUNT(*) = 281 THEN 'OK' ELSE 'CHECK' END AS LOAD_STATUS
  FROM KBO_PITCHER_STATS P
  JOIN KBO_GAME G ON G.GAME_ID = P.GAME_ID
 WHERE G.SEASON_ID = 202501
   AND G.GAME_ID = 20259900 + P.TEAM_ID;

-- Change PLAYER_ID in each SELECTED_PLAYER CTE to the same registered player ID.
-- Run the hitter or pitcher SELECT with Ctrl+Enter.
WITH SELECTED_PLAYER AS (
     SELECT 50106 AS PLAYER_ID
       FROM DUAL
)
SELECT B.PLAYER_ID,
        P.PLAYER_NAME,
        T.TEAM_ID,
        T.TEAM_NAME,
        B.PA,
        B.AB,
        B.H,
        B.DOUBLES,
        B.TRIPLES,
        B.HR,
        B.RBI,
        B.RUNS,
        B.BB,
        B.HBP,
        B.SO,
        B.SH,
        B.SF,
        B.SB,
        B.CS,
        B.GIDP,
        B.ERRORS,
        ROUND(B.H / NULLIF(B.AB, 0), 3) AS BA,
        ROUND((B.H + B.BB + B.HBP)
              / NULLIF(B.AB + B.BB + B.HBP + B.SF, 0), 3) AS OBP,
        ROUND((B.H + B.DOUBLES + 2 * B.TRIPLES + 3 * B.HR)
              / NULLIF(B.AB, 0), 3) AS SLG,
        ROUND((B.H + B.BB + B.HBP)
              / NULLIF(B.AB + B.BB + B.HBP + B.SF, 0)
              + (B.H + B.DOUBLES + 2 * B.TRIPLES + 3 * B.HR)
              / NULLIF(B.AB, 0), 3) AS OPS,
        ROUND(B.SB / NULLIF(B.SB + B.CS, 0), 3) AS SB_PCT
   FROM KBO_BATTER_STATS B
   JOIN KBO_GAME G ON G.GAME_ID = B.GAME_ID
   JOIN KBO_PLAYER P ON P.PLAYER_ID = B.PLAYER_ID
   JOIN KBO_TEAM T ON T.TEAM_ID = B.TEAM_ID
  CROSS JOIN SELECTED_PLAYER S
  WHERE G.SEASON_ID = 202501
    AND G.GAME_ID = 20259900 + B.TEAM_ID
    AND B.PLAYER_ID = S.PLAYER_ID;

WITH SELECTED_PLAYER AS (
     SELECT 50106 AS PLAYER_ID
       FROM DUAL
)
SELECT P.PLAYER_ID,
        PL.PLAYER_NAME,
        T.TEAM_ID,
        T.TEAM_NAME,
        P.OUTS_RECORDED,
        TO_CHAR(TRUNC(P.OUTS_RECORDED / 3), 'FM999990')
            || CASE MOD(P.OUTS_RECORDED, 3)
                   WHEN 1 THEN ' 1/3'
                   WHEN 2 THEN ' 2/3'
                   ELSE ''
               END AS IP_DISPLAY,
        P.BATTERS_FACED,
        P.PITCH_COUNT,
        P.HITS_ALLOWED,
        P.HR_ALLOWED,
        P.BB_ALLOWED,
        P.HBP_ALLOWED,
        P.STRIKEOUTS,
        P.RUNS_ALLOWED,
        P.EARNED_RUNS,
        P.DECISION,
        ROUND(P.EARNED_RUNS * 27 / NULLIF(P.OUTS_RECORDED, 0), 2) AS ERA,
        ROUND((P.HITS_ALLOWED + P.BB_ALLOWED) * 3
              / NULLIF(P.OUTS_RECORDED, 0), 3) AS WHIP
   FROM KBO_PITCHER_STATS P
   JOIN KBO_GAME G ON G.GAME_ID = P.GAME_ID
   JOIN KBO_PLAYER PL ON PL.PLAYER_ID = P.PLAYER_ID
   JOIN KBO_TEAM T ON T.TEAM_ID = P.TEAM_ID
  CROSS JOIN SELECTED_PLAYER S
  WHERE G.SEASON_ID = 202501
    AND G.GAME_ID = 20259900 + P.TEAM_ID
    AND P.PLAYER_ID = S.PLAYER_ID;


