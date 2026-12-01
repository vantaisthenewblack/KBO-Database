-- Change TEAM_A_ID and TEAM_B_ID, then run each SELECT with Ctrl+Enter.
-- TEAM_ID: 1=LG, 2=KT, 3=SSG, 4=NC, 5=DOOSAN, 6=KIA, 7=SAMSUNG, 8=HANWHA, 9=KIWOOM, 10=LOTTE

-- Count Excel-sourced head-to-head games.
WITH SELECTED_TEAMS AS (
    SELECT 1 AS TEAM_A_ID,
           2 AS TEAM_B_ID
      FROM DUAL
)
SELECT COUNT(*) AS SOURCE_MATCHUP_GAMES
  FROM KBO_GAME G
 CROSS JOIN SELECTED_TEAMS S
 WHERE G.SEASON_ID = 202501
   AND G.SOURCE_GAME_ID IS NOT NULL
   AND S.TEAM_A_ID <> S.TEAM_B_ID
   AND (
       (G.HOME_TEAM_ID = S.TEAM_A_ID AND G.AWAY_TEAM_ID = S.TEAM_B_ID)
       OR
       (G.HOME_TEAM_ID = S.TEAM_B_ID AND G.AWAY_TEAM_ID = S.TEAM_A_ID)
   );

-- Show Excel-sourced head-to-head game results.
WITH SELECTED_TEAMS AS (
    SELECT 1 AS TEAM_A_ID,
           2 AS TEAM_B_ID
      FROM DUAL
)
SELECT G.GAME_AT,
       G.SOURCE_GAME_ID,
       G.HOME_TEAM_ID,
       CASE G.HOME_TEAM_ID
           WHEN 1 THEN 'LG'
           WHEN 2 THEN 'KT'
           WHEN 3 THEN 'SSG'
           WHEN 4 THEN 'NC'
           WHEN 5 THEN 'DOOSAN'
           WHEN 6 THEN 'KIA'
           WHEN 7 THEN 'SAMSUNG'
           WHEN 8 THEN 'HANWHA'
           WHEN 9 THEN 'KIWOOM'
           WHEN 10 THEN 'LOTTE'
       END AS HOME_TEAM,
       G.HOME_SCORE,
       G.AWAY_TEAM_ID,
       CASE G.AWAY_TEAM_ID
           WHEN 1 THEN 'LG'
           WHEN 2 THEN 'KT'
           WHEN 3 THEN 'SSG'
           WHEN 4 THEN 'NC'
           WHEN 5 THEN 'DOOSAN'
           WHEN 6 THEN 'KIA'
           WHEN 7 THEN 'SAMSUNG'
           WHEN 8 THEN 'HANWHA'
           WHEN 9 THEN 'KIWOOM'
           WHEN 10 THEN 'LOTTE'
       END AS AWAY_TEAM,
       G.AWAY_SCORE,
       CASE
           WHEN G.HOME_SCORE IS NULL OR G.AWAY_SCORE IS NULL
               THEN 'NO_RESULT'
           WHEN G.HOME_SCORE = G.AWAY_SCORE
               THEN 'DRAW'
           WHEN G.HOME_TEAM_ID = S.TEAM_A_ID AND G.HOME_SCORE > G.AWAY_SCORE
               THEN 'TEAM_A_WIN'
           WHEN G.AWAY_TEAM_ID = S.TEAM_A_ID AND G.AWAY_SCORE > G.HOME_SCORE
               THEN 'TEAM_A_WIN'
           ELSE 'TEAM_A_LOSS'
       END AS TEAM_A_RESULT,
       CASE
           WHEN G.HOME_SCORE IS NULL OR G.AWAY_SCORE IS NULL
               THEN 'NO_SCORE'
           ELSE 'SCORED'
       END AS SCORE_STATUS
  FROM KBO_GAME G
 CROSS JOIN SELECTED_TEAMS S
 WHERE G.SEASON_ID = 202501
   AND G.SOURCE_GAME_ID IS NOT NULL
   AND S.TEAM_A_ID <> S.TEAM_B_ID
   AND (
       (G.HOME_TEAM_ID = S.TEAM_A_ID AND G.AWAY_TEAM_ID = S.TEAM_B_ID)
       OR
       (G.HOME_TEAM_ID = S.TEAM_B_ID AND G.AWAY_TEAM_ID = S.TEAM_A_ID)
   )
 ORDER BY G.GAME_AT, G.SOURCE_GAME_ID;

-- Compare 2025 Excel-loaded cumulative batter totals.
WITH TEAM_IDS AS (
    SELECT 1 AS TEAM_A_ID,
           2 AS TEAM_B_ID
      FROM DUAL
),
SELECTED_TEAMS AS (
    SELECT T.TEAM_ID,
           CASE T.TEAM_ID
               WHEN 1 THEN 'LG'
               WHEN 2 THEN 'KT'
               WHEN 3 THEN 'SSG'
               WHEN 4 THEN 'NC'
               WHEN 5 THEN 'DOOSAN'
               WHEN 6 THEN 'KIA'
               WHEN 7 THEN 'SAMSUNG'
               WHEN 8 THEN 'HANWHA'
               WHEN 9 THEN 'KIWOOM'
               WHEN 10 THEN 'LOTTE'
           END AS TEAM_CODE
      FROM KBO_TEAM T
      CROSS JOIN TEAM_IDS I
     WHERE T.TEAM_ID IN (I.TEAM_A_ID, I.TEAM_B_ID)
),
BATTER_TOTALS AS (
    SELECT B.TEAM_ID,
           COUNT(*) AS PLAYER_ROWS,
           SUM(B.PA) AS PA,
           SUM(B.AB) AS AB,
           SUM(B.H) AS H,
           SUM(B.DOUBLES) AS DOUBLES,
           SUM(B.TRIPLES) AS TRIPLES,
           SUM(B.HR) AS HR,
           SUM(B.RBI) AS RBI,
           SUM(B.RUNS) AS RUNS,
           SUM(B.BB) AS BB,
           SUM(B.HBP) AS HBP,
           SUM(B.SF) AS SF,
           SUM(B.SB) AS SB,
           SUM(B.CS) AS CS
      FROM KBO_BATTER_STATS B
      JOIN KBO_GAME G ON G.GAME_ID = B.GAME_ID
      CROSS JOIN TEAM_IDS I
     WHERE G.SEASON_ID = 202501
       AND G.GAME_ID = 20259900 + B.TEAM_ID
       AND B.TEAM_ID IN (I.TEAM_A_ID, I.TEAM_B_ID)
     GROUP BY B.TEAM_ID
)
SELECT T.TEAM_ID,
       T.TEAM_CODE,
       NVL(B.PLAYER_ROWS, 0) AS PLAYER_ROWS,
       NVL(B.PA, 0) AS PA,
       NVL(B.AB, 0) AS AB,
       NVL(B.H, 0) AS H,
       NVL(B.HR, 0) AS HR,
       NVL(B.RBI, 0) AS RBI,
       NVL(B.RUNS, 0) AS RUNS,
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
  FROM SELECTED_TEAMS T
  LEFT JOIN BATTER_TOTALS B ON B.TEAM_ID = T.TEAM_ID
 ORDER BY T.TEAM_ID;

-- Compare 2025 Excel-loaded cumulative pitcher totals.
WITH TEAM_IDS AS (
    SELECT 1 AS TEAM_A_ID,
           2 AS TEAM_B_ID
      FROM DUAL
),
SELECTED_TEAMS AS (
    SELECT T.TEAM_ID,
           CASE T.TEAM_ID
               WHEN 1 THEN 'LG'
               WHEN 2 THEN 'KT'
               WHEN 3 THEN 'SSG'
               WHEN 4 THEN 'NC'
               WHEN 5 THEN 'DOOSAN'
               WHEN 6 THEN 'KIA'
               WHEN 7 THEN 'SAMSUNG'
               WHEN 8 THEN 'HANWHA'
               WHEN 9 THEN 'KIWOOM'
               WHEN 10 THEN 'LOTTE'
           END AS TEAM_CODE
      FROM KBO_TEAM T
      CROSS JOIN TEAM_IDS I
     WHERE T.TEAM_ID IN (I.TEAM_A_ID, I.TEAM_B_ID)
),
PITCHER_TOTALS AS (
    SELECT P.TEAM_ID,
           COUNT(*) AS PLAYER_ROWS,
           SUM(P.OUTS_RECORDED) AS OUTS_RECORDED,
           SUM(P.HITS_ALLOWED) AS HITS_ALLOWED,
           SUM(P.HR_ALLOWED) AS HR_ALLOWED,
           SUM(P.BB_ALLOWED) AS BB_ALLOWED,
           SUM(P.HBP_ALLOWED) AS HBP_ALLOWED,
           SUM(P.STRIKEOUTS) AS STRIKEOUTS,
           SUM(P.RUNS_ALLOWED) AS RUNS_ALLOWED,
           SUM(P.EARNED_RUNS) AS EARNED_RUNS
      FROM KBO_PITCHER_STATS P
      JOIN KBO_GAME G ON G.GAME_ID = P.GAME_ID
      CROSS JOIN TEAM_IDS I
     WHERE G.SEASON_ID = 202501
       AND G.GAME_ID = 20259900 + P.TEAM_ID
       AND P.TEAM_ID IN (I.TEAM_A_ID, I.TEAM_B_ID)
     GROUP BY P.TEAM_ID
)
SELECT T.TEAM_ID,
       T.TEAM_CODE,
       NVL(P.PLAYER_ROWS, 0) AS PLAYER_ROWS,
       NVL(P.OUTS_RECORDED, 0) AS OUTS_RECORDED,
       TO_CHAR(TRUNC(NVL(P.OUTS_RECORDED, 0) / 3))
           || CASE MOD(NVL(P.OUTS_RECORDED, 0), 3)
                  WHEN 0 THEN ''
                  ELSE ' ' || TO_CHAR(MOD(NVL(P.OUTS_RECORDED, 0), 3)) || '/3'
              END AS IP_DISPLAY,
       NVL(P.HITS_ALLOWED, 0) AS HITS_ALLOWED,
       NVL(P.HR_ALLOWED, 0) AS HR_ALLOWED,
       NVL(P.BB_ALLOWED, 0) AS BB_ALLOWED,
       NVL(P.HBP_ALLOWED, 0) AS HBP_ALLOWED,
       NVL(P.STRIKEOUTS, 0) AS STRIKEOUTS,
       NVL(P.RUNS_ALLOWED, 0) AS RUNS_ALLOWED,
       NVL(P.EARNED_RUNS, 0) AS EARNED_RUNS,
       ROUND(P.EARNED_RUNS * 27 / NULLIF(P.OUTS_RECORDED, 0), 2) AS ERA,
       ROUND((P.HITS_ALLOWED + P.BB_ALLOWED) * 3
             / NULLIF(P.OUTS_RECORDED, 0), 3) AS WHIP
  FROM SELECTED_TEAMS T
  LEFT JOIN PITCHER_TOTALS P ON P.TEAM_ID = T.TEAM_ID
 ORDER BY T.TEAM_ID;
