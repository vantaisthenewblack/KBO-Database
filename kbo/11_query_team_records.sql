SELECT G.SOURCE_GAME_ID AS EXCEL_GAME_ID,
       G.GAME_ID AS DB_GAME_ID,
       G.GAME_AT,
       G.BALLPARK_ID,
       BP.BALLPARK_NAME,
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
       V.HOME_SCORE,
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
       V.AWAY_SCORE,
       G.GAME_STATUS,
       G.SOURCE_STATUS AS EXCEL_STATUS,
       G.SOURCE_RESULT_TYPE AS EXCEL_RESULT,
       V.RESULT_TYPE AS CALCULATED_RESULT,
       V.WINNER_TEAM_ID
  FROM KBO_GAME G
  JOIN KBO_BALLPARK BP ON BP.BALLPARK_ID = G.BALLPARK_ID
  JOIN V_GAME_RESULT V ON V.GAME_ID = G.GAME_ID
 WHERE G.SEASON_ID = 202501
   AND G.SOURCE_GAME_ID IS NOT NULL
 ORDER BY G.GAME_AT, G.SOURCE_GAME_ID;

-- Change TEAM_ID, then run this SELECT with Ctrl+Enter.
-- TEAM_ID: 1=LG, 2=KT, 3=SSG, 4=NC, 5=DOOSAN, 6=KIA, 7=SAMSUNG, 8=HANWHA, 9=KIWOOM, 10=LOTTE
WITH SELECTED_TEAM AS (
    SELECT 1 AS TEAM_ID
      FROM DUAL
)
SELECT G.SOURCE_GAME_ID AS EXCEL_GAME_ID,
       G.GAME_AT,
       G.BALLPARK_ID,
       BP.BALLPARK_NAME,
       S.TEAM_ID,
       CASE S.TEAM_ID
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
       END AS TEAM,
       CASE
           WHEN G.HOME_TEAM_ID = S.TEAM_ID THEN 'HOME'
           ELSE 'AWAY'
       END AS VENUE,
       CASE
           WHEN G.HOME_TEAM_ID = S.TEAM_ID THEN G.AWAY_TEAM_ID
           ELSE G.HOME_TEAM_ID
       END AS OPPONENT_ID,
       CASE
           WHEN G.HOME_TEAM_ID = S.TEAM_ID THEN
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
               END
           ELSE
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
               END
       END AS OPPONENT,
       CASE
           WHEN G.HOME_TEAM_ID = S.TEAM_ID THEN V.HOME_SCORE
           ELSE V.AWAY_SCORE
       END AS RUNS_FOR,
       CASE
           WHEN G.HOME_TEAM_ID = S.TEAM_ID THEN V.AWAY_SCORE
           ELSE V.HOME_SCORE
       END AS RUNS_AGAINST,
       G.GAME_STATUS,
       V.RESULT_TYPE,
       CASE
           WHEN V.RESULT_TYPE = '미종료' THEN 'NOT_FINISHED'
           WHEN V.RESULT_TYPE = '기록없음' THEN 'NO_SCORE'
           WHEN V.RESULT_TYPE = '무승부' THEN 'DRAW'
           WHEN V.WINNER_TEAM_ID = S.TEAM_ID THEN 'WIN'
           WHEN V.WINNER_TEAM_ID IS NOT NULL THEN 'LOSS'
           ELSE 'NO_RESULT'
       END AS TEAM_RESULT
  FROM KBO_GAME G
  JOIN KBO_BALLPARK BP ON BP.BALLPARK_ID = G.BALLPARK_ID
  JOIN V_GAME_RESULT V ON V.GAME_ID = G.GAME_ID
 CROSS JOIN SELECTED_TEAM S
 WHERE G.SEASON_ID = 202501
   AND G.SOURCE_GAME_ID IS NOT NULL
   AND S.TEAM_ID IN (SELECT TEAM_ID FROM KBO_TEAM)
   AND S.TEAM_ID IN (G.HOME_TEAM_ID, G.AWAY_TEAM_ID)
 ORDER BY G.GAME_AT, G.SOURCE_GAME_ID;

-- Change TEAM_A_ID and TEAM_B_ID, then run this SELECT with Ctrl+Enter.
-- TEAM_ID: 1=LG, 2=KT, 3=SSG, 4=NC, 5=DOOSAN, 6=KIA, 7=SAMSUNG, 8=HANWHA, 9=KIWOOM, 10=LOTTE
WITH SELECTED_TEAMS AS (
    SELECT 1 AS TEAM_A_ID,
           2 AS TEAM_B_ID
      FROM DUAL
)
SELECT G.SOURCE_GAME_ID AS EXCEL_GAME_ID,
       G.GAME_AT,
       G.BALLPARK_ID,
       BP.BALLPARK_NAME,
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
       V.HOME_SCORE,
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
       V.AWAY_SCORE,
       G.GAME_STATUS,
       V.RESULT_TYPE,
       V.WINNER_TEAM_ID,
       CASE
           WHEN V.WINNER_TEAM_ID = S.TEAM_A_ID THEN 'TEAM_A_WIN'
           WHEN V.WINNER_TEAM_ID = S.TEAM_B_ID THEN 'TEAM_A_LOSS'
           WHEN V.RESULT_TYPE = '무승부' THEN 'DRAW'
           ELSE 'NO_DECISION'
       END AS TEAM_A_RESULT
  FROM KBO_GAME G
  JOIN KBO_BALLPARK BP ON BP.BALLPARK_ID = G.BALLPARK_ID
  JOIN V_GAME_RESULT V ON V.GAME_ID = G.GAME_ID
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
