SET DEFINE OFF
SET SERVEROUTPUT ON

PROMPT === V_GAME_RESULT: 경기별 이닝 합산 점수와 결과 ===
SELECT GAME_ID, GAME_STATUS, AWAY_SCORE, HOME_SCORE, WINNER_TEAM_ID, RESULT_TYPE
  FROM V_GAME_RESULT
 WHERE SEASON_ID = 202501
 ORDER BY GAME_AT;

PROMPT === V_SEASON_BATTER_STATS: 시즌 타자 누적 및 비율 지표 ===
SELECT PLAYER_ID, PLAYER_NAME, PA, AB, H, HR, BA, OBP, SLG, OPS, SB_PCT
  FROM V_SEASON_BATTER_STATS
 WHERE SEASON_ID = 202501
 ORDER BY PLAYER_ID;

PROMPT === V_SEASON_PITCHER_STATS: 시즌 투수 누적 및 투구 지표 ===
SELECT PLAYER_ID, PLAYER_NAME, G, GS, OUTS_RECORDED, IP_DISPLAY, ERA, WHIP
  FROM V_SEASON_PITCHER_STATS
 WHERE SEASON_ID = 202501
 ORDER BY PLAYER_ID;

PROMPT === V_SEASON_TEAM_STANDINGS: 시즌 구단 순위 ===
SELECT TEAM_ID, TEAM_NAME, W, L, D, WIN_PCT, GB
  FROM V_SEASON_TEAM_STANDINGS
 WHERE SEASON_ID = 202501
 ORDER BY WIN_PCT DESC NULLS LAST, W DESC, L, TEAM_ID;

PROMPT === Negative test 1: 동일 홈/원정 구단은 CHECK 제약으로 거부 ===
BEGIN
    INSERT INTO KBO_GAME
        (GAME_ID, SEASON_ID, BALLPARK_ID, HOME_TEAM_ID, AWAY_TEAM_ID, GAME_AT, GAME_STATUS)
    VALUES
        (20259999, 202501, 1, 1, 1, TIMESTAMP '2025-09-30 18:30:00', '예정');
    RAISE_APPLICATION_ERROR(-20990, '테스트 실패: 홈팀과 원정팀이 같은 경기가 입력되었습니다.');
EXCEPTION
    WHEN OTHERS THEN
        IF SQLCODE = -2290 THEN
            DBMS_OUTPUT.PUT_LINE('통과: 홈팀=원정팀 입력이 CHECK 제약으로 차단되었습니다.');
        ELSE
            RAISE;
        END IF;
END;
/

PROMPT === Negative test 2: 홈런이 안타보다 큰 타격 기록은 CHECK 제약으로 거부 ===
BEGIN
    INSERT INTO KBO_BATTER_STATS (GAME_ID, PLAYER_ID, TEAM_ID, PA, AB, H, HR)
    VALUES (20250101, 80000004, 1, 1, 1, 0, 1);
    RAISE_APPLICATION_ERROR(-20990, '테스트 실패: 홈런이 안타보다 큰 기록이 입력되었습니다.');
EXCEPTION
    WHEN OTHERS THEN
        IF SQLCODE = -2290 THEN
            DBMS_OUTPUT.PUT_LINE('통과: HR > H 입력이 CHECK 제약으로 차단되었습니다.');
        ELSE
            RAISE;
        END IF;
END;
/

PROMPT === Negative test 3: 경기 참가팀이 아닌 구단의 타격 기록은 트리거로 거부 ===
BEGIN
    INSERT INTO KBO_BATTER_STATS (GAME_ID, PLAYER_ID, TEAM_ID, PA, AB, H)
    VALUES (20250101, 80000001, 2, 1, 1, 0);
    RAISE_APPLICATION_ERROR(-20990, '테스트 실패: 경기 참가팀이 아닌 구단 기록이 입력되었습니다.');
EXCEPTION
    WHEN OTHERS THEN
        IF SQLCODE = -20001 THEN
            DBMS_OUTPUT.PUT_LINE('통과: 경기 참가팀이 아닌 TEAM_ID가 트리거로 차단되었습니다.');
        ELSE
            RAISE;
        END IF;
END;
/

PROMPT === Negative test 4: 동일 경기·구단의 두 번째 선발투수는 조건부 고유 인덱스로 거부 ===
BEGIN
    SAVEPOINT BEFORE_STARTER_NEGATIVE_TEST;
    INSERT INTO KBO_PITCHER_STATS (GAME_ID, PLAYER_ID, TEAM_ID, IS_STARTER)
    VALUES (20250104, 80000014, 6, 'Y');

    BEGIN
        INSERT INTO KBO_PITCHER_STATS (GAME_ID, PLAYER_ID, TEAM_ID, IS_STARTER)
        VALUES (20250104, 80000015, 6, 'Y');
        RAISE_APPLICATION_ERROR(-20990, '테스트 실패: 같은 팀의 두 번째 선발투수가 입력되었습니다.');
    EXCEPTION
        WHEN OTHERS THEN
            IF SQLCODE = -1 THEN
                DBMS_OUTPUT.PUT_LINE('통과: 경기·구단별 두 번째 선발투수가 고유 인덱스로 차단되었습니다.');
            ELSE
                RAISE;
            END IF;
    END;
    ROLLBACK TO BEFORE_STARTER_NEGATIVE_TEST;
EXCEPTION
    WHEN OTHERS THEN
        ROLLBACK TO BEFORE_STARTER_NEGATIVE_TEST;
        RAISE;
END;
/

COMMIT;
