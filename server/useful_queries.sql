-- 용접조건 DB - 자주 쓰는 조회 모음
-- HeidiSQL에서 파일 > 열기로 불러서, 보고 싶은 블록만 드래그 후 F9로 실행.
-- 명령줄이면:  mysql -u spot -p spot_welding < useful_queries.sql

USE spot_welding;

-- ─────────────────────────────────────────────────────────────
-- 1. 지금 얼마나 쌓였나 (제일 먼저 보는 것)
-- ─────────────────────────────────────────────────────────────
SELECT `source` AS 출처, COUNT(*) AS 건수
FROM `records`
GROUP BY `source`
ORDER BY 건수 DESC;
--   실측     : 과거 승인 조건표에서 시딩한 것
--   예측     : 앱이 ML로 추정해서 자동 기록한 것 (아직 사람 확인 전)
--   예측확정 : 담당자가 검토해서 맞다고 승격시킨 것


-- ─────────────────────────────────────────────────────────────
-- 2. 차종·부위별 현황
-- ─────────────────────────────────────────────────────────────
SELECT `drawing`                        AS 차종부위,
       COUNT(*)                         AS 건수,
       SUM(`squeeze` IS NOT NULL)       AS 스퀴즈있음,
       SUM(`cur3` IS NOT NULL)          AS `3통전있음`,
       ROUND(MIN(`time_cy`),1)          AS 시간최소,
       ROUND(MAX(`time_cy`),1)          AS 시간최대
FROM `records`
GROUP BY `drawing`
ORDER BY 건수 DESC;


-- ─────────────────────────────────────────────────────────────
-- 3. 두께가 두꺼울수록 통전이 길어지는가 (물리 검증)
-- ─────────────────────────────────────────────────────────────
SELECT CASE
         WHEN `total_thk` < 1.5 THEN 'A. ~1.5mm'
         WHEN `total_thk` < 2.5 THEN 'B. 1.5~2.5'
         WHEN `total_thk` < 3.5 THEN 'C. 2.5~3.5'
         WHEN `total_thk` < 5.0 THEN 'D. 3.5~5'
         ELSE                        'E. 5mm+'
       END                              AS 총두께구간,
       COUNT(*)                         AS 건수,
       ROUND(AVG(`current`),2)          AS 평균전류_kA,
       ROUND(AVG(`time_cy`),1)          AS 평균시간_CY,
       ROUND(AVG(`force`),0)            AS 평균가압력_kgf
FROM `records`
GROUP BY 총두께구간
ORDER BY 총두께구간;


-- ─────────────────────────────────────────────────────────────
-- 4. 가장 많이 나오는 판넬 조합 20개
-- ─────────────────────────────────────────────────────────────
SELECT CONCAT_WS(' + ',
         CONCAT(`mat1`,' ',`thk1`),
         CONCAT(`mat2`,' ',`thk2`),
         CONCAT(`mat3`,' ',`thk3`),
         CONCAT(`mat4`,' ',`thk4`))     AS 판넬조합,
       COUNT(*)                         AS 건수,
       ROUND(AVG(`current`),2)          AS 전류,
       ROUND(AVG(`time_cy`),1)          AS 시간,
       ROUND(AVG(`force`),0)            AS 가압력
FROM `records`
GROUP BY 판넬조합
ORDER BY 건수 DESC
LIMIT 20;


-- ─────────────────────────────────────────────────────────────
-- 5. 담당자 확인 대기 - ML이 예측해서 자동 기록한 것
--    (review_cli.py 로 승격하면 다음 재학습에 실측과 같은 비중으로 들어간다)
-- ─────────────────────────────────────────────────────────────
SELECT `id`, `created_at` AS 기록시각, `user_name` AS 작성자, `drawing` AS 도면,
       CONCAT_WS(' + ', CONCAT(`mat1`,' ',`thk1`), CONCAT(`mat2`,' ',`thk2`),
                        CONCAT(`mat3`,' ',`thk3`), CONCAT(`mat4`,' ',`thk4`)) AS 판넬조합,
       `current` AS 전류, `time_cy` AS 시간, `force` AS 가압력
FROM `records`
WHERE `source` = '예측'
ORDER BY `id` DESC
LIMIT 50;


-- ─────────────────────────────────────────────────────────────
-- 6. 최근 실사용 기록 (앱을 쓸 때마다 여기 쌓인다)
-- ─────────────────────────────────────────────────────────────
SELECT `id`, `created_at` AS 기록시각, `source` AS 출처,
       `user_name` AS 작성자, `drawing` AS 도면,
       `current` AS 전류, `time_cy` AS 시간, `force` AS 가압력
FROM `records`
ORDER BY `id` DESC
LIMIT 30;


-- ─────────────────────────────────────────────────────────────
-- 7. 스퀴즈 값 분포 - 재질이 아니라 용접건이 정하는 설비값이다
-- ─────────────────────────────────────────────────────────────
SELECT `squeeze` AS 스퀴즈_CY, COUNT(*) AS 건수,
       GROUP_CONCAT(DISTINCT `drawing` ORDER BY `drawing` SEPARATOR ', ') AS 나오는_차종
FROM `records`
WHERE `squeeze` IS NOT NULL
GROUP BY `squeeze`
ORDER BY 건수 DESC;


-- ─────────────────────────────────────────────────────────────
-- 8. 이상치 감시 - 물리적으로 말이 안 되는 값이 들어왔나
--    (0건이어야 정상. 나오면 시딩이나 로깅 쪽을 봐야 한다)
-- ─────────────────────────────────────────────────────────────
SELECT '전류 20kA 초과' AS 항목, COUNT(*) AS 건수 FROM `records` WHERE `current` > 20
UNION ALL SELECT '전류 3kA 미만',   COUNT(*) FROM `records` WHERE `current` < 3
UNION ALL SELECT '시간 50CY 초과',  COUNT(*) FROM `records` WHERE `time_cy` > 50
UNION ALL SELECT '시간 5CY 미만',   COUNT(*) FROM `records` WHERE `time_cy` < 5
UNION ALL SELECT '가압력 100 미만', COUNT(*) FROM `records` WHERE `force` < 100
UNION ALL SELECT '가압력 600 초과', COUNT(*) FROM `records` WHERE `force` > 600;


-- ─────────────────────────────────────────────────────────────
-- 9. 누적된 사양표 (앱이 사양표를 올릴 때마다 합쳐진다)
-- ─────────────────────────────────────────────────────────────
SELECT `assy_no` AS 사양, COUNT(*) AS 부품수, MAX(`updated_at`) AS 최종갱신
FROM `spec_entries`
GROUP BY `assy_no`
ORDER BY 최종갱신 DESC;


-- ─────────────────────────────────────────────────────────────
-- 10. 한글이 안 깨졌는지 눈으로 확인
-- ─────────────────────────────────────────────────────────────
SELECT `mat1`, `drawing`, `source` FROM `records` LIMIT 5;
