-- 03_audit.sql : every source line accounted for
DROP TABLE IF EXISTS rpt_audit;
CREATE TABLE rpt_audit AS
SELECT COALESCE(ExclusionReason, 'Included - ' || LineClass) AS Bucket,
       COUNT(*) AS Lines, ROUND(SUM(LineAmount), 2) AS SourceValue
FROM lines GROUP BY 1 ORDER BY 1;

DROP TABLE IF EXISTS rpt_join_check;
CREATE TABLE rpt_join_check AS
SELECT (SELECT COUNT(*) FROM source_lines)                          AS SourceLines,
       (SELECT COUNT(*) FROM v_lines)                               AS ClassifiedLines,
       (SELECT COUNT(*) FROM lines)                                 AS LinesAfterLookupJoin,
       (SELECT COUNT(*) FROM lines WHERE ProductLabel IS NULL)      AS UnmatchedLookups,
       (SELECT COUNT(*) FROM product_lookup)                        AS LookupRows,
       (SELECT COUNT(DISTINCT ProductKey) FROM product_lookup)      AS LookupDistinctKeys;
