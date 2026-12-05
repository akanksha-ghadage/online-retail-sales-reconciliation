-- 02_lines.sql : classify every source line (independent re-implementation of the Excel rules).
DROP VIEW IF EXISTS v_lines;
CREATE VIEW v_lines AS
WITH base AS (
  SELECT s.*,
         UPPER(TRIM(StockCode))                         AS ProductKey,
         SUBSTR(InvoiceDate,1,7)                        AS InvoiceMonth,
         ROUND(Quantity * UnitPrice, 3)                 AS LineAmount,
         CASE WHEN InvoiceNo LIKE 'C%' THEN 1 ELSE 0 END AS IsCInvoice,
         ROW_NUMBER() OVER (PARTITION BY InvoiceNo, StockCode, IFNULL(Description,'~'), Quantity,
                            InvoiceDate, UnitPrice, IFNULL(CustomerID,'~'), Country
                            ORDER BY SourceRow)        AS RepeatNo
  FROM source_lines s
), r AS (
  SELECT b.*,
    CASE
      WHEN InvoiceNo IS NULL OR StockCode = '' OR Quantity IS NULL OR Quantity = 0 OR UnitPrice IS NULL
           OR InvoiceDate NOT BETWEEN '2010-12-01' AND '2011-12-09 23:59:59'  THEN 'E1 Invalid field'
      WHEN InvoiceNo LIKE 'A%'                                              THEN 'E2 Bad-debt adjustment (A invoice)'
      WHEN ProductKey IN ('POST','DOT','M','C2','D','S','BANK CHARGES','AMAZONFEE','CRUK','B')
           OR ProductKey LIKE 'GIFT\_%' ESCAPE '\'                         THEN 'E3 Non-merchandise code'
      WHEN UnitPrice = 0 AND Quantity < 0                                   THEN 'E4 Zero price, negative qty (stock adjustment)'
      WHEN UnitPrice = 0                                                    THEN 'E5 Zero price, positive qty'
      WHEN UnitPrice < 0                                                    THEN 'E6 Negative unit price'
      WHEN RepeatNo > 1                                                     THEN 'E7 Exact repeat of earlier line'
    END AS ExclusionReason
  FROM base b
)
SELECT r.*,
  CASE WHEN ExclusionReason IS NOT NULL THEN 'Excluded'
       WHEN Quantity > 0 AND IsCInvoice = 0 THEN 'Sale'
       WHEN Quantity < 0 AND IsCInvoice = 1 THEN 'Credit - C cancellation'
       WHEN Quantity < 0 AND IsCInvoice = 0 THEN 'Credit - non-C negative'
       ELSE 'Positive C line' END                                           AS LineClass,
  CASE WHEN ExclusionReason IS NULL AND Quantity > 0 AND IsCInvoice = 0 THEN LineAmount ELSE 0 END AS GrossAmt,
  CASE WHEN ExclusionReason IS NULL AND Quantity < 0 THEN -LineAmount ELSE 0 END                   AS CreditAmt,
  CASE WHEN ExclusionReason IS NULL AND Quantity < 0 AND IsCInvoice = 1 THEN -LineAmount ELSE 0 END AS CreditC,
  CASE WHEN ExclusionReason IS NULL AND Quantity < 0 AND IsCInvoice = 0 THEN -LineAmount ELSE 0 END AS CreditNonC
FROM r;

-- materialise with the lookup join; the row-count check proves the join adds no rows
DROP TABLE IF EXISTS lines;
CREATE TABLE lines AS
SELECT v.*, p.ProductLabel, p.Category FROM v_lines v LEFT JOIN product_lookup p ON p.ProductKey = v.ProductKey;
