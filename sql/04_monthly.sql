-- 04_monthly.sql : invoice month x country, with month-over-month via LAG.
-- December 2011 runs only to 9 Dec 2011: flagged partial and kept out of MoM comparisons.
DROP TABLE IF EXISTS rpt_month_country;
CREATE TABLE rpt_month_country AS
WITH m AS (
  SELECT InvoiceMonth, Country,
         SUM(CASE WHEN LineClass='Sale' THEN 1 ELSE 0 END)              AS SaleLines,
         SUM(CASE WHEN LineClass LIKE 'Credit%' THEN 1 ELSE 0 END)     AS CreditLines,
         ROUND(SUM(GrossAmt),2) AS Gross, ROUND(SUM(CreditC),2) AS CreditsC,
         ROUND(SUM(CreditNonC),2) AS CreditsNonC, ROUND(SUM(CreditAmt),2) AS Credits,
         ROUND(SUM(GrossAmt) - SUM(CreditAmt),2) AS Net
  FROM lines WHERE ExclusionReason IS NULL GROUP BY InvoiceMonth, Country
), f AS (
  SELECT m.*, CASE WHEN InvoiceMonth = '2011-12' THEN 'Partial (1-9 Dec)' ELSE 'Complete' END AS MonthStatus FROM m
)
SELECT f.*,
  ROUND(Credits / NULLIF(Gross,0), 4) AS CreditValueRatio,
  CASE WHEN MonthStatus='Complete' THEN LAG(Net) OVER w END                       AS PrevMonthNet,
  CASE WHEN MonthStatus='Complete' THEN ROUND(Net - LAG(Net) OVER w,2) END        AS MoMNetChange,
  CASE WHEN MonthStatus='Complete' THEN ROUND(Net / NULLIF(LAG(Net) OVER w,0) - 1,4) END AS MoMNetPct
FROM f
WINDOW w AS (PARTITION BY Country, MonthStatus ORDER BY InvoiceMonth)
ORDER BY InvoiceMonth, Country;
-- note: LAG pairs consecutive months a country traded in; a gap month is visible via PrevMonth below.

DROP TABLE IF EXISTS rpt_month;
CREATE TABLE rpt_month AS
WITH m AS (
  SELECT InvoiceMonth, SUM(SaleLines) SaleLines, SUM(CreditLines) CreditLines,
         ROUND(SUM(Gross),2) Gross, ROUND(SUM(CreditsC),2) CreditsC, ROUND(SUM(CreditsNonC),2) CreditsNonC,
         ROUND(SUM(Credits),2) Credits, ROUND(SUM(Net),2) Net, MAX(MonthStatus) MonthStatus
  FROM rpt_month_country GROUP BY InvoiceMonth
)
SELECT m.*, ROUND(Credits/NULLIF(Gross,0),4) AS CreditValueRatio,
  CASE WHEN MonthStatus='Complete' THEN LAG(InvoiceMonth) OVER w END AS PrevMonth,
  CASE WHEN MonthStatus='Complete' THEN ROUND(Gross - LAG(Gross) OVER w,2) END AS MoMGrossChange,
  CASE WHEN MonthStatus='Complete' THEN ROUND(Net - LAG(Net) OVER w,2) END AS MoMNetChange,
  CASE WHEN MonthStatus='Complete' THEN ROUND(Net / LAG(Net) OVER w - 1,4) END AS MoMNetPct
FROM m
WINDOW w AS (PARTITION BY MonthStatus ORDER BY InvoiceMonth)
ORDER BY InvoiceMonth;
