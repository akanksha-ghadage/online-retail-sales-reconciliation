-- 05_products.sql : rank products by gross and by net with ROW_NUMBER (full period, merchandise only;
-- ties broken by ProductKey so ranks are deterministic). RankChange = GrossRank - NetRank
-- (negative = product falls after credits).
DROP TABLE IF EXISTS rpt_product_rank;
CREATE TABLE rpt_product_rank AS
WITH p AS (
  SELECT ProductKey, ProductLabel, ROUND(SUM(GrossAmt),2) Gross, ROUND(SUM(CreditAmt),2) Credits,
         ROUND(SUM(GrossAmt)-SUM(CreditAmt),2) Net, SUM(LineClass LIKE 'Credit%') CreditLines,
         COUNT(DISTINCT CASE WHEN LineClass LIKE 'Credit%' THEN InvoiceNo END) CreditInvoices
  FROM lines WHERE ExclusionReason IS NULL GROUP BY ProductKey, ProductLabel
)
SELECT p.*, ROUND(Credits/NULLIF(Gross,0),4) CreditValueRatio,
  ROW_NUMBER() OVER (ORDER BY Gross DESC, ProductKey) GrossRank,
  ROW_NUMBER() OVER (ORDER BY Net DESC, ProductKey)   NetRank
FROM p;
ALTER TABLE rpt_product_rank ADD COLUMN RankChange INTEGER;
UPDATE rpt_product_rank SET RankChange = GrossRank - NetRank;

-- same ranking inside each country
DROP TABLE IF EXISTS rpt_product_country_rank;
CREATE TABLE rpt_product_country_rank AS
WITH p AS (
  SELECT Country, ProductKey, ProductLabel, ROUND(SUM(GrossAmt),2) Gross, ROUND(SUM(CreditAmt),2) Credits,
         ROUND(SUM(GrossAmt)-SUM(CreditAmt),2) Net, SUM(LineClass LIKE 'Credit%') CreditLines,
         GROUP_CONCAT(DISTINCT CASE WHEN LineClass LIKE 'Credit%' THEN InvoiceNo END) CreditInvoiceList
  FROM lines WHERE ExclusionReason IS NULL GROUP BY Country, ProductKey, ProductLabel
)
SELECT p.*, ROUND(Credits/NULLIF(Gross,0),4) CreditValueRatio,
  ROW_NUMBER() OVER (PARTITION BY Country ORDER BY Gross DESC, ProductKey) GrossRankInCountry,
  ROW_NUMBER() OVER (PARTITION BY Country ORDER BY Net DESC, ProductKey)   NetRankInCountry,
  COUNT(*) OVER (PARTITION BY Country) ProductsInCountry
FROM p;
ALTER TABLE rpt_product_country_rank ADD COLUMN RankChange INTEGER;
UPDATE rpt_product_country_rank SET RankChange = GrossRankInCountry - NetRankInCountry;
