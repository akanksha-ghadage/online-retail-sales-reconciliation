-- 06_exceptions.sql : product x country rows whose ranking changes materially after credits.
-- Material = credit value >= GBP 250 AND credit value ratio >= 10% AND |rank change| >= 10 places.
-- Requiring both the amount and the ratio stops a tiny sales base (or one tiny credit) dominating.
DROP TABLE IF EXISTS rpt_product_exceptions;
CREATE TABLE rpt_product_exceptions AS
SELECT Country, ProductKey, ProductLabel, Gross, Credits, Net, CreditValueRatio,
       GrossRankInCountry, NetRankInCountry, RankChange, ProductsInCountry, CreditLines, CreditInvoiceList
FROM rpt_product_country_rank
WHERE Credits >= 250 AND CreditValueRatio >= 0.10 AND ABS(RankChange) >= 10
ORDER BY Credits DESC;

-- largest credit invoices, for tracing
DROP TABLE IF EXISTS rpt_top_credit_invoices;
CREATE TABLE rpt_top_credit_invoices AS
SELECT InvoiceNo, MIN(InvoiceDate) InvoiceDate, CustomerID, Country, COUNT(*) Lines, ROUND(SUM(CreditAmt),2) CreditValue,
       MIN(SourceRow) FirstSourceRow, MAX(SourceRow) LastSourceRow
FROM lines WHERE ExclusionReason IS NULL AND LineClass LIKE 'Credit%'
GROUP BY InvoiceNo, CustomerID, Country ORDER BY CreditValue DESC LIMIT 25;
