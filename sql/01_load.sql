-- 01_load.sql : raw source table. Keys stay TEXT so leading zeros / letters survive.
DROP TABLE IF EXISTS source_lines;
CREATE TABLE source_lines (
  SourceRow   INTEGER PRIMARY KEY,   -- row number in Online Retail.xlsx (header = row 1)
  InvoiceNo   TEXT NOT NULL,
  StockCode   TEXT NOT NULL,
  Description TEXT,
  Quantity    INTEGER,
  InvoiceDate TEXT,                  -- 'YYYY-MM-DD HH:MM:SS'
  UnitPrice   REAL,
  CustomerID  TEXT,                  -- nullable; never an exclusion reason on its own
  Country     TEXT
);
DROP TABLE IF EXISTS product_lookup;
CREATE TABLE product_lookup (
  ProductKey TEXT PRIMARY KEY,       -- UPPER(TRIM(StockCode)); PK enforces one row per code
  ProductLabel TEXT NOT NULL,
  Category TEXT NOT NULL,
  SourceDescVariants INTEGER
);
