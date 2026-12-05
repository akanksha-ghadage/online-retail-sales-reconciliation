"""Step 1: read the UCI source workbook, keep keys as text, write WORKDIR/raw.pkl and WORKDIR/source_lines.csv.
Usage: python python/prepare.py "Online Retail.xlsx" WORKDIR"""
import sys, os, pandas as pd
src, W = sys.argv[1], sys.argv[2]; os.makedirs(W, exist_ok=True)
df = pd.read_excel(src, dtype={"InvoiceNo": str, "StockCode": str})
df.to_pickle(f"{W}/raw.pkl")
out = df.copy(); out.insert(0, "SourceRow", range(2, len(out) + 2))
out["InvoiceDate"] = out.InvoiceDate.dt.strftime("%Y-%m-%d %H:%M:%S")
out.to_csv(f"{W}/source_lines.csv", index=False)
print("rows", len(df))
