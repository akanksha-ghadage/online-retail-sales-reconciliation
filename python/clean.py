"""Cleaning / classification rules (the Python twin of the Power Query M in pq/qryLines.pq).
Outputs lines.pkl (every source row + status) and lookup.pkl (one row per product key)."""
import re, sys
import numpy as np, pandas as pd

W = sys.argv[1]
df = pd.read_pickle(f"{W}/raw.pkl")
df.insert(0, "SourceRow", np.arange(2, len(df) + 2))  # Excel row in source sheet (header = row 1)

NONMERCH = {"POST", "DOT", "M", "C2", "D", "S", "BANK CHARGES", "AMAZONFEE", "CRUK", "B"}
df["ProductKey"] = df.StockCode.str.strip().str.upper()
df["IsCInvoice"] = df.InvoiceNo.str.startswith("C")
df["InvoiceMonth"] = df.InvoiceDate.dt.strftime("%Y-%m")
df["LineAmount"] = (df.Quantity * df.UnitPrice).round(3)

valid = (
    df.InvoiceNo.str.match(r"^[A-Z]?\d{6}$") & df.StockCode.str.len().gt(0)
    & df.InvoiceDate.between("2010-12-01", "2011-12-09 23:59:59")
    & df.Quantity.ne(0) & df.UnitPrice.notna()
)
dup = df.duplicated(subset=["InvoiceNo", "StockCode", "Description", "Quantity", "InvoiceDate",
                            "UnitPrice", "CustomerID", "Country"], keep="first")
nonmerch = df.ProductKey.isin(NONMERCH) | df.ProductKey.str.startswith("GIFT_")

reason = np.select(
    [~valid,
     df.InvoiceNo.str.startswith("A"),
     nonmerch,
     df.UnitPrice.eq(0) & df.Quantity.lt(0),
     df.UnitPrice.eq(0),
     df.UnitPrice.lt(0),
     dup],
    ["E1 Invalid field",
     "E2 Bad-debt adjustment (A invoice)",
     "E3 Non-merchandise code",
     "E4 Zero price, negative qty (stock adjustment)",
     "E5 Zero price, positive qty",
     "E6 Negative unit price",
     "E7 Exact repeat of earlier line"],
    default="")
df["ExclusionReason"] = reason
df["Status"] = np.where(df.ExclusionReason.eq(""), "Included", "Excluded")
inc = df.Status.eq("Included")
df["LineClass"] = np.select(
    [~inc, df.Quantity.gt(0) & ~df.IsCInvoice, df.Quantity.lt(0) & df.IsCInvoice,
     df.Quantity.lt(0) & ~df.IsCInvoice, df.Quantity.gt(0) & df.IsCInvoice],
    ["Excluded", "Sale", "Credit - C cancellation", "Credit - non-C negative", "Positive C line"],
    default="?")
assert not df.LineClass.isin(["?", "Positive C line"]).any()
df["GrossAmt"] = np.where(df.LineClass.eq("Sale"), df.LineAmount, 0.0)
df["CreditAmt"] = np.where(df.LineClass.str.startswith("Credit"), -df.LineAmount, 0.0)
df["NetAmt"] = df.GrossAmt - df.CreditAmt

# Product lookup: one row per ProductKey; label = most frequent non-blank description
d = df[df.Description.notna()].copy()
d["Desc"] = d.Description.str.strip().str.upper().str.replace(r"\s+", " ", regex=True)
lab = (d.groupby(["ProductKey", "Desc"]).size().reset_index(name="n")
       .sort_values(["ProductKey", "n", "Desc"], ascending=[True, False, True])
       .drop_duplicates("ProductKey"))
nd = d.groupby("ProductKey").Desc.nunique().rename("SourceDescVariants")
lk = pd.DataFrame({"ProductKey": sorted(df.ProductKey.unique())})
lk = lk.merge(lab[["ProductKey", "Desc"]], how="left").merge(nd, how="left", left_on="ProductKey", right_index=True)
lk["ProductLabel"] = lk.Desc.fillna("(NO DESCRIPTION IN SOURCE)")
lk["SourceDescVariants"] = lk.SourceDescVariants.fillna(0).astype(int)
lk["Category"] = np.where(lk.ProductKey.isin(NONMERCH) | lk.ProductKey.str.startswith("GIFT_"),
                          "Non-merchandise", "Merchandise")
lk = lk[["ProductKey", "ProductLabel", "Category", "SourceDescVariants"]]
assert lk.ProductKey.is_unique
n0 = len(df); j = df.merge(lk, on="ProductKey", how="left", validate="many_to_one")
assert len(j) == n0
df["ProductLabel"] = j.ProductLabel.values

df.to_pickle(f"{W}/lines.pkl"); lk.to_pickle(f"{W}/lookup.pkl")
print(df.ExclusionReason.replace("", "Included").value_counts().sort_index())
print(df.groupby("LineClass")[["GrossAmt", "CreditAmt"]].sum())
print("lookup rows", len(lk))
lk.to_csv(f"{W}/product_lookup.csv", index=False)
