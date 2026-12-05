import sqlite3, sys, glob, os, pandas as pd
W=sys.argv[1]; db=f"{W}/retail.db"; SQL=os.path.dirname(os.path.abspath(__file__))
import os; os.path.exists(db) and os.remove(db)
con=sqlite3.connect(db)
con.executescript(open(f"{SQL}/01_load.sql").read())
src=pd.read_csv(f"{W}/source_lines.csv",dtype={'InvoiceNo':str,'StockCode':str,'Description':str,'Country':str})
src['CustomerID']=src.CustomerID.astype('Int64').astype(str).replace('<NA>',None)
con.executemany("INSERT INTO source_lines VALUES (?,?,?,?,?,?,?,?,?)",
  [tuple(None if (isinstance(v,float) and v!=v) else v for v in r) for r in src.itertuples(index=False)])
lk=pd.read_csv(f"{W}/product_lookup.csv",dtype=str,keep_default_na=False)
con.executemany("INSERT INTO product_lookup VALUES (?,?,?,?)",lk.itertuples(index=False))
con.commit()
for f in sorted(glob.glob(f"{SQL}/0[2-9]*.sql")):
    con.executescript(open(f).read()); print("ran",f)
for t in ['rpt_audit','rpt_join_check','rpt_month']:
    print(pd.read_sql(f"select * from {t}",con).to_string())
OUTD=f"{SQL}/output"; os.makedirs(OUTD,exist_ok=True)
for t in ['rpt_audit','rpt_join_check','rpt_month','rpt_month_country','rpt_product_rank','rpt_product_country_rank','rpt_product_exceptions','rpt_top_credit_invoices']:
    pd.read_sql(f"select * from {t}",con).to_csv(f"{OUTD}/{t}.csv",index=False)
print(pd.read_sql("select count(*) n, sum(Credits) from rpt_product_exceptions",con))
