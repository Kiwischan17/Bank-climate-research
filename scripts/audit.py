"""Kiểm toán dữ liệu ngân hàng. Không ghi đè dữ liệu nguồn."""
import argparse, csv, hashlib, json, math, re, statistics
from collections import Counter, defaultdict
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
# Mã cố định theo danh mục tài chính; không tách mã bằng ngoặc vì SHBVN (SHB).
ALIASES = {
    "ACB": ["ACB"], "AGRIBANK": ["Argibank", "Agribank"],
    "BAOVIETBANK": ["Bao Viet", "BaoVietBank"], "BID": ["BIDV"],
    "BVB": ["BVB - Viet Capital Bank", "VietCapital Bank", "BVBank"],
    "CTG": ["Vietinbank"], "EIB": ["Eximbank"], "HDB": ["HDBank"],
    "IVB": ["IVB"], "KLB": ["Kien Long Bank", "KienLongBank"],
    "MBB": ["MBbank"], "NAB": ["Nam A", "Nam A Bank"],
    "OCB": ["OCB"], "PGB": ["PG Bank"], "SHB": ["SHB"],
    "SHBVN": ["SHBVN"], "SSB": ["Seabank"], "STB": ["Sacombank"],
    "TCB": ["Tech", "TCB", "Techcombank"], "TPB": ["TP Bank", "TPBank"],
    "VCB": ["Vietcombank"], "VIB": ["VIB"], "VPB": ["VP Bank", "VPBank"],
}
def normalize(v):
    return re.sub(r'\s+', '', re.sub(r'\([^)]*\)\s*$', '', str(v)).strip()).casefold()

MAP = {normalize(a): k for k, names in ALIASES.items() for a in [k, *names]}
def bank_id(v):
    return MAP.get(normalize(v))

def number(v):
    # Sheet2 chứa số thực; chỉ đọc chuỗi phần trăm có nghĩa rõ ràng.
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v) if math.isfinite(v) else None
    if isinstance(v, str):
        try:
            s = v.strip().replace(',', '')
            return float(s[:-1])/100 if s.endswith('%') else float(s)
        except ValueError:
            pass
    return None

def year(v):
    n = number(v)
    return int(n) if n is not None and n.is_integer() and 1900 <= n <= 2100 else None

def ratio(a, b):
    return a/b if a is not None and b is not None and b > 0 else None

def rolling_z(roa, cap, history):
    # history phải là [t-2,t-1,t], đã kiểm tra đúng khóa.
    if roa is None or cap is None or len(history) != 3 or any(x is None for x in history):
        return None, None, None
    sd = statistics.stdev(history)
    z = (roa+cap)/sd if sd > 0 else None
    return sd, z, math.log(z) if z is not None and z > 0 else None

def read_rows(wb, sheet):
    for i, row in enumerate(wb[sheet].iter_rows(min_row=2, values_only=True), 2):
        if row and row[0] is not None:
            yield i, row

def source_key(row):
    return bank_id(row[0]), year(row[1])

def finance_row(row, sheet, i, key):
    # Chỉ số cột theo schema đã xác minh của hai trang tính nguồn.
    cols = {"NPL_goc":2,"LDR_goc":3,"Z_goc":4,"LLP_goc":9,"CG_goc":10}
    if sheet == "Sheet2":
        cols.update({"ROA_goc":15,"CAP_goc":17,"Total_Assets":20,"Provision_Raw":21,
                     "Gross_Loans":22,"Total_Liabilities":23,"Deposits":24,"Equity":25,
                     "Net_Income":26,"CPI_goc":27,"GDPG_goc":28,"SD_ROA_goc":29})
    else:
        cols.update({"ROA_goc":12,"CAP_goc":14,"Total_Assets":17,"Provision_Raw":18,
                     "Gross_Loans":19,"Total_Liabilities":20,"Deposits":21,"Equity":22,
                     "Net_Income":23,"CPI_goc":24,"GDPG_goc":25,"SD_ROA_goc":26})
    d = {"Bank_ID":key[0],"Year":key[1],"Bank_Name_source":str(row[0]),
         "Source_Row":f"{sheet}!{i}"}
    for col, ix in cols.items():
        d[col] = number(row[ix]) if ix < len(row) else None
    if sheet == "Tổng hợp":
        # Ngoại lệ nguồn hiện có, không áp dụng tự động cho ngân hàng/năm khác.
        money = ["Total_Assets","Provision_Raw","Gross_Loans","Total_Liabilities","Deposits","Equity","Net_Income"]
        if key == ("VPB",2024):
            for col in money:
                if d[col] is not None:
                    d[col] *= 1000
        elif key != ("BID",2024):
            for col in money:
                d[col] = None
    return d

def export(out, tables):
    wb = Workbook()
    wb.remove(wb.active)
    for name, rows in tables.items():
        fields = list(dict.fromkeys(k for row in rows for k in row))
        with (out / f"{name}.csv").open("w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=fields)
            writer.writeheader()
            writer.writerows(rows)
        ws = wb.create_sheet(name)
        if not fields:
            ws.append(["Không có dòng"])
            continue
        ws.append(fields)
        for row in rows:
            ws.append([row.get(k) for k in fields])
        ws.freeze_panes = "C2" if len(fields) >= 3 else "A2"
        ws.auto_filter.ref = ws.dimensions
        for c in ws[1]:
            c.font = Font(name="Times New Roman", bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="30475E")
        for j, col in enumerate(fields,1):
            ws.column_dimensions[get_column_letter(j)].width = min(45,max(13,len(col)+3))
    wb.save(out / "audit.xlsx")

def run(finance, branches, out):
    out.mkdir(parents=True, exist_ok=True)
    log = []
    def flag(bank, y, src, issue, value=None, ref=None):
        log.append(dict(Bank_ID=bank,Year=y,Source_Row=src,Issue=issue,Value=value,Reference=ref))
    print("[01/07] Đọc dữ liệu tài chính và kiểm tra khóa", flush=True)
    fw = load_workbook(finance, read_only=True, data_only=True)
    header = list(next(fw["Sheet2"].values))
    if str(header[0]).strip() != "Bank" or str(header[20]).strip() != "Tổng tài sản":
        raise ValueError("Schema Sheet2 thay đổi: cần kiểm tra lại ánh xạ cột.")
    fin = {}
    for sheet in ("Sheet2","Tổng hợp","Sheet1"):
        seen = set()
        for i,row in read_rows(fw,sheet):
            b,y = source_key(row)
            src = f"{sheet}!{i}"
            if b is None or y is None:
                flag(b,y,src,"Khóa ngân hàng/năm không nhận diện",str(row[0]))
                continue
            key = (b,y)
            if key in seen:
                flag(b,y,src,"Trùng khóa trong cùng sheet")
                continue
            seen.add(key)
            if sheet == "Sheet1" or (sheet == "Tổng hợp" and (y != 2024 or key in fin)):
                continue
            fin[key] = finance_row(row,sheet,i,key)
            if sheet == "Tổng hợp":
                flag(b,y,src,"Dòng bổ sung 2024: cần xác minh đơn vị và BCTC")
    fw.close()
    print("[02/07] Chuẩn hóa chi nhánh theo cùng Bank_ID", flush=True)
    bw = load_workbook(branches, read_only=True, data_only=True)
    groups, branch_rows, branch_keys = defaultdict(list), [], set()
    for i,row in read_rows(bw,"CHI NHÁNH (CHÍNH)"):
        b,y = source_key(row)
        if b is None or y is None:
            flag(b,y,f"branch!{i}","Khóa chi nhánh không nhận diện",str(row[0]))
            continue
        region = str(row[2]).strip() if row[2] else ""
        d = dict(Bank_ID=b,Year=y,Region_original=region,Branch_Count=number(row[3]),
                 Weight=number(row[4]),Total_8_regions=number(row[5]),Bank_Name_source=str(row[0]),
                 Source_Row=i,Source=str(row[7] or "") if len(row)>7 else "")
        key = (b,y,region)
        if key in branch_keys:
            flag(b,y,f"branch!{i}","Trùng khóa ngân hàng-năm-vùng",region)
        branch_keys.add(key)
        if d["Branch_Count"] is not None and (d["Branch_Count"] < 0 or not d["Branch_Count"].is_integer()):
            flag(b,y,f"branch!{i}","Số điểm giao dịch không hợp lệ",d["Branch_Count"])
        if not d["Source"]:
            flag(b,y,f"branch!{i}","Thiếu nguồn chi nhánh")
        groups[(b,y)].append(d)
        branch_rows.append(d)
    bw.close()
    print("[03/07] Kiểm toán số học BCTC", flush=True)
    for (b,y),d in fin.items():
        a,l,e,p,loan,dep,prov = [d[k] for k in ("Total_Assets","Total_Liabilities","Equity","Net_Income","Gross_Loans","Deposits","Provision_Raw")]
        src = d["Source_Row"]
        gap = a-l-e if all(x is not None for x in (a,l,e)) else None
        d.update(Balance_Gap=gap,ROA_calc=ratio(p,a),CAP_calc=ratio(e,a),
                 LLP_candidate=ratio(prov,loan),SIZE=math.log(a) if a is not None and a>0 else None,
                 LDR=ratio(loan,dep))
        if gap is not None and a>0 and abs(gap)>max(2,0.001*a):
            flag(b,y,src,"Lệch phương trình kế toán",gap,0)
        if d["ROA_goc"] is not None and d["ROA_calc"] is not None and abs(d["ROA_goc"]-d["ROA_calc"])>0.005:
            flag(b,y,src,"ROA lệch > 0,5 điểm phần trăm",d["ROA_goc"],d["ROA_calc"])
        if prov is not None:
            flag(b,y,src,"Xác minh tử số LLP là chi phí dự phòng trong kỳ",d["LLP_goc"],d["LLP_candidate"])
        for col in ("Total_Assets","Total_Liabilities","Equity","Net_Income","Gross_Loans","Deposits","Provision_Raw"):
            if d[col] is None:
                flag(b,y,src,"Thiếu "+col)
    print("[04/07] Đối chiếu GDPG, CPI với snapshot", flush=True)
    with (ROOT/"data/reference/macro.csv").open(encoding="utf-8") as f:
        macro = {int(r["Year"]):{k:float(r[k]) for k in ("GDPG","CPI")} for r in csv.DictReader(f)}
    macro_rows = []
    for y,m in sorted(macro.items()):
        r = dict(Year=y,**m)
        for col in ("GDPG","CPI"):
            vals = sorted({d[col+"_goc"] for (b,t),d in fin.items() if t==y and d[col+"_goc"] is not None})
            r[col+"_goc_values"] = "; ".join(map(str,vals))
            r[col+"_delta_pp"] = (m[col]-vals[0])*100 if len(vals)==1 else None
            if len(vals)>1:
                flag(None,y,"finance",col+" gốc không đồng nhất giữa ngân hàng",r[col+"_goc_values"])
        macro_rows.append(r)
    print("[05/07] Tính ROA trượt 3 năm, CG và lnZ-score", flush=True)
    for (b,y),d in fin.items():
        prev=fin.get((b,y-1),{})
        gr=ratio(d["Gross_Loans"],prev.get("Gross_Loans"))
        d["CG"]=gr-1 if gr is not None else None
        hist=[fin.get((b,t),{}).get("ROA_calc") for t in (y-2,y-1,y)]
        d["SD_ROA_3Y"],d["Z_score_3Y"],d["lnZ_score"]=rolling_z(d["ROA_calc"],d["CAP_calc"],hist)
        if d["lnZ_score"] is None:
            flag(b,y,d["Source_Row"],"Không tính được lnZ: thiếu cửa sổ hoặc Z không dương / SD bằng 0")
    print("[06/07] Kiểm tra khóa ghép, không nhân dòng tài chính", flush=True)
    panel, keys = [], []
    banks=sorted({b for b,y in fin})
    for b in banks:
        for y in range(2013,2025):
            key=(b,y)
            g=groups.get(key,[])
            complete=len(g)==8 and len({r["Region_original"] for r in g})==8 and all(r["Branch_Count"] is not None for r in g)
            if complete:
                total=sum(r["Branch_Count"] for r in g)
                if total <= 0 or any(r["Total_8_regions"] is None or abs(r["Total_8_regions"]-total)>1e-6 for r in g):
                    flag(b,y,"branches","Tổng điểm vùng không khớp hoặc bằng 0")
                    complete=False
                elif any(r["Weight"] is None or abs(r["Weight"]-r["Branch_Count"]/total)>1e-6 for r in g):
                    flag(b,y,"branches","Tỷ trọng vùng không khớp")
                    complete=False
            keyrow=dict(Bank_ID=b,Year=y,Finance_present=key in fin,Branch_present=bool(g),
                        Region_rows=len(g),Branch_complete=complete)
            keys.append(keyrow)
            if key not in fin:
                flag(b,y,"panel","Thiếu dòng tài chính")
            if not g:
                flag(b,y,"panel","Thiếu dòng chi nhánh")
            panel.append(dict(Bank_ID=b,Year=y,**{k:v for k,v in fin.get(key,{}).items() if k not in ("Bank_ID","Year")},
                              **macro.get(y,{}),Branch_complete=complete))
    for key in set(groups)-set((b,y) for b in banks for y in range(2013,2025)):
        flag(*key,"branches","Khóa ngoài danh mục hoặc giai đoạn tài chính")
    if any(r["Region_original"]=="Đông Bắc Bộ" for r in branch_rows) and any(r["Region_original"]=="Trung du và miền núi phía Bắc" for r in branch_rows):
        flag(None,None,"branches","Tên vùng phía Bắc khác nhau; chưa đồng nhất phạm vi tỉnh")
    print("[07/07] Xuất CSV, Excel, note và manifest", flush=True)
    counts=Counter(x["Issue"] for x in log)
    matched=sum(k["Finance_present"] and k["Branch_present"] for k in keys)
    ready=sum(k["Finance_present"] and k["Branch_complete"] for k in keys)
    summary=(f"# Kết quả kiểm toán\n\n- Ngân hàng trong nguồn tài chính: {len(banks)} (mục tiêu 24)"
             f"\n- Khóa panel 2013–2024: {len(panel)}\n- Dòng tài chính trong mẫu: {sum(k['Finance_present'] for k in keys)}"
             f"\n- Khớp khóa chi nhánh: {matched}\n- Khớp và đủ 8 vùng, tổng/tỷ trọng hợp lệ: {ready}"
             f"\n- lnZ tính được: {sum(d.get('lnZ_score') is not None for d in panel)}"
             f"\n- Cảnh báo: {len(log)}\n\n## Nhóm cảnh báo\n"
             + "\n".join(f"- {k}: {v}" for k,v in counts.most_common())
             + "\n\nChưa đối chiếu từng BCTC gốc. Không phải bộ dữ liệu hồi quy cuối cùng.\n")
    (out/"AUDIT_NOTE.md").write_text(summary,encoding="utf-8")
    manifest={str(p.name):hashlib.sha256(p.read_bytes()).hexdigest() for p in [finance,branches,ROOT/"data/reference/macro.csv"]}
    (out/"manifest.json").write_text(json.dumps(manifest,indent=2),encoding="utf-8")
    export(out,{"bank_id":[dict(Bank_ID=b,Aliases=" | ".join(ALIASES[b])) for b in banks],
                "panel":panel,"macro":macro_rows,"branches":branch_rows,"key_audit":keys,"audit_log":log})
    print(summary,flush=True)

if __name__ == "__main__":
    ap=argparse.ArgumentParser()
    ap.add_argument("--finance",type=Path,default=ROOT/"data/raw/finance.xlsx")
    ap.add_argument("--branches",type=Path,default=ROOT/"data/raw/branches.xlsx")
    ap.add_argument("--out",type=Path,default=ROOT/"outputs")
    args=ap.parse_args()
    run(args.finance,args.branches,args.out)
