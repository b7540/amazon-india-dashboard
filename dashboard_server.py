import csv
import datetime
import io
import json
import os
import re
import sys
import webbrowser
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import parse_qs, urlparse

SESSION_DATA: Dict[str, Any] = {
    "filename": None,
    "sheets": [],
    "active_sheet": None,
    "raw_file_bytes": None,
    "headers": [],
    "raw_rows": [],
    "mapping": {},
    "records": [],
    "filter_options": {},
}

REQUIRED_FIELDS: List[Tuple[str, str, List[str]]] = [
    ("order_id", "Order ID", ["order_id", "orderid", "order id", "id", "invoice_id", "invoice"]),
    ("order_date", "Order Date", ["order_date", "orderdate", "order date", "date", "purchase_date"]),
    ("category", "Category", ["category", "product_category", "product category", "department", "dept"]),
    ("product", "Product", ["product", "product_name", "product name", "item", "sku"]),
    ("quantity", "Quantity", ["quantity", "qty", "units", "units_sold"]),
    ("sales", "Total Sales (INR)", ["total_sales_inr", "total_sales", "sales_inr", "sales", "revenue", "amount"]),
    ("profit", "Profit (INR)", ["profit_inr", "profit", "net_profit", "margin_inr"]),
    ("payment", "Payment Method", ["payment_method", "payment method", "payment", "payment_mode", "pay_mode"]),
    ("fulfillment", "Fulfillment Method", ["fulfillment", "fulfilment", "fulfillment_method", "channel"]),
    ("status", "Order Status", ["order_status", "order status", "status", "delivery_status"]),
    ("state", "Ship State", ["ship_state", "ship state", "state", "customer_state", "delivery_state", "region"]),
]

OPTIONAL_FIELDS: List[Tuple[str, str, List[str]]] = [
    ("unit_price", "Unit Price (INR)", ["unit_price_inr", "unit_price", "price"]),
    ("discount", "Discount %", ["discount_pct", "discount", "disc_pct"]),
]


def _col_letters_to_index(cell_ref: str) -> Optional[int]:
    letters = ""
    for ch in cell_ref:
        if "A" <= ch <= "Z" or "a" <= ch <= "z":
            letters += ch.upper()
        else:
            break
    if not letters:
        return None
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - 64)
    return idx - 1


def parse_xlsx_bytes(file_bytes: bytes, target_sheet: Optional[str] = None) -> Tuple[List[str], List[List[str]], List[str], str]:
    ns = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    rel_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

    with zipfile.ZipFile(io.BytesIO(file_bytes), "r") as z:
        namelist = set(z.namelist())
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in namelist:
            ss_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_root.findall("main:si", ns):
                shared_strings.append("".join(t.text or "" for t in si.findall(".//main:t", ns)))

        rid_to_target: Dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in namelist:
            rels_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            for rel in rels_root:
                rid = rel.attrib.get("Id", "")
                tgt = rel.attrib.get("Target", "").lstrip("/")
                if not tgt.startswith("xl/"):
                    tgt = "xl/" + tgt
                rid_to_target[rid] = tgt

        wb_root = ET.fromstring(z.read("xl/workbook.xml"))
        sheet_entries: List[Tuple[str, str]] = []
        for idx, sh in enumerate(wb_root.findall(".//main:sheet", ns), start=1):
            s_name = sh.attrib.get("name", f"Sheet{idx}")
            rid = sh.attrib.get(rel_ns, "")
            xml_path = rid_to_target.get(rid, f"xl/worksheets/sheet{idx}.xml")
            if xml_path in namelist:
                sheet_entries.append((s_name, xml_path))

        if not sheet_entries:
            raise ValueError("No readable worksheets found in the uploaded .xlsx workbook.")

        sheet_names = [s[0] for s in sheet_entries]
        chosen_name, chosen_path = sheet_entries[0]
        if target_sheet:
            for s_name, s_path in sheet_entries:
                if s_name == target_sheet:
                    chosen_name, chosen_path = s_name, s_path
                    break

        ws_root = ET.fromstring(z.read(chosen_path))
        parsed_rows: List[List[str]] = []
        max_cols = 0

        for row_el in ws_root.findall(".//main:row", ns):
            row_dict: Dict[int, str] = {}
            seq_col = 0
            for c_el in row_el.findall("main:c", ns):
                ref = c_el.attrib.get("r", "")
                c_idx = _col_letters_to_index(ref)
                if c_idx is None:
                    c_idx = seq_col
                seq_col = c_idx + 1

                cell_type = c_el.attrib.get("t", "")
                v_el = c_el.find("main:v", ns)
                is_el = c_el.find("main:is", ns)

                val = ""
                if cell_type == "s" and v_el is not None and v_el.text is not None:
                    s_idx = int(v_el.text)
                    val = shared_strings[s_idx] if 0 <= s_idx < len(shared_strings) else ""
                elif cell_type == "inlineStr" and is_el is not None:
                    val = "".join(t.text or "" for t in is_el.findall(".//main:t", ns))
                elif cell_type == "b" and v_el is not None:
                    val = "TRUE" if v_el.text == "1" else "FALSE"
                elif v_el is not None and v_el.text is not None:
                    val = v_el.text

                row_dict[c_idx] = val
                if c_idx + 1 > max_cols:
                    max_cols = c_idx + 1

            if row_dict:
                parsed_rows.append([row_dict.get(i, "") for i in range(max_cols)])

        for r in parsed_rows:
            if len(r) < max_cols:
                r.extend([""] * (max_cols - len(r)))

        while parsed_rows and not any(str(cell).strip() for cell in parsed_rows[0]):
            parsed_rows.pop(0)

        if not parsed_rows:
            return [], [], sheet_names, chosen_name

        headers = [str(h).strip() or f"Column_{i+1}" for i, h in enumerate(parsed_rows[0])]
        data_rows = [r for r in parsed_rows[1:] if any(str(cell).strip() for cell in r)]
        return headers, data_rows, sheet_names, chosen_name


def parse_csv_bytes(file_bytes: bytes) -> Tuple[List[str], List[List[str]]]:
    text = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            text = file_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = file_bytes.decode("utf-8", errors="replace")

    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel

    reader = csv.reader(io.StringIO(text), dialect)
    all_rows = [r for r in reader if any(str(c).strip() for c in r)]
    if not all_rows:
        return [], []
    headers = [str(h).strip() or f"Column_{i+1}" for i, h in enumerate(all_rows[0])]
    max_len = len(headers)
    norm_rows = []
    for r in all_rows[1:]:
        if len(r) < max_len:
            r = r + [""] * (max_len - len(r))
        norm_rows.append(r[:max_len])
    return headers, norm_rows


def auto_detect_mapping(headers: List[str]) -> Dict[str, Optional[str]]:
    norm_lookup = {re.sub(r"[^a-z0-9]+", "_", h.lower()).strip("_"): h for h in headers}
    mapping: Dict[str, Optional[str]] = {}

    for key, _, candidates in REQUIRED_FIELDS + OPTIONAL_FIELDS:
        matched = None
        for cand in candidates:
            nc = re.sub(r"[^a-z0-9]+", "_", cand.lower()).strip("_")
            if nc in norm_lookup:
                matched = norm_lookup[nc]
                break
        if matched is None:
            for nh, orig_h in norm_lookup.items():
                if any(re.sub(r"[^a-z0-9]+", "_", c.lower()).strip("_") in nh for c in candidates):
                    matched = orig_h
                    break
        if matched is None and key in dict((k, v) for k, v, _ in REQUIRED_FIELDS) and headers:
            matched = headers[0]
        mapping[key] = matched
    return mapping


def parse_number(val: Any) -> float:
    if val is None:
        return 0.0
    s = str(val).strip()
    if not s:
        return 0.0
    s = s.replace("₹", "").replace("$", "").replace(",", "").replace("%", "").strip()
    try:
        return float(s)
    except ValueError:
        return 0.0


EXCEL_EPOCH = datetime.date(1899, 12, 30)


def parse_flexible_date(val: Any) -> Optional[datetime.date]:
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    if re.fullmatch(r"\d+(\.\d+)?", s):
        num = int(float(s))
        if 20000 <= num <= 80000:
            return EXCEL_EPOCH + datetime.timedelta(days=num)

    s_date = s.split("T")[0].split(" ")[0]
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y", "%Y/%m/%d", "%d-%b-%Y", "%d %b %Y"):
        try:
            return datetime.datetime.strptime(s_date, fmt).date()
        except ValueError:
            continue
    return None


def classify_status_bucket(status_str: str) -> str:
    low = status_str.lower()
    if any(w in low for w in ("deliver", "complete")):
        return "Delivered"
    if any(w in low for w in ("ship", "transit", "dispatch", "out for")):
        return "Shipped"
    if any(w in low for w in ("return", "refund", "rto")):
        return "Returned"
    if any(w in low for w in ("cancel", "reject", "fail")):
        return "Cancelled"
    return "Other"


def rebuild_records_from_session(custom_mapping: Optional[Dict[str, Optional[str]]] = None) -> None:
    headers = SESSION_DATA["headers"]
    raw_rows = SESSION_DATA["raw_rows"]
    mapping = custom_mapping if custom_mapping else auto_detect_mapping(headers)
    SESSION_DATA["mapping"] = mapping

    h_idx = {h: i for i, h in enumerate(headers)}

    def get_cell(row: List[str], field_key: str, default: str = "") -> str:
        col_name = mapping.get(field_key)
        if not col_name or col_name not in h_idx:
            return default
        val = row[h_idx[col_name]]
        return str(val).strip() if val is not None else default

    records: List[Dict[str, Any]] = []
    years_set, cats_set, statuses_set, states_set, fuls_set, pays_set = set(), set(), set(), set(), set(), set()

    for idx, r in enumerate(raw_rows):
        dt = parse_flexible_date(get_cell(r, "order_date"))
        if dt is None:
            continue

        oid = get_cell(r, "order_id") or f"ROW-{idx + 1}"
        cat = get_cell(r, "category") or "Uncategorized"
        prod = get_cell(r, "product") or "Unknown Product"
        qty = parse_number(get_cell(r, "quantity", "0"))
        sales = round(parse_number(get_cell(r, "sales", "0")), 2)
        profit = round(parse_number(get_cell(r, "profit", "0")), 2)
        pay = get_cell(r, "payment") or "Unknown"
        ful = get_cell(r, "fulfillment") or "Unknown"
        st_raw = get_cell(r, "status") or "Unknown"
        st_bucket = classify_status_bucket(st_raw)
        state = get_cell(r, "state") or "Unknown"

        u_price = round(parse_number(get_cell(r, "unit_price", "0")), 2)
        disc_raw = parse_number(get_cell(r, "discount", "0"))
        disc_pct = round(disc_raw * 100, 1) if 0 < disc_raw <= 1.0 else round(disc_raw, 1)

        yr_str = str(dt.year)
        ym_str = f"{dt.year:04d}-{dt.month:02d}"
        yq_str = f"{dt.year:04d}-Q{(dt.month - 1) // 3 + 1}"

        years_set.add(yr_str)
        cats_set.add(cat)
        statuses_set.add(st_raw)
        states_set.add(state)
        fuls_set.add(ful)
        pays_set.add(pay)

        records.append(
            {
                "id": oid,
                "date": dt.isoformat(),
                "year": yr_str,
                "ym": ym_str,
                "yq": yq_str,
                "cat": cat,
                "prod": prod,
                "qty": qty,
                "price": u_price,
                "disc": disc_pct,
                "sales": sales,
                "profit": profit,
                "pay": pay,
                "ful": ful,
                "status": st_raw,
                "bucket": st_bucket,
                "state": state,
            }
        )

    SESSION_DATA["records"] = records
    dates_sorted = sorted(x["date"] for x in records) if records else []
    SESSION_DATA["filter_options"] = {
        "years": sorted(years_set),
        "categories": sorted(cats_set),
        "statuses": sorted(statuses_set),
        "states": sorted(states_set),
        "fulfillments": sorted(fuls_set),
        "payments": sorted(pays_set),
        "min_date": dates_sorted[0] if dates_sorted else "",
        "max_date": dates_sorted[-1] if dates_sorted else "",
        "total_records": len(records),
    }


def filter_records(filters: Dict[str, Any]) -> List[Dict[str, Any]]:
    recs = SESSION_DATA["records"]
    if not recs:
        return []

    yr = filters.get("year", "ALL")
    cat = filters.get("category", "ALL")
    status = filters.get("status", "ALL")
    state = filters.get("state", "ALL")
    ful = filters.get("fulfillment", "ALL")
    pay = filters.get("payment", "ALL")

    out = []
    for x in recs:
        if yr != "ALL" and x["year"] != yr:
            continue
        if cat != "ALL" and x["cat"] != cat:
            continue
        if status != "ALL":
            if status == "__REALIZED__":
                if x["bucket"] not in ("Delivered", "Shipped"):
                    continue
            elif x["status"] != status:
                continue
        if state != "ALL" and x["state"] != state:
            continue
        if ful != "ALL" and x["ful"] != ful:
            continue
        if pay != "ALL" and x["pay"] != pay:
            continue
        out.append(x)
    return out


def compute_analytics(filters: Dict[str, Any]) -> Dict[str, Any]:
    rows = filter_records(filters)
    total_uploaded = len(SESSION_DATA["records"])
    n_orders = len(rows)

    total_sales = round(sum(x["sales"] for x in rows), 2)
    total_profit = round(sum(x["profit"] for x in rows), 2)
    total_units = round(sum(x["qty"] for x in rows), 2)
    aov = round(total_sales / n_orders, 2) if n_orders else 0.0
    margin_pct = round(total_profit / total_sales * 100, 2) if total_sales else 0.0

    realized_rows = [x for x in rows if x["bucket"] in ("Delivered", "Shipped")]
    realized_sales = round(sum(x["sales"] for x in realized_rows), 2)
    realized_margin = round(total_profit / realized_sales * 100, 2) if realized_sales else 0.0

    gran = filters.get("granularity", "month")
    g_key = "ym" if gran == "month" else "yq" if gran == "quarter" else "year"
    trend_map: Dict[str, List[float]] = defaultdict(lambda: [0, 0.0, 0.0, 0.0])
    yearly_map: Dict[str, Dict[str, Any]] = defaultdict(lambda: {"orders": 0, "units": 0.0, "sales": 0.0, "profit": 0.0, "months": set()})

    cat_map: Dict[str, Dict[str, Any]] = defaultdict(
        lambda: {"orders": 0, "units": 0.0, "sales": 0.0, "profit": 0.0, "deliv": 0, "ship": 0, "ret": 0, "can": 0, "ret_rev": 0.0, "can_rev": 0.0}
    )
    prod_map: Dict[Tuple[str, str], List[float]] = defaultdict(lambda: [0, 0.0, 0.0, 0.0])

    bucket_counts = {"Delivered": 0, "Shipped": 0, "Returned": 0, "Cancelled": 0, "Other": 0}
    bucket_sales = {"Delivered": 0.0, "Shipped": 0.0, "Returned": 0.0, "Cancelled": 0.0, "Other": 0.0}
    raw_status_map: Dict[str, List[float]] = defaultdict(lambda: [0, 0.0])

    pay_map: Dict[str, List[float]] = defaultdict(lambda: [0, 0.0, 0.0])
    ful_map: Dict[str, List[float]] = defaultdict(lambda: [0, 0.0, 0.0, 0])
    state_map: Dict[str, List[float]] = defaultdict(lambda: [0, 0.0, 0.0, 0.0])

    for x in rows:
        t = trend_map[x[g_key]]
        t[0] += 1
        t[1] += x["qty"]
        t[2] += x["sales"]
        t[3] += x["profit"]

        yb = yearly_map[x["year"]]
        yb["orders"] += 1
        yb["units"] += x["qty"]
        yb["sales"] += x["sales"]
        yb["profit"] += x["profit"]
        yb["months"].add(x["ym"])

        c = cat_map[x["cat"]]
        c["orders"] += 1
        c["units"] += x["qty"]
        c["sales"] += x["sales"]
        c["profit"] += x["profit"]
        b = x["bucket"]
        bucket_counts[b] = bucket_counts.get(b, 0) + 1
        bucket_sales[b] = bucket_sales.get(b, 0.0) + x["sales"]
        if b == "Delivered":
            c["deliv"] += 1
        elif b == "Shipped":
            c["ship"] += 1
        elif b == "Returned":
            c["ret"] += 1
            c["ret_rev"] += x["sales"]
        elif b == "Cancelled":
            c["can"] += 1
            c["can_rev"] += x["sales"]

        rs = raw_status_map[x["status"]]
        rs[0] += 1
        rs[1] += x["sales"]

        pr = prod_map[(x["prod"], x["cat"])]
        pr[0] += 1
        pr[1] += x["qty"]
        pr[2] += x["sales"]
        pr[3] += x["profit"]

        py = pay_map[x["pay"]]
        py[0] += 1
        py[1] += x["sales"]
        py[2] += x["profit"]

        fl = ful_map[x["ful"]]
        fl[0] += 1
        fl[1] += x["sales"]
        fl[2] += x["profit"]
        if b in ("Delivered", "Shipped"):
            fl[3] += 1

        st = state_map[x["state"]]
        st[0] += 1
        st[1] += x["qty"]
        st[2] += x["sales"]
        st[3] += x["profit"]

    trend_list = [
        {"period": k, "orders": int(v[0]), "units": round(v[1], 2), "sales": round(v[2], 2), "profit": round(v[3], 2)}
        for k, v in sorted(trend_map.items())
    ]

    yearly_list = []
    prev_mo_avg = None
    for yr_k in sorted(yearly_map.keys()):
        yd = yearly_map[yr_k]
        m_cnt = max(len(yd["months"]), 1)
        mo_avg = yd["sales"] / m_cnt
        growth = round((mo_avg - prev_mo_avg) / prev_mo_avg * 100, 1) if prev_mo_avg else None
        prev_mo_avg = mo_avg
        yearly_list.append(
            {
                "year": yr_k,
                "months": m_cnt,
                "orders": yd["orders"],
                "units": round(yd["units"], 2),
                "sales": round(yd["sales"], 2),
                "profit": round(yd["profit"], 2),
                "monthly_avg": round(mo_avg, 2),
                "margin_pct": round(yd["profit"] / yd["sales"] * 100, 2) if yd["sales"] else 0.0,
                "pace_growth_pct": growth,
            }
        )

    categories_list = [
        {
            "name": k,
            "orders": v["orders"],
            "units": round(v["units"], 2),
            "sales": round(v["sales"], 2),
            "profit": round(v["profit"], 2),
            "margin_pct": round(v["profit"] / v["sales"] * 100, 2) if v["sales"] else 0.0,
            "share_pct": round(v["sales"] / total_sales * 100, 2) if total_sales else 0.0,
            "deliv": v["deliv"],
            "ship": v["ship"],
            "ret": v["ret"],
            "can": v["can"],
            "ret_rate": round(v["ret"] / v["orders"] * 100, 2) if v["orders"] else 0.0,
            "can_rate": round(v["can"] / v["orders"] * 100, 2) if v["orders"] else 0.0,
            "ret_rev": round(v["ret_rev"], 2),
            "can_rev": round(v["can_rev"], 2),
            "lost_rev": round(v["ret_rev"] + v["can_rev"], 2),
        }
        for k, v in sorted(cat_map.items(), key=lambda i: -i[1]["sales"])
    ]

    products_list = [
        {
            "name": pr_name,
            "category": cat_name,
            "orders": int(v[0]),
            "units": round(v[1], 2),
            "sales": round(v[2], 2),
            "profit": round(v[3], 2),
            "margin_pct": round(v[3] / v[2] * 100, 2) if v[2] else 0.0,
        }
        for (pr_name, cat_name), v in sorted(prod_map.items(), key=lambda i: -i[1][2])
    ]

    payments_list = [
        {
            "name": k,
            "orders": int(v[0]),
            "sales": round(v[1], 2),
            "profit": round(v[2], 2),
            "share_pct": round(v[1] / total_sales * 100, 2) if total_sales else 0.0,
        }
        for k, v in sorted(pay_map.items(), key=lambda i: -i[1][1])
    ]

    fulfillments_list = [
        {
            "name": k,
            "orders": int(v[0]),
            "sales": round(v[1], 2),
            "profit": round(v[2], 2),
            "share_pct": round(v[1] / total_sales * 100, 2) if total_sales else 0.0,
            "margin_pct": round(v[2] / v[1] * 100, 2) if v[1] else 0.0,
            "fulfilled_pct": round(v[3] / v[0] * 100, 2) if v[0] else 0.0,
        }
        for k, v in sorted(ful_map.items(), key=lambda i: -i[1][1])
    ]

    states_list = [
        {
            "name": k,
            "orders": int(v[0]),
            "units": round(v[1], 2),
            "sales": round(v[2], 2),
            "profit": round(v[3], 2),
            "share_pct": round(v[2] / total_sales * 100, 2) if total_sales else 0.0,
        }
        for k, v in sorted(state_map.items(), key=lambda i: -i[1][2])
    ]

    q = str(filters.get("search", "")).strip().lower()
    explorer_rows = []
    for x in rows:
        if q and not (
            q in x["id"].lower()
            or q in x["prod"].lower()
            or q in x["cat"].lower()
            or q in x["state"].lower()
            or q in x["status"].lower()
        ):
            continue
        explorer_rows.append(x)
        if len(explorer_rows) >= 100:
            break

    n_ret = bucket_counts["Returned"]
    n_can = bucket_counts["Cancelled"]
    lost_rev = round(bucket_sales["Returned"] + bucket_sales["Cancelled"], 2)

    return {
        "filename": SESSION_DATA["filename"],
        "sheets": SESSION_DATA["sheets"],
        "active_sheet": SESSION_DATA["active_sheet"],
        "headers": SESSION_DATA["headers"],
        "mapping": SESSION_DATA["mapping"],
        "filter_options": SESSION_DATA["filter_options"],
        "total_uploaded": total_uploaded,
        "filtered_orders": n_orders,
        "kpis": {
            "total_sales": total_sales,
            "total_profit": total_profit,
            "total_orders": n_orders,
            "total_units": total_units,
            "aov": aov,
            "margin_pct": margin_pct,
            "realized_sales": realized_sales,
            "realized_orders": len(realized_rows),
            "realized_margin": realized_margin,
            "delivered_orders": bucket_counts["Delivered"],
            "delivered_sales": round(bucket_sales["Delivered"], 2),
            "shipped_orders": bucket_counts["Shipped"],
            "shipped_sales": round(bucket_sales["Shipped"], 2),
            "returned_orders": n_ret,
            "returned_sales": round(bucket_sales["Returned"], 2),
            "cancelled_orders": n_can,
            "cancelled_sales": round(bucket_sales["Cancelled"], 2),
            "return_rate_pct": round(n_ret / n_orders * 100, 2) if n_orders else 0.0,
            "cancel_rate_pct": round(n_can / n_orders * 100, 2) if n_orders else 0.0,
            "lost_revenue": lost_rev,
        },
        "trend": trend_list,
        "yearly": yearly_list,
        "categories": categories_list,
        "products": products_list,
        "statuses": [
            {"name": k, "orders": int(v[0]), "sales": round(v[1], 2)}
            for k, v in sorted(raw_status_map.items(), key=lambda i: -i[1][0])
        ],
        "payments": payments_list,
        "fulfillments": fulfillments_list,
        "states": states_list,
        "explorer": explorer_rows,
    }


INDEX_HTML = r"""<!DOCTYPE html>
<html lang="en" data-theme="light">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Amazon India Python Analytics Dashboard | SAPPhiRE IQ</title>
  <style>
    :root {
      --bg: #f4f6fb; --surface: #ffffff; --surface-2: #f8fafc; --border: #e2e8f0;
      --text: #0f172a; --muted: #64748b; --blue: #1d4ed8; --indigo: #4f46e5;
      --emerald: #059669; --emerald-bg: rgba(5,150,105,0.1);
      --amber: #d97706; --amber-bg: rgba(217,119,6,0.12);
      --rose: #e11d48; --rose-bg: rgba(225,29,72,0.1);
      --sky: #0284c7; --sky-bg: rgba(2,132,199,0.1);
      --shadow: 0 1px 3px rgba(15,23,42,0.06);
    }
    [data-theme="dark"] {
      --bg: #0b1120; --surface: #131c31; --surface-2: #19243d; --border: #26334d;
      --text: #f1f5f9; --muted: #94a3b8; --blue: #3b82f6; --indigo: #6366f1;
      --emerald: #10b981; --emerald-bg: rgba(16,185,129,0.15);
      --amber: #f59e0b; --amber-bg: rgba(245,158,11,0.15);
      --rose: #fb7185; --rose-bg: rgba(251,113,133,0.15);
      --sky: #38bdf8; --sky-bg: rgba(56,189,248,0.15);
      --shadow: 0 1px 4px rgba(0,0,0,0.35);
    }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: var(--bg); color: var(--text); font-size: 14px; line-height: 1.5; padding-bottom: 48px; }
    .top-bar { height: 4px; background: linear-gradient(90deg, #06b6d4, #2563eb, #7c3aed, #ff9900); }
    .container { max-width: 1380px; margin: 0 auto; padding: 0 20px; }
    header { background: var(--surface); border-bottom: 1px solid var(--border); padding: 14px 0; box-shadow: var(--shadow); }
    .header-inner { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 12px; }
    .amz-logo { background: #131921; color: #fff; font-weight: 800; font-size: 16px; padding: 7px 12px; border-radius: 9px; }
    .amz-logo span { color: #ff9900; font-size: 12px; }
    .btn { background: var(--surface-2); color: var(--text); border: 1px solid var(--border); padding: 7px 12px; border-radius: 8px; font-size: 12.5px; font-weight: 600; cursor: pointer; display: inline-flex; align-items: center; gap: 6px; }
    .btn:hover { border-color: var(--blue); }
    .btn-primary { background: var(--blue); color: #fff; border-color: var(--blue); }
    
    .upload-hero { max-width: 680px; margin: 56px auto; background: var(--surface); border: 2px dashed var(--border); border-radius: 16px; padding: 42px 28px; text-align: center; box-shadow: var(--shadow); transition: border-color 0.2s; }
    .upload-hero.dragover { border-color: var(--blue); background: var(--sky-bg); }
    .upload-icon { font-size: 42px; margin-bottom: 12px; }
    
    .filter-bar { background: var(--surface); border: 1px solid var(--border); border-radius: 12px; padding: 12px 15px; margin-top: 16px; display: flex; flex-wrap: wrap; gap: 10px; align-items: center; box-shadow: var(--shadow); }
    .f-grp { display: flex; flex-direction: column; gap: 3px; flex: 1 1 135px; min-width: 130px; }
    .f-grp label { font-size: 11px; font-weight: 700; text-transform: uppercase; color: var(--muted); }
    .f-grp select { background: var(--surface-2); color: var(--text); border: 1px solid var(--border); border-radius: 7px; padding: 6px 8px; font-size: 12.5px; font-weight: 500; }
    .tabs-nav { display: flex; gap: 8px; margin-top: 16px; overflow-x: auto; padding-bottom: 3px; }
    .tab-btn { background: var(--surface); color: var(--muted); border: 1px solid var(--border); border-radius: 10px; padding: 10px 15px; font-size: 13px; font-weight: 700; cursor: pointer; white-space: nowrap; flex: 1 1 auto; text-align: center; }
    .tab-btn.active { background: linear-gradient(135deg, #1d4ed8, #4338ca); color: #fff; border-color: transparent; }
    .insight-box { margin-top: 15px; background: var(--surface); border: 1px solid var(--border); border-left: 4px solid var(--blue); border-radius: 11px; padding: 13px 16px; box-shadow: var(--shadow); }
    .kpi-grid { display: grid; grid-template-columns: repeat(6, 1fr); gap: 12px; margin-top: 15px; }
    @media (max-width: 1100px) { .kpi-grid { grid-template-columns: repeat(3, 1fr); } }
    @media (max-width: 640px) { .kpi-grid { grid-template-columns: repeat(2, 1fr); } }
    .kpi-card { background: var(--surface); border: 1px solid var(--border); border-radius: 12px; padding: 13px 15px; box-shadow: var(--shadow); }
    .kpi-lbl { font-size: 12px; font-weight: 600; color: var(--muted); margin-bottom: 6px; }
    .kpi-val { font-size: 21px; font-weight: 800; font-variant-numeric: tabular-nums; }
    .kpi-sub { font-size: 11.5px; color: var(--muted); margin-top: 4px; font-variant-numeric: tabular-nums; }
    .grid-12 { display: grid; grid-template-columns: repeat(12, 1fr); gap: 15px; margin-top: 15px; }
    .col-12 { grid-column: span 12; } .col-8 { grid-column: span 8; } .col-7 { grid-column: span 7; }
    .col-6 { grid-column: span 6; } .col-5 { grid-column: span 5; } .col-4 { grid-column: span 4; }
    @media (max-width: 960px) { .col-8,.col-7,.col-6,.col-5,.col-4 { grid-column: span 12; } }
    .card { background: var(--surface); border: 1px solid var(--border); border-radius: 12px; padding: 16px; box-shadow: var(--shadow); }
    .card-hdr { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 8px; margin-bottom: 12px; }
    .card-title { font-size: 14.5px; font-weight: 700; }
    .card-sub { font-size: 12px; color: var(--muted); }
    .seg { display: inline-flex; background: var(--surface-2); border: 1px solid var(--border); border-radius: 8px; padding: 2px; gap: 2px; }
    .seg button { border: none; background: transparent; color: var(--muted); font-size: 11.5px; font-weight: 600; padding: 4px 9px; border-radius: 6px; cursor: pointer; }
    .seg button.active { background: var(--surface); color: var(--text); box-shadow: var(--shadow); }
    .hbar-list { display: flex; flex-direction: column; gap: 10px; }
    .hbar-head { display: flex; justify-content: space-between; font-size: 12.5px; margin-bottom: 3px; gap: 8px; }
    .hbar-track { height: 8px; background: var(--surface-2); border-radius: 99px; overflow: hidden; }
    .hbar-fill { height: 100%; border-radius: 99px; }
    .table-wrap { overflow-x: auto; }
    table { width: 100%; border-collapse: collapse; font-size: 12.5px; }
    th { text-align: left; padding: 8px 9px; border-bottom: 1px solid var(--border); color: var(--muted); font-size: 11px; text-transform: uppercase; white-space: nowrap; }
    td { padding: 8px 9px; border-bottom: 1px solid var(--border); font-variant-numeric: tabular-nums; }
    .num { text-align: right; }
    .badge { display: inline-block; padding: 2px 8px; border-radius: 99px; font-size: 11px; font-weight: 700; }
    .hidden { display: none !important; }
    #tooltip { position: fixed; pointer-events: none; z-index: 9999; background: rgba(15,23,42,0.95); color: #fff; padding: 9px 12px; border-radius: 9px; font-size: 12px; display: none; max-width: 260px; }
  </style>
</head>
<body>
  <div class="top-bar"></div>
  <header>
    <div class="container header-inner">
      <div style="display:flex; align-items:center; gap:14px;">
        <div class="amz-logo">amazon <span>.in</span></div>
        <div>
          <div style="font-size:11px; font-weight:700; color:var(--blue); text-transform:uppercase; letter-spacing:0.6px;">SAPPhiRE IQ • Dynamic Python Analytics</div>
          <h1 style="font-size:19px; font-weight:800;">Amazon India Management Dashboard</h1>
          <div id="fileBadge" style="font-size:12px; color:var(--muted);">No dataset uploaded yet — waiting for Excel (.xlsx) or CSV upload</div>
        </div>
      </div>
      <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
        <label class="btn btn-primary" style="cursor:pointer;">
          📂 Upload Excel / CSV
          <input type="file" id="headerFileInput" accept=".xlsx,.csv,.tsv" style="display:none;" />
        </label>
        <button class="btn hidden" id="colMapBtn">⚙ Column Mapping</button>
        <button class="btn" id="fmtBtn">₹ Format: <strong>Cr / Lakh</strong></button>
        <button class="btn" id="themeBtn">🌙 Dark</button>
        <button class="btn hidden" id="exportBtn">⬇ Export CSV</button>
      </div>
    </div>
  </header>

  <main class="container">
    
    <section id="uploadView" class="upload-hero">
      <div class="upload-icon">📊</div>
      <h2 style="font-size:21px; font-weight:800; margin-bottom:6px;">Upload Order Dataset to Analyze</h2>
      <p style="color:var(--muted); font-size:13.5px; max-width:500px; margin:0 auto 20px auto;">
        No database or numbers are hardcoded. Drag &amp; drop any <strong>Excel (<code>.xlsx</code>)</strong> or <strong>CSV (<code>.csv</code>)</strong> file here, and the Python backend will dynamically parse, validate, and build all 4 management dashboard tabs.
      </p>
      <label class="btn btn-primary" style="padding:11px 22px; font-size:14px; cursor:pointer;">
        Select .xlsx or .csv File
        <input type="file" id="heroFileInput" accept=".xlsx,.csv,.tsv" style="display:none;" />
      </label>
      <div id="uploadStatus" style="margin-top:16px; font-size:13px; font-weight:600; color:var(--blue);"></div>
      <div style="margin-top:24px; padding-top:16px; border-top:1px solid var(--border); font-size:12px; color:var(--muted); text-align:left;">
        <strong>Auto-detected columns:</strong> <code>Order_ID</code>, <code>Order_Date</code>, <code>Category</code>, <code>Product</code>, <code>Quantity</code>, <code>Total_Sales_INR</code>, <code>Profit_INR</code>, <code>Payment_Method</code>, <code>Fulfillment</code>, <code>Order_Status</code>, <code>Ship_State</code> (plus custom column mapping for other schemas).
      </div>
    </section>

    
    <section id="colMapPanel" class="card hidden" style="margin-top:16px;">
      <div class="card-hdr">
        <div>
          <div class="card-title">Dynamic Column Mapping &amp; Worksheet Selection</div>
          <div class="card-sub">Map columns from your uploaded file to dashboard fields</div>
        </div>
        <button class="btn btn-primary" id="applyMapBtn">Apply Mapping</button>
      </div>
      <div id="colMapGrid" style="display:grid; grid-template-columns:repeat(auto-fill, minmax(210px, 1fr)); gap:10px;"></div>
    </section>

    
    <div id="dashboardView" class="hidden">
      <section class="filter-bar">
        <div class="f-grp"><label>Year</label><select id="fYear"><option value="ALL">All Years</option></select></div>
        <div class="f-grp"><label>Category</label><select id="fCat"><option value="ALL">All Categories</option></select></div>
        <div class="f-grp"><label>Order Status</label><select id="fStatus"><option value="ALL">All Orders (Gross)</option><option value="__REALIZED__">Delivered + Shipped Only</option></select></div>
        <div class="f-grp"><label>Ship State</label><select id="fState"><option value="ALL">All States</option></select></div>
        <div class="f-grp"><label>Fulfillment</label><select id="fFul"><option value="ALL">All Channels</option></select></div>
        <div class="f-grp"><label>Payment Method</label><select id="fPay"><option value="ALL">All Payments</option></select></div>
        <div style="display:flex; align-items:center; gap:8px; padding-top:14px; margin-left:auto;">
          <span id="recCountBadge" class="badge" style="background:var(--sky-bg); color:var(--sky); padding:5px 10px;"></span>
          <button class="btn" id="resetBtn">↺ Reset</button>
        </div>
      </section>

      <nav class="tabs-nav">
        <button class="tab-btn active" data-tab="t1">1) Overall Sales &amp; Profit</button>
        <button class="tab-btn" data-tab="t2">2) Category &amp; Products</button>
        <button class="tab-btn" data-tab="t3">3) Order Status &amp; Revenue Loss</button>
        <button class="tab-btn" data-tab="t4">4) Payment, Fulfillment &amp; Geography</button>
        <button class="tab-btn" data-tab="t5">5) Data Explorer</button>
      </nav>

      
      <section id="t1" class="tab-pane">
        <div class="insight-box"><div style="font-size:11px;font-weight:700;color:var(--blue);text-transform:uppercase;">Business Question 1 • How is the business performing overall?</div><div id="t1Insight" style="margin-top:3px;"></div></div>
        <div class="kpi-grid" id="t1Kpis"></div>
        <div class="grid-12">
          <div class="card col-8">
            <div class="card-hdr">
              <div><div class="card-title">Sales &amp; Profit Trend Over Time</div><div class="card-sub">Blue bars = Total Sales (₹) • Green line = Total Profit (₹)</div></div>
              <div class="seg" id="granSeg"><button class="active" data-v="month">Monthly</button><button data-v="quarter">Quarterly</button><button data-v="year">Yearly</button></div>
            </div>
            <div id="trendSvg"></div>
          </div>
          <div class="card col-4">
            <div class="card-hdr"><div><div class="card-title">Annual Performance &amp; Run-Rate</div><div class="card-sub">Dynamically grouped by year</div></div></div>
            <div id="yearlyCards" style="display:flex;flex-direction:column;gap:10px;"></div>
          </div>
        </div>
      </section>

      
      <section id="t2" class="tab-pane hidden">
        <div class="insight-box"><div style="font-size:11px;font-weight:700;color:var(--blue);text-transform:uppercase;">Business Question 2 • Which products and categories are driving the business?</div><div id="t2Insight" style="margin-top:3px;"></div></div>
        <div class="grid-12">
          <div class="card col-4"><div class="card-hdr"><div><div class="card-title">Category-wise Sales</div><div class="card-sub">Revenue &amp; % share</div></div></div><div id="catSales" class="hbar-list"></div></div>
          <div class="card col-4"><div class="card-hdr"><div><div class="card-title">Category-wise Profit</div><div class="card-sub">Profit &amp; Margin %</div></div></div><div id="catProfit" class="hbar-list"></div></div>
          <div class="card col-4"><div class="card-hdr"><div><div class="card-title">Category-wise Units Sold</div><div class="card-sub">Units &amp; Order volume</div></div></div><div id="catUnits" class="hbar-list"></div></div>
          <div class="card col-12">
            <div class="card-hdr">
              <div><div class="card-title" id="prodHdr">Top 10 Products by Sales</div><div class="card-sub">High-performing products vs items needing attention</div></div>
              <div class="seg" id="prodSeg"><button class="active" data-v="top10">Top 10</button><button data-v="low10">Needs Attention (Bottom 10)</button><button data-v="all">All Products</button></div>
            </div>
            <div class="table-wrap" id="prodTable"></div>
          </div>
        </div>
      </section>

      
      <section id="t3" class="tab-pane hidden">
        <div class="insight-box" style="border-left-color:var(--rose);"><div style="font-size:11px;font-weight:700;color:var(--rose);text-transform:uppercase;">Business Question 3 • How many orders are successfully completed and how many are being lost?</div><div id="t3Insight" style="margin-top:3px;"></div></div>
        <div class="kpi-grid" id="t3Kpis"></div>
        <div class="grid-12">
          <div class="card col-5"><div class="card-hdr"><div><div class="card-title">Order Status Breakdown</div><div class="card-sub">Orders &amp; revenue impact by status</div></div></div><div id="statusList" style="display:flex;flex-direction:column;gap:10px;"></div></div>
          <div class="card col-7"><div class="card-hdr"><div><div class="card-title">Category-wise Returns &amp; Cancellations</div><div class="card-sub">Return rate, cancellation rate &amp; lost revenue by category</div></div></div><div class="table-wrap" id="catLossTable"></div></div>
        </div>
      </section>

      
      <section id="t4" class="tab-pane hidden">
        <div class="insight-box" style="border-left-color:var(--emerald);"><div style="font-size:11px;font-weight:700;color:var(--emerald);text-transform:uppercase;">Business Question 4 • Which payment methods, fulfillment methods and states are generating business?</div><div id="t4Insight" style="margin-top:3px;"></div></div>
        <div class="grid-12">
          <div class="card col-6"><div class="card-hdr"><div><div class="card-title">Sales &amp; Profit by Payment Method</div></div></div><div id="payList" class="hbar-list"></div></div>
          <div class="card col-6"><div class="card-hdr"><div><div class="card-title">Sales &amp; Profit by Fulfillment Method</div></div></div><div id="fulList" style="display:flex;flex-direction:column;gap:10px;"></div></div>
          <div class="card col-12"><div class="card-hdr"><div><div class="card-title">State-wise Sales, Profit &amp; Orders</div><div class="card-sub">All active shipping states ranked dynamically</div></div></div><div class="table-wrap" id="stateTable"></div></div>
        </div>
      </section>

      
      <section id="t5" class="tab-pane hidden">
        <div class="card" style="margin-top:15px;">
          <div class="card-hdr">
            <div><div class="card-title">Uploaded Order Explorer</div><div class="card-sub">Showing up to 100 matching rows from the Python backend</div></div>
            <input type="text" id="searchBox" placeholder="Search Order ID, Product, Category, State..." style="background:var(--surface-2);color:var(--text);border:1px solid var(--border);border-radius:8px;padding:7px 12px;min-width:250px;" />
          </div>
          <div class="table-wrap" id="explorerTable"></div>
        </div>
      </section>
    </div>
  </main>

  <div id="tooltip"></div>

  <script>
    let ui = { compact: true, gran: 'month', prodMode: 'top10', search: '', lastData: null };
    const COLORS = ['#2563eb', '#0891b2', '#7c3aed', '#db2777', '#059669', '#d97706'];
    const fmtInt = (n) => Math.round(n || 0).toLocaleString('en-IN');
    const fmtExact = (n) => '₹' + Math.round(n || 0).toLocaleString('en-IN');
    function fmtINR(n, forceCompact) {
      const val = Number(n || 0);
      const c = forceCompact !== undefined ? forceCompact : ui.compact;
      if (!c) return fmtExact(val);
      const a = Math.abs(val), s = val < 0 ? '-' : '';
      if (a >= 1e7) return s + '₹' + (a / 1e7).toFixed(2) + ' Cr';
      if (a >= 1e5) return s + '₹' + (a / 1e5).toFixed(2) + ' L';
      if (a >= 1e3) return s + '₹' + (a / 1e3).toFixed(1) + ' K';
      return s + '₹' + Math.round(a).toLocaleString('en-IN');
    }

    async function uploadDataset(file) {
      if (!file) return;
      const st = document.getElementById('uploadStatus');
      st.textContent = `Uploading & analyzing "${file.name}" in Python...`;
      const resp = await fetch('/api/upload?filename=' + encodeURIComponent(file.name), {
        method: 'POST',
        headers: { 'Content-Type': 'application/octet-stream' },
        body: await file.arrayBuffer()
      });
      const data = await resp.json();
      if (!resp.ok || data.error) {
        st.textContent = 'Error: ' + (data.error || 'Upload failed');
        alert('Upload error: ' + (data.error || 'Could not parse file'));
        return;
      }
      st.textContent = '';
      populateFilterOptions(data);
      buildColumnMapper(data);
      document.getElementById('uploadView').classList.add('hidden');
      document.getElementById('dashboardView').classList.remove('hidden');
      document.getElementById('colMapBtn').classList.remove('hidden');
      document.getElementById('exportBtn').classList.remove('hidden');
      ui.lastData = data;
      renderDashboard(data);
    }

    function populateSelect(id, items, defaultLabel) {
      const sel = document.getElementById(id);
      const prev = sel.value;
      sel.innerHTML = `<option value="ALL">${defaultLabel}</option>`;
      if (id === 'fStatus') sel.innerHTML += `<option value="__REALIZED__">Completed / Active (Delivered + Shipped)</option>`;
      (items || []).forEach(v => {
        const o = document.createElement('option');
        o.value = v; o.textContent = v;
        sel.appendChild(o);
      });
      if ([...sel.options].some(o => o.value === prev)) sel.value = prev;
    }

    function populateFilterOptions(data) {
      const fo = data.filter_options;
      populateSelect('fYear', fo.years, 'All Years');
      populateSelect('fCat', fo.categories, 'All Categories');
      populateSelect('fStatus', fo.statuses, 'All Orders (Gross)');
      populateSelect('fState', fo.states, 'All States');
      populateSelect('fFul', fo.fulfillments, 'All Channels');
      populateSelect('fPay', fo.payments, 'All Payments');
    }

    function buildColumnMapper(data) {
      const fields = [
        ['order_id','Order ID'], ['order_date','Order Date'], ['category','Category'],
        ['product','Product'], ['quantity','Quantity'], ['sales','Total Sales (INR)'],
        ['profit','Profit (INR)'], ['payment','Payment Method'], ['fulfillment','Fulfillment'],
        ['status','Order Status'], ['state','Ship State']
      ];
      let html = '';
      if (data.sheets && data.sheets.length > 1) {
        html += `<div class="f-grp"><label>Excel Worksheet</label><select id="map_sheet">${data.sheets.map(s => `<option value="${s}" ${s===data.active_sheet?'selected':''}>${s}</option>`).join('')}</select></div>`;
      }
      fields.forEach(([k, lbl]) => {
        html += `<div class="f-grp"><label>${lbl}</label><select data-mapkey="${k}">${data.headers.map(h => `<option value="${h}" ${data.mapping[k]===h?'selected':''}>${h}</option>`).join('')}</select></div>`;
      });
      document.getElementById('colMapGrid').innerHTML = html;
    }

    async function fetchAnalysis() {
      const params = {
        year: document.getElementById('fYear').value,
        category: document.getElementById('fCat').value,
        status: document.getElementById('fStatus').value,
        state: document.getElementById('fState').value,
        fulfillment: document.getElementById('fFul').value,
        payment: document.getElementById('fPay').value,
        granularity: ui.gran,
        search: ui.search
      };
      const resp = await fetch('/api/analyze', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(params)
      });
      const data = await resp.json();
      ui.lastData = data;
      renderDashboard(data);
    }

    function renderDashboard(data) {
      if (!data) return;
      const k = data.kpis;
      document.getElementById('fileBadge').innerHTML = `Active File: <strong>${data.filename}</strong> (${data.filter_options.min_date} to ${data.filter_options.max_date})`;
      document.getElementById('recCountBadge').textContent = `${fmtInt(data.filtered_orders)} / ${fmtInt(data.total_uploaded)} Orders`;

      let peak = data.trend[0] || { period: 'N/A', sales: 0 };
      data.trend.forEach(t => { if (t.sales > peak.sales) peak = t; });
      document.getElementById('t1Insight').innerHTML = k.total_orders === 0
        ? 'No orders match active filters.'
        : `Across <strong>${fmtInt(k.total_orders)} orders</strong> (${fmtInt(k.total_units)} units) dynamically parsed from <strong>${data.filename}</strong>, total sales reached <strong>${fmtINR(k.total_sales)}</strong> (<strong>${fmtINR(k.realized_sales)}</strong> net realized) and total profit is <strong>${fmtINR(k.total_profit)}</strong> (<strong>${k.margin_pct.toFixed(2)}%</strong> gross margin; <strong>${k.realized_margin.toFixed(2)}%</strong> realized margin). Peak period: <strong>${peak.period}</strong> (${fmtINR(peak.sales)}).`;

      const k1 = [
        ['Total Sales', fmtINR(k.total_sales), `Exact: ${fmtExact(k.total_sales)}`],
        ['Total Profit', fmtINR(k.total_profit), `Exact: ${fmtExact(k.total_profit)}`],
        ['Total Orders', fmtInt(k.total_orders), `${fmtInt(k.realized_orders)} Delivered/Shipped`],
        ['Total Units Sold', fmtInt(k.total_units), `${k.total_orders ? (k.total_units/k.total_orders).toFixed(2) : 0} units/order`],
        ['Average Order Value', fmtExact(k.aov), `Realized: ${fmtINR(k.realized_sales)}`],
        ['Profit Margin %', k.margin_pct.toFixed(2) + '%', `${k.realized_margin.toFixed(2)}% on realized`]
      ];
      document.getElementById('t1Kpis').innerHTML = k1.map(([l,v,s]) => `<div class="kpi-card"><div class="kpi-lbl">${l}</div><div class="kpi-val">${v}</div><div class="kpi-sub">${s}</div></div>`).join('');

      renderTrendChart(data.trend);
      document.getElementById('yearlyCards').innerHTML = data.yearly.map(y => `
        <div style="background:var(--surface-2);border:1px solid var(--border);border-radius:10px;padding:11px 13px;">
          <div style="display:flex;justify-content:space-between;margin-bottom:4px;">
            <strong>FY ${y.year} (${y.months} mo)</strong>
            ${y.pace_growth_pct !== null ? `<span class="badge" style="background:${y.pace_growth_pct>=0?'var(--emerald-bg)':'var(--rose-bg)'};color:${y.pace_growth_pct>=0?'var(--emerald)':'var(--rose)'};">${y.pace_growth_pct>=0?'+':''}${y.pace_growth_pct}% / mo</span>` : ''}
          </div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:4px;font-size:12px;">
            <div>Sales: <strong>${fmtINR(y.sales)}</strong></div>
            <div>Profit: <strong style="color:var(--emerald);">${fmtINR(y.profit)}</strong></div>
            <div>Avg/Mo: <strong>${fmtINR(y.monthly_avg)}</strong></div>
            <div>Orders: <strong>${fmtInt(y.orders)} (${y.margin_pct}%)</strong></div>
          </div>
        </div>
      `).join('');

      const topC = data.categories[0], topP = data.products[0], lowP = data.products[data.products.length - 1];
      document.getElementById('t2Insight').innerHTML = !topC ? 'No data.' :
        `<strong>${topC.name}</strong> leads with <strong>${fmtINR(topC.sales)}</strong> (${topC.share_pct}% of sales) and <strong>${fmtINR(topC.profit)}</strong> profit, led by <strong>${topP ? topP.name : ''}</strong> (${topP ? fmtINR(topP.sales) : ''}). Lowest revenue item: <strong>${lowP ? lowP.name : ''}</strong> (${lowP ? fmtINR(lowP.sales) : ''}).`;

      const maxCS = Math.max(...data.categories.map(c => c.sales), 1);
      document.getElementById('catSales').innerHTML = data.categories.map((c, i) => `
        <div><div class="hbar-head"><strong>${c.name}</strong><span><strong>${fmtINR(c.sales)}</strong> (${c.share_pct}%)</span></div>
        <div class="hbar-track"><div class="hbar-fill" style="width:${(c.sales/maxCS*100).toFixed(1)}%;background:${COLORS[i%COLORS.length]};"></div></div></div>
      `).join('');

      const byCP = [...data.categories].sort((a,b) => b.profit - a.profit);
      const maxCP = Math.max(...byCP.map(c => c.profit), 1);
      document.getElementById('catProfit').innerHTML = byCP.map(c => `
        <div><div class="hbar-head"><strong>${c.name}</strong><span style="color:var(--emerald);"><strong>${fmtINR(c.profit)}</strong> (${c.margin_pct}%)</span></div>
        <div class="hbar-track"><div class="hbar-fill" style="width:${(c.profit/maxCP*100).toFixed(1)}%;background:var(--emerald);"></div></div></div>
      `).join('');

      const byCU = [...data.categories].sort((a,b) => b.units - a.units);
      const maxCU = Math.max(...byCU.map(c => c.units), 1);
      document.getElementById('catUnits').innerHTML = byCU.map(c => `
        <div><div class="hbar-head"><strong>${c.name}</strong><span><strong>${fmtInt(c.units)}</strong> units (${fmtInt(c.orders)} ord)</span></div>
        <div class="hbar-track"><div class="hbar-fill" style="width:${(c.units/maxCU*100).toFixed(1)}%;background:var(--indigo);"></div></div></div>
      `).join('');

      let prods = [...data.products];
      const maxPS = Math.max(...prods.map(p => p.sales), 1);
      if (ui.prodMode === 'low10') { prods.reverse(); prods = prods.slice(0, 10); document.getElementById('prodHdr').textContent = 'Bottom 10 Products — Needs Attention'; }
      else if (ui.prodMode === 'top10') { prods = prods.slice(0, 10); document.getElementById('prodHdr').textContent = 'Top 10 Products by Sales'; }
      else { document.getElementById('prodHdr').textContent = `All ${prods.length} Products by Sales`; }

      document.getElementById('prodTable').innerHTML = `<table><thead><tr><th>#</th><th>Product</th><th>Category</th><th style="width:180px;">Volume</th><th class="num">Sales</th><th class="num">Profit</th><th class="num">Margin %</th><th class="num">Units</th><th class="num">Orders</th></tr></thead><tbody>` +
        prods.map((p, i) => `<tr><td><strong>${i+1}</strong></td><td><strong>${p.name}</strong></td><td>${p.category}</td><td><div class="hbar-track"><div class="hbar-fill" style="width:${(p.sales/maxPS*100).toFixed(1)}%;background:var(--blue);"></div></div></td><td class="num"><strong>${fmtINR(p.sales)}</strong></td><td class="num" style="color:var(--emerald);font-weight:600;">${fmtINR(p.profit)}</td><td class="num">${p.margin_pct}%</td><td class="num">${fmtInt(p.units)}</td><td class="num">${fmtInt(p.orders)}</td></tr>`).join('') + `</tbody></table>`;

      const okPct = k.total_orders ? ((k.delivered_orders + k.shipped_orders) / k.total_orders * 100).toFixed(2) : '0.00';
      document.getElementById('t3Insight').innerHTML = `<strong>${okPct}%</strong> of orders (${fmtInt(k.delivered_orders + k.shipped_orders)}) are Delivered or Shipped, while <strong>${fmtInt(k.returned_orders + k.cancelled_orders)} orders (${(k.return_rate_pct + k.cancel_rate_pct).toFixed(2)}%)</strong> were Returned or Cancelled—representing <strong>${fmtINR(k.lost_revenue)}</strong> (${fmtExact(k.lost_revenue)}) in lost revenue.`;

      const k3 = [
        ['Delivered Orders', fmtInt(k.delivered_orders), fmtINR(k.delivered_sales)],
        ['Shipped Orders', fmtInt(k.shipped_orders), fmtINR(k.shipped_sales)],
        ['Returned Orders', fmtInt(k.returned_orders), `Lost: ${fmtINR(k.returned_sales)}`],
        ['Cancelled Orders', fmtInt(k.cancelled_orders), `Lost: ${fmtINR(k.cancelled_sales)}`],
        ['Return Rate %', k.return_rate_pct.toFixed(2) + '%', `${fmtInt(k.returned_orders)} returned`],
        ['Cancellation Rate %', k.cancel_rate_pct.toFixed(2) + '%', `Total Lost: ${fmtINR(k.lost_revenue)}`]
      ];
      document.getElementById('t3Kpis').innerHTML = k3.map(([l,v,s]) => `<div class="kpi-card"><div class="kpi-lbl">${l}</div><div class="kpi-val">${v}</div><div class="kpi-sub">${s}</div></div>`).join('');

      document.getElementById('statusList').innerHTML = data.statuses.map(s => `
        <div style="display:flex;justify-content:space-between;padding:10px 12px;background:var(--surface-2);border-radius:8px;">
          <strong>${s.name}</strong>
          <span><strong>${fmtInt(s.orders)}</strong> (${k.total_orders ? (s.orders/k.total_orders*100).toFixed(1) : 0}%) • <strong>${fmtINR(s.sales)}</strong></span>
        </div>
      `).join('') + `<div style="display:flex;justify-content:space-between;padding:11px 12px;background:var(--rose-bg);color:var(--rose);border-radius:8px;font-weight:700;"><span>Total Revenue Lost (Returns + Cancellations)</span><span>${fmtINR(k.lost_revenue)}</span></div>`;

      document.getElementById('catLossTable').innerHTML = `<table><thead><tr><th>Category</th><th class="num">Orders</th><th class="num">Returned</th><th class="num">Return %</th><th class="num">Cancelled</th><th class="num">Cancel %</th><th class="num">Revenue Lost</th></tr></thead><tbody>` +
        [...data.categories].sort((a,b) => b.lost_rev - a.lost_rev).map(c => `<tr><td><strong>${c.name}</strong></td><td class="num">${fmtInt(c.orders)}</td><td class="num">${fmtInt(c.ret)}</td><td class="num">${c.ret_rate}%</td><td class="num">${fmtInt(c.can)}</td><td class="num">${c.can_rate}%</td><td class="num" style="color:var(--rose);font-weight:700;">${fmtINR(c.lost_rev)}</td></tr>`).join('') + `</tbody></table>`;

      const topPay = data.payments[0], topFul = data.fulfillments[0], topSt = data.states[0];
      document.getElementById('t4Insight').innerHTML = !topPay ? 'No data.' :
        `<strong>${topPay.name}</strong> leads payment methods at <strong>${fmtINR(topPay.sales)}</strong> (${topPay.share_pct}%). <strong>${topFul ? topFul.name : ''}</strong> generates <strong>${topFul ? fmtINR(topFul.sales) : ''}</strong> (${topFul ? topFul.fulfilled_pct : 0}% fulfilled). Top geographic state: <strong>${topSt ? topSt.name : ''}</strong> (${topSt ? fmtINR(topSt.sales) : ''}, ${topSt ? fmtInt(topSt.orders) : 0} orders).`;

      const maxPy = Math.max(...data.payments.map(p => p.sales), 1);
      document.getElementById('payList').innerHTML = data.payments.map(p => `
        <div><div class="hbar-head"><strong>${p.name} (${p.share_pct}%)</strong><span><strong>${fmtINR(p.sales)}</strong> • <span style="color:var(--emerald);">Profit ${fmtINR(p.profit)}</span></span></div>
        <div class="hbar-track"><div class="hbar-fill" style="width:${(p.sales/maxPy*100).toFixed(1)}%;background:var(--blue);"></div></div></div>
      `).join('');

      document.getElementById('fulList').innerHTML = data.fulfillments.map(f => `
        <div style="background:var(--surface-2);border:1px solid var(--border);border-radius:10px;padding:11px 13px;">
          <div style="display:flex;justify-content:space-between;margin-bottom:5px;"><strong>${f.name} (${f.share_pct}% share)</strong><span class="badge" style="background:var(--emerald-bg);color:var(--emerald);">${f.fulfilled_pct}% fulfilled</span></div>
          <div style="display:grid;grid-template-columns:repeat(3,1fr);font-size:12px;">
            <div>Sales: <strong>${fmtINR(f.sales)}</strong></div>
            <div>Profit: <strong style="color:var(--emerald);">${fmtINR(f.profit)}</strong></div>
            <div>Orders: <strong>${fmtInt(f.orders)}</strong></div>
          </div>
        </div>
      `).join('');

      const maxSt = Math.max(...data.states.map(s => s.sales), 1);
      document.getElementById('stateTable').innerHTML = `<table><thead><tr><th>Rank</th><th>State</th><th style="width:180px;">Sales Bar</th><th class="num">State-wise Sales</th><th class="num">Share %</th><th class="num">State-wise Profit</th><th class="num">State-wise Orders</th></tr></thead><tbody>` +
        data.states.map((s, i) => `<tr><td><strong>#${i+1}</strong></td><td><strong>${s.name}</strong></td><td><div class="hbar-track"><div class="hbar-fill" style="width:${(s.sales/maxSt*100).toFixed(1)}%;background:var(--blue);"></div></div></td><td class="num"><strong>${fmtINR(s.sales)}</strong></td><td class="num">${s.share_pct}%</td><td class="num" style="color:var(--emerald);font-weight:600;">${fmtINR(s.profit)}</td><td class="num">${fmtInt(s.orders)}</td></tr>`).join('') + `</tbody></table>`;

      document.getElementById('explorerTable').innerHTML = `<table><thead><tr><th>Order ID</th><th>Date</th><th>Category</th><th>Product</th><th class="num">Qty</th><th class="num">Sales</th><th class="num">Profit</th><th>Payment</th><th>Fulfillment</th><th>Status</th><th>State</th></tr></thead><tbody>` +
        data.explorer.map(r => `<tr><td><strong>${r.id}</strong></td><td>${r.date}</td><td>${r.cat}</td><td>${r.prod}</td><td class="num">${r.qty}</td><td class="num"><strong>${fmtExact(r.sales)}</strong></td><td class="num" style="color:var(--emerald);">${fmtExact(r.profit)}</td><td>${r.pay}</td><td>${r.ful}</td><td>${r.status}</td><td>${r.state}</td></tr>`).join('') + `</tbody></table>`;
    }

    function renderTrendChart(trend) {
      const wrap = document.getElementById('trendSvg');
      if (!trend.length) { wrap.innerHTML = '<p style="padding:30px;text-align:center;color:var(--muted);">No data</p>'; return; }
      const W = 800, H = 285, pL = 62, pR = 20, pT = 20, pB = 50, pW = W - pL - pR, pH = H - pT - pB;
      const maxS = Math.max(...trend.map(t => t.sales), 1);
      const step = pW / trend.length, bW = Math.min(34, Math.max(8, step * 0.58));
      let grid = '', bars = '', pts = [], dots = '', lbls = '';
      for (let i = 0; i <= 4; i++) {
        const y = pT + pH - (i / 4) * pH;
        grid += `<line x1="${pL}" y1="${y}" x2="${W-pR}" y2="${y}" stroke="var(--border)" stroke-dasharray="3,3"/>`;
        grid += `<text x="${pL-8}" y="${y+4}" text-anchor="end" fill="var(--muted)" font-size="11">${fmtINR(maxS*i/4, true)}</text>`;
      }
      const skip = trend.length > 18 ? 2 : 1;
      trend.forEach((t, i) => {
        const cx = pL + i * step + step / 2;
        const bH = (t.sales / maxS) * pH, by = pT + pH - bH, py = pT + pH - (t.profit / maxS) * pH;
        pts.push(`${cx.toFixed(1)},${py.toFixed(1)}`);
        bars += `<rect x="${(cx-bW/2).toFixed(1)}" y="${by.toFixed(1)}" width="${bW.toFixed(1)}" height="${Math.max(bH,1).toFixed(1)}" rx="3" fill="#3b82f6" fill-opacity="0.84"><title>${t.period} | Sales: ${fmtExact(t.sales)} | Profit: ${fmtExact(t.profit)} | Orders: ${t.orders}</title></rect>`;
        dots += `<circle cx="${cx.toFixed(1)}" cy="${py.toFixed(1)}" r="3.8" fill="#10b981"><title>${t.period} Profit: ${fmtExact(t.profit)}</title></circle>`;
        if (i % skip === 0 || i === trend.length - 1) {
          lbls += `<text x="${cx.toFixed(1)}" y="${pT+pH+16}" text-anchor="end" transform="rotate(-35 ${cx.toFixed(1)} ${pT+pH+16})" fill="var(--muted)" font-size="10.5">${t.period}</text>`;
        }
      });
      wrap.innerHTML = `<svg viewBox="0 0 ${W} ${H}" style="width:100%;height:auto;">${grid}${bars}<polyline fill="none" stroke="#10b981" stroke-width="2.5" points="${pts.join(' ')}"/>${dots}${lbls}</svg>`;
    }

    document.getElementById('heroFileInput').addEventListener('change', e => uploadDataset(e.target.files[0]));
    document.getElementById('headerFileInput').addEventListener('change', e => uploadDataset(e.target.files[0]));

    const hero = document.getElementById('uploadView');
    hero.addEventListener('dragover', e => { e.preventDefault(); hero.classList.add('dragover'); });
    hero.addEventListener('dragleave', () => hero.classList.remove('dragover'));
    hero.addEventListener('drop', e => { e.preventDefault(); hero.classList.remove('dragover'); if (e.dataTransfer.files[0]) uploadDataset(e.dataTransfer.files[0]); });

    ['fYear','fCat','fStatus','fState','fFul','fPay'].forEach(id => document.getElementById(id).addEventListener('change', fetchAnalysis));
    document.getElementById('resetBtn').addEventListener('click', () => {
      ['fYear','fCat','fStatus','fState','fFul','fPay'].forEach(id => document.getElementById(id).value = 'ALL');
      fetchAnalysis();
    });

    document.querySelectorAll('.tab-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
        document.querySelectorAll('.tab-pane').forEach(p => p.classList.add('hidden'));
        btn.classList.add('active');
        document.getElementById(btn.dataset.tab).classList.remove('hidden');
      });
    });

    document.querySelectorAll('#granSeg button').forEach(b => b.addEventListener('click', () => {
      document.querySelectorAll('#granSeg button').forEach(x => x.classList.remove('active'));
      b.classList.add('active'); ui.gran = b.dataset.v; fetchAnalysis();
    }));

    document.querySelectorAll('#prodSeg button').forEach(b => b.addEventListener('click', () => {
      document.querySelectorAll('#prodSeg button').forEach(x => x.classList.remove('active'));
      b.classList.add('active'); ui.prodMode = b.dataset.v; renderDashboard(ui.lastData);
    }));

    document.getElementById('fmtBtn').addEventListener('click', e => {
      ui.compact = !ui.compact;
      e.currentTarget.innerHTML = `₹ Format: <strong>${ui.compact ? 'Cr / Lakh' : 'Exact ₹'}</strong>`;
      renderDashboard(ui.lastData);
    });

    document.getElementById('themeBtn').addEventListener('click', e => {
      const h = document.documentElement, nxt = h.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
      h.setAttribute('data-theme', nxt);
      e.currentTarget.textContent = nxt === 'dark' ? '☀ Light' : '🌙 Dark';
    });

    document.getElementById('colMapBtn').addEventListener('click', () => document.getElementById('colMapPanel').classList.toggle('hidden'));
    document.getElementById('applyMapBtn').addEventListener('click', async () => {
      const mapping = {};
      document.querySelectorAll('#colMapGrid select[data-mapkey]').forEach(s => { mapping[s.dataset.mapkey] = s.value; });
      const sheetEl = document.getElementById('map_sheet');
      const resp = await fetch('/api/remap', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ mapping, sheet: sheetEl ? sheetEl.value : null })
      });
      const data = await resp.json();
      populateFilterOptions(data);
      ui.lastData = data;
      renderDashboard(data);
      document.getElementById('colMapPanel').classList.add('hidden');
    });

    let searchTimer = null;
    document.getElementById('searchBox').addEventListener('input', e => {
      ui.search = e.target.value;
      clearTimeout(searchTimer);
      searchTimer = setTimeout(fetchAnalysis, 220);
    });

    document.getElementById('exportBtn').addEventListener('click', () => {
      const q = new URLSearchParams({
        year: document.getElementById('fYear').value,
        category: document.getElementById('fCat').value,
        status: document.getElementById('fStatus').value,
        state: document.getElementById('fState').value,
        fulfillment: document.getElementById('fFul').value,
        payment: document.getElementById('fPay').value,
      });
      window.location.href = '/api/export.csv?' + q.toString();
    });
  </script>
</body>
</html>
"""


class DashboardRequestHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt: str, *args: Any) -> None:
        sys.stdout.write(f"[Dashboard] {self.address_string()} - {fmt % args}\n")

    def _send_json(self, payload: Dict[str, Any], status_code: int = 200) -> None:
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status_code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/":
            body = INDEX_HTML.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return

        if parsed.path == "/api/export.csv":
            qs = parse_qs(parsed.query)
            filters = {k: v[0] for k, v in qs.items()}
            rows = filter_records(filters)
            buf = io.StringIO()
            writer = csv.writer(buf)
            writer.writerow(
                ["Order_ID", "Order_Date", "Category", "Product", "Quantity", "Total_Sales_INR", "Profit_INR", "Payment_Method", "Fulfillment", "Order_Status", "Ship_State"]
            )
            for r in rows:
                writer.writerow([r["id"], r["date"], r["cat"], r["prod"], r["qty"], r["sales"], r["profit"], r["pay"], r["ful"], r["status"], r["state"]])
            csv_bytes = buf.getvalue().encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/csv; charset=utf-8")
            self.send_header("Content-Disposition", 'attachment; filename="Filtered_Orders.csv"')
            self.send_header("Content-Length", str(len(csv_bytes)))
            self.end_headers()
            self.wfile.write(csv_bytes)
            return

        self.send_error(404, "Not Found")

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        length = int(self.headers.get("Content-Length", "0"))
        raw_body = self.rfile.read(length) if length > 0 else b""

        if parsed.path == "/api/upload":
            qs = parse_qs(parsed.query)
            filename = qs.get("filename", ["uploaded_dataset.xlsx"])[0]
            try:
                if filename.lower().endswith(".xlsx"):
                    headers, rows, sheets, active_sheet = parse_xlsx_bytes(raw_body)
                else:
                    headers, rows = parse_csv_bytes(raw_body)
                    sheets, active_sheet = [], None

                if not headers or not rows:
                    self._send_json({"error": "Uploaded file contains no data rows."}, 400)
                    return

                SESSION_DATA["filename"] = filename
                SESSION_DATA["raw_file_bytes"] = raw_body
                SESSION_DATA["sheets"] = sheets
                SESSION_DATA["active_sheet"] = active_sheet
                SESSION_DATA["headers"] = headers
                SESSION_DATA["raw_rows"] = rows
                rebuild_records_from_session()

                if not SESSION_DATA["records"]:
                    self._send_json(
                        {"error": "File loaded, but no valid dates were detected in the Order Date column. Use Column Mapping."},
                        200,
                    )
                    return

                self._send_json(compute_analytics({}))
            except Exception as exc:
                self._send_json({"error": f"Failed to parse {filename}: {exc}"}, 400)
            return

        if parsed.path == "/api/remap":
            try:
                req = json.loads(raw_body.decode("utf-8"))
                new_sheet = req.get("sheet")
                if new_sheet and SESSION_DATA["raw_file_bytes"] and new_sheet != SESSION_DATA["active_sheet"]:
                    headers, rows, sheets, active_sheet = parse_xlsx_bytes(SESSION_DATA["raw_file_bytes"], new_sheet)
                    SESSION_DATA["headers"] = headers
                    SESSION_DATA["raw_rows"] = rows
                    SESSION_DATA["sheets"] = sheets
                    SESSION_DATA["active_sheet"] = active_sheet
                    rebuild_records_from_session()
                else:
                    rebuild_records_from_session(req.get("mapping"))
                self._send_json(compute_analytics({}))
            except Exception as exc:
                self._send_json({"error": str(exc)}, 400)
            return

        if parsed.path == "/api/analyze":
            try:
                filters = json.loads(raw_body.decode("utf-8")) if raw_body else {}
                self._send_json(compute_analytics(filters))
            except Exception as exc:
                self._send_json({"error": str(exc)}, 400)
            return

        self.send_error(404, "Not Found")


def run_server(port: int = 8500, open_browser: bool = True) -> None:
    server = ThreadingHTTPServer(("127.0.0.1", port), DashboardRequestHandler)
    url = f"http://127.0.0.1:{port}"
    print("=" * 68)
    print(" Amazon India Management Dashboard (Python Upload & Analytics App)")
    print(f" Running at: {url}")
    print(" Zero hardcoded data — upload any .xlsx or .csv file in your browser!")
    print(" Press Ctrl+C to stop the server.")
    print("=" * 68)
    if open_browser:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down Python dashboard server...")
        server.server_close()


if __name__ == "__main__":
    port_arg = int(sys.argv[1]) if len(sys.argv) > 1 else 8500
    no_open = "--no-browser" in sys.argv
    run_server(port=port_arg, open_browser=not no_open)
