from fastapi import FastAPI, File, UploadFile, HTTPException
from fastapi.responses import StreamingResponse
from fastapi.middleware.cors import CORSMiddleware
import pandas as pd
import io
from openpyxl import load_workbook

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:3000"],  # Frontend origin
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=[
        "Content-Disposition"  # Only needed for file download
    ],
)


# --- New Implementation: Return analytics as JSON, file as separate endpoint ---

from fastapi.responses import JSONResponse
from fastapi import Body
import os
import json
import uuid

from fastapi import UploadFile
from typing import List

@app.post("/upload")
async def upload_excel(files: List[UploadFile] = File(...)):
    import re
    from datetime import datetime, timedelta
    import os
    import io
    import pandas as pd
    results = {}
    months = []
    # Store file bytes and name for each token
    global _file_store
    if '_file_store' not in globals():
        _file_store = {}
    for file in files:
        try:
            contents = await file.read()
            excel_io = io.BytesIO(contents)
            # --- Month extraction logic (same as before) ---
            report_month = None
            try:
                excel_io.seek(0)
                all_sheet_names = pd.ExcelFile(excel_io).sheet_names
                summary_sheet_name = None
                for s in all_sheet_names:
                    if 'summary' in s.lower():
                        summary_sheet_name = s
                        break
                if summary_sheet_name:
                    excel_io.seek(0)
                    summary_df = pd.read_excel(excel_io, sheet_name=summary_sheet_name, header=None)
                    month_pattern = re.compile(r"([A-Za-z]+\s+\d{4})")
                    found = False
                    for row in range(min(5, summary_df.shape[0])):
                        for col in range(min(5, summary_df.shape[1])):
                            val = summary_df.iloc[row, col]
                            if isinstance(val, str) and val.strip():
                                m = month_pattern.search(val.strip())
                                if m:
                                    report_month = m.group(1)
                                    found = True
                                    break
                            if isinstance(val, (int, float)) and not pd.isnull(val):
                                try:
                                    dt = datetime(1899, 12, 30) + timedelta(days=float(val))
                                    report_month = dt.strftime('%B %Y')
                                    found = True
                                    break
                                except Exception:
                                    pass
                        if found:
                            break
                # Fallback: filename
                if not report_month:
                    filename = file.filename if hasattr(file, 'filename') else str(file)
                    month_regex = re.compile(r"((?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[\s_\-]+\d{4})", re.IGNORECASE)
                    m = month_regex.search(filename)
                    if m:
                        try:
                            dt = datetime.strptime(m.group(1).replace('_', ' ').replace('-', ' '), "%b %Y")
                        except Exception:
                            try:
                                dt = datetime.strptime(m.group(1).replace('_', ' ').replace('-', ' '), "%B %Y")
                            except Exception:
                                dt = None
                        if dt:
                            report_month = dt.strftime('%B %Y')
                        else:
                            report_month = m.group(1).title()
                # Fallback: by flight sheet
                if not report_month:
                    try:
                        excel_io.seek(0)
                        all_sheets = pd.ExcelFile(excel_io).sheet_names
                        by_flight_sheet_name = None
                        for s in all_sheets:
                            if any(x in s.lower() for x in ["by flight", "by_flight", "flight", "flights"]):
                                by_flight_sheet_name = s
                                break
                        if by_flight_sheet_name:
                            excel_io.seek(0)
                            by_flight_df = pd.read_excel(excel_io, sheet_name=by_flight_sheet_name)
                            flight_date_col = None
                            for col in by_flight_df.columns:
                                norm_col = col.replace(' ', '').replace('_', '').lower()
                                if norm_col.startswith('flightdate'):
                                    flight_date_col = col
                                    break
                            if flight_date_col:
                                first_date_val = by_flight_df[flight_date_col].dropna().iloc[0]
                                if isinstance(first_date_val, str):
                                    try:
                                        dt = pd.to_datetime(first_date_val)
                                    except Exception:
                                        dt = None
                                elif isinstance(first_date_val, (int, float)):
                                    try:
                                        dt = datetime(1899, 12, 30) + timedelta(days=float(first_date_val))
                                    except Exception:
                                        dt = None
                                elif isinstance(first_date_val, pd.Timestamp):
                                    dt = first_date_val
                                else:
                                    dt = None
                                if dt is not None:
                                    report_month = dt.strftime('%B %Y')
                    except Exception:
                        pass
            except Exception:
                pass
            # --- End month extraction ---
            # --- Main analysis logic (copy from previous function) ---
            excel_io.seek(0)
            df = pd.read_excel(excel_io, sheet_name="IFC_MonthlySLA")
            df.columns = [col.strip() for col in df.columns]
            if "CTN" in df.columns:
                df = df[df["CTN"].notnull() & (df["CTN"].astype(str).str.strip() != "")]
            sla_metrics = [
                "API Availability",
                "WAP-Health availability",
                "FL 15",
                "FL 4",
                "RL 0.25",
                "RL 0.5",
                "WebPage_QOE 15",
                "WebPage_QOE 20",
                "VideoST 15",
                "VideoST 25",
                "Rebuffer 50",
                "Rebuffer 90"
            ]
            metric_cols = sla_metrics.copy()
            remedy_cols = [
                'Remedy%', 'Remedy%.1', 'Remedy%.2', 'Remedy%.3', 'Remedy%.4', 'Remedy%.5',
                'Remedy%.6', 'Remedy%.7', 'Remedy%.8', 'Remedy%.9', 'Remedy%.10', 'Remedy%.11'
            ]
            for metric, remedy_col in zip(metric_cols, remedy_cols):
                new_name = f"Remedy% {metric}"
                df.rename(columns={remedy_col: new_name}, inplace=True)
            # Restore creation of 'Original Remedy%' columns for calculations
            for metric in metric_cols:
                col = f"Remedy% {metric}"
                orig_col = f"Original {col}"
                df[orig_col] = df[col]
            api_col = "API Availability"
            wap_col = "WAP-Health availability"
            max_col = "API or WAP-Health (max)"
            df[max_col] = df.apply(
                lambda row: row[api_col] if pd.to_numeric(row[api_col], errors="coerce") >= pd.to_numeric(row[wap_col], errors="coerce") else row[wap_col],
                axis=1
            )
            remedy_api = "Remedy% API Availability"
            remedy_wap = "Remedy% WAP-Health availability"
            remedy_max_col = "Remedy% API or WAP-Health (max)"
            df[remedy_max_col] = df.apply(
                lambda row: max(pd.to_numeric(row[remedy_api], errors="coerce"), pd.to_numeric(row[remedy_wap], errors="coerce")),
                axis=1
            )
            # Debug: Compare original 'Remedy Amount' column with calculated 'Total Remedy Amount' and print mismatches
            print("DataFrame columns:", list(df.columns), flush=True)
            # Use exact column names as in the processed Excel file
            remedy_amt_col = 'Remedy Amount'
            total_remedy_amt_col = 'Total Remedy Amount'
            if remedy_amt_col in df.columns and total_remedy_amt_col in df.columns:
                print(f"{remedy_amt_col} column:", list(df[remedy_amt_col]), flush=True)
                print(f"{total_remedy_amt_col} column:", list(df[total_remedy_amt_col]), flush=True)
            billable_col = 'Billable Amount Subjected to SLA Penalties'
            # Calculate IFC Compound Penalty No Cap FIRST
            no_cap_cols = [
                'Max of col Srvc & WAP',
                'Remedy% FL 15',
                'Remedy% FL 4',
                'Remedy% RL 0.25',
                'Remedy% RL 0.5',
                'Remedy% WebPage_QOE 15',
                'Remedy% WebPage_QOE 20',
                'Remedy% VideoST 15',
                'Remedy% VideoST 25',
                'Remedy% Rebuffer 50',
                'Remedy% Rebuffer 90'
            ]
            df['IFC Compound Penalty No Cap'] = df[no_cap_cols].apply(lambda row: sum(pd.to_numeric(row, errors='coerce')), axis=1)
            compound_penalty_col = 'IFC Compound Penalty No Cap'

            # Now add separate Remedy Ratio columns for API and WAP-Health
            sla_metrics_calc = ["API Availability", "WAP-Health availability", "API or WAP-Health (max)"] + metric_cols[2:]
            for metric in sla_metrics_calc:
                if metric == "API or WAP-Health (max)":
                    def get_max_api_wap_percent(row):
                        api_pct = pd.to_numeric(row["Original Remedy% API Availability"], errors="coerce")
                        wap_pct = pd.to_numeric(row["Original Remedy% WAP-Health availability"], errors="coerce")
                        return max(api_pct, wap_pct)
                    ratio_col = f"Remedy Ratio {metric}"
                    df[ratio_col] = df.apply(
                        lambda row: (get_max_api_wap_percent(row) / row[compound_penalty_col]) if pd.notnull(get_max_api_wap_percent(row)) and pd.notnull(row[compound_penalty_col]) and row[compound_penalty_col] != 0 else '',
                        axis=1
                    )
                elif metric == "API Availability":
                    orig_col = f"Original Remedy% API Availability"
                    ratio_col = f"Remedy Ratio API Availability"
                    df[ratio_col] = df.apply(
                        lambda row: (pd.to_numeric(row[orig_col], errors="coerce") / row[compound_penalty_col]) if pd.notnull(row[orig_col]) and pd.notnull(row[compound_penalty_col]) and row[compound_penalty_col] != 0 else '',
                        axis=1
                    )
                elif metric == "WAP-Health availability":
                    orig_col = f"Original Remedy% WAP-Health availability"
                    ratio_col = f"Remedy Ratio WAP-Health availability"
                    df[ratio_col] = df.apply(
                        lambda row: (pd.to_numeric(row[orig_col], errors="coerce") / row[compound_penalty_col]) if pd.notnull(row[orig_col]) and pd.notnull(row[compound_penalty_col]) and row[compound_penalty_col] != 0 else '',
                        axis=1
                    )
                else:
                    orig_col = f"Original Remedy% {metric}"
                    ratio_col = f"Remedy Ratio {metric}"
                    df[ratio_col] = df.apply(
                        lambda row: (pd.to_numeric(row[orig_col], errors="coerce") / row[compound_penalty_col]) if pd.notnull(row[orig_col]) and pd.notnull(row[compound_penalty_col]) and row[compound_penalty_col] != 0 else '',
                        axis=1
                    )
            for metric in sla_metrics_calc:
                ratio_col = f"Remedy Ratio {metric}"
                df[ratio_col] = df[ratio_col].apply(lambda x: f"{x*100:.2f}%" if isinstance(x, float) and pd.notnull(x) else (f"{float(x)*100:.2f}%" if isinstance(x, str) and x != '' else ''))

            # Now calculate remedy amount columns
            remedy_amount_cols = []
            for metric in metric_cols:
                remedy_col = f"Remedy% {metric}"
                amount_col = f"Remedy Amount {metric}"
                ratio_col = f"Remedy Ratio {metric}"
                def get_ratio_div100(row):
                    val = row.get(ratio_col, '')
                    if isinstance(val, str) and val.endswith('%'):
                        try:
                            return float(val.replace('%','')) / 100.0
                        except Exception:
                            return 0.0
                    try:
                        return float(val) / 100.0
                    except Exception:
                        return 0.0
                # Debug: Print conversion for API Availability for first 5 rows
                if amount_col == "Remedy Amount API Availability":
                    print("[DEBUG] Remedy Ratio API Availability conversion:", flush=True)
                    for i in range(min(5, len(df))):
                        val = df.iloc[i][ratio_col]
                        try:
                            if isinstance(val, str) and val.endswith('%'):
                                converted = float(val.replace('%','')) / 100.0
                            else:
                                converted = float(val) / 100.0
                        except Exception:
                            converted = 0.0
                        print(f"Row {i+2}: raw='{val}', converted={converted}", flush=True)
                # Calculate remedy amount without rounding
                df[amount_col] = df.apply(
                    lambda row: get_ratio_div100(row) * pd.to_numeric(row['Remedy Amount'], errors="coerce"),
                    axis=1
                )
                remedy_amount_cols.append(amount_col)
            # Add separate Remedy Ratio columns for API and WAP-Health
            sla_metrics_calc = ["API Availability", "WAP-Health availability", "API or WAP-Health (max)"] + metric_cols[2:]
            api_amt_col = "Remedy Amount API Availability"
            wap_amt_col = "Remedy Amount WAP-Health availability"
            other_amt_cols = [f"Remedy Amount {m}" for m in metric_cols[2:]]
            # Sum unrounded values for total remedy amount, then round only the total
            df["Total Remedy Amount"] = df.apply(
                lambda row: max(pd.to_numeric(row[api_amt_col], errors="coerce"), pd.to_numeric(row[wap_amt_col], errors="coerce")) + sum(pd.to_numeric(row[col], errors="coerce") for col in other_amt_cols),
                axis=1
            ).round(2)
            # Add 'Avail remedy' and 'Wap remedy' columns, each showing only the greater value per row
            # Only one of these columns will be nonzero per row

            df['Avail remedy'] = df.apply(
                lambda row: pd.to_numeric(row[api_amt_col], errors="coerce") if pd.to_numeric(row[api_amt_col], errors="coerce") >= pd.to_numeric(row[wap_amt_col], errors="coerce") else 0,
                axis=1
            )
            df['Wap remedy'] = df.apply(
                lambda row: pd.to_numeric(row[wap_amt_col], errors="coerce") if pd.to_numeric(row[wap_amt_col], errors="coerce") > pd.to_numeric(row[api_amt_col], errors="coerce") else 0,
                axis=1
            )
            # Debug: Print columns after calculation
            print("DataFrame columns after Total Remedy Amount calculation:", list(df.columns), flush=True)
            remedy_amt_col = 'Remedy Amount'
            total_remedy_amt_col = 'Total Remedy Amount'
            if remedy_amt_col in df.columns and total_remedy_amt_col in df.columns:
                print(f"{remedy_amt_col} column:", list(df[remedy_amt_col]), flush=True)
                print(f"{total_remedy_amt_col} column:", list(df[total_remedy_amt_col]), flush=True)
            else:
                print(f"[DEBUG] Columns present: {list(df.columns)}", flush=True)
                if remedy_amt_col not in df.columns:
                    print(f"[DEBUG] '{remedy_amt_col}' column missing", flush=True)
                if total_remedy_amt_col not in df.columns:
                    print(f"[DEBUG] '{total_remedy_amt_col}' column missing", flush=True)
            no_cap_cols = [
                'Max of col Srvc & WAP',
                'Remedy% FL 15',
                'Remedy% FL 4',
                'Remedy% RL 0.25',
                'Remedy% RL 0.5',
                'Remedy% WebPage_QOE 15',
                'Remedy% WebPage_QOE 20',
                'Remedy% VideoST 15',
                'Remedy% VideoST 25'
            ]
            df['IFC Compound Penalty No Cap'] = df[no_cap_cols].apply(lambda row: sum(pd.to_numeric(row, errors='coerce')), axis=1)
            compound_penalty_col = 'IFC Compound Penalty No Cap'
            for metric in sla_metrics_calc:
                if metric == "API or WAP-Health (max)":
                    def get_max_api_wap_percent(row):
                        api_pct = pd.to_numeric(row["Original Remedy% API Availability"], errors="coerce")
                        wap_pct = pd.to_numeric(row["Original Remedy% WAP-Health availability"], errors="coerce")
                        return max(api_pct, wap_pct)
                    ratio_col = f"Remedy Ratio {metric}"
                    df[ratio_col] = df.apply(
                        lambda row: (get_max_api_wap_percent(row) / row[compound_penalty_col]) if pd.notnull(get_max_api_wap_percent(row)) and pd.notnull(row[compound_penalty_col]) and row[compound_penalty_col] != 0 else '',
                        axis=1
                    )
                elif metric == "API Availability":
                    orig_col = f"Original Remedy% API Availability"
                    ratio_col = f"Remedy Ratio API Availability"
                    df[ratio_col] = df.apply(
                        lambda row: (pd.to_numeric(row[orig_col], errors="coerce") / row[compound_penalty_col]) if pd.notnull(row[orig_col]) and pd.notnull(row[compound_penalty_col]) and row[compound_penalty_col] != 0 else '',
                        axis=1
                    )
                elif metric == "WAP-Health availability":
                    orig_col = f"Original Remedy% WAP-Health availability"
                    ratio_col = f"Remedy Ratio WAP-Health availability"
                    df[ratio_col] = df.apply(
                        lambda row: (pd.to_numeric(row[orig_col], errors="coerce") / row[compound_penalty_col]) if pd.notnull(row[orig_col]) and pd.notnull(row[compound_penalty_col]) and row[compound_penalty_col] != 0 else '',
                        axis=1
                    )
                else:
                    orig_col = f"Original Remedy% {metric}"
                    ratio_col = f"Remedy Ratio {metric}"
                    df[ratio_col] = df.apply(
                        lambda row: (pd.to_numeric(row[orig_col], errors="coerce") / row[compound_penalty_col]) if pd.notnull(row[orig_col]) and pd.notnull(row[compound_penalty_col]) and row[compound_penalty_col] != 0 else '',
                        axis=1
                    )
            for metric in sla_metrics_calc:
                ratio_col = f"Remedy Ratio {metric}"
                df[ratio_col] = df[ratio_col].apply(lambda x: f"{x*100:.2f}%" if isinstance(x, float) and pd.notnull(x) else (f"{float(x)*100:.2f}%" if isinstance(x, str) and x != '' else ''))
            remedy_totals = {}
            api_max_total = 0.0
            wap_max_total = 0.0
            for idx, row in df.iterrows():
                api_val = pd.to_numeric(row[api_amt_col], errors="coerce")
                wap_val = pd.to_numeric(row[wap_amt_col], errors="coerce")
                if api_val >= wap_val:
                    api_max_total += api_val if not pd.isnull(api_val) else 0.0
                else:
                    wap_max_total += wap_val if not pd.isnull(wap_val) else 0.0
            remedy_totals["Remedy Amount API Availability"] = float(api_max_total)
            remedy_totals["Remedy Amount WAP-Health availability"] = float(wap_max_total)
            remedy_totals["Remedy Amount API or WAP-Health (max)"] = float((df[[api_amt_col, wap_amt_col]].max(axis=1)).sum())
            for metric in metric_cols[2:]:
                amount_col = f"Remedy Amount {metric}"
                remedy_totals[amount_col] = float(df[amount_col].sum())

            # Debug: Print only mismatches between 'Remedy Amount' and 'Total Remedy Amount' with Excel row number
            remedy_amt_col = 'Remedy Amount'
            total_remedy_amt_col = 'Total Remedy Amount'
            if remedy_amt_col in df.columns and total_remedy_amt_col in df.columns:
                mismatches = []
                for idx, (orig, calc) in enumerate(zip(df[remedy_amt_col], df[total_remedy_amt_col])):
                    # Use a tolerance for float comparison
                    try:
                        orig_val = float(orig)
                        calc_val = float(calc)
                        if abs(orig_val - calc_val) > 0.01:
                            mismatches.append((idx+2, orig_val, calc_val))  # +2 for Excel row number (header + 1-based)
                    except Exception:
                        if str(orig) != str(calc):
                            mismatches.append((idx+2, orig, calc))
                if mismatches:
                    print("[DEBUG] Remedy Amount mismatches (Excel row, Original, Calculated):", flush=True)
                    for rownum, orig, calc in mismatches:
                        print(f"  Row {rownum}: Original={orig}, Calculated={calc}", flush=True)
                else:
                    print("[DEBUG] No mismatches between Remedy Amount and Total Remedy Amount.", flush=True)
            else:
                print(f"[DEBUG] Columns present: {list(df.columns)}", flush=True)
                if remedy_amt_col not in df.columns:
                    print(f"[DEBUG] '{remedy_amt_col}' column missing", flush=True)
                if total_remedy_amt_col not in df.columns:
                    print(f"[DEBUG] '{total_remedy_amt_col}' column missing", flush=True)
            # By flight analysis (reuse code)
            excel_io.seek(0)
            by_flight_analysis = {}
            try:
                all_sheets = pd.read_excel(excel_io, sheet_name=None)
                by_flight_sheet = None
                for name in all_sheets:
                    if name.strip().lower() in ["by flight", "by_flight", "flight", "flights"]:
                        by_flight_sheet = all_sheets[name]
                        break
                if by_flight_sheet is not None:
                    bf = by_flight_sheet.copy()
                    bf.columns = [str(c).strip() for c in bf.columns]
                    fleet_col = "Subfleet"
                    tail_col = "Aircraft FAA Registration Number"
                    origin_col = "IATA Code Origin"
                    dest_col = "IATA Code Destination"
                    sla_metric_map = {
                        "API Availability": ("Successful API Availability Tests", "Total API Availability Attempts"),
                        "WAP-Health availability": ("Successful WAP-Health Availability Tests", "Total WAP-Health Availability Attempts"),
                        "FL 15": ("Successful FL 15Mbps Tests", "Total FL 15Mbps Attempts"),
                        "FL 4": ("Successful FL 4Mbps Tests", "Total FL 4Mbps Attempts"),
                        "RL 0.25": ("Successful  RL 0.25Mbps Tests", "Successful  RL 0.25Mbps Attempts"),
                        "RL 0.5": ("Successful  RL 0.5Mbps Tests", "Total  RL 0.5Mbps Attempts"),
                        "WebPage_QOE 15": ("Successful Web Page QoE 15sec Tests", "Total Web Page QoE 15sec Attempts"),
                        "WebPage_QOE 20": ("Successful Web Page QoE 20sec Tests", "Total Web Page QoE 20sec Attempts"),
                        "VideoST 15": ("Successful Video QoE 15sec Tests", "Total Video QoE 15sec Attempts"),
                        "VideoST 25": ("Successful Video QoE 25sec Tests", "Total Video QoE 25sec Attempts"),
                    }
                    # Calculate top 50 most flown routes
                    if origin_col in bf.columns and dest_col in bf.columns:
                        valid_routes = bf[bf[origin_col].notnull() & bf[dest_col].notnull()].copy()
                        valid_routes["route"] = valid_routes[origin_col].astype(str).str.strip() + "-" + valid_routes[dest_col].astype(str).str.strip()
                        def find_col(cols, target):
                            target_norm = target.replace(' ', '').lower()
                            for c in cols:
                                c_norm = c.replace(' ', '').lower()
                                if c_norm.startswith(target_norm):
                                    return c
                            return None
                        internet_sessions_col = find_col(bf.columns, "Internet Sessions")
                        pax_col = find_col(bf.columns, "PAX")
                        route_grouped = valid_routes.groupby("route").agg(
                            count=("route", "size"),
                            internet_sessions=(internet_sessions_col, "sum") if internet_sessions_col else ("route", "size"),
                            pax=(pax_col, "sum") if pax_col else ("route", "size")
                        ).reset_index()
                        if not internet_sessions_col:
                            route_grouped["internet_sessions"] = 0
                        if not pax_col:
                            route_grouped["pax"] = 0
                        route_grouped = route_grouped.sort_values("count", ascending=False).head(50)
                        top_50_routes = []
                        for _, row in route_grouped.iterrows():
                            take_rate = (row["internet_sessions"] / row["pax"]) if row["pax"] and row["pax"] > 0 else None
                            top_50_routes.append({
                                "route": row["route"],
                                "count": int(row["count"]),
                                "internet_sessions": float(row["internet_sessions"]) if internet_sessions_col else None,
                                "pax": float(row["pax"]) if pax_col else None,
                                "take_rate": float(take_rate) if take_rate is not None else None
                            })
                        by_flight_analysis["top_50_routes"] = top_50_routes
                    fleet_rankings_by_sla = {}
                    all_fleet_pass_rates = {}
                    for metric, (succ_col, att_col) in sla_metric_map.items():
                        if succ_col not in bf.columns or att_col not in bf.columns:
                            continue
                        bf_metric = bf[[fleet_col, tail_col, origin_col, dest_col, succ_col, att_col]].copy()
                        bf_metric[succ_col] = pd.to_numeric(bf_metric[succ_col], errors='coerce')
                        bf_metric[att_col] = pd.to_numeric(bf_metric[att_col], errors='coerce')
                        bf_metric['pass_rate'] = bf_metric[succ_col] / bf_metric[att_col]
                        bf_metric = bf_metric[bf_metric[att_col] > 0]
                        fleet_group = bf_metric.groupby(fleet_col)['pass_rate'].mean().sort_values(ascending=False)
                        fleet_rankings_by_sla[metric] = [
                            {"fleet": fleet, "pass_rate": float(pass_rate)}
                            for fleet, pass_rate in fleet_group.items()
                        ]
                        for fleet, pass_rate in fleet_group.items():
                            if fleet not in all_fleet_pass_rates:
                                all_fleet_pass_rates[fleet] = []
                            all_fleet_pass_rates[fleet].append(pass_rate)
                        billable_col_candidates = [c for c in bf.columns if 'billable' in c.lower()]
                        billable_col_bf = billable_col_candidates[0] if billable_col_candidates else None
                        if billable_col_bf:
                            bf_metric['remedy_est'] = (1 - bf_metric['pass_rate']) * pd.to_numeric(bf[billable_col_bf], errors='coerce')
                        else:
                            bf_metric['remedy_est'] = (1 - bf_metric['pass_rate'])
                        remedy_vals = bf_metric['remedy_est'].dropna().sort_values(ascending=False)
                        n = len(remedy_vals)
                        top_n = max(1, int(n * 0.1))
                        top_10pct_sum = remedy_vals.iloc[:top_n].sum()
                        total_sum = remedy_vals.sum()
                        # Group by tail, calculate average pass rate and flight count
                        tail_stats = bf_metric.groupby(tail_col).agg(
                            avg_pass_rate=('pass_rate', 'mean'),
                            flight_count=('pass_rate', 'size')
                        )
                        tail_stats = tail_stats.sort_values(['avg_pass_rate', 'flight_count'], ascending=[True, False])
                        worst_10_flights = [
                            {
                                'tail': tail,
                                'failure_rate': 1 - row['avg_pass_rate'],
                                'flight_count': int(row['flight_count'])
                            }
                            for tail, row in tail_stats.head(10).iterrows()
                        ]
                        worst_fleet = fleet_group.index[-1] if not fleet_group.empty else None
                        # For backward compatibility, keep worst_10_flight_failure_rates as a list
                        worst_10_flight_failure_rates = [f['failure_rate'] for f in worst_10_flights]
                        bf_metric['route'] = bf_metric[origin_col].astype(str).str.strip() + '-' + bf_metric[dest_col].astype(str).str.strip()
                        # Group by route, calculate average pass rate and flight count
                        route_stats = bf_metric.groupby('route').agg(
                            avg_pass_rate=('pass_rate', 'mean'),
                            flight_count=('pass_rate', 'size')
                        )
                        route_stats = route_stats.sort_values(['avg_pass_rate', 'flight_count'], ascending=[True, False])
                        # Only include routes with at least 10 flights
                        filtered_routes = route_stats[route_stats['flight_count'] >= 10]
                        worst_10_routes = [
                            {
                                'route': route,
                                'failure_rate': 1 - row['avg_pass_rate'],
                                'flight_count': int(row['flight_count'])
                            }
                            for route, row in filtered_routes.head(10).iterrows()
                        ]
                        # For backward compatibility, keep worst_10_route_failure_rates as a list
                        worst_10_route_failure_rates = [r['failure_rate'] for r in worst_10_routes]
                        # Fix: define tail_group for worst_tail
                        tail_group = bf_metric.groupby(tail_col)['pass_rate'].mean().sort_values()
                        worst_tail = tail_group.index[0] if not tail_group.empty else None
                        worst_route = None
                        if worst_fleet is not None:
                            fleet_df = bf_metric[bf_metric[fleet_col] == worst_fleet]
                            tail_group_fleet = fleet_df.groupby(tail_col)['pass_rate'].mean().sort_values()
                            worst_tail = tail_group_fleet.index[0] if not tail_group_fleet.empty else None
                            if worst_tail is not None:
                                tail_df = fleet_df[fleet_df[tail_col] == worst_tail]
                                tail_df = tail_df.copy()
                                tail_df.loc[:, 'route'] = tail_df[origin_col].astype(str) + '-' + tail_df[dest_col].astype(str)
                                route_group = tail_df.groupby('route')['pass_rate'].mean().sort_values()
                                worst_route = route_group.index[0] if not route_group.empty else None
                            else:
                                worst_route = None
                        else:
                            worst_tail = None
                            worst_route = None
                        by_flight_analysis[metric] = {
                            'worst_fleet': worst_fleet,
                            'worst_tail': worst_tail,
                            'worst_route': worst_route,
                            'worst_10_flights': worst_10_flights,  # Now a list of dicts with tail, failure_rate, flight_count
                            'worst_10_flight_failure_rates': worst_10_flight_failure_rates,
                            'worst_10_routes': worst_10_routes,
                            'worst_10_route_failure_rates': worst_10_route_failure_rates
                        }
                    fleet_average_pass_rate_ranking = [
                        {"fleet": fleet, "pass_rate": float(sum(rates) / len(rates))}
                        for fleet, rates in all_fleet_pass_rates.items()
                    ]
                    fleet_average_pass_rate_ranking.sort(key=lambda x: x["pass_rate"], reverse=True)
                    all_metric = bf.copy()
                    first_metric = next(iter(sla_metric_map.values()))
                    succ_col, att_col = first_metric
                    all_metric[succ_col] = pd.to_numeric(all_metric[succ_col], errors='coerce')
                    all_metric[att_col] = pd.to_numeric(all_metric[att_col], errors='coerce')
                    all_metric['pass_rate'] = all_metric[succ_col] / all_metric[att_col]
                    all_metric = all_metric[all_metric[att_col] > 0]
                    fleet_group = all_metric.groupby(fleet_col)['pass_rate'].mean().sort_values()
                    overall_worst_fleet = fleet_group.index[0] if not fleet_group.empty else None
                    overall_worst_tail = None
                    if overall_worst_fleet is not None:
                        fleet_df = all_metric[all_metric[fleet_col] == overall_worst_fleet]
                        tail_group = fleet_df.groupby(tail_col)['pass_rate'].mean().sort_values()
                        overall_worst_tail = tail_group.index[0] if not tail_group.empty else None
                        overall_worst_route = None
                        if overall_worst_tail is not None:
                            tail_df = fleet_df[fleet_df[tail_col] == overall_worst_tail]
                            tail_df = tail_df.copy()
                            tail_df.loc[:, 'route'] = tail_df[origin_col].astype(str) + '-' + tail_df[dest_col].astype(str)
                            route_group = tail_df.groupby('route')['pass_rate'].mean().sort_values()
                            overall_worst_route = route_group.index[0] if not route_group.empty else None
                        else:
                            overall_worst_route = None
                    else:
                        overall_worst_tail = None
                        overall_worst_route = None
                    by_flight_analysis["Overall"] = {
                        'worst_fleet': overall_worst_fleet,
                        'worst_tail': overall_worst_tail,
                        'worst_route': overall_worst_route,
                        'fleet_rankings_by_sla': fleet_rankings_by_sla,
                        'fleet_average_pass_rate_ranking': fleet_average_pass_rate_ranking
                    }
            except Exception:
                pass
            # Store results by month
            if report_month:
                # Generate a unique download token for this file/month
                token = str(uuid.uuid4())
                results[report_month] = {
                    "remedy_totals": remedy_totals,
                    "by_flight_analysis": by_flight_analysis,
                    "report_month": report_month,
                    "filename": file.filename,
                    "download_token": token
                }
                months.append(report_month)
                # Store processed DataFrame as downloadable file (overwrite original upload)
                processed_excel_io = io.BytesIO()
                try:
                    # Remove 'Original Remedy%' columns before saving
                    cols_to_drop = [col for col in df.columns if col.startswith('Original Remedy%')]
                    df_to_save = df.drop(columns=cols_to_drop) if cols_to_drop else df
                    df_to_save.to_excel(processed_excel_io, index=False, sheet_name="Processed_SLA")
                    processed_excel_io.seek(0)
                    processed_bytes = processed_excel_io.read()
                    # Always use .xlsx extension for processed file
                    orig_name = file.filename.rsplit('.', 1)[0]
                    processed_filename = f"processed_{orig_name}.xlsx"
                except Exception as e:
                    processed_bytes = contents  # fallback to original
                    processed_filename = file.filename
                _file_store[token] = {
                    "bytes": processed_bytes,
                    "filename": processed_filename
                }
        except Exception as e:
            print(f"[ERROR] Could not process file {getattr(file, 'filename', str(file))}: {e}")
    # Sort results by month (chronologically)
    def month_sort_key(m):
        try:
            return datetime.strptime(m, "%B %Y")
        except Exception:
            return m
    sorted_months = sorted(months, key=month_sort_key)
    sorted_results = {m: results[m] for m in sorted_months}
    response_json = {
        "per_month": sorted_results,
        "months": sorted_months
    }
    # ...no debug output...
    return JSONResponse(response_json)

# Download endpoint for processed file
from fastapi import Query
@app.get("/download")
def download_processed_file(token: str = Query(...)):
    global _file_store
    if '_file_store' not in globals():
        raise HTTPException(status_code=404, detail="File not found")
    if token not in _file_store:
        raise HTTPException(status_code=404, detail="File not found")
    file_entry = _file_store[token]
    headers = {
        'Content-Disposition': f'attachment; filename="{file_entry["filename"]}"'
    }
    return StreamingResponse(
        io.BytesIO(file_entry['bytes']),
        media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        headers=headers
    )
