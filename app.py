import calendar
import csv
import datetime
import io
import json
import os
from flask import Flask, jsonify, render_template, request, send_file

try:
    import openpyxl

    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

app = Flask(__name__)
DATA_FILE = "data.json"

DEFAULT_CLIENT = "Panasonic Life Solutions India Private Limited"
DEFAULT_LOCATION = "Faridabad"
DEFAULT_PERSON = "Pradeep Sharma"

# Default KPI Master Data (From your Dashboard Image)
DEFAULT_KPIS = [
    {
        "id": 1,
        "client": DEFAULT_CLIENT,
        "wh_location": DEFAULT_LOCATION,
        "person_responsible": DEFAULT_PERSON,
        "s_no": "1",
        "sla": "Unloading Performance",
        "kpi_parameter": (
            "Vehicle received before 4 PM to be unloaded on same biz day"
        ),
        "measurement": "Percentage of vehicle unloaded as per TAT",
        "formula": (
            "Total no of vehicle unloaded as per cutoff / Total no of vehicles"
            " received"
        ),
        "type_of_sla": "P2",
        "frequency": "Daily",
        "weightage": "10%",
        "target_pct": 97.0,
        "category": "Number of Truck",
        "category_color": "#f59e0b",
    },
    {
        "id": 2,
        "client": DEFAULT_CLIENT,
        "wh_location": DEFAULT_LOCATION,
        "person_responsible": DEFAULT_PERSON,
        "s_no": "3",
        "sla": "GRN Performance",
        "kpi_parameter": (
            "GRN on same biz day for vehicle received before 2 PM"
        ),
        "measurement": "Percentage of GRN made as per TAT",
        "formula": (
            "No of invoices GRN done for the day as per cutoff / Total no of"
            " invoices received"
        ),
        "type_of_sla": "P2",
        "frequency": "Daily",
        "weightage": "10%",
        "target_pct": 97.0,
        "category": "Number of GRN",
        "category_color": "#f59e0b",
    },
    {
        "id": 3,
        "client": DEFAULT_CLIENT,
        "wh_location": DEFAULT_LOCATION,
        "person_responsible": DEFAULT_PERSON,
        "s_no": "5",
        "sla": "Order Execution Performance",
        "kpi_parameter": (
            "In-City-Pickslip raised till 2:00 PM to be processed & delivered"
            " same day (Faridabad Local)"
        ),
        "measurement": "Percentage of orders executed as per defined cut-off",
        "formula": (
            "No of Orders executed as per defined cut-off / No of orders"
            " planned"
        ),
        "type_of_sla": "P2",
        "frequency": "Daily",
        "weightage": "10%",
        "target_pct": 97.0,
        "category": "Outbound - Dispatched",
        "category_color": "#f59e0b",
    },
    {
        "id": 4,
        "client": DEFAULT_CLIENT,
        "wh_location": DEFAULT_LOCATION,
        "person_responsible": DEFAULT_PERSON,
        "s_no": "6",
        "sla": "Order Execution Performance",
        "kpi_parameter": (
            "In-City- Pickslip received after cut-off should be processed by"
            " EOD and delivery before 2:00 PM next day"
        ),
        "measurement": "Pick Slip Upto 7:00 Pm",
        "formula": (
            "No of Pickslip processed for the day as per cutoff / Total no of"
            " pickslip received"
        ),
        "type_of_sla": "P2",
        "frequency": "Daily",
        "weightage": "10%",
        "target_pct": 97.0,
        "category": "Outbound - Dispatched",
        "category_color": "#f59e0b",
    },
    {
        "id": 5,
        "client": DEFAULT_CLIENT,
        "wh_location": DEFAULT_LOCATION,
        "person_responsible": DEFAULT_PERSON,
        "s_no": "7",
        "sla": "Order Execution Performance",
        "kpi_parameter": (
            "Upcountry- Pick Slip raised till 5:00 PM to processed by same day"
            " Dispatch"
        ),
        "measurement": "Order execution performance % (in-city)",
        "formula": (
            "No of orders executed within defined cut-off / total no of"
            " invoices raised"
        ),
        "type_of_sla": "P2",
        "frequency": "Daily",
        "weightage": "10%",
        "target_pct": 97.0,
        "category": "Outbound - Dispatched",
        "category_color": "#f59e0b",
    },
    {
        "id": 6,
        "client": DEFAULT_CLIENT,
        "wh_location": DEFAULT_LOCATION,
        "person_responsible": DEFAULT_PERSON,
        "s_no": "8",
        "sla": "Order Execution Performance",
        "kpi_parameter": (
            "Upcountry- Pickslip received after cut-off should be processed"
            " (Invoicing) by EOD and Dispatch next day"
        ),
        "measurement": "Pick Slip Upto 7:00 Pm",
        "formula": (
            "No of orders executed within defined cut-off / total no of"
            " invoices raised"
        ),
        "type_of_sla": "P2",
        "frequency": "Daily",
        "weightage": "10%",
        "target_pct": 97.0,
        "category": "Outbound - Dispatched",
        "category_color": "#f59e0b",
    },
    {
        "id": 7,
        "client": DEFAULT_CLIENT,
        "wh_location": DEFAULT_LOCATION,
        "person_responsible": DEFAULT_PERSON,
        "s_no": "9",
        "sla": "Order Execution Performance",
        "kpi_parameter": (
            "Upcountry-Invoices received after cut-off should be processed next"
            " day Dispatch (After 7.00 PM)"
        ),
        "measurement": "Order execution performance % (Upcountry)",
        "formula": (
            "No of orders executed within defined cut-off / total no of"
            " invoices raised"
        ),
        "type_of_sla": "P2",
        "frequency": "Daily",
        "weightage": "10%",
        "target_pct": 97.0,
        "category": "Outbound - Dispatched",
        "category_color": "#f59e0b",
    },
    {
        "id": 8,
        "client": DEFAULT_CLIENT,
        "wh_location": DEFAULT_LOCATION,
        "person_responsible": DEFAULT_PERSON,
        "s_no": "10",
        "sla": "Order Execution Performance",
        "kpi_parameter": (
            "TMS : Dispatch 100% Dispatch by TMS, to be Update on Real time at"
            " the time of Dispatch Same Day"
        ),
        "measurement": "Daily Realtime Updates",
        "formula": (
            "Total no of invoices updated in TMS / Total no of Invoices planned"
            " to update in TMS"
        ),
        "type_of_sla": "P2",
        "frequency": "Daily",
        "weightage": "10%",
        "target_pct": 97.0,
        "category": "Outbound - Dispatched",
        "category_color": "#f59e0b",
    },
    {
        "id": 9,
        "client": DEFAULT_CLIENT,
        "wh_location": DEFAULT_LOCATION,
        "person_responsible": DEFAULT_PERSON,
        "s_no": "11",
        "sla": "Order Execution Performance",
        "kpi_parameter": (
            "STN: Pick Slip to be Execute N+2 Days 100% Dispatch from Warehouse"
        ),
        "measurement": "Order execution performance % (Upcountry)",
        "formula": (
            "No of orders executed within defined cut-off for despatches /"
            " total no of STN invoices"
        ),
        "type_of_sla": "P2",
        "frequency": "Daily",
        "weightage": "10%",
        "target_pct": 97.0,
        "category": "Outbound - Dispatched",
        "category_color": "#f59e0b",
    },
    {
        "id": 10,
        "client": DEFAULT_CLIENT,
        "wh_location": DEFAULT_LOCATION,
        "person_responsible": DEFAULT_PERSON,
        "s_no": "22",
        "sla": "INVENTORY - Daily SKU Audit PLAN adherence",
        "kpi_parameter": "Daily Cycle Count of ABC class wise sku wise",
        "measurement": "Adherence %",
        "formula": (
            "(No of actual counted SKU / No of planned SKU for counting) X 100"
        ),
        "type_of_sla": "P3",
        "frequency": "Daily",
        "weightage": "15%",
        "target_pct": 100.0,
        "category": "Cycle Count - Number of SKU",
        "category_color": "#1d4ed8",
    },
    {
        "id": 11,
        "client": DEFAULT_CLIENT,
        "wh_location": DEFAULT_LOCATION,
        "person_responsible": DEFAULT_PERSON,
        "s_no": "23",
        "sla": "INVENTORY - Daily SKU qty audit accuracy",
        "kpi_parameter": "Daily Cycle Count of ABC class wise and qty wise",
        "measurement": "Accuracy %",
        "formula": (
            "(Total count of physical Qty matched with system / Total Qty"
            " SKUWISE) X 100"
        ),
        "type_of_sla": "P3",
        "frequency": "Daily",
        "weightage": "15%",
        "target_pct": 100.0,
        "category": "Cycle Count - Accuracy",
        "category_color": "#9333ea",
    },
]


def load_store():
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            store = json.load(f)
    else:
        store = {
            "clients": [DEFAULT_CLIENT],
            "locations": [DEFAULT_LOCATION],
            "persons": [DEFAULT_PERSON],
            "kpis": DEFAULT_KPIS,
            "entries": {},
        }

    store.setdefault("clients", [DEFAULT_CLIENT])
    store.setdefault("locations", [DEFAULT_LOCATION])
    store.setdefault("persons", [DEFAULT_PERSON])
    store.setdefault("kpis", DEFAULT_KPIS)
    store.setdefault("entries", {})

    for k in store["kpis"]:
        k.setdefault("client", DEFAULT_CLIENT)
        k.setdefault("wh_location", DEFAULT_LOCATION)
        k.setdefault("person_responsible", DEFAULT_PERSON)
        if k["client"] not in store["clients"]:
            store["clients"].append(k["client"])
        if k["wh_location"] not in store["locations"]:
            store["locations"].append(k["wh_location"])
        if k["person_responsible"] not in store["persons"]:
            store["persons"].append(k["person_responsible"])

    return store


def save_store(store):
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(store, f, indent=4)


def get_scope_key(client, wh_location):
    return f"{client.strip()} || {wh_location.strip()}"


def register_scope_values(store, client, wh_location, person=None):
    c = (client or "").strip()
    l = (wh_location or "").strip()
    p = (person or "").strip()
    if c and c not in store["clients"]:
        store["clients"].append(c)
    if l and l not in store["locations"]:
        store["locations"].append(l)
    if p and p not in store["persons"]:
        store["persons"].append(p)


def parse_tabular_upload(file_storage):
    """Parse uploaded .xlsx or .csv file into (headers, rows_as_dicts)."""
    filename = (file_storage.filename or "").lower()
    content = file_storage.read()

    if filename.endswith(".xlsx"):
        if not HAS_OPENPYXL:
            raise ValueError(
                "openpyxl is not installed. Run: pip install openpyxl"
            )
        wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
        ws = wb.active
        raw_rows = list(ws.iter_rows(values_only=True))
        if not raw_rows:
            return [], []
        headers = [str(h).strip() if h is not None else "" for h in raw_rows[0]]
        records = []
        for r in raw_rows[1:]:
            if all(v is None or str(v).strip() == "" for v in r):
                continue
            row_dict = {}
            for idx, h in enumerate(headers):
                if h:
                    val = r[idx] if idx < len(r) else ""
                    row_dict[h.lower()] = (
                        "" if val is None else str(val).strip()
                    )
            records.append(row_dict)
        return headers, records

    # Default CSV
    text = content.decode("utf-8-sig", errors="replace")
    reader = csv.DictReader(io.StringIO(text))
    records = []
    for row in reader:
        if not row or all(
            (v is None or str(v).strip() == "") for v in row.values()
        ):
            continue
        clean_row = {
            (k or "").strip().lower(): (v or "").strip()
            for k, v in row.items()
        }
        records.append(clean_row)
    return reader.fieldnames or [], records


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/dashboard", methods=["GET"])
def get_dashboard():
    month_year = request.args.get("month", "2026-10")
    client_filter = request.args.get("client", "ALL").strip()
    location_filter = request.args.get("location", "ALL").strip()

    year, month = map(int, month_year.split("-"))
    num_days = calendar.monthrange(year, month)[1]

    store = load_store()
    month_entries = store["entries"].get(month_year, {})

    filtered_kpis = []
    for k in store["kpis"]:
        k_client = k.get("client", DEFAULT_CLIENT)
        k_loc = k.get("wh_location", DEFAULT_LOCATION)

        if client_filter != "ALL" and k_client != client_filter:
            continue
        if location_filter != "ALL" and k_loc != location_filter:
            continue

        kpi_id_str = str(k["id"])
        scope_key = get_scope_key(k_client, k_loc)

        scope_block = month_entries.get(scope_key, {})
        kpi_days = scope_block.get(kpi_id_str)
        if kpi_days is None and isinstance(month_entries.get(kpi_id_str), dict):
            kpi_days = month_entries.get(kpi_id_str, {})
        if not isinstance(kpi_days, dict):
            kpi_days = {}

        days_data = {}
        mtd_plan = 0.0
        mtd_actual = 0.0

        for d in range(1, num_days + 1):
            day_str = str(d).zfill(2)
            cell = kpi_days.get(day_str, {"plan": "0", "actual": "0"})
            days_data[day_str] = cell

            try:
                mtd_plan += float(cell.get("plan", 0))
            except ValueError:
                pass

            try:
                mtd_actual += float(cell.get("actual", 0))
            except ValueError:
                pass

        achieved_pct = (
            round((mtd_actual / mtd_plan) * 100, 1) if mtd_plan > 0 else 0.0
        )

        kpi_item = dict(k)
        kpi_item["mtd_plan"] = (
            int(mtd_plan) if mtd_plan.is_integer() else round(mtd_plan, 2)
        )
        kpi_item["mtd_actual"] = (
            int(mtd_actual) if mtd_actual.is_integer() else round(mtd_actual, 2)
        )
        kpi_item["achieved_pct"] = achieved_pct
        kpi_item["days"] = days_data
        filtered_kpis.append(kpi_item)

    active_person = (
        filtered_kpis[0]["person_responsible"]
        if filtered_kpis
        else (store["persons"][0] if store["persons"] else DEFAULT_PERSON)
    )

    return jsonify({
        "month_year": month_year,
        "num_days": num_days,
        "clients": store["clients"],
        "locations": store["locations"],
        "persons": store["persons"],
        "person_responsible": active_person,
        "kpis": filtered_kpis,
    })


@app.route("/api/update_cell", methods=["POST"])
def update_cell():
    data = request.json
    kpi_id_str = str(data["kpi_id"])
    month_year = data["month_year"]
    day_str = str(int(data["day"])).zfill(2)
    field = data["field"]  # 'plan' or 'actual'
    value = str(data["value"]).strip() or "0"

    store = load_store()

    kpi_obj = next(
        (k for k in store["kpis"] if str(k["id"]) == kpi_id_str), None
    )
    client = (
        data.get("client")
        or (kpi_obj.get("client") if kpi_obj else DEFAULT_CLIENT)
        or DEFAULT_CLIENT
    )
    wh_location = (
        data.get("wh_location")
        or (kpi_obj.get("wh_location") if kpi_obj else DEFAULT_LOCATION)
        or DEFAULT_LOCATION
    )
    scope_key = get_scope_key(client, wh_location)

    if month_year not in store["entries"]:
        store["entries"][month_year] = {}
    if scope_key not in store["entries"][month_year]:
        store["entries"][month_year][scope_key] = {}
    if kpi_id_str not in store["entries"][month_year][scope_key]:
        store["entries"][month_year][scope_key][kpi_id_str] = {}
    if day_str not in store["entries"][month_year][scope_key][kpi_id_str]:
        store["entries"][month_year][scope_key][kpi_id_str][day_str] = {
            "plan": "0",
            "actual": "0",
        }

    store["entries"][month_year][scope_key][kpi_id_str][day_str][field] = value
    save_store(store)

    return jsonify({"status": "success"})


@app.route("/api/add_kpi", methods=["POST"])
def add_kpi():
    data = request.json
    store = load_store()

    client_name = (data.get("client") or DEFAULT_CLIENT).strip()
    wh_location = (data.get("wh_location") or DEFAULT_LOCATION).strip()
    person_resp = (data.get("person_responsible") or DEFAULT_PERSON).strip()

    register_scope_values(store, client_name, wh_location, person_resp)

    new_id = max([k["id"] for k in store["kpis"]], default=0) + 1
    new_kpi = {
        "id": new_id,
        "client": client_name,
        "wh_location": wh_location,
        "person_responsible": person_resp,
        "s_no": data.get("s_no", str(new_id)),
        "sla": data.get("sla", ""),
        "kpi_parameter": data.get("kpi_parameter", ""),
        "measurement": data.get("measurement", ""),
        "formula": data.get("formula", ""),
        "type_of_sla": data.get("type_of_sla", "P2"),
        "frequency": data.get("frequency", "Daily"),
        "weightage": data.get("weightage", "10%"),
        "target_pct": float(data.get("target_pct", 97)),
        "category": data.get("category", "Outbound - Dispatched"),
        "category_color": data.get("category_color", "#f59e0b"),
    }

    store["kpis"].append(new_kpi)
    save_store(store)

    return jsonify({"status": "success", "kpi": new_kpi})


# Fixed Template Download for Bulk Master (Clients, Locations, KPIs) & Daily Status
@app.route("/api/download_template/<template_type>", methods=["GET"])
def download_template(template_type):
    if template_type == "master":
        headers = [
            "client",
            "wh_location",
            "person_responsible",
            "s_no",
            "sla",
            "kpi_parameter",
            "measurement",
            "formula",
            "type_of_sla",
            "frequency",
            "weightage",
            "target_pct",
            "category",
            "category_color",
        ]
        sample_rows = [
            [
                "Panasonic Life Solutions India Private Limited",
                "Gurgaon",
                "Rajesh Kumar",
                "1",
                "Unloading Performance",
                "Vehicle received before 4 PM to be unloaded on same biz day",
                "Percentage of vehicle unloaded as per TAT",
                (
                    "Total no of vehicle unloaded as per cutoff / Total no of"
                    " vehicles received"
                ),
                "P2",
                "Daily",
                "10%",
                "97",
                "Number of Truck",
                "#f59e0b",
            ],
            [
                "Havells India Limited",
                "Faridabad",
                "Amit Verma",
                "2",
                "GRN Performance",
                "GRN on same biz day for vehicle received before 2 PM",
                "Percentage of GRN made as per TAT",
                (
                    "No of invoices GRN done for the day as per cutoff / Total"
                    " no of invoices received"
                ),
                "P2",
                "Daily",
                "10%",
                "98",
                "Number of GRN",
                "#f59e0b",
            ],
        ]
        filename_base = "TVS_SCS_Client_Location_KPI_Template"
    else:
        headers = [
            "client",
            "wh_location",
            "month_year",
            "day",
            "s_no",
            "kpi_parameter",
            "plan",
            "actual",
        ]
        sample_rows = [
            [
                "Panasonic Life Solutions India Private Limited",
                "Faridabad",
                "2026-10",
                "01",
                "1",
                (
                    "Vehicle received before 4 PM to be unloaded on same biz"
                    " day"
                ),
                "369",
                "192",
            ],
            [
                "Panasonic Life Solutions India Private Limited",
                "Faridabad",
                "2026-10",
                "01",
                "3",
                "GRN on same biz day for vehicle received before 2 PM",
                "329",
                "0",
            ],
        ]
        filename_base = "TVS_SCS_Daily_Status_Template"

    if HAS_OPENPYXL:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Template"
        ws.append(headers)
        for r in sample_rows:
            ws.append(r)
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return send_file(
            buf,
            as_attachment=True,
            download_name=f"{filename_base}.xlsx",
            mimetype=(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ),
        )

    out = io.StringIO()
    writer = csv.writer(out)
    writer.writerow(headers)
    writer.writerows(sample_rows)
    mem = io.BytesIO(out.getvalue().encode("utf-8"))
    return send_file(
        mem,
        as_attachment=True,
        download_name=f"{filename_base}.csv",
        mimetype="text/csv",
    )


# Bulk Upload 1: Create Clients, WH Locations & KPIs from Fixed Excel/CSV Format
@app.route("/api/upload_master", methods=["POST"])
def upload_master():
    if "file" not in request.files or not request.files["file"].filename:
        return jsonify({"status": "error", "message": "Please choose a file."}), 400

    try:
        _, records = parse_tabular_upload(request.files["file"])
    except Exception as exc:
        return jsonify({"status": "error", "message": str(exc)}), 400

    if not records:
        return jsonify({"status": "error", "message": "Uploaded file is empty."}), 400

    store = load_store()
    added_kpis = 0
    touched_clients = set()
    touched_locations = set()

    for rec in records:
        client = (rec.get("client") or "").strip()
        wh_location = (rec.get("wh_location") or "").strip()
        person = (rec.get("person_responsible") or DEFAULT_PERSON).strip()

        if not client and not wh_location:
            continue

        final_client = client or DEFAULT_CLIENT
        final_loc = wh_location or DEFAULT_LOCATION
        register_scope_values(store, final_client, final_loc, person)
        touched_clients.add(final_client)
        touched_locations.add(final_loc)

        kpi_param = (rec.get("kpi_parameter") or "").strip()
        sla_name = (rec.get("sla") or "").strip()
        if kpi_param or sla_name:
            try:
                target_val = float(rec.get("target_pct") or 97)
            except ValueError:
                target_val = 97.0

            new_id = max([k["id"] for k in store["kpis"]], default=0) + 1
            new_kpi = {
                "id": new_id,
                "client": final_client,
                "wh_location": final_loc,
                "person_responsible": person,
                "s_no": rec.get("s_no") or str(new_id),
                "sla": sla_name or "General SLA",
                "kpi_parameter": kpi_param or sla_name,
                "measurement": rec.get("measurement")
                or "Percentage as per TAT",
                "formula": rec.get("formula") or "Actual / Plan * 100",
                "type_of_sla": rec.get("type_of_sla") or "P2",
                "frequency": rec.get("frequency") or "Daily",
                "weightage": rec.get("weightage") or "10%",
                "target_pct": target_val,
                "category": rec.get("category") or "Outbound - Dispatched",
                "category_color": rec.get("category_color") or "#f59e0b",
            }
            store["kpis"].append(new_kpi)
            added_kpis += 1

    save_store(store)
    return jsonify({
        "status": "success",
        "added_kpis": added_kpis,
        "clients_count": len(touched_clients),
        "locations_count": len(touched_locations),
    })


# Bulk Upload 2: Upload Daily Status (Plan & Actual) Date-wise per Customer & Location
@app.route("/api/upload_daily_status", methods=["POST"])
def upload_daily_status():
    if "file" not in request.files or not request.files["file"].filename:
        return jsonify({"status": "error", "message": "Please choose a file."}), 400

    default_month = (
        request.form.get("month_year")
        or datetime.date.today().strftime("%Y-%m")
    ).strip()

    try:
        _, records = parse_tabular_upload(request.files["file"])
    except Exception as exc:
        return jsonify({"status": "error", "message": str(exc)}), 400

    if not records:
        return jsonify({"status": "error", "message": "Uploaded file is empty."}), 400

    store = load_store()
    updated_cells = 0

    for rec in records:
        client = (rec.get("client") or DEFAULT_CLIENT).strip()
        wh_location = (rec.get("wh_location") or DEFAULT_LOCATION).strip()
        month_year = (rec.get("month_year") or default_month).strip()
        day_raw = (rec.get("day") or "").strip()

        if not day_raw:
            continue
        try:
            day_int = int(float(day_raw))
        except ValueError:
            continue
        if day_int < 1 or day_int > 31:
            continue

        day_str = str(day_int).zfill(2)
        register_scope_values(store, client, wh_location)

        # Match KPI by id, s_no, or kpi_parameter within client & location
        kpi_id_rec = (rec.get("kpi_id") or "").strip()
        s_no_rec = (rec.get("s_no") or "").strip()
        param_rec = (rec.get("kpi_parameter") or "").strip().lower()

        matched_kpi = None
        for k in store["kpis"]:
            if (
                k.get("client") == client
                and k.get("wh_location") == wh_location
            ):
                if kpi_id_rec and str(k["id"]) == kpi_id_rec:
                    matched_kpi = k
                    break
                if s_no_rec and str(k.get("s_no", "")).strip() == s_no_rec:
                    matched_kpi = k
                    break
                if (
                    param_rec
                    and str(k.get("kpi_parameter", "")).strip().lower()
                    == param_rec
                ):
                    matched_kpi = k
                    break

        if not matched_kpi:
            for k in store["kpis"]:
                if (kpi_id_rec and str(k["id"]) == kpi_id_rec) or (
                    s_no_rec and str(k.get("s_no", "")).strip() == s_no_rec
                ):
                    matched_kpi = k
                    break

        if not matched_kpi:
            continue

        kpi_id_str = str(matched_kpi["id"])
        scope_key = get_scope_key(client, wh_location)

        store["entries"].setdefault(month_year, {})
        store["entries"][month_year].setdefault(scope_key, {})
        store["entries"][month_year][scope_key].setdefault(kpi_id_str, {})
        cell_obj = store["entries"][month_year][scope_key][kpi_id_str].setdefault(
            day_str, {"plan": "0", "actual": "0"}
        )

        if "plan" in rec and rec["plan"] != "":
            cell_obj["plan"] = str(rec["plan"]).strip()
            updated_cells += 1
        if "actual" in rec and rec["actual"] != "":
            cell_obj["actual"] = str(rec["actual"]).strip()
            updated_cells += 1

    save_store(store)
    return jsonify({"status": "success", "updated_cells": updated_cells})


if __name__ == "__main__":
    app.run(debug=True, port=5000)