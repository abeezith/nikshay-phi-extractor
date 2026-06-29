import argparse
import csv
import html
import json
import re
import sys
import time
import traceback
from pathlib import Path

import pandas as pd
import requests


BASE_URL = "https://reports.ni-kshay.mohfw.gov.in"
DEFAULT_ALIASES = {
    ("andhra pradesh", "alluri sita ramaraju"): "alluri sitharama raju",
    ("andhra pradesh", "parvathipuram"): "parvathipuram manyam",
    ("madhya pradesh", "khargone west nimar"): "khargone",
    ("gujarat", "the dangs"): "dangs",
}


def parse_args():
    parser = argparse.ArgumentParser(
        description=(
            "Extract Ni-kshay PHI directory rows for a district list from Excel, "
            "optionally reusing rows from an existing extract."
        )
    )
    parser.add_argument(
        "--district-list",
        required=True,
        help="Path to the Excel file containing State and Name of District columns.",
    )
    parser.add_argument(
        "--output-xlsx",
        required=True,
        help="Path to the output Excel workbook.",
    )
    parser.add_argument(
        "--existing-csv",
        help=(
            "Optional path to a previously extracted PHI CSV. If provided, matching "
            "districts are reused instead of fetched again."
        ),
    )
    parser.add_argument(
        "--summary-json",
        help="Optional path for the JSON summary file.",
    )
    parser.add_argument(
        "--output-csv",
        help="Optional path for the flat CSV export of the final PHI rows.",
    )
    return parser.parse_args()


def normalize(value):
    value = (value or "").strip().lower()
    value = value.replace("&", "and")
    value = re.sub(r"^district\s+", "", value)
    value = value.replace("sita", "sitha")
    value = value.replace("sitharama", "sitha rama")
    value = value.replace("ramaraju", "rama raju")
    value = re.sub(r"\((.*?)\)", r" \1 ", value)
    value = re.sub(r"[^a-z0-9]+", " ", value)
    value = re.sub(r"\bthe\b", " ", value)
    value = re.sub(r"\s+", " ", value).strip()
    return value


def create_session():
    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": "Mozilla/5.0",
            "Referer": BASE_URL + "/Reports/PhiDirectory",
        }
    )
    return session


def post(session, path, data):
    last_error = None
    for attempt in range(1, 6):
        try:
            response = session.post(
                BASE_URL + path,
                data=data,
                timeout=60,
            )
            response.raise_for_status()
            return response.text
        except requests.RequestException as error:
            last_error = error
            wait_seconds = min(30, attempt * 5)
            print(
                f"RETRY {attempt}/5 path={path} wait={wait_seconds}s error={error}",
                flush=True,
            )
            time.sleep(wait_seconds)
    raise last_error


def get_children(session, parent_id):
    return json.loads(post(session, "/Shared/GetHierarchyListDDL", {"value": str(parent_id)}))


def clean_text(value):
    value = re.sub(r"<[^>]+>", " ", value)
    value = html.unescape(value).replace("\xa0", " ")
    return re.sub(r"\s+", " ", value).strip()


def parse_phi_rows(fragment):
    rows = []
    state = district = tb_unit = None
    body_match = re.search(r"<tbody[^>]*>(.*)</tbody>", fragment, re.I | re.S)
    body = body_match.group(1) if body_match else fragment
    for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", body, re.I | re.S):
        header_match = re.search(
            r"<td[^>]*colspan=[\"']?\d+[\"']?[^>]*>\s*<b>(.*?)</b>\s*</td>",
            tr,
            re.I | re.S,
        )
        if header_match:
            text = clean_text(header_match.group(1))
            if text.startswith("State :"):
                state = text.split(":", 1)[1].strip()
            elif text.startswith("District :"):
                district = text.split(":", 1)[1].strip()
            elif text.startswith("TB Unit :"):
                tb_unit = text.split(":", 1)[1].strip()
            continue

        cols = re.findall(r"<td[^>]*>(.*?)</td>", tr, re.I | re.S)
        if len(cols) < 4:
            continue

        code = clean_text(cols[0])
        name = clean_text(cols[1])
        microscopy = "Y" if re.search(r"fa-check|>\s*Y\s*<", cols[2], re.I) else ""
        cbnaat = "Y" if re.search(r"fa-check|>\s*Y\s*<", cols[3], re.I) else ""
        if code or name:
            rows.append(
                {
                    "state": state or "",
                    "district": district or "",
                    "tb_unit": tb_unit or "",
                    "phi_code": code,
                    "phi_name": name,
                    "microscopy": microscopy,
                    "cbnaat": cbnaat,
                }
            )
    return rows


def load_requested_pairs(district_list_path):
    df = pd.read_excel(district_list_path)
    current_state = None
    requested = []
    for _, row in df.iterrows():
        state = "" if pd.isna(row["State"]) else str(row["State"]).strip()
        district = "" if pd.isna(row["Name of District"]) else str(row["Name of District"]).strip()
        if state:
            current_state = state
        if district:
            district = re.sub(r"^\d+\.\s*", "", district).strip()
            requested.append(
                {
                    "requested_state": current_state,
                    "requested_district": district,
                    "requested_state_norm": normalize(current_state),
                    "requested_district_norm": normalize(district),
                }
            )
    return requested


def load_existing_rows(existing_csv_path):
    index = {}
    if not existing_csv_path:
        return index

    with Path(existing_csv_path).open(newline="", encoding="utf-8-sig") as handle:
        for row in csv.DictReader(handle):
            key = (normalize(row["state"]), normalize(row["district"]))
            index.setdefault(key, []).append(row)
    return index


def build_state_index(session):
    state_items = get_children(session, 1)
    return {normalize(item["HierarchyName"]): item for item in state_items}


def match_district(requested_state_norm, requested_district_norm, state_districts):
    alias_norm = DEFAULT_ALIASES.get((requested_state_norm, requested_district_norm))

    for district in state_districts:
        district_norm = normalize(district["HierarchyName"])
        if district_norm == requested_district_norm:
            return district
        if alias_norm and district_norm == alias_norm:
            return district

    contains_matches = []
    for district in state_districts:
        district_norm = normalize(district["HierarchyName"])
        if requested_district_norm in district_norm or district_norm in requested_district_norm:
            contains_matches.append(district)

    if len(contains_matches) == 1:
        return contains_matches[0]

    raise ValueError(
        f"Could not match district '{requested_district_norm}' in state '{requested_state_norm}'."
    )


def fetch_district_rows(session, state_id, district):
    all_rows = []
    tb_units = get_children(session, district["Id"])
    for tb_unit in tb_units:
        fragment = post(
            session,
            "/Reports/PhiDirectory",
            {
                "State": str(state_id),
                "District": str(district["Id"]),
                "Tu": str(tb_unit["Id"]),
            },
        )
        all_rows.extend(parse_phi_rows(fragment))
    return all_rows, len(tb_units)


def build_outputs(requested_pairs, existing_index, session):
    state_index = build_state_index(session)
    state_district_cache = {}

    output_rows = []
    summary_rows = []

    for item in requested_pairs:
        requested_state = item["requested_state"]
        requested_district = item["requested_district"]
        state_norm = item["requested_state_norm"]
        district_norm = item["requested_district_norm"]

        existing_rows = existing_index.get((state_norm, district_norm))
        if not existing_rows:
            alias = DEFAULT_ALIASES.get((state_norm, district_norm))
            if alias:
                existing_rows = existing_index.get((state_norm, alias))

        if existing_rows:
            for row in existing_rows:
                output_rows.append(
                    {
                        "requested_state": requested_state,
                        "requested_district": requested_district,
                        "matched_state": row["state"],
                        "matched_district": row["district"],
                        "tb_unit": row["tb_unit"],
                        "phi_code": row["phi_code"],
                        "phi_name": row["phi_name"],
                        "microscopy": row["microscopy"],
                        "cbnaat": row["cbnaat"],
                        "source_status": "reused_existing_extract",
                    }
                )
            summary_rows.append(
                {
                    "requested_state": requested_state,
                    "requested_district": requested_district,
                    "matched_district": existing_rows[0]["district"],
                    "source_status": "reused_existing_extract",
                    "phi_rows": len(existing_rows),
                    "tb_units": "",
                }
            )
            print(
                f"REUSED {requested_state} | {requested_district} -> "
                f"{existing_rows[0]['district']} rows={len(existing_rows)}",
                flush=True,
            )
            continue

        state_item = state_index.get(state_norm)
        if not state_item:
            raise ValueError(f"State not found on site: {requested_state}")

        if state_norm not in state_district_cache:
            state_district_cache[state_norm] = get_children(session, state_item["Id"])

        district = match_district(state_norm, district_norm, state_district_cache[state_norm])
        fetched_rows, tb_unit_count = fetch_district_rows(session, state_item["Id"], district)

        for row in fetched_rows:
            output_rows.append(
                {
                    "requested_state": requested_state,
                    "requested_district": requested_district,
                    "matched_state": row["state"],
                    "matched_district": row["district"],
                    "tb_unit": row["tb_unit"],
                    "phi_code": row["phi_code"],
                    "phi_name": row["phi_name"],
                    "microscopy": row["microscopy"],
                    "cbnaat": row["cbnaat"],
                    "source_status": "fresh_extract",
                }
            )

        matched_district = fetched_rows[0]["district"] if fetched_rows else district["HierarchyName"]
        summary_rows.append(
            {
                "requested_state": requested_state,
                "requested_district": requested_district,
                "matched_district": matched_district,
                "source_status": "fresh_extract",
                "phi_rows": len(fetched_rows),
                "tb_units": tb_unit_count,
            }
        )
        print(
            f"FETCHED {requested_state} | {requested_district} -> {matched_district} "
            f"tbus={tb_unit_count} rows={len(fetched_rows)}",
            flush=True,
        )

    output_rows.sort(
        key=lambda row: (
            row["requested_state"].lower(),
            row["requested_district"].lower(),
            row["matched_district"].lower(),
            row["tb_unit"].lower(),
            row["phi_code"],
            row["phi_name"].lower(),
        )
    )
    return output_rows, summary_rows


def write_outputs(output_rows, summary_rows, output_xlsx, output_csv=None, summary_json=None):
    output_xlsx = Path(output_xlsx)
    output_xlsx.parent.mkdir(parents=True, exist_ok=True)

    data_df = pd.DataFrame(output_rows)
    summary_df = pd.DataFrame(summary_rows)

    with pd.ExcelWriter(output_xlsx, engine="openpyxl") as writer:
        data_df.to_excel(writer, index=False, sheet_name="PHI_Directory")
        summary_meta = pd.DataFrame(
            [
                ["requested_districts", len(summary_rows)],
                ["output_phi_rows", len(output_rows)],
            ],
            columns=["metric", "value"],
        )
        summary_meta.to_excel(writer, index=False, sheet_name="Crosscheck", startrow=0)
        summary_df.to_excel(writer, index=False, sheet_name="Crosscheck", startrow=4)

    if output_csv:
        Path(output_csv).parent.mkdir(parents=True, exist_ok=True)
        data_df.to_csv(output_csv, index=False, encoding="utf-8-sig")

    if summary_json:
        Path(summary_json).parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "requested_district_count": len(summary_rows),
            "output_row_count": len(output_rows),
            "summary_rows": summary_rows,
        }
        Path(summary_json).write_text(json.dumps(payload, indent=2), encoding="utf-8")


def main():
    args = parse_args()
    session = create_session()
    requested_pairs = load_requested_pairs(args.district_list)
    existing_index = load_existing_rows(args.existing_csv)
    output_rows, summary_rows = build_outputs(requested_pairs, existing_index, session)
    write_outputs(
        output_rows,
        summary_rows,
        args.output_xlsx,
        output_csv=args.output_csv,
        summary_json=args.summary_json,
    )
    print(f"WROTE_XLSX {args.output_xlsx}", flush=True)
    print(f"TOTAL_ROWS {len(output_rows)}", flush=True)


if __name__ == "__main__":
    try:
        main()
    except Exception:
        traceback.print_exc()
        sys.exit(1)
