import json
import os
import re
from datetime import datetime
from io import BytesIO
from typing import Literal
from urllib.parse import parse_qs, urlencode, urlparse

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from PIL import Image, ImageOps
import requests
import streamlit as st
from google import genai
from google.genai import types
from pydantic import BaseModel, Field

KEYS_FILE = "keys.json"
ACCURACY_LOG_FILE = "accuracy_log.json"
DEFAULT_FORM_VIEW_URL = (
    "https://docs.google.com/forms/d/1l2QtJYdslAa-c2q6lIKJK9zXWKsLYEU9XETcT7xD218/viewform"
)

ConditionChoice = Literal[
    "A+ (New / Sealed) – Brand new, unopened, no use",
    "A- (Open but Unused / Like New) – Open box, not used, no marks, complete",
    "B (Very Good) – Light use, fully working, minor marks",
    "C (Used / Fair) – Clearly used, visible wear, still working",
    "D (Faulty / Parts) – Not working, missing parts, or untested",
]

BATCH_EXCEL_HEADERS = [
    "Item #",
    "Google Form Link",
    "SS Number",
    "Product Name",
    "Condition Grade",
    "Item Description",
    "Form Status",
    "Accuracy Rating",
    "Feedback Issue",
    "Feedback Note",
    "Images Used",
    "Scanned At",
]

ISSUE_CATEGORIES = [
    "None",
    "Wrong brand / model",
    "Missed damage / wear",
    "Wrong condition grade",
    "Missing specs / accessories",
    "Too vague / wordy",
    "Other",
]


class ScannedProduct(BaseModel):
    product_name: str = Field(
        description="Clean, accurate product title (Brand + Model + Key Spec/Colour)"
    )
    condition_grade: ConditionChoice = Field(
        description="Exact Grade Rating matching the worst verified flaw across all photos"
    )
    item_description: str = Field(
        description=(
            "Ready-to-paste listing description covering item type, key features, "
            "included accessories, and any visible marks/defects"
        )
    )


def get_api_keys() -> dict:
    """Loads keys and optional form template URL from Streamlit Cloud Secrets or local keys.json."""
    keys = {}
    try:
        if "GEMINI_API_KEY" in st.secrets:
            keys["gemini"] = st.secrets["GEMINI_API_KEY"].strip()
            keys["serpapi"] = st.secrets.get("SERPAPI_API_KEY", "").strip()
            keys["imgbb"] = st.secrets.get("IMGBB_API_KEY", "").strip()
            keys["webhook_url"] = st.secrets.get("WEBHOOK_URL", "").strip()
            keys["webhook_secret"] = st.secrets.get("WEBHOOK_SECRET", "").strip()
            keys["prefill_template_url"] = st.secrets.get("PREFILL_TEMPLATE_URL", "").strip()
            return keys
    except Exception:
        pass

    if os.path.exists(KEYS_FILE):
        try:
            with open(KEYS_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def load_accuracy_store() -> dict:
    """Loads persistent all-time scan metrics, feedback history, custom rules, and form template."""
    if os.path.exists(ACCURACY_LOG_FILE):
        try:
            with open(ACCURACY_LOG_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    data.setdefault("records", [])
                    data.setdefault("custom_rules", "")
                    data.setdefault("prefill_template_url", "")
                    return data
        except Exception:
            pass
    return {"records": [], "custom_rules": "", "prefill_template_url": ""}


def save_accuracy_store(store: dict) -> None:
    try:
        with open(ACCURACY_LOG_FILE, "w", encoding="utf-8") as f:
            json.dump(store, f, indent=2)
    except Exception:
        pass


def get_active_prefill_template(keys: dict, store: dict) -> str:
    return (
        keys.get("prefill_template_url", "").strip()
        or store.get("prefill_template_url", "").strip()
    )


def parse_prefill_template(template_url: str) -> dict | None:
    """Extracts the base Google Form URL and entry IDs from a sample pre-filled link."""
    url = template_url.strip()
    if not url or "docs.google.com/forms" not in url:
        return None

    parsed = urlparse(url)
    base_url = f"{parsed.scheme}://{parsed.netloc}{parsed.path}"
    params = parse_qs(parsed.query)

    mapping: dict[str, str] = {"base_url": base_url}
    grade_markers = (
        "A+",
        "A-",
        "NEWSEALED",
        "OPENBUTUNUSED",
        "VERYGOOD",
        "USEDFAIR",
        "FAULTYPARTS",
    )

    for key, values in params.items():
        if not key.startswith("entry.") or not values:
            continue
        norm_val = re.sub(r"[^A-Z0-9+-]", "", values[0].upper())
        if "TESTSS" in norm_val:
            mapping["ss"] = key
        elif "TESTNAME" in norm_val:
            mapping["name"] = key
        elif "TESTDESC" in norm_val:
            mapping["desc"] = key
        elif any(marker in norm_val for marker in grade_markers):
            mapping["grade"] = key

    if len(mapping) <= 1:
        return None
    return mapping


def build_prefilled_form_url(item: dict, mapping: dict | None) -> str:
    """Builds a clickable Google Form URL pre-populated with the scanned item's fields."""
    if not mapping:
        return DEFAULT_FORM_VIEW_URL

    query_pairs = [("usp", "pp_url")]
    if mapping.get("ss"):
        query_pairs.append((mapping["ss"], item.get("SS Number", "")))
    if mapping.get("name"):
        query_pairs.append((mapping["name"], item.get("Product Name", "")))
    if mapping.get("grade"):
        query_pairs.append((mapping["grade"], item.get("Condition Grade", "")))
    if mapping.get("desc"):
        query_pairs.append((mapping["desc"], item.get("Item Description", "")))

    return f"{mapping['base_url']}?{urlencode(query_pairs)}"


def upsert_accuracy_record(record: dict) -> None:
    """Adds or updates a scan record in the persistent accuracy log."""
    store = load_accuracy_store()
    records = store["records"]
    for idx, existing in enumerate(records):
        if existing.get("scan_id") == record.get("scan_id"):
            records[idx] = record
            save_accuracy_store(store)
            return
    records.append(record)
    save_accuracy_store(store)


def build_continuous_improvement_context() -> str:
    """Builds prompt guidance from custom warehouse rules and recent flagged mistakes."""
    store = load_accuracy_store()
    sections = []

    custom_rules = store.get("custom_rules", "").strip()
    if custom_rules:
        sections.append(f"Permanent Warehouse Guidelines:\n{custom_rules}")

    flagged = [
        r
        for r in store.get("records", [])
        if r.get("Accuracy Rating") in ("Minor tweak", "Inaccurate")
        and (r.get("Feedback Issue") not in (None, "", "None") or r.get("Feedback Note"))
    ]
    recent_lessons = flagged[-10:]
    if recent_lessons:
        lines = []
        for r in recent_lessons:
            issue = r.get("Feedback Issue", "Issue")
            note = r.get("Feedback Note", "").strip()
            prod = r.get("Product Name", "Unknown item")
            lesson = f"- [{r.get('Accuracy Rating')} | {issue}] on '{prod}'"
            if note:
                lesson += f": {note}"
            lines.append(lesson)
        sections.append(
            "Recent Staff Accuracy Feedback (Avoid repeating these mistakes):\n"
            + "\n".join(lines)
        )

    if not sections:
        return ""
    return "\n\n" + "\n\n".join(sections)


def normalize_ss(raw_ss: str) -> str:
    cleaned = re.sub(r"\s+", "", raw_ss.strip().upper())
    if not cleaned:
        return ""
    return cleaned if cleaned.startswith("SS") else f"SS{cleaned}"


def prepare_jpeg_bytes(image_bytes: bytes, max_dim: int = 1600) -> bytes:
    """Converts and resizes Photo 1 to a clean JPEG for fast, reliable hosting."""
    try:
        with Image.open(BytesIO(image_bytes)) as img:
            img = ImageOps.exif_transpose(img)
            if img.mode != "RGB":
                img = img.convert("RGB")
            img.thumbnail((max_dim, max_dim))
            out = BytesIO()
            img.save(out, format="JPEG", quality=85, optimize=True)
            return out.getvalue()
    except Exception:
        return image_bytes


def upload_temp_for_lens(image_bytes: bytes, imgbb_key: str) -> str | None:
    """Uploads Photo 1 to imgbb, falling back to 1-hour Litterbox hosting if imgbb fails."""
    clean_bytes = prepare_jpeg_bytes(image_bytes)

    if imgbb_key:
        try:
            resp = requests.post(
                "https://api.imgbb.com/1/upload",
                params={"expiration": 600, "key": imgbb_key.strip()},
                files={"image": ("photo.jpg", clean_bytes, "image/jpeg")},
                timeout=20,
            )
            if resp.ok:
                data = resp.json()
                if data.get("data", {}).get("url"):
                    return data["data"]["url"]
        except Exception:
            pass

    try:
        resp2 = requests.post(
            "https://litterbox.catbox.moe/resources/internals/api.php",
            data={"reqtype": "fileupload", "time": "1h"},
            files={"fileToUpload": ("photo.jpg", clean_bytes, "image/jpeg")},
            timeout=20,
        )
        text_url = resp2.text.strip()
        if resp2.ok and text_url.startswith("https://"):
            return text_url
    except Exception:
        pass

    return None


def query_google_lens(public_image_url: str | None, serpapi_key: str) -> tuple[list[dict], bool]:
    """Queries Google Lens via SerpApi; returns (matches, success_flag) without crashing."""
    if not public_image_url or not serpapi_key:
        return [], False
    try:
        resp = requests.get(
            "https://serpapi.com/search",
            params={
                "engine": "google_lens",
                "url": public_image_url,
                "type": "visual_matches",
                "api_key": serpapi_key.strip(),
            },
            timeout=25,
        )
        if not resp.ok:
            return [], False
        matches = [
            {"title": m.get("title"), "source": m.get("source")}
            for m in resp.json().get("visual_matches", [])[:8]
        ]
        return matches, True
    except Exception:
        return [], False


def analyze_photos(
    ss_number: str, uploaded_files: list, keys: dict
) -> tuple[ScannedProduct, bool]:
    primary_bytes = uploaded_files[0].getvalue()
    temp_url = upload_temp_for_lens(primary_bytes, keys.get("imgbb", ""))
    lens_matches, lens_used = query_google_lens(temp_url, keys.get("serpapi", ""))
    improvement_notes = build_continuous_improvement_context()

    contents: list[str | types.Part] = []
    for idx, f in enumerate(uploaded_files, start=1):
        role = "Primary / Front" if idx == 1 else "Angle / Detail / Box"
        contents.append(f"Photo {idx} ({role}):")
        contents.append(types.Part.from_bytes(data=f.getvalue(), mime_type=f.type))

    lens_section = (
        f"Google Lens visual matches for Photo 1:\n{lens_matches}"
        if lens_used
        else "Google Lens matches unavailable for this item — identify the exact brand, model, and specs directly from the uploaded photos and labels."
    )

    contents.append(
        f"""
        You are identifying warehouse resale inventory for SKU {ss_number}.

        {lens_section}

        Instructions:
        - product_name: Combine any visual matches with brand, model number, or size visible in the photos to write an accurate, buyer-ready product name.
        - condition_grade: Inspect ALL photos for factory seals, open packaging, scratches, dents, or missing parts. Pick the exact grade matching the worst verified flaw.
        - item_description: Write a clear, concise description ready to paste into the listing form (key specs, colour/size, what is included, and any visible marks or 'Working condition unconfirmed' if electronic and untested).
        {improvement_notes}
        """
    )

    client = genai.Client(api_key=keys["gemini"])
    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=contents,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=ScannedProduct,
            temperature=0.1,
        ),
    )
    return ScannedProduct.model_validate_json(response.text), lens_used


def style_worksheet(ws, headers: list[str], rows_data: list[list], widths: dict) -> None:
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    zebra_fill = PatternFill(start_color="F5F8FC", end_color="F5F8FC", fill_type="solid")
    thin_side = Side(style="thin", color="D9D9D9")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.append(headers)
    ws.row_dimensions[1].height = 28
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border

    for idx, row_vals in enumerate(rows_data, start=1):
        row_num = idx + 1
        ws.append(row_vals)
        ws.row_dimensions[row_num].height = 42
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_num, column=col_idx)
            cell.border = cell_border
            if idx % 2 == 0:
                cell.fill = zebra_fill
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width

    ws.freeze_panes = "A2"
    if rows_data:
        last_col = openpyxl.utils.get_column_letter(len(headers))
        ws.auto_filter.ref = f"A1:{last_col}{len(rows_data) + 1}"


def build_batch_excel_bytes(history: list[dict], form_mapping: dict | None) -> bytes:
    """Creates a formatted Excel workbook with clickable Pre-Filled Google Form links."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bulk Form Queue"

    link_label = "Open Pre-Filled Form" if form_mapping else "Open Form (Setup Needed)"
    rows_data = [
        [
            idx,
            link_label,
            item["SS Number"],
            item["Product Name"],
            item["Condition Grade"],
            item["Item Description"],
            "Pending",
            item.get("Accuracy Rating", "Unrated"),
            item.get("Feedback Issue", "None"),
            item.get("Feedback Note", ""),
            item.get("Image Count", 1),
            item["Timestamp"],
        ]
        for idx, item in enumerate(history, start=1)
    ]

    widths = {
        "A": 9,   # Item #
        "B": 23,  # Google Form Link
        "C": 14,  # SS Number
        "D": 36,  # Product Name
        "E": 46,  # Condition Grade
        "F": 62,  # Item Description
        "G": 15,  # Form Status
        "H": 18,  # Accuracy Rating
        "I": 24,  # Feedback Issue
        "J": 34,  # Feedback Note
        "K": 13,  # Images Used
        "L": 20,  # Scanned At
    }
    style_worksheet(ws, BATCH_EXCEL_HEADERS, rows_data, widths)

    link_font = Font(color="0563C1", underline="single", bold=True)
    for idx, item in enumerate(history, start=1):
        row_num = idx + 1
        desc_lines = max(2, (len(item["Item Description"]) // 55) + 2)
        ws.row_dimensions[row_num].height = min(140, desc_lines * 16)

        link_cell = ws.cell(row=row_num, column=2)
        link_cell.hyperlink = build_prefilled_form_url(item, form_mapping)
        link_cell.font = link_font
        link_cell.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)

    if history:
        status_dropdown = DataValidation(
            type="list", formula1='"Pending,Done"', allow_blank=False
        )
        ws.add_data_validation(status_dropdown)
        status_dropdown.add(f"G2:G{len(history) + 1}")

    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def build_all_time_report_bytes(records: list[dict]) -> bytes:
    """Creates a 2-tab All-Time Accuracy & Continuous Improvement Excel report."""
    wb = openpyxl.Workbook()
    ws_summary = wb.active
    ws_summary.title = "Accuracy Summary"

    total_items = len(records)
    total_images = sum(int(r.get("Image Count", 1)) for r in records)
    ready_count = sum(1 for r in records if r.get("Accuracy Rating") == "Ready as-is")
    tweak_count = sum(1 for r in records if r.get("Accuracy Rating") == "Minor tweak")
    inacc_count = sum(1 for r in records if r.get("Accuracy Rating") == "Inaccurate")
    unrated_count = sum(
        1 for r in records if r.get("Accuracy Rating", "Unrated") == "Unrated"
    )
    rated_total = ready_count + tweak_count + inacc_count

    ready_pct = f"{(ready_count / rated_total * 100):.1f}%" if rated_total else "N/A"
    usable_pct = (
        f"{((ready_count + tweak_count) / rated_total * 100):.1f}%"
        if rated_total
        else "N/A"
    )

    summary_rows = [
        ["Total Items Scanned (All-Time)", total_items],
        ["Total Images Searched & Analyzed", total_images],
        ["Total Rated Items", rated_total],
        ["Unrated Items", unrated_count],
        ["Ready as-is (100% Accurate)", ready_count],
        ["Minor tweak Needed", tweak_count],
        ["Inaccurate", inacc_count],
        ["Exact Accuracy Rate (Ready as-is %)", ready_pct],
        ["Usable Rate (Ready as-is + Minor tweak %)", usable_pct],
    ]
    style_worksheet(
        ws_summary,
        ["Metric", "Value"],
        summary_rows,
        {"A": 42, "B": 20},
    )

    ws_log = wb.create_sheet(title="All Scans & Feedback")
    log_headers = [
        "Scanned At",
        "SS Number",
        "Images Used",
        "Product Name",
        "Condition Grade",
        "Accuracy Rating",
        "Feedback Issue",
        "Feedback Note",
        "Item Description",
    ]
    log_rows = [
        [
            r.get("Timestamp", ""),
            r.get("SS Number", ""),
            r.get("Image Count", 1),
            r.get("Product Name", ""),
            r.get("Condition Grade", ""),
            r.get("Accuracy Rating", "Unrated"),
            r.get("Feedback Issue", "None"),
            r.get("Feedback Note", ""),
            r.get("Item Description", ""),
        ]
        for r in records
    ]
    style_worksheet(
        ws_log,
        log_headers,
        log_rows,
        {
            "A": 20,
            "B": 14,
            "C": 13,
            "D": 36,
            "E": 44,
            "F": 18,
            "G": 24,
            "H": 34,
            "I": 60,
        },
    )

    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def update_item_feedback(
    scan_id: str, rating: str, issue: str = "None", note: str = ""
) -> None:
    """Updates rating and feedback in both current session and persistent accuracy store."""
    for item in st.session_state.get("scan_history", []):
        if item.get("scan_id") == scan_id:
            item["Accuracy Rating"] = rating
            item["Feedback Issue"] = issue
            item["Feedback Note"] = note.strip()
            upsert_accuracy_record(item)
            return

    store = load_accuracy_store()
    for rec in store["records"]:
        if rec.get("scan_id") == scan_id:
            rec["Accuracy Rating"] = rating
            rec["Feedback Issue"] = issue
            rec["Feedback Note"] = note.strip()
            save_accuracy_store(store)
            return


st.set_page_config(page_title="Product Photo Scanner", layout="centered")
st.title("Product Photo Scanner")

keys = get_api_keys()
store = load_accuracy_store()
active_template = get_active_prefill_template(keys, store)
form_mapping = parse_prefill_template(active_template)

if "scan_history" not in st.session_state:
    st.session_state["scan_history"] = []
if "scan_counter" not in st.session_state:
    st.session_state["scan_counter"] = 0

batch_count = len(st.session_state["scan_history"])
form_badge = "Pre-Fill Form Connected ✅" if form_mapping else "Pre-Fill Form Not Connected Yet"
st.caption(
    f"Current Bulk Batch: **{batch_count}** item(s) ready · **{form_badge}**"
)

counter = st.session_state["scan_counter"]
ss_input = st.text_input(
    f"1. Enter the SS Number (Item #{batch_count + 1})",
    placeholder="e.g. SS101",
    key=f"ss_input_{counter}",
)
photos = st.file_uploader(
    "2. Upload all photos for this item (put the main front photo first)",
    type=["jpg", "jpeg", "png", "webp"],
    accept_multiple_files=True,
    key=f"photos_{counter}",
)

if photos:
    st.caption("Uploaded Photos Preview (Photo 1 is sent to Google Lens)")
    cols = st.columns(3)
    for idx, photo in enumerate(photos):
        label = f"Photo {idx + 1} (Main)" if idx == 0 else f"Photo {idx + 1}"
        cols[idx % 3].image(photo, caption=label, width="stretch")

if st.button("Scan Photos", type="primary", width="stretch"):
    clean_ss = normalize_ss(ss_input)
    if not keys.get("gemini"):
        st.error("GEMINI_API_KEY is missing. Please add it in Streamlit Cloud Secrets.")
    elif not clean_ss:
        st.error("Please enter an SS number first.")
    elif not photos:
        st.error("Please upload at least one product photo.")
    else:
        with st.spinner(f"Scanning {clean_ss} with Google Lens & Gemini..."):
            try:
                scanned, lens_used = analyze_photos(clean_ss, photos, keys)
                existing_ss = [row["SS Number"] for row in st.session_state["scan_history"]]
                duplicate = clean_ss in existing_ss
                scan_id = f"{clean_ss}_{datetime.now().strftime('%Y%m%d%H%M%S%f')}"

                row_record = {
                    "scan_id": scan_id,
                    "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "SS Number": clean_ss,
                    "Product Name": scanned.product_name,
                    "Condition Grade": scanned.condition_grade,
                    "Item Description": scanned.item_description,
                    "Image Count": len(photos),
                    "Accuracy Rating": "Unrated",
                    "Feedback Issue": "None",
                    "Feedback Note": "",
                }
                st.session_state["scan_history"].append(row_record)
                upsert_accuracy_record(row_record)
                st.session_state["last_scan"] = (scan_id, clean_ss, scanned, duplicate, lens_used)
                st.session_state["scan_counter"] += 1

                if keys.get("webhook_url"):
                    requests.post(
                        keys["webhook_url"],
                        json={
                            "secret": keys.get("webhook_secret", ""),
                            "sku": clean_ss,
                            "item_name": scanned.product_name,
                            "condition": scanned.condition_grade,
                            "notes": scanned.item_description,
                        },
                        timeout=15,
                    )

                st.rerun()
            except Exception as exc:
                st.error(f"Scan failed: {exc}")

if "last_scan" in st.session_state:
    scan_id, clean_ss, scanned, duplicate, lens_used = st.session_state["last_scan"]
    if duplicate:
        st.warning(
            f"Saved {clean_ss}, but note that {clean_ss} was already scanned earlier in this batch. "
            "Use 'Undo Last Item' below if this was a duplicate."
        )
    else:
        st.success(f"Saved {clean_ss} to batch! Input boxes above are cleared and ready for the next item.")

    if not lens_used:
        st.caption(
            "Note: Google Lens lookup was skipped (image host busy or monthly limit reached) — identified directly from your photos with Gemini."
        )

    current_item = next(
        (x for x in st.session_state["scan_history"] if x.get("scan_id") == scan_id),
        None,
    )
    current_rating = current_item.get("Accuracy Rating", "Unrated") if current_item else "Unrated"

    with st.expander(f"View Last Scanned Item ({clean_ss}) — Open Pre-Filled Form & Rate", expanded=True):
        if current_item and form_mapping:
            st.link_button(
                f"🚀 Open Pre-Filled Google Form for {clean_ss}",
                url=build_prefilled_form_url(current_item, form_mapping),
                type="primary",
                width="stretch",
            )

        st.caption("SS Number")
        st.code(clean_ss, language=None)

        st.caption("Product Name")
        st.code(scanned.product_name, language=None)

        st.caption("Condition Grade")
        st.code(scanned.condition_grade, language=None)

        st.caption("Item Description")
        st.code(scanned.item_description, language=None)

        st.markdown("**Rate Description Accuracy (Feeds Continuous Improvement):**")
        r_col1, r_col2, r_col3 = st.columns(3)
        with r_col1:
            if st.button(
                "✅ Ready as-is",
                key=f"rate_ready_{scan_id}",
                type="primary" if current_rating == "Ready as-is" else "secondary",
                width="stretch",
            ):
                update_item_feedback(scan_id, "Ready as-is", "None", "")
                st.rerun()
        with r_col2:
            if st.button(
                "✏️ Minor tweak",
                key=f"rate_tweak_{scan_id}",
                type="primary" if current_rating == "Minor tweak" else "secondary",
                width="stretch",
            ):
                update_item_feedback(
                    scan_id,
                    "Minor tweak",
                    current_item.get("Feedback Issue", "None") if current_item else "None",
                    current_item.get("Feedback Note", "") if current_item else "",
                )
                st.rerun()
        with r_col3:
            if st.button(
                "❌ Inaccurate",
                key=f"rate_inacc_{scan_id}",
                type="primary" if current_rating == "Inaccurate" else "secondary",
                width="stretch",
            ):
                update_item_feedback(
                    scan_id,
                    "Inaccurate",
                    current_item.get("Feedback Issue", "None") if current_item else "None",
                    current_item.get("Feedback Note", "") if current_item else "",
                )
                st.rerun()

        if current_rating == "Ready as-is":
            st.caption("Current rating: **✅ Ready as-is**")
        elif current_rating in ("Minor tweak", "Inaccurate"):
            st.caption(f"Current rating: **{current_rating}** — Tell the AI what to improve next time:")
            existing_issue = current_item.get("Feedback Issue", "None") if current_item else "None"
            issue_idx = ISSUE_CATEGORIES.index(existing_issue) if existing_issue in ISSUE_CATEGORIES else 0
            chosen_issue = st.selectbox(
                "What needed fixing?",
                ISSUE_CATEGORIES,
                index=issue_idx,
                key=f"issue_select_{scan_id}",
            )
            note_text = st.text_input(
                "Quick correction note (optional — automatically guides future scans)",
                value=current_item.get("Feedback Note", "") if current_item else "",
                placeholder="e.g. Missed scratch on back corner, or brand was Anker not generic",
                key=f"note_input_{scan_id}",
            )
            if st.button("Save Feedback Note", key=f"save_note_{scan_id}"):
                update_item_feedback(scan_id, current_rating, chosen_issue, note_text)
                st.success("Feedback saved! Future scans will learn from this note.")

if st.session_state["scan_history"]:
    st.divider()
    total = len(st.session_state["scan_history"])
    st.subheader(f"Bulk Batch Ready for Forms ({total} Items)")

    if not form_mapping:
        st.info(
            "Connect your Google Form in the 'Google Form Pre-Fill Setup' box below so every row in your Excel download has a one-click pre-filled form link."
        )

    st.download_button(
        label=f"Download Bulk Excel Sheet with Pre-Filled Form Links ({total} Items)",
        data=build_batch_excel_bytes(st.session_state["scan_history"], form_mapping),
        file_name=f"scanned_items_batch_{total}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width="stretch",
    )

    display_rows = [
        {
            "#": i,
            "Open Form": build_prefilled_form_url(r, form_mapping),
            "SS Number": r["SS Number"],
            "Product Name": r["Product Name"],
            "Condition Grade": r["Condition Grade"],
            "Accuracy": r.get("Accuracy Rating", "Unrated"),
            "Item Description": r["Item Description"],
        }
        for i, r in enumerate(st.session_state["scan_history"], start=1)
    ]
    st.dataframe(
        display_rows,
        width="stretch",
        hide_index=True,
        column_config={
            "Open Form": st.column_config.LinkColumn(
                "Google Form",
                display_text="Open Pre-Filled Form",
            )
        },
    )

    col1, col2 = st.columns(2)
    with col1:
        if st.button("Undo Last Item", width="stretch"):
            removed = st.session_state["scan_history"].pop()
            store = load_accuracy_store()
            store["records"] = [
                r for r in store["records"] if r.get("scan_id") != removed.get("scan_id")
            ]
            save_accuracy_store(store)
            st.session_state.pop("last_scan", None)
            st.rerun()
    with col2:
        if st.button("Clear Entire Batch", width="stretch"):
            st.session_state["scan_history"] = []
            st.session_state.pop("last_scan", None)
            st.rerun()

# --- One-Time Google Form Pre-Fill Connector ---
st.divider()
with st.expander("🔗 Google Form Pre-Fill Setup (One-Time Connection)", expanded=not bool(form_mapping)):
    st.markdown(
        """
        1. Open your Google Form in edit mode and click the **three dots (`⋮`)** in the top-right corner → **Get pre-filled link**.
        2. Type **`TESTSS`** for SS Number, **`TESTNAME`** for Product Name, pick **`A+ (New / Sealed) – Brand new, unopened, no use`** for Condition Grade, and type **`TESTDESC`** for Item Description.
        3. Click **Get link** at the bottom → **Copy link**, paste it below, and click **Save Form Link**.
        """
    )
    template_input = st.text_input(
        "Sample Pre-Filled Google Form Link",
        value=active_template,
        placeholder="https://docs.google.com/forms/d/e/.../viewform?usp=pp_url&entry.123=TESTSS...",
    )
    if st.button("Save Form Link", width="stretch"):
        parsed_test = parse_prefill_template(template_input)
        if not parsed_test:
            st.error(
                "Could not detect the test fields. Make sure you typed TESTSS, TESTNAME, A+, and TESTDESC before clicking 'Get link'."
            )
        else:
            store = load_accuracy_store()
            store["prefill_template_url"] = template_input.strip()
            save_accuracy_store(store)
            detected = [
                label
                for key, label in [
                    ("ss", "SS Number"),
                    ("name", "Product Name"),
                    ("grade", "Condition Grade"),
                    ("desc", "Item Description"),
                ]
                if key in parsed_test
            ]
            st.success(f"Connected! Detected fields: {', '.join(detected)}.")
            st.caption(
                "Tip: To keep this saved permanently even if Streamlit Cloud restarts, also add this line in Streamlit Secrets:"
            )
            st.code(f'PREFILL_TEMPLATE_URL = "{template_input.strip()}"', language="toml")

# --- Overall Search Accuracy & Continuous Improvement Tracker ---
store = load_accuracy_store()
all_records = store.get("records", [])

with st.expander("📊 Overall App Search Accuracy & Continuous Improvement Tracker", expanded=True):
    total_items_all = len(all_records)
    total_images_all = sum(int(r.get("Image Count", 1)) for r in all_records)
    ready_all = sum(1 for r in all_records if r.get("Accuracy Rating") == "Ready as-is")
    tweak_all = sum(1 for r in all_records if r.get("Accuracy Rating") == "Minor tweak")
    inacc_all = sum(1 for r in all_records if r.get("Accuracy Rating") == "Inaccurate")
    rated_all = ready_all + tweak_all + inacc_all

    exact_acc_str = f"{(ready_all / rated_all * 100):.0f}%" if rated_all else "—"
    usable_acc_str = (
        f"{((ready_all + tweak_all) / rated_all * 100):.0f}%" if rated_all else "—"
    )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Items Scanned", total_items_all)
    m2.metric("Images Searched", total_images_all)
    m3.metric("Ready As-Is %", exact_acc_str, help="Percentage of rated items needing zero edits")
    m4.metric("Usable Rate %", usable_acc_str, help="Ready as-is + Minor tweak combined")

    st.caption(
        f"Breakdown of {rated_all} rated scan(s): "
        f"**✅ Ready as-is:** {ready_all} · "
        f"**✏️ Minor tweak:** {tweak_all} · "
        f"**❌ Inaccurate:** {inacc_all} · "
        f"**⏳ Unrated:** {total_items_all - rated_all}"
    )

    issue_counts: dict[str, int] = {}
    for r in all_records:
        iss = r.get("Feedback Issue", "None")
        if iss and iss != "None":
            issue_counts[iss] = issue_counts.get(iss, 0) + 1
    if issue_counts:
        sorted_issues = sorted(issue_counts.items(), key=lambda x: x[1], reverse=True)
        summary_issues = ", ".join(f"{k} ({v})" for k, v in sorted_issues)
        st.caption(f"**Top Flagged Issues:** {summary_issues}")

    st.markdown("**🧠 Continuous Improvement: Custom Warehouse AI Rules**")
    st.caption(
        "Any rules written below—plus recent staff feedback notes—are automatically sent to Gemini on every future scan."
    )
    updated_rules = st.text_area(
        "Permanent AI Instructions",
        value=store.get("custom_rules", ""),
        placeholder="e.g.\n- Always check box labels for exact model numbers and storage capacity.\n- Mention whether a UK plug or power cable is visible in the photos.",
        height=95,
        label_visibility="collapsed",
    )
    if st.button("Save AI Rules", width="stretch"):
        store["custom_rules"] = updated_rules
        save_accuracy_store(store)
        st.success("AI rules updated! All future scans will follow these instructions.")

    if all_records:
        st.download_button(
            label="Download Full All-Time Accuracy Report (.xlsx)",
            data=build_all_time_report_bytes(all_records),
            file_name="sandsco_all_time_accuracy_report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
