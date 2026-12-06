import json
import os
import re
from datetime import datetime
from io import BytesIO
from typing import Literal

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
import requests
import streamlit as st
from google import genai
from google.genai import types
from pydantic import BaseModel, Field

KEYS_FILE = "keys.json"

ConditionChoice = Literal[
    "A+ (New / Sealed) – Brand new, unopened, no use",
    "A- (Open but Unused / Like New) – Open box, not used, no marks, complete",
    "B (Very Good) – Light use, fully working, minor marks",
    "C (Used / Fair) – Clearly used, visible wear, still working",
    "D (Faulty / Parts) – Not working, missing parts, or untested",
]

EXCEL_HEADERS = [
    "Item #",
    "SS Number",
    "Product Name",
    "Condition Grade",
    "Item Description",
    "Form Status",
    "Scanned At",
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
    """Loads keys from Streamlit Cloud Secrets first, falling back to local keys.json."""
    keys = {}
    try:
        if "GEMINI_API_KEY" in st.secrets:
            keys["gemini"] = st.secrets["GEMINI_API_KEY"]
            keys["serpapi"] = st.secrets["SERPAPI_API_KEY"]
            keys["imgbb"] = st.secrets["IMGBB_API_KEY"]
            keys["webhook_url"] = st.secrets.get("WEBHOOK_URL", "")
            keys["webhook_secret"] = st.secrets.get("WEBHOOK_SECRET", "")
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


def normalize_ss(raw_ss: str) -> str:
    cleaned = re.sub(r"\s+", "", raw_ss.strip().upper())
    if not cleaned:
        return ""
    return cleaned if cleaned.startswith("SS") else f"SS{cleaned}"


def upload_temp_for_lens(image_bytes: bytes, imgbb_key: str) -> str:
    resp = requests.post(
        "https://api.imgbb.com/1/upload",
        params={"expiration": 600, "key": imgbb_key},
        files={"image": image_bytes},
        timeout=20,
    )
    resp.raise_for_status()
    return resp.json()["data"]["url"]


def query_google_lens(public_image_url: str, serpapi_key: str) -> list[dict]:
    resp = requests.get(
        "https://serpapi.com/search",
        params={
            "engine": "google_lens",
            "url": public_image_url,
            "type": "visual_matches",
            "api_key": serpapi_key,
        },
        timeout=25,
    )
    resp.raise_for_status()
    return [
        {"title": m.get("title"), "source": m.get("source")}
        for m in resp.json().get("visual_matches", [])[:8]
    ]


def analyze_photos(
    ss_number: str, uploaded_files: list, keys: dict
) -> ScannedProduct:
    primary_bytes = uploaded_files[0].getvalue()
    temp_url = upload_temp_for_lens(primary_bytes, keys["imgbb"])
    lens_matches = query_google_lens(temp_url, keys["serpapi"])

    contents: list[str | types.Part] = []
    for idx, f in enumerate(uploaded_files, start=1):
        role = "Primary / Front" if idx == 1 else "Angle / Detail / Box"
        contents.append(f"Photo {idx} ({role}):")
        contents.append(types.Part.from_bytes(data=f.getvalue(), mime_type=f.type))

    contents.append(
        f"""
        You are identifying warehouse resale inventory for SKU {ss_number}.

        Google Lens visual matches for Photo 1:
        {lens_matches}

        Instructions:
        - product_name: Combine the Google Lens matches with any brand, model number, or size visible in the photos to write an accurate, buyer-ready product name.
        - condition_grade: Inspect ALL photos for factory seals, open packaging, scratches, dents, or missing parts. Pick the exact grade matching the worst verified flaw.
        - item_description: Write a clear, concise description ready to paste into the listing form (key specs, colour/size, what is included, and any visible marks or 'Working condition unconfirmed' if electronic and untested).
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
    return ScannedProduct.model_validate_json(response.text)


def build_excel_bytes(history: list[dict]) -> bytes:
    """Creates a formatted Excel workbook ready for bulk form-filling."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bulk Form Queue"

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    zebra_fill = PatternFill(start_color="F5F8FC", end_color="F5F8FC", fill_type="solid")
    thin_side = Side(style="thin", color="D9D9D9")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.append(EXCEL_HEADERS)
    ws.row_dimensions[1].height = 28
    for col_idx in range(1, len(EXCEL_HEADERS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border

    for idx, item in enumerate(history, start=1):
        row_num = idx + 1
        ws.append([
            idx,
            item["SS Number"],
            item["Product Name"],
            item["Condition Grade"],
            item["Item Description"],
            "Pending",
            item["Timestamp"],
        ])

        desc_lines = max(2, (len(item["Item Description"]) // 55) + 2)
        ws.row_dimensions[row_num].height = min(140, desc_lines * 16)

        for col_idx in range(1, len(EXCEL_HEADERS) + 1):
            cell = ws.cell(row=row_num, column=col_idx)
            cell.border = cell_border
            if idx % 2 == 0:
                cell.fill = zebra_fill
            if col_idx in (1, 2, 6, 7):
                cell.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    # Add Pending/Done dropdown in Form Status column so staff can track progress
    if history:
        status_dropdown = DataValidation(
            type="list", formula1='"Pending,Done"', allow_blank=False
        )
        ws.add_data_validation(status_dropdown)
        status_dropdown.add(f"F2:F{len(history) + 1}")

    column_widths = {
        "A": 9,   # Item #
        "B": 14,  # SS Number
        "C": 38,  # Product Name
        "D": 48,  # Condition Grade
        "E": 65,  # Item Description
        "F": 15,  # Form Status
        "G": 20,  # Scanned At
    }
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{len(history) + 1}"

    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


st.set_page_config(page_title="Product Photo Scanner", layout="centered")
st.title("Product Photo Scanner")

keys = get_api_keys()
if "scan_history" not in st.session_state:
    st.session_state["scan_history"] = []
if "scan_counter" not in st.session_state:
    st.session_state["scan_counter"] = 0

batch_count = len(st.session_state["scan_history"])
st.caption(f"Current Bulk Batch: **{batch_count}** item(s) ready for Excel export")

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
    if not (keys.get("gemini") and keys.get("serpapi") and keys.get("imgbb")):
        st.error("API keys are missing. Please add them in Streamlit Cloud Secrets.")
    elif not clean_ss:
        st.error("Please enter an SS number first.")
    elif not photos:
        st.error("Please upload at least one product photo.")
    else:
        with st.spinner(f"Scanning {clean_ss} with Google Lens & Gemini..."):
            try:
                scanned = analyze_photos(clean_ss, photos, keys)
                existing_ss = [row["SS Number"] for row in st.session_state["scan_history"]]
                duplicate = clean_ss in existing_ss

                row_record = {
                    "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "SS Number": clean_ss,
                    "Product Name": scanned.product_name,
                    "Condition Grade": scanned.condition_grade,
                    "Item Description": scanned.item_description,
                }
                st.session_state["scan_history"].append(row_record)
                st.session_state["last_scan"] = (clean_ss, scanned, duplicate)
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
    clean_ss, scanned, duplicate = st.session_state["last_scan"]
    if duplicate:
        st.warning(
            f"Saved {clean_ss}, but note that {clean_ss} was already scanned earlier in this batch. "
            "Use 'Undo Last Item' below if this was a duplicate."
        )
    else:
        st.success(f"Saved {clean_ss} to batch! Input boxes above are cleared and ready for the next item.")

    with st.expander(f"View Last Scanned Item ({clean_ss}) — Individual Copy Boxes", expanded=True):
        st.caption("SS Number")
        st.code(clean_ss, language=None)

        st.caption("Product Name")
        st.code(scanned.product_name, language=None)

        st.caption("Condition Grade")
        st.code(scanned.condition_grade, language=None)

        st.caption("Item Description")
        st.code(scanned.item_description, language=None)

if st.session_state["scan_history"]:
    st.divider()
    total = len(st.session_state["scan_history"])
    st.subheader(f"Bulk Batch Ready for Forms ({total} Items)")

    st.download_button(
        label=f"Download Bulk Excel Sheet ({total} Items)",
        data=build_excel_bytes(st.session_state["scan_history"]),
        file_name=f"scanned_items_batch_{total}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width="stretch",
    )

    display_rows = [
        {
            "#": i,
            "SS Number": r["SS Number"],
            "Product Name": r["Product Name"],
            "Condition Grade": r["Condition Grade"],
            "Item Description": r["Item Description"],
        }
        for i, r in enumerate(st.session_state["scan_history"], start=1)
    ]
    st.dataframe(display_rows, width="stretch", hide_index=True)

    col1, col2 = st.columns(2)
    with col1:
        if st.button("Undo Last Item", width="stretch"):
            st.session_state["scan_history"].pop()
            st.session_state.pop("last_scan", None)
            st.rerun()
    with col2:
        if st.button("Clear Entire Batch", width="stretch"):
            st.session_state["scan_history"] = []
            st.session_state.pop("last_scan", None)
            st.rerun()
