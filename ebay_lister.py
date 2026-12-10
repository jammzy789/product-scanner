import json
import os
import re
import time
import zipfile
from datetime import datetime
from io import BytesIO

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from PIL import Image, ImageOps
from pydantic import BaseModel, Field
import requests
import streamlit as st
from google import genai
from google.genai import types

KEYS_FILE = "keys.json"

EXCEL_HEADERS = [
    "Item #",
    "SS Number",
    "eBay Title",
    "eBay Category",
    "Required Item Specifics",
    "Estimated Price",
    "eBay Description",
    "Main Image File",
    "Listing Status",
    "Scanned At",
]


class ItemSpecific(BaseModel):
    name: str = Field(
        description="eBay Required Item Specific field name (e.g., Brand, Model, Type, Colour, Material, MPN, Connectivity)"
    )
    value: str = Field(
        description="Exact value verified from photos or visual matches (use 'Unbranded' or 'Does Not Apply' if applicable)"
    )


class EbayListingDraft(BaseModel):
    item_name: str = Field(
        description="SEO-friendly eBay title (max 80 characters: Brand + Model + Key Specs + Colour/Size, no ALL CAPS spam)"
    )
    ebay_category: str = Field(
        description="Full eBay UK category path separated by ' > ' (e.g., Home, Furniture & DIY > Appliances > Coffee, Tea & Espresso Makers > Espresso & Cappuccino Machines)"
    )
    required_specifics: list[ItemSpecific] = Field(
        description="All required and key recommended eBay Item Specifics for this category, including Condition"
    )
    item_description: str = Field(
        description=(
            "Clean, buyer-ready eBay listing description covering product overview, key specifications, "
            "exact physical condition/any visible marks, and what is included in the sale"
        )
    )
    estimated_price: str = Field(
        description="Realistic estimated resale price or tight range in GBP (e.g., '£45.00' or '£40.00 - £50.00')"
    )
    price_rationale: str = Field(
        description="One-sentence explanation of how the price was estimated based on retail/comparable listings and condition"
    )


def get_api_keys() -> dict:
    """Loads keys from Streamlit Cloud Secrets first, falling back to local keys.json."""
    keys = {}
    try:
        if "GEMINI_API_KEY" in st.secrets:
            keys["gemini"] = st.secrets["GEMINI_API_KEY"]
            keys["serpapi"] = st.secrets["SERPAPI_API_KEY"]
            keys["imgbb"] = st.secrets["IMGBB_API_KEY"]
            keys["poof"] = st.secrets.get("POOF_API_KEY", "")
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


def prepare_photo_bytes(raw_bytes: bytes) -> tuple[bytes, str]:
    """Optimizes phone photos to a lightweight JPEG so batch queues stay fast and use minimal memory."""
    img = Image.open(BytesIO(raw_bytes))
    img = ImageOps.exif_transpose(img).convert("RGB")
    img.thumbnail((1400, 1400), Image.Resampling.LANCZOS)
    buf = BytesIO()
    img.save(buf, format="JPEG", quality=88)
    return buf.getvalue(), "image/jpeg"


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
    matches = []
    for m in resp.json().get("visual_matches", [])[:10]:
        raw_price = m.get("price")
        price_val = raw_price.get("value") if isinstance(raw_price, dict) else raw_price
        matches.append(
            {
                "title": m.get("title"),
                "source": m.get("source"),
                "price": price_val,
            }
        )
    return matches


def generate_ebay_listing(
    ss_number: str, photo_pairs: list[tuple[bytes, str]], keys: dict
) -> EbayListingDraft:
    primary_bytes = photo_pairs[0][0]
    temp_url = upload_temp_for_lens(primary_bytes, keys["imgbb"])
    lens_matches = query_google_lens(temp_url, keys["serpapi"])

    contents: list[str | types.Part] = []
    for idx, (img_bytes, mime_type) in enumerate(photo_pairs, start=1):
        role = "Primary / Front" if idx == 1 else "Angle / Detail / Label / Box"
        contents.append(f"Photo {idx} ({role}):")
        contents.append(types.Part.from_bytes(data=img_bytes, mime_type=mime_type))

    contents.append(
        f"""
        You are creating a ready-to-publish eBay UK listing for warehouse resale SKU {ss_number}.

        Google Lens visual matches (with retail/resale prices where available) for Photo 1:
        {json.dumps(lens_matches, ensure_ascii=False)}

        Instructions:
        1. item_name: Write a high-converting eBay title strictly <= 80 characters. Put Brand + Model + Key Spec/Colour first. No promotional fluff ("WOW", "LOOK") or ALL CAPS.
        2. ebay_category: Provide the most accurate full eBay UK category path (e.g., "Electronics > ...").
        3. required_specifics: List all required and important eBay Item Specifics for that category (always include Condition, Brand, Model, Type, Colour, and any visible MPN/Size/Material). Only list facts supported by the photos or Lens matches.
        4. item_description: Write a clear, structured plain-text description ready to paste into eBay:
           - Brief overview of what the item is
           - Key features & specifications
           - Exact condition notes (mention any scratches, scuffs, open packaging, missing accessories, or state "Unopened / factory sealed" or "Powered/working status untested" if electronic and unverified)
           - What is included (only items visible in the photos)
        5. estimated_price & price_rationale: Estimate a competitive eBay UK selling price in GBP (£) factoring in the Google Lens comps and the item's observed condition and completeness.
        """
    )

    client = genai.Client(api_key=keys["gemini"])
    models_to_try = [
        "gemini-3.5-flash-lite",
        "gemini-3.8-flash",
        "gemini-3.1-flash-lite",
    ]
    last_error = None

    for model_name in models_to_try:
        for attempt in range(2):
            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=contents,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=EbayListingDraft,
                        temperature=0.1,
                    ),
                )
                return EbayListingDraft.model_validate_json(response.text)
            except Exception as err:
                last_error = err
                err_str = str(err)
                if "503" in err_str or "UNAVAILABLE" in err_str or "429" in err_str:
                    time.sleep(2 * (attempt + 1))
                    continue
                raise

    raise RuntimeError(f"All Gemini models are temporarily busy. Last error: {last_error}")


def create_ebay_main_image(
    primary_bytes: bytes,
    poof_key: str = "",
    remove_bg: bool = True,
    canvas_size: int = 1200,
    fill_ratio: float = 0.84,
) -> bytes:
    """Creates a 1:1 white-framed eBay main image using Poof cloud AI (zero server RAM)."""
    src_img = Image.open(BytesIO(primary_bytes))
    src_img = ImageOps.exif_transpose(src_img).convert("RGBA")
    src_img.thumbnail((1600, 1600), Image.Resampling.LANCZOS)

    if remove_bg and poof_key:
        upload_buf = BytesIO()
        src_img.convert("RGB").save(upload_buf, format="JPEG", quality=92)
        resp = requests.post(
            "https://api.poof.bg/v1/remove",
            headers={"x-api-key": poof_key},
            files={"file": ("product.jpg", upload_buf.getvalue(), "image/jpeg")},
            timeout=30,
        )
        if not resp.ok:
            raise RuntimeError(f"Poof API error ({resp.status_code}): {resp.text[:160]}")

        cutout = Image.open(BytesIO(resp.content)).convert("RGBA")
        bbox = cutout.getbbox()
        if bbox:
            cutout = cutout.crop(bbox)
        target_ratio = fill_ratio
    else:
        cutout = src_img
        target_ratio = 0.92

    max_product_dim = int(canvas_size * target_ratio)
    w, h = cutout.size
    if w > 0 and h > 0:
        scale = max_product_dim / max(w, h)
        new_w = max(1, int(w * scale))
        new_h = max(1, int(h * scale))
        cutout = cutout.resize((new_w, new_h), Image.Resampling.LANCZOS)

    canvas = Image.new("RGB", (canvas_size, canvas_size), (255, 255, 255))
    offset_x = (canvas_size - cutout.width) // 2
    offset_y = (canvas_size - cutout.height) // 2
    canvas.paste(cutout, (offset_x, offset_y), cutout)

    out_buf = BytesIO()
    canvas.save(out_buf, format="PNG")
    return out_buf.getvalue()


def process_and_save_item(
    clean_ss: str, photo_pairs: list[tuple[bytes, str]], keys: dict
) -> tuple[EbayListingDraft, bool, str | None, str | None]:
    """Shared worker used by both Single Item mode and Fast Batch Queue mode."""
    listing = generate_ebay_listing(clean_ss, photo_pairs, keys)
    primary_bytes = photo_pairs[0][0]
    st.session_state["ebay_source_photos"][clean_ss] = primary_bytes

    main_image_bytes = None
    image_error = None
    has_bg_key = bool(keys.get("poof"))
    try:
        main_image_bytes = create_ebay_main_image(
            primary_bytes,
            poof_key=keys.get("poof", ""),
            remove_bg=has_bg_key,
        )
        st.session_state["ebay_images"][clean_ss] = main_image_bytes
    except Exception as img_exc:
        image_error = str(img_exc)
        main_image_bytes = create_ebay_main_image(primary_bytes, remove_bg=False)
        st.session_state["ebay_images"][clean_ss] = main_image_bytes

    existing_ss = [row["SS Number"] for row in st.session_state["ebay_history"]]
    duplicate = clean_ss in existing_ss

    specifics_dicts = [
        {"name": s.name, "value": s.value} for s in listing.required_specifics
    ]
    main_image_filename = f"{clean_ss}_ebay_main.png" if main_image_bytes else "Failed"

    row_record = {
        "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "SS Number": clean_ss,
        "Item Name": listing.item_name,
        "eBay Category": listing.ebay_category,
        "Required Specifics": specifics_dicts,
        "Estimated Price": listing.estimated_price,
        "Price Rationale": listing.price_rationale,
        "Item Description": listing.item_description,
        "Main Image File": main_image_filename,
    }
    st.session_state["ebay_history"].append(row_record)

    webhook_error = None
    if keys.get("webhook_url"):
        try:
            requests.post(
                keys["webhook_url"],
                json={
                    "secret": keys.get("webhook_secret", ""),
                    "sku": clean_ss,
                    "item_name": listing.item_name,
                    "ebay_category": listing.ebay_category,
                    "required_specifics": specifics_dicts,
                    "estimated_price": listing.estimated_price,
                    "description": listing.item_description,
                },
                timeout=15,
            )
        except Exception as wh_exc:
            webhook_error = str(wh_exc)

    return listing, duplicate, image_error, webhook_error


def format_specifics_text(specifics: list[dict]) -> str:
    return "\n".join(f"{s['name']}: {s['value']}" for s in specifics)


def build_excel_bytes(history: list[dict]) -> bytes:
    """Creates a formatted Excel workbook ready for bulk eBay listing."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "eBay Listing Queue"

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
        specifics_str = format_specifics_text(item["Required Specifics"])
        ws.append(
            [
                idx,
                item["SS Number"],
                item["Item Name"],
                item["eBay Category"],
                specifics_str,
                item["Estimated Price"],
                item["Item Description"],
                item.get("Main Image File", "Not generated"),
                "Pending",
                item["Timestamp"],
            ]
        )

        max_lines = max(
            3,
            (len(item["Item Description"]) // 55) + 2,
            len(item["Required Specifics"]) + 1,
        )
        ws.row_dimensions[row_num].height = min(180, max_lines * 16)

        for col_idx in range(1, len(EXCEL_HEADERS) + 1):
            cell = ws.cell(row=row_num, column=col_idx)
            cell.border = cell_border
            if idx % 2 == 0:
                cell.fill = zebra_fill
            if col_idx in (1, 2, 6, 8, 9, 10):
                cell.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    if history:
        status_dropdown = DataValidation(
            type="list", formula1='"Pending,Listed"', allow_blank=False
        )
        ws.add_data_validation(status_dropdown)
        status_dropdown.add(f"I2:I{len(history) + 1}")

    column_widths = {
        "A": 9,   # Item #
        "B": 14,  # SS Number
        "C": 42,  # eBay Title
        "D": 40,  # eBay Category
        "E": 36,  # Required Item Specifics
        "F": 18,  # Estimated Price
        "G": 65,  # eBay Description
        "H": 22,  # Main Image File
        "I": 15,  # Listing Status
        "J": 20,  # Scanned At
    }
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:J{len(history) + 1}"

    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def build_images_zip(images_map: dict[str, bytes]) -> bytes:
    """Bundles all generated 1:1 eBay main images into a single ZIP file."""
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for ss_num, img_bytes in images_map.items():
            zf.writestr(f"{ss_num}_ebay_main.png", img_bytes)
    return buf.getvalue()


# --- Streamlit UI ---
st.set_page_config(page_title="Sandsco eBay Listing Agent", layout="centered")
st.title("Sandsco eBay Listing Agent")

keys = get_api_keys()
if "ebay_history" not in st.session_state:
    st.session_state["ebay_history"] = []
if "ebay_images" not in st.session_state:
    st.session_state["ebay_images"] = {}
if "ebay_source_photos" not in st.session_state:
    st.session_state["ebay_source_photos"] = {}
if "ebay_counter" not in st.session_state:
    st.session_state["ebay_counter"] = 0
if "batch_queue" not in st.session_state:
    st.session_state["batch_queue"] = []
if "queue_counter" not in st.session_state:
    st.session_state["queue_counter"] = 0

batch_count = len(st.session_state["ebay_history"])
queue_count = len(st.session_state["batch_queue"])
st.caption(
    f"Completed in Excel: **{batch_count}** item(s)  |  Waiting in Fast Queue: **{queue_count}** item(s)"
)

tab_single, tab_batch = st.tabs(
    [
        "1. Single Item (One at a Time)",
        f"2. Fast Batch Queue ({queue_count} Waiting)",
    ]
)

# =====================================================================
# TAB 1: EXISTING SINGLE-ITEM MODE
# =====================================================================
with tab_single:
    counter = st.session_state["ebay_counter"]
    ss_input = st.text_input(
        f"1. Enter the SS Number (Item #{batch_count + 1})",
        placeholder="e.g. SS101",
        key=f"ebay_ss_{counter}",
    )
    photos = st.file_uploader(
        "2. Upload product photos (put the main front photo first — used for Google Lens & 1:1 main image)",
        type=["jpg", "jpeg", "png", "webp"],
        accept_multiple_files=True,
        key=f"ebay_photos_{counter}",
    )

    if photos:
        st.caption("Uploaded Photos Preview (Photo 1 is used for Google Lens & 1:1 Main Image)")
        cols = st.columns(3)
        for idx, photo in enumerate(photos):
            label = f"Photo {idx + 1} (Main)" if idx == 0 else f"Photo {idx + 1}"
            cols[idx % 3].image(photo, caption=label, width="stretch")

    if st.button("Generate eBay Listing & 1:1 Main Photo", type="primary", width="stretch"):
        clean_ss = normalize_ss(ss_input)
        if not (keys.get("gemini") and keys.get("serpapi") and keys.get("imgbb")):
            st.error("API keys are missing. Please add them in Streamlit Cloud Secrets or keys.json.")
        elif not clean_ss:
            st.error("Please enter an SS number first.")
        elif not photos:
            st.error("Please upload at least one product photo.")
        else:
            with st.spinner(f"Analyzing {clean_ss}, pricing comps, and creating 1:1 white-background image..."):
                try:
                    photo_pairs = [prepare_photo_bytes(f.getvalue()) for f in photos]
                    listing, duplicate, image_error, webhook_error = process_and_save_item(
                        clean_ss, photo_pairs, keys
                    )
                    st.session_state["last_ebay_scan"] = (
                        clean_ss,
                        listing,
                        duplicate,
                        image_error,
                    )
                    st.session_state["ebay_counter"] += 1
                    if webhook_error:
                        st.warning(f"Saved locally, but webhook sync failed: {webhook_error}")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Listing generation failed: {exc}")

    if "last_ebay_scan" in st.session_state:
        clean_ss, listing, duplicate, image_error = st.session_state["last_ebay_scan"]
        if duplicate:
            st.warning(
                f"Saved {clean_ss}, but note that {clean_ss} was already scanned earlier in this batch. "
                "Use 'Undo Last Item' below if this was a duplicate."
            )
        else:
            st.success(f"eBay listing ready for {clean_ss}! Inputs cleared for the next item.")

        if image_error:
            st.warning(f"Background cutout fell back to 1:1 white frame ({image_error})")
        elif not keys.get("poof"):
            st.info(
                "Tip: Add a free POOF_API_KEY in Streamlit Secrets to automatically cut out backgrounds."
            )

        with st.expander(f"eBay Listing & 1:1 Main Image ({clean_ss})", expanded=True):
            gen_img = st.session_state["ebay_images"].get(clean_ss)
            src_photo = st.session_state["ebay_source_photos"].get(clean_ss)

            if gen_img and src_photo:
                st.markdown("**1:1 eBay Main Image (Pure White Square)**")
                img_col1, img_col2 = st.columns(2)
                with img_col1:
                    st.image(src_photo, caption="Original Photo 1", width="stretch")
                with img_col2:
                    st.image(gen_img, caption=f"{clean_ss}_ebay_main.png (1:1)", width="stretch")

                if keys.get("poof"):
                    mode_col1, mode_col2 = st.columns(2)
                    with mode_col1:
                        if st.button(
                            "Remove Background (White BG)",
                            key=f"cutout_{clean_ss}",
                            width="stretch",
                        ):
                            with st.spinner("Cutting out background..."):
                                st.session_state["ebay_images"][clean_ss] = create_ebay_main_image(
                                    src_photo,
                                    poof_key=keys["poof"],
                                    remove_bg=True,
                                )
                                st.rerun()
                    with mode_col2:
                        if st.button(
                            "Keep Full Photo (1:1 White Frame)",
                            key=f"frame_{clean_ss}",
                            width="stretch",
                        ):
                            st.session_state["ebay_images"][clean_ss] = create_ebay_main_image(
                                src_photo, remove_bg=False
                            )
                            st.rerun()

                st.download_button(
                    label=f"Download {clean_ss}_ebay_main.png",
                    data=gen_img,
                    file_name=f"{clean_ss}_ebay_main.png",
                    mime="image/png",
                    type="primary",
                    width="stretch",
                )

            st.divider()

            st.caption("SS Number")
            st.code(clean_ss, language=None)

            title_len = len(listing.item_name)
            st.caption(f"eBay Item Name ({title_len}/80 characters)")
            st.code(listing.item_name, language=None)

            st.caption("eBay Item Category")
            st.code(listing.ebay_category, language=None)

            st.caption(f"Estimated Selling Price — {listing.price_rationale}")
            st.code(listing.estimated_price, language=None)

            st.caption("eBay Required Item Specifics")
            specifics_table = [
                {"Field": s.name, "Value": s.value} for s in listing.required_specifics
            ]
            st.dataframe(specifics_table, width="stretch", hide_index=True)

            specifics_raw = [
                {"name": s.name, "value": s.value} for s in listing.required_specifics
            ]
            st.code(format_specifics_text(specifics_raw), language=None)

            st.caption("eBay Item Description")
            st.code(listing.item_description, language=None)

# =====================================================================
# TAB 2: FAST BATCH QUEUE MODE (NO WAITING BETWEEN UPLOADS)
# =====================================================================
with tab_batch:
    st.markdown(
        "**Step 1:** Quickly load all your items below (no waiting between items).  \n"
        "**Step 2:** Click **Process All Queued Items** once you're ready, and everything will fill into the Excel sheet at the bottom."
    )

    q_counter = st.session_state["queue_counter"]
    q_ss_input = st.text_input(
        f"Enter SS Number (Queue Item #{queue_count + 1})",
        placeholder="e.g. SS102",
        key=f"q_ss_{q_counter}",
    )
    q_photos = st.file_uploader(
        "Upload photos for this item (put the main front photo first)",
        type=["jpg", "jpeg", "png", "webp"],
        accept_multiple_files=True,
        key=f"q_photos_{q_counter}",
    )

    if st.button("Add to Queue (Instant — No Waiting)", type="secondary", width="stretch"):
        clean_q_ss = normalize_ss(q_ss_input)
        if not clean_q_ss:
            st.error("Please enter an SS number first.")
        elif not q_photos:
            st.error("Please upload at least one photo for this item.")
        else:
            compressed_pairs = [prepare_photo_bytes(f.getvalue()) for f in q_photos]
            st.session_state["batch_queue"].append(
                {
                    "ss_number": clean_q_ss,
                    "photos": compressed_pairs,
                }
            )
            st.session_state["queue_counter"] += 1
            st.session_state["last_queued_msg"] = clean_q_ss
            st.rerun()

    if "last_queued_msg" in st.session_state:
        added_ss = st.session_state.pop("last_queued_msg")
        st.success(f"Added **{added_ss}** to queue! Ready for the next item immediately.")

    if "batch_done_summary" in st.session_state:
        done_ok, done_errors = st.session_state.pop("batch_done_summary")
        if done_ok:
            st.success(
                f"Finished processing **{done_ok}** item(s)! Scroll down to download your updated Excel sheet and 1:1 photos."
            )
        for err_ss, err_msg in done_errors:
            st.error(f"**{err_ss}** failed: {err_msg}")

    if st.session_state["batch_queue"]:
        st.divider()
        q_total = len(st.session_state["batch_queue"])
        st.subheader(f"Items Waiting in Queue ({q_total})")

        for idx, q_item in enumerate(st.session_state["batch_queue"]):
            row_c1, row_c2, row_c3 = st.columns([2, 3, 1.5])
            row_c1.markdown(f"**#{idx + 1} — {q_item['ss_number']}**")
            row_c2.caption(f"{len(q_item['photos'])} photo(s) attached")
            if row_c3.button("Remove", key=f"rm_q_{idx}_{q_item['ss_number']}", width="stretch"):
                st.session_state["batch_queue"].pop(idx)
                st.rerun()

        act_c1, act_c2 = st.columns([3, 1])
        with act_c1:
            start_batch = st.button(
                f"Process All {q_total} Queued Items Now",
                type="primary",
                width="stretch",
            )
        with act_c2:
            if st.button("Clear Queue", width="stretch"):
                st.session_state["batch_queue"] = []
                st.rerun()

        if start_batch:
            if not (keys.get("gemini") and keys.get("serpapi") and keys.get("imgbb")):
                st.error("API keys are missing. Please add them in Streamlit Cloud Secrets or keys.json.")
            else:
                progress_bar = st.progress(0.0)
                status_placeholder = st.empty()
                items_to_run = list(st.session_state["batch_queue"])
                succeeded_count = 0
                failed_items: list[tuple[str, str]] = []
                remaining_queue = []

                for idx, item in enumerate(items_to_run, start=1):
                    ss_code = item["ss_number"]
                    status_placeholder.info(
                        f"Processing item **{idx} of {q_total}**: **{ss_code}** (Please keep this tab open)..."
                    )
                    try:
                        process_and_save_item(ss_code, item["photos"], keys)
                        succeeded_count += 1
                    except Exception as item_exc:
                        failed_items.append((ss_code, str(item_exc)))
                        remaining_queue.append(item)

                    progress_bar.progress(idx / q_total)
                    if idx < q_total:
                        time.sleep(1.5)

                st.session_state["batch_queue"] = remaining_queue
                st.session_state["batch_done_summary"] = (succeeded_count, failed_items)
                st.rerun()

# =====================================================================
# SHARED EXCEL & 1:1 PHOTO DOWNLOADS (COMBINE BOTH TABS)
# =====================================================================
if st.session_state["ebay_history"]:
    st.divider()
    total = len(st.session_state["ebay_history"])
    st.subheader(f"Bulk eBay Batch Ready for Excel ({total} Items)")

    exp_col1, exp_col2 = st.columns(2)
    with exp_col1:
        st.download_button(
            label=f"Download eBay Excel Sheet ({total} Items)",
            data=build_excel_bytes(st.session_state["ebay_history"]),
            file_name=f"ebay_listings_batch_{total}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            width="stretch",
        )
    with exp_col2:
        if st.session_state["ebay_images"]:
            img_count = len(st.session_state["ebay_images"])
            st.download_button(
                label=f"Download All 1:1 Photos ({img_count} PNGs)",
                data=build_images_zip(st.session_state["ebay_images"]),
                file_name=f"ebay_main_images_batch_{img_count}.zip",
                mime="application/zip",
                width="stretch",
            )

    display_rows = [
        {
            "#": i,
            "SS Number": r["SS Number"],
            "eBay Title": r["Item Name"],
            "Category": r["eBay Category"],
            "Est. Price": r["Estimated Price"],
            "Specifics": ", ".join(
                f"{s['name']}: {s['value']}" for s in r["Required Specifics"][:4]
            )
            + ("..." if len(r["Required Specifics"]) > 4 else ""),
        }
        for i, r in enumerate(st.session_state["ebay_history"], start=1)
    ]
    st.dataframe(display_rows, width="stretch", hide_index=True)

    col1, col2 = st.columns(2)
    with col1:
        if st.button("Undo Last Item", width="stretch"):
            removed = st.session_state["ebay_history"].pop()
            removed_ss = removed["SS Number"]
            if not any(r["SS Number"] == removed_ss for r in st.session_state["ebay_history"]):
                st.session_state["ebay_images"].pop(removed_ss, None)
                st.session_state["ebay_source_photos"].pop(removed_ss, None)
            st.session_state.pop("last_ebay_scan", None)
            st.rerun()
    with col2:
        if st.button("Clear Entire Batch", width="stretch"):
            st.session_state["ebay_history"] = []
            st.session_state["ebay_images"] = {}
            st.session_state["ebay_source_photos"] = {}
            st.session_state.pop("last_ebay_scan", None)
            st.rerun()
