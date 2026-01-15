from fastapi import FastAPI, File, UploadFile
from fastapi.responses import StreamingResponse
import pandas as pd
import re
import ast
from datetime import datetime
import io

# Import all your helper functions and run_qa from the original code
# For example, you can put them in a file named qa_helpers.py and import:
# from qa_helpers import run_qa

CHECK_WORDS = [
    "&amp", "&lt", "&nbsp", "&quot", "&deg", "&#", "</", "&reg", "<br",
    "<sup", "&apos", "&plus", "&gt;", "<frame>", "<span>", "<style>",
    "<p>", "<footer>", "\u2009", "\xa0",
    # Some CSS properties fragments (as junk indicators)
    "accent-color:", "align-content:", "align-items:", "align-self:",
    "animation:", "background:", "border:", "box-shadow:", "color:",
    "display:", "font-size:", "grid:", "height:", "margin:", "padding:",
    "position:", "text-align:", "width:", "z-index:", "zoom:"
]


def contains_check_words(cell) -> bool:
    if pd.isna(cell):
        return False
    s = str(cell)
    return any(word in s for word in CHECK_WORDS)


def clean_description_html(raw_html: str) -> str:
    """Remove tables, HTML tags, common HTML entities and normalize whitespace."""
    if not raw_html or pd.isna(raw_html):
        return ""
    text = str(raw_html)
    # Remove HTML table blocks first
    text = re.sub(r"<table.*?>.*?</table>", "", text, flags=re.DOTALL | re.IGNORECASE)
    # Remove all tags
    text = re.sub(r"<.*?>", "", text, flags=re.DOTALL)
    # Remove common entities
    bad_entities_pattern = r"(&amp;|&lt;|&nbsp;|&quot;|&deg;|&reg;|&apos;|&plus;|&gt;|&#\d+;)"
    text = re.sub(bad_entities_pattern, "", text, flags=re.IGNORECASE)
    # normalize whitespace and CRLF artifacts
    text = re.sub(r"\s+", " ", text).strip()
    text = re.sub(r"_x000D_", " ", text).strip()
    return text


def add_issue(issues: list, row: pd.Series, col: str, msg: str, description=None, cleaned_html=None):
    """Append an issue row. Keep original values as strings for reliable Excel writing."""
    issues.append({
        "sr.no": len(issues) + 1,
        "sku": row.get("sku", ""),
        "pdp_url": row.get("pdp_url", ""),
        "name": row.get("name", ""),
        "column": col,
        "issue": msg,
        "value": str(row.get(col, "")),
        "description": description if description is None or isinstance(description, str) else str(description),
        "removes_description_html": cleaned_html
    })


# Validators: use ast.literal_eval (safer than eval)
def validate_attributes(attr_value):
    if pd.isna(attr_value):
        return False, "Attributes is blank"
    try:
        parsed = ast.literal_eval(str(attr_value))
    except Exception:
        return False, "Attributes value is not valid Python/JSON format"
    if parsed == []:
        return True, None
    if isinstance(parsed, list) and all(isinstance(d, dict) for d in parsed):
        for idx, d in enumerate(parsed):
            if not all(k in d for k in ["name", "group", "value"]):
                return False, f"Attributes dict missing required keys at index {idx}"
        return True, None
    return False, "Attributes is not in required list-of-dicts format"


def validate_features(features_value):
    if pd.isna(features_value):
        return False, "Features is blank"
    try:
        parsed = ast.literal_eval(str(features_value))
    except Exception:
        return False, "Features value is not valid Python/JSON format"
    if parsed == []:
        return True, None
    if isinstance(parsed, list) and all(isinstance(d, dict) for d in parsed):
        for idx, d in enumerate(parsed):
            if not all(k in d for k in ["text", "group"]):
                return False, f"Features dict missing required keys at index {idx}"
        return True, None
    return False, "Features is not in required list-of-dicts format"


def validate_scrape_metadata(meta_value, pdp_url):
    if pd.isna(meta_value):
        return False, "Scrape metadata is blank"
    try:
        parsed = ast.literal_eval(str(meta_value))
    except Exception:
        return False, "Scrape metadata not valid Python/JSON"
    if not isinstance(parsed, dict):
        return False, "Scrape metadata must be a dictionary"
    # required keys
    if not all(k in parsed for k in ("url", "breadcrumbs", "date_visited")):
        return False, "Scrape metadata missing required keys (url, breadcrumbs, date_visited)"
    # url must match pdp_url
    if pdp_url is not None and str(parsed.get("url", "")).strip() != str(pdp_url).strip():
        return False, "Scrape metadata url does not match pdp_url"

    breadcrumbs = parsed.get("breadcrumbs", [])
    if (not isinstance(breadcrumbs, list)) or (not breadcrumbs) or (not isinstance(breadcrumbs[0], dict)):
        return False, "Breadcrumbs must be a non-empty list of dicts"
    # require first breadcrumb name == home
    if breadcrumbs[0].get("name", "").strip().lower() != "home":
        return False, "Breadcrumbs must start with 'home'"

    # date_visited ISO format check
    try:
        datetime.strptime(parsed["date_visited"], "%Y-%m-%dT%H:%M:%S.%fZ")
    except Exception:
        return False, "date_visited is not in valid ISO 8601 format (YYYY-MM-DDTHH:MM:SS.sssZ)"
    return True, None


def validate_price(price_value):
    """Price must be non-empty list of dicts, or single call-for-price dict allowed."""
    if pd.isna(price_value):
        return False, "Price is blank"
    sval = str(price_value).strip()
    if sval in ("", "N/A"):
        return False, "Price is blank/N/A"
    try:
        parsed = ast.literal_eval(sval)
    except Exception:
        return False, "Price value is not valid Python/JSON format"
    if not isinstance(parsed, list) or len(parsed) == 0:
        return False, "Price must be a non-empty list of dictionaries"
    # special valid case: [{'min_qty': 1, 'price_string': 'Call for price'}]
    if (len(parsed) == 1 and isinstance(parsed[0], dict) and
            parsed[0].get("min_qty") == 1 and parsed[0].get("price_string") and
            str(parsed[0]["price_string"]).strip().lower() == "call for price"):
        return True, None
    for idx, item in enumerate(parsed):
        if not isinstance(item, dict):
            return False, f"Price item at index {idx} is not a dict"
        if 'price_string' in item.keys():
            if 'currency' in item.keys():
                return False, f"If 'call for price' in price_string, then 'currency' should not go."
        else:
            if not all(k in item for k in ("min_qty", "price", "currency")):
                return False, f"Price dict at index {idx} missing required keys"
            # numeric checks
            try:
                min_qty = float(item["min_qty"])
            except Exception:
                return False, f"min_qty not numeric at index {idx}"
            try:
                price = float(item["price"])
            except Exception:
                return False, f"price not numeric at index {idx}"
            if min_qty == 0:
                return False, f"min_qty cannot be 0 at index {idx}"
            if price == 0:
                return False, f"price cannot be 0 at index {idx}"
            # currency check
            if not item.get("currency") or str(item["currency"]).strip().lower() in ("none", ""):
                return False, f"currency missing/invalid at index {idx}"
    return True, None


def validate_assets(assets_value, main_image_value):
    # assets must be [] or list of dicts with required keys
    if pd.isna(assets_value):
        return False, "Assets is blank"
    sval = str(assets_value).strip()
    if sval in ("", "N/A"):
        return False, "Assets cannot be blank/N/A (should be [] if no assets)"
    try:
        parsed = ast.literal_eval(sval)
    except Exception:
        return False, "Assets value is not valid Python/JSON format"
    if parsed == []:
        return True, None
    if not isinstance(parsed, list):
        return False, "Assets must be a list"
    for idx, a in enumerate(parsed):
        if not isinstance(a, dict):
            return False, f"Asset at index {idx} is not a dict"
        if not all(k in a for k in ("name", "source", "sha256", "type", "media_type")):
            return False, f"Asset at index {idx} missing required keys"
        if "html" in str(a.get("media_type", "")).lower():
            return False, f"Asset media_type html not allowed at index {idx}"
        # check source not same as main_image.source (if main_image provided)
        if main_image_value and not pd.isna(main_image_value):
            try:
                mi = ast.literal_eval(str(main_image_value))
                if isinstance(mi, dict) and a.get("source") == mi.get("source"):
                    return False, f"Asset source matches main_image source at index {idx}"
            except Exception:
                # If main_image isn't a parsable dict, skip strict compare
                pass
    return True, None


def validate_main_image(main_image_value):
    # main_image may be blank (allowed); but if present must be dict with required keys and not html media_type
    if pd.isna(main_image_value) or str(main_image_value).strip() in ("", "N/A"):
        return True, None
    try:
        parsed = ast.literal_eval(str(main_image_value))
    except Exception:
        return False, "Main image value is not valid Python/JSON format"
    if not isinstance(parsed, dict):
        return False, "Main image must be a dictionary"
    required_keys = ("name", "source", "sha256", "type", "media_type")
    if not all(k in parsed for k in required_keys):
        return False, "Main image missing required keys"
    media_type = parsed.get("media_type")
    if media_type is None or str(media_type).strip() == "":
        return False, "Main image media_type cannot be None or empty"
    if "html" in str(media_type).lower():
        return False, "Main image media_type html not allowed"
    return True, None


# -------------------------
# Main run_qa function
# -------------------------

def run_qa(df: pd.DataFrame) -> pd.DataFrame:
    issues = []

    # compute static values if present
    vendor_static = df["vendor_name"].dropna().mode()[0] if "vendor_name" in df.columns and not df[
        "vendor_name"].dropna().empty else None
    uom_static = df["uom"].dropna().mode()[0] if "uom" in df.columns and not df["uom"].dropna().empty else None
    sku_unit_static = df["sku_unit"].dropna().mode()[0] if "sku_unit" in df.columns and not df[
        "sku_unit"].dropna().empty else None

    # create slug for duplicate detection
    def make_slug(row):
        sku = "" if pd.isna(row.get("sku")) else str(row.get("sku"))
        url = "" if pd.isna(row.get("pdp_url")) else str(row.get("pdp_url"))
        name = "" if pd.isna(row.get("name")) else str(row.get("name"))
        return f"{sku}&&{url}&&{name}"

    df["_slug"] = df.apply(make_slug, axis=1)
    duplicate_slugs = set(df[df.duplicated("_slug", keep=False)]["_slug"].tolist())

    for idx, row in df.iterrows():
        # Duplicate slug
        if row.get("_slug") in duplicate_slugs:
            add_issue(issues, row, "sku/pdp_url/name", "Duplicate combination of sku, pdp_url and name found")

        # Vendor name & PDP URL checks
        v = row.get("vendor_name")
        v_clean = str(v).replace(" ", "").lower() if v else ""
        vendor_static_clean = str(vendor_static).replace(" ", "").lower() if vendor_static else ""

        if v is None or str(v).strip().upper() in ("", "N/A"):
            add_issue(issues, row, "vendor_name", "Vendor name is blank or N/A")
        elif vendor_static and v_clean != vendor_static_clean:
            add_issue(issues, row, "vendor_name", f"Vendor name should be static '{vendor_static}'")

        url = row.get("pdp_url", "")
        if url is None or str(url).strip().upper() in ("", "N/A"):
            add_issue(issues, row, "pdp_url", "PDP URL is blank or N/A")
        else:
            s_url = str(url).strip().lower()
            if not s_url.startswith("https://"):
                add_issue(issues, row, "pdp_url", "URL does not start with https://")
            if len(s_url) > 300:
                add_issue(issues, row, "pdp_url", "URL length > 300 chars")
            if vendor_static and vendor_static_clean not in s_url.replace(" ", ""):
                add_issue(issues, row, "pdp_url", "Vendor name (without spaces) missing in URL")

        # sku checks
        sku = row.get("sku", "")
        if sku is None or str(sku).strip().upper() in ("", "N/A"):
            add_issue(issues, row, "sku", "SKU is blank or N/A")
        else:
            if len(str(sku)) > 50:
                add_issue(issues, row, "sku", "SKU length > 50 chars")

        # name checks
        name = row.get("name", "")
        if name is None or str(name).strip().upper() in ("", "N/A"):
            add_issue(issues, row, "name", "Name is blank or N/A")
        else:
            if contains_check_words(name):
                add_issue(issues, row, "name", "Name contains junk/HTML/CSS")
            if "   " in str(name):
                add_issue(issues, row, "name", "Name contains extra spaces")

                # description vs description_html
        desc_val = str(row.get("description", "")) if pd.notna(row.get("description")) else ""
        html_val = str(row.get("description_html", "")) if pd.notna(row.get("description_html")) else ""
        cleaned_html = clean_description_html(html_val)
        cleaned_html = clean_description_html(cleaned_html)
        if desc_val.strip().upper() == "N/A" or len(desc_val.strip()) == 1:
            add_issue(issues, row, "description", "Description should not be 'N/A' or only 1 char",
                      description=desc_val, cleaned_html=cleaned_html)
        if desc_val.strip() == "" and cleaned_html.strip() not in ["", "N/A"]:
            add_issue(issues, row, "description_html", "Description blank but description_html has content",
                      description=desc_val, cleaned_html=cleaned_html)
        if desc_val.strip() != "" and cleaned_html.strip() in ["", "N/A"]:
            add_issue(issues, row, "description_html", "Description has content but description_html is blank",
                      description=desc_val, cleaned_html=cleaned_html)
        if desc_val.strip() and cleaned_html.strip() and desc_val.strip() != cleaned_html.strip():
            add_issue(issues, row, "description_html",
                      "Mismatch after cleaning: Description and description_html differ",
                      description=desc_val, cleaned_html=cleaned_html)

        # attributes
        valid, msg = validate_attributes(row.get("attributes", ""))
        if not valid:
            add_issue(issues, row, "attributes", msg, description=row.get("attributes", ""))

        # features
        valid, msg = validate_features(row.get("features", ""))
        if not valid:
            add_issue(issues, row, "features", msg, description=row.get("features", ""))

        # _scrape_metadata
        valid, msg = validate_scrape_metadata(row.get("_scrape_metadata", ""), row.get("pdp_url", ""))
        if not valid:
            add_issue(issues, row, "_scrape_metadata", msg, description=row.get("_scrape_metadata", ""))

        # price
        valid, msg = validate_price(row.get("price", ""))
        if not valid:
            add_issue(issues, row, "price", msg, description=row.get("price", ""))

        # assets
        valid, msg = validate_assets(row.get("assets", ""), row.get("main_image", ""))
        if not valid:
            add_issue(issues, row, "assets", msg, description=row.get("assets", ""))

        # main_image
        valid, msg = validate_main_image(row.get("main_image", ""))
        if not valid:
            add_issue(issues, row, "main_image", msg, description=row.get("main_image", ""))

        # uom
        if "uom" in df.columns:
            if not row.get("uom") or str(row["uom"]).strip().upper() in ("", "N/A"):
                add_issue(issues, row, "uom", "UOM is blank or N/A")
            elif uom_static and str(row["uom"]) != str(uom_static):
                add_issue(issues, row, "uom", f"UOM should be static '{uom_static}'")

        # sku_unit
        if "sku_unit" in df.columns:
            if not row.get("sku_unit") or str(row["sku_unit"]).strip().upper() in ("", "N/A"):
                add_issue(issues, row, "sku_unit", "SKU Unit is blank or N/A")
            elif sku_unit_static and str(row["sku_unit"]) != str(sku_unit_static):
                add_issue(issues, row, "sku_unit", f"SKU Unit should be static '{sku_unit_static}'")

        # sku_quantity
        if "sku_quantity" in df.columns:
            if not row.get("sku_quantity") or str(row["sku_quantity"]).strip().upper() in ("", "N/A", "0", "0.0"):
                add_issue(issues, row, "sku_quantity", "SKU Quantity is blank, N/A, or 0")

        # quantity_increment
        if "quantity_increment" in df.columns:
            if not row.get("quantity_increment") or str(row["quantity_increment"]).strip().upper() in ("", "N/A", "0",
                                                                                                       "0.0"):
                add_issue(issues, row, "quantity_increment", "Quantity Increment is blank, N/A, or 0")

        # available_to_checkout
        if "available_to_checkout" in df.columns:
            if str(row.get("available_to_checkout", "")).strip().lower() not in ("true", "false"):
                add_issue(issues, row, "available_to_checkout", "Invalid value (must be true/false)")

        # in_stock
        if "in_stock" in df.columns:
            if str(row.get("in_stock", "")).strip().lower() not in ("true", "false"):
                add_issue(issues, row, "in_stock", "Invalid value (must be true/false)")

        # manufacturer
        if "manufacturer" in df.columns:
            if not row.get("manufacturer") or str(row["manufacturer"]).strip().upper() in ("", "N/A"):
                add_issue(issues, row, "manufacturer", "Manufacturer is blank or N/A")

    # final DF
    return pd.DataFrame(issues, columns=[
        "sr.no", "sku", "pdp_url", "name", "column", "issue", "value", "description", "removes_description_html"
    ])


app = FastAPI(title="ICS QA Checker API")


@app.post("/run_qa/")
async def run_qa_api(file: UploadFile = File(...), output_format: str = "xlsx"):
    """
    Upload an Excel file and run QA checks.
    Returns QA report as Excel or CSV.
    """
    if not file.filename.endswith(".xlsx"):
        return {"error": "Only .xlsx files are supported"}

    try:
        df = pd.read_excel(file.file, engine="openpyxl")
    except Exception as e:
        return {"error": f"Error reading Excel file: {e}"}

    # Run QA
    report = run_qa(df)

    if report.empty:
        report = report.where(pd.notna(report), '')
        return {"message": "No issues found"}

    # Convert to requested format
    output_buffer = io.BytesIO()
    filename = ""
    if output_format.lower() == "csv":
        report.to_csv(output_buffer, index=False)
        output_buffer.seek(0)
        filename = "qa_report.csv"
        return StreamingResponse(
            output_buffer,
            media_type="text/csv",
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )
    else:  # default Excel
        report.to_excel(output_buffer, index=False, engine="openpyxl")
        output_buffer.seek(0)
        filename = "qa_report.xlsx"
        return StreamingResponse(
            output_buffer,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )


@app.get("/")
def read_root():
    return {"message": "ICS QA Checker API is running. Use POST /run_qa/ to upload an Excel file."}


if __name__ == "__main__":
    import uvicorn

    uvicorn.run("ics_qa_api:app", host="172.28.148.63", port=4004, workers=16)