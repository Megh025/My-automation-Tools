import os
from pathlib import Path
from typing import Any, List
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# ----------------------------
# CONFIG: list of junk/HTML-like entities to detect
# ----------------------------
CHECK_WORDS = [
    "&amp", "&lt", "&nbsp", "&quot", "&deg", "&#", "</", "&reg", "<br",
    "<sup", "&apos", "&plus", "&gt;", "&apos;", "<frame>", "<span>",
    "<style>", "<p>", "<footer>", "\u2009", "\xa0",

    # CSS Properties (with colons)
    "accent-color:", "align-content:", "align-items:", "align-self:",
    "alignment-baseline:", "all:", "animation:", "animation-delay:", "animation-direction:", "animation-duration:",
    "animation-fill-mode:", "animation-iteration-count:", "animation-name:", "animation-play-state:",
    "animation-timing-function:", "appearance:", "aspect-ratio:", "backdrop-filter:",
    "backface-visibility:", "background:", "background-attachment:", "background-blend-mode:",
    "background-clip:", "background-color:", "background-image:", "background-origin:",
    "background-position:", "background-position-x:", "background-position-y:",
    "background-repeat:", "background-size:", "block-size:", "border:", "border-block:",
    "border-block-color:", "border-block-end:", "border-block-end-color:", "border-block-end-style:",
    "border-block-end-width:", "border-block-start:", "border-block-start-color:",
    "border-block-start-style:", "border-block-start-width:", "border-block-style:",
    "border-block-width:", "border-bottom-color:", "border-bottom-left-radius:",
    "border-bottom-right-radius:", "border-bottom-style:", "border-bottom-width:",
    "border-collapse:", "border-color:", "border-image:", "border-image-outset:",
    "border-image-repeat:", "border-image-slice:", "border-image-source:", "border-image-width:",
    "border-inline:", "border-inline-color:", "border-inline-end:", "border-inline-end-color:",
    "border-inline-end-style:", "border-inline-end-width:", "border-inline-start:",
    "border-inline-start-color:", "border-inline-start-style:", "border-inline-start-width:",
    "border-inline-style:", "border-inline-width:", "border-radius:", "border-right-color:",
    "border-right-style:", "border-right-width:", "border-spacing:", "border-start-end-radius:",
    "border-start-start-radius:", "border-style:", "border-top-color:", "border-top-left-radius:",
    "border-top-right-radius:", "border-top-style:", "border-top-width:", "border-width:",
    "bottom:", "box-decoration-break:", "box-shadow:", "box-sizing:", "break-after:",
    "break-before:", "break-inside:", "caption-side:", "caret-color:", "clear:", "clip-path:",
    "clip:", "color:", "color-scheme:", "column-count:", "column-fill:", "column-gap:",
    "column-rule:", "column-rule-color:", "column-rule-style:", "column-rule-width:", "column-span:",
    "column-width:", "columns:", "content:", "counter-increment:", "counter-reset:",
    "counter-set:", "cursor:", "direction:", "display:", "empty-cells:", "filter:", "flex:",
    "flex-basis:", "flex-direction:", "flex-flow:", "flex-grow:", "flex-shrink:", "flex-wrap:",
    "float:", "font:", "font-family:", "font-feature-settings:", "font-kerning:",
    "font-palette-values:", "@font-face:", "font-size:", "font-size-adjust:", "font-stretch:",
    "font-style:", "font-variant:", "font-variant-caps:", "font-weight:", "gap:", "grid:",
    "grid-area:", "grid-auto-columns:", "grid-auto-flow:", "grid-auto-rows:", "grid-column:",
    "grid-column-end:", "grid-column-start:", "grid-row:", "grid-row-end:", "grid-row-start:",
    "grid-template:", "grid-template-areas:", "grid-template-columns:", "grid-template-rows:",
    "hanging-punctuation:", "height:", "hyphens:", "hyphenate-character:", "image-rendering:",
    "@import:", "initial-letter:", "inline-size:", "inset:", "inset-block:", "inset-block-end:",
    "inset-block-start:", "inset-inline:", "inset-inline-end:", "inset-inline-start:", "isolation:",
    "justify-content:", "justify-items:", "justify-self:", "@keyframes:", "@layer:", "left:",
    "letter-spacing:", "line-height:", "list-style:", "list-style-image:", "list-style-position:",
    "list-style-type:", "margin:", "margin-block:", "margin-block-end:", "margin-block-start:",
    "margin-bottom:", "margin-inline:", "margin-inline-end:", "margin-inline-start:", "margin-left:",
    "margin-right:", "margin-top:", "marker:", "marker-end:", "marker-mid:", "marker-start:",
    "mask:", "mask-clip:", "mask-composite:", "mask-image:", "mask-mode:", "mask-origin:",
    "mask-position:", "mask-repeat:", "mask-size:", "mask-type:", "max-block-size:", "max-height:",
    "max-inline-size:", "max-width:", "@media:", "min-block-size:", "min-height:", "min-inline-size:",
    "min-width:", "mix-blend-mode:", "@namespace:", "object-fit:", "object-position:", "offset:",
    "offset-anchor:", "offset-distance:", "offset-path:", "offset-position:", "offset-rotate:",
    "opacity:", "order:", "orphans:", "outline:", "outline-color:", "outline-offset:", "outline-style:",
    "outline-width:", "overflow:", "overflow-anchor:", "overflow-wrap:", "overflow-x:", "overflow-y:",
    "overscroll-behavior:", "overscroll-behavior-block:", "overscroll-behavior-inline:",
    "overscroll-behavior-x:", "overscroll-behavior-y:", "padding:", "padding-block:",
    "padding-block-end:", "padding-block-start:", "padding-bottom:", "padding-inline:",
    "padding-inline-end:", "padding-inline-start:", "padding-left:", "padding-right:", "padding-top:",
    "page-break-after:", "page-break-before:", "page-break-inside:", "@page:", "paint-order:",
    "perspective:", "perspective-origin:", "place-content:", "place-items:", "place-self:",
    "pointer-events:", "position:", "@property:", "quotes:", "resize:", "right:", "rotate:",
    "row-gap:", "scale:", "@scope:", "scroll-behavior:", "scroll-margin:", "scroll-margin-block:",
    "scroll-margin-block-end:", "scroll-margin-block-start:", "scroll-margin-bottom:",
    "scroll-margin-inline:", "scroll-margin-inline-end:", "scroll-margin-inline-start:",
    "scroll-margin-left:", "scroll-margin-right:", "scroll-margin-top:", "scroll-padding:",
    "scroll-padding-block:", "scroll-padding-block-end:", "scroll-padding-block-start:",
    "scroll-padding-bottom:", "scroll-padding-inline:", "scroll-padding-inline-end:",
    "scroll-padding-inline-start:", "scroll-padding-left:", "scroll-padding-right:", "scroll-padding-top:",
    "scroll-snap-align:", "scroll-snap-stop:", "scroll-snap-type:", "scrollbar-color:", "shape-outside:",
    "@supports:", "tab-size:", "table-layout:", "text-align:", "text-align-last:",
    "text-decoration:", "text-decoration-color:", "text-decoration-line:", "text-decoration-style:",
    "text-decoration-thickness:", "text-emphasis:", "text-emphasis-color:", "text-emphasis-position:",
    "text-emphasis-style:", "text-indent:", "text-justify:", "text-orientation:", "text-overflow:",
    "text-shadow:", "text-transform:", "text-underline-offset:", "text-underline-position:", "top:",
    "transform:", "transform-origin:", "transform-style:", "transition:", "transition-delay:",
    "transition-duration:", "transition-property:", "transition-timing-function:", "translate:",
    "unicode-bidi:", "user-select:", "vertical-align:", "visibility:", "white-space:", "widows:",
    "width:", "word-break:", "word-spacing:", "word-wrap:", "writing-mode:", "z-index:", "zoom:"
]

# ----------------------------
# Helper functions
# ----------------------------
def contains_check_words(cell: Any) -> bool:
    """Return True if any junk word is found in the cell."""
    if pd.isna(cell):
        return False
    cell_str = str(cell)
    # case-sensitive matching as the CHECK_WORDS list contains case-sensitive tokens like "&amp"
    return any(word in cell_str for word in CHECK_WORDS)


def extract_junk_words(cell: Any) -> List[str]:
    """Return a list of junk words found in the cell (may contain duplicates if not deduped by caller)."""
    if pd.isna(cell):
        return []
    cell_str = str(cell)
    found = [word for word in CHECK_WORDS if word in cell_str]
    return found


# ----------------------------
# Core processing
# ----------------------------
def check_html_entities(input_file: str) -> str:
    """
    Process a single Excel file and save the result with _checked.xlsx and red highlights.
    Adds two columns:
      - Junk_Characters_Extracted : comma-separated list of detected junk words in that row
      - Junk_Character_Found      : True/False
    """
    # Read Excel file with pandas
    df = pd.read_excel(input_file, engine='openpyxl')

    if df.empty:
        print(f"⚠️  File '{input_file}' has no data. Skipping.")
        return ""

    # Number of original data columns (so we don't scan the new summary columns while highlighting)
    original_col_count = df.shape[1]

    # NEW: Extract junk characters per row (scan only original columns)
    def extract_junk_for_row(row) -> str:
        junk_set = set()
        for i in range(original_col_count):
            cell = row.iloc[i]
            for junk in extract_junk_words(cell):
                junk_set.add(junk)
        if not junk_set:
            return ""
        # sort for deterministic order
        return ", ".join(sorted(junk_set))

    df['Junk_Characters_Extracted'] = df.apply(extract_junk_for_row, axis=1)
    df['Junk_Character_Found'] = df['Junk_Characters_Extracted'].apply(lambda x: bool(str(x).strip()))

    # Output file path
    output_file = str(Path(input_file).with_suffix('')) + "_checked.xlsx"

    # Save DataFrame temporarily to apply formatting later
    df.to_excel(output_file, index=False, engine='openpyxl')

    # Load workbook with openpyxl for cell formatting
    wb = load_workbook(output_file)
    ws = wb.active

    # Define red fill style (for highlighting cells containing junk)
    red_fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")

    # Iterate through original data cells and highlight any cell that contains junk words
    for row_idx in range(len(df)):
        for col_idx in range(original_col_count):
            cell_value = df.iat[row_idx, col_idx]
            if extract_junk_words(cell_value):
                excel_cell = ws.cell(row=row_idx + 2, column=col_idx + 1)  # +2 because openpyxl rows start at 1 and header occupies row 1
                excel_cell.fill = red_fill

    # Optionally, highlight the summary column "Junk_Characters_Extracted" where non-empty
    summary_col_index = original_col_count + 1  # 1-based index of the 'Junk_Characters_Extracted' column in the Excel
    for row_idx in range(len(df)):
        if df.at[row_idx, 'Junk_Characters_Extracted']:
            excel_cell = ws.cell(row=row_idx + 2, column=summary_col_index)
            excel_cell.fill = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")  # yellow for summary cell

    # Save the final workbook with formatting
    wb.save(output_file)

    print(f"✅ Processed: {input_file} -> {output_file}")
    return output_file


def process_folder(folder_path: str):
    """Process all .xlsx files in the given folder."""
    folder = Path(folder_path)
    if not folder.exists() or not folder.is_dir():
        print(f"❌ Folder not found: {folder_path}")
        return

    files = [str(p) for p in folder.glob("*.xlsx") if not p.name.endswith("_checked.xlsx")]
    if not files:
        print("❌ No .xlsx files found in the folder.")
        return

    print(f"📁 Found {len(files)} Excel file(s). Processing...")
    for file in files:
        try:
            check_html_entities(file)
        except Exception as e:
            print(f"⚠️ Error processing {file}: {e}")

    print("\n✅ All files processed.")


# ----------------------------
# Entry point
# ----------------------------
if __name__ == "__main__":
    # Example usage: update this path to the folder where your .xlsx files are stored
    folder_to_check = r"E:\junk_charcter_check_input"
    process_folder(folder_to_check)
