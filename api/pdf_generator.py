import io
import math
import os
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import inch
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# ─────────────────────────────────────────────
# FONT SETUP
# ─────────────────────────────────────────────
# Adjust font directory relative to this file's location (api folder -> parent -> fonts)
_FONT_DIR = os.path.join(os.path.dirname(os.path.dirname(__file__)), "fonts")

try:
    pdfmetrics.registerFont(TTFont("Arial",           f"{_FONT_DIR}/arial.ttf"))
    pdfmetrics.registerFont(TTFont("Arial-Bold",      f"{_FONT_DIR}/arialbd.ttf"))
    pdfmetrics.registerFont(TTFont("Arial-Italic",    f"{_FONT_DIR}/ariali.ttf"))
    pdfmetrics.registerFont(TTFont("Arial-BoldItalic",f"{_FONT_DIR}/arialbi.ttf"))
except Exception as e:
    print(f"Failed to load fonts from {_FONT_DIR}. Error: {e}")

BASE_FONT      = "Arial"
BOLD_FONT      = "Arial-Bold"
ITALIC_FONT    = "Arial-Italic"
BASE_FONT_SIZE = 10          # pt  — all body text

# ─────────────────────────────────────────────
# FORMATTING HELPERS
# ─────────────────────────────────────────────

def format_number(value, with_dollar=False):
    if pd.isna(value):
        return ""
    if not isinstance(value, (int, float)):
        return str(value)

    abs_val = abs(value)
    if with_dollar:
        if value == 0:
            return "$ -"
        if abs_val < 0.01:
            mag = math.floor(math.log10(abs_val))
            dec = min(-mag + 1, 15)
            s   = f"{abs_val:.{dec}f}".rstrip("0").rstrip(".")
            return f"$ ({s})" if value < 0 else f"$ {s}"
        if value < 0:
            return f"$ ({abs_val:,.2f})"
        return f"$ {value:,.2f}"
    else:
        if value == 0:
            return "-"
        if abs_val < 0.01:
            mag = math.floor(math.log10(abs_val))
            dec = min(-mag + 1, 15)
            s   = f"{abs_val:.{dec}f}".rstrip("0").rstrip(".")
            return f"({s})" if value < 0 else s
        if value < 0:
            return f"({abs_val:,.2f})"
        return f"{value:,.2f}"

def format_value(value, is_currency=False, with_dollar=False):
    if pd.isna(value):
        return ""
    if isinstance(value, (int, float)):
        return format_number(value, with_dollar=with_dollar and is_currency)
    return str(value)

def is_currency_column(col_name):
    keywords = ["amount", "proceeds", "gain", "loss", "value", "total", "basis", "usd"]
    return any(k in str(col_name).lower() for k in keywords)

def get_alignment(col_name):
    return "center"

# ─────────────────────────────────────────────
# DATA PREPARATION
# ─────────────────────────────────────────────

_FOOTER_PREFIXES = ("Source:", "Notes:", "<A>", "<B>", "<C>", "<D>")

def _is_footer_row(row):
    first = row.iloc[0]
    if pd.isna(first):
        return False
    return str(first).strip().startswith(_FOOTER_PREFIXES)

def prepare_df(file_obj, sheet):
    file_obj.seek(0)
    df = pd.read_excel(file_obj, sheet_name=sheet)
    df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed")]
    df = df.dropna(axis=1, how="all")
    for col in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[col]):
            df[col] = df[col].dt.strftime("%m/%d/%Y")

    if "income summary" in str(sheet).strip().lower():
        for col in df.columns:
            if "type" in str(col).strip().lower():
                def format_type_col(x):
                    if pd.isna(x):
                        return x
                    try:
                        return str(int(float(x)))
                    except (ValueError, TypeError):
                        return str(x)
                df[col] = df[col].apply(format_type_col)

    footer_texts, data_indices = [], []
    for idx, row in df.iterrows():
        if _is_footer_row(row):
            footer_texts.append(str(row.iloc[0]).strip())
        else:
            data_indices.append(idx)

    data_df = df.loc[data_indices].copy()
    data_df.name = sheet
    return data_df, footer_texts

def _is_total_row(row):
    first = str(row.iloc[0]).lower().strip()
    if "total" in first or "net income" in first or "net loss" in first:
        return True
    if first == "net":
        return True
    if pd.isna(row.iloc[0]) and row.count() > 0:
        return True
    return False

def _should_underline(val, i):
    if pd.isna(val) or str(val).strip() == "": return False
    if i == 0: return False
    if isinstance(val, (int, float)): return True
    if any(c.isdigit() for c in str(val)): return True
    return False

# ─────────────────────────────────────────────
# LAYOUT CONSTANTS
# ─────────────────────────────────────────────

_BODY_TOP_OFFSET = 1.20 * inch
_BODY_BOTTOM     = 0.65 * inch

# ─────────────────────────────────────────────
# PAGE HEADER/FOOTER
# ─────────────────────────────────────────────

def create_header(c, width, height, sheet_name, author_name, year):
    c.setFont(BOLD_FONT, 10)
    c.drawString(0.5 * inch, height - 0.50 * inch, str(author_name))
    c.drawString(0.5 * inch, height - 0.65 * inch, str(year))

    c.setFont(ITALIC_FONT, 10)
    c.setFillColorRGB(1, 0, 0)
    c.drawRightString(width - 0.5 * inch, height - 0.50 * inch, "Tentative & Preliminary")
    c.drawRightString(width - 0.5 * inch, height - 0.65 * inch, "Confidential Work Product")
    c.setFillColorRGB(0, 0, 0)

    exhibit_text = f"Exhibit : {sheet_name}"
    exhibit_w    = c.stringWidth(exhibit_text, BOLD_FONT, 10)
    exhibit_y    = height - 0.85 * inch
    exhibit_x    = width - 0.5 * inch

    c.setFont(BOLD_FONT, 10)
    c.drawRightString(exhibit_x, exhibit_y, exhibit_text)
    c.setLineWidth(1)
    c.line(exhibit_x - exhibit_w, exhibit_y - 2, exhibit_x, exhibit_y - 2)

def add_footer(c, width, page_num, total_pages, file_name):
    c.setLineWidth(0.5)
    c.line(0.5 * inch, 0.57 * inch, width - 0.5 * inch, 0.57 * inch)
    c.setFont(BOLD_FONT, 9)
    c.drawString(0.5 * inch,        0.40 * inch, "File : Workpapers - Crypto Calculations")
    c.drawCentredString(width / 2,  0.40 * inch, f"Page {page_num} of {total_pages}")
    c.drawRightString(width - 0.5 * inch, 0.40 * inch,
                      f"Date: {datetime.now().strftime('%m/%d/%Y')}")

# ─────────────────────────────────────────────
# COLUMN WIDTH & TABLES
# ─────────────────────────────────────────────

def calculate_col_widths(df, c):
    widths = []
    first_seen = {col: False for col in df.columns}
    for col in df.columns:
        widths.append(c.stringWidth(str(col), BOLD_FONT, BASE_FONT_SIZE))

    for _, row in df.iterrows():
        if row.isnull().all(): continue
        is_total = _is_total_row(row)
        for i, val in enumerate(row):
            col = df.columns[i]
            is_curr = is_currency_column(str(col))
            use_dollar = is_total or (not first_seen[col])
            text = format_value(val, is_curr, with_dollar=use_dollar)
            
            if text and is_curr and not is_total:
                first_seen[col] = True
                
            w = c.stringWidth(text, BASE_FONT, BASE_FONT_SIZE)
            if w > widths[i]:
                widths[i] = w

    return [w + 14 for w in widths]

def fit_widths(col_widths, page_width):
    available = page_width - 1.0 * inch
    total     = sum(col_widths)
    if total <= available:
        return col_widths, 1.0
    scale = available / total
    return [w * scale for w in col_widths], scale

def draw_footer_texts(c, footer_texts, x_start, y, max_width, font_scale):
    if not footer_texts:
        return y
    fs     = max(7, 8 * font_scale)
    line_h = fs + 3
    y     -= 10
    for text in footer_texts:
        words, line = text.split(), ""
        for word in words:
            candidate = (line + " " + word).strip()
            if c.stringWidth(candidate, BASE_FONT, fs) <= max_width:
                line = candidate
            else:
                if line:
                    c.setFont(BASE_FONT, fs)
                    c.drawString(x_start, y, line)
                    y -= line_h
                line = word
        if line:
            c.setFont(BASE_FONT, fs)
            c.drawString(x_start, y, line)
            y -= line_h
        y -= 3
    return y

def count_sheet_pages(df, width, height, measuring_canvas):
    raw   = calculate_col_widths(df, measuring_canvas)
    _, fs = fit_widths(raw, width)
    lh    = max(10, BASE_FONT_SIZE * 1.4 * fs)
    hdr_h = lh + 4

    BODY_TOP    = height - _BODY_TOP_OFFSET
    BODY_BOTTOM = _BODY_BOTTOM

    y, pages = BODY_TOP - hdr_h, 1
    for _, row in df.iterrows():
        if row.isnull().all():
            y -= 6 * fs; continue
        is_total = _is_total_row(row)
        needed = lh + (12 * fs if is_total else 0)
        if y - needed < BODY_BOTTOM:
            pages += 1
            y = BODY_TOP - hdr_h
        y -= needed
    return pages

def draw_table(c, df, footer_texts, width, height,
               file_name, start_page_num, total_pages, author_name, year):
    BODY_TOP    = height - _BODY_TOP_OFFSET
    BODY_BOTTOM = _BODY_BOTTOM

    raw_widths          = calculate_col_widths(df, c)
    col_widths, font_scale = fit_widths(raw_widths, width)
    table_width         = sum(col_widths)

    available = width - 1.0 * inch
    x_start   = (width - table_width) / 2 if table_width < available else 0.5 * inch

    fs      = max(6, BASE_FONT_SIZE * font_scale)
    hdr_fs  = fs
    lh      = max(10, fs * 1.4)
    page_num = start_page_num

    def draw_col_headers(y_top):
        box_y = y_top - 4
        box_h = lh + 2
        text_y = box_y + box_h / 2 - hdr_fs * 0.30

        c.setFont(BOLD_FONT, hdr_fs)
        c.setLineWidth(1.2)
        c.rect(x_start, box_y, table_width, box_h)
        c.setLineWidth(0.5)
        cur_x = x_start
        for i, col in enumerate(df.columns):
            if i > 0:
                c.line(cur_x, box_y, cur_x, box_y + box_h)
            c.drawCentredString(cur_x + col_widths[i] / 2, text_y, str(col))
            cur_x += col_widths[i]
        return y_top - (lh + 6)

    y = draw_col_headers(BODY_TOP)
    first_seen = {col: False for col in df.columns}

    for _, row in df.iterrows():
        if row.isnull().all():
            y -= 6 * font_scale
            continue

        is_total  = _is_total_row(row)
        extra_gap = 4 * font_scale if is_total else 0
        needed = lh + (12 * font_scale if is_total else 0)

        if y - needed < BODY_BOTTOM:
            add_footer(c, width, page_num, total_pages, file_name)
            c.showPage()
            c.setPageSize((width, height))
            page_num += 1
            create_header(c, width, height, df.name, author_name, year)
            y = draw_col_headers(BODY_TOP)

        if is_total:
            y -= extra_gap
            line_y = y + fs + 2
            c.setLineWidth(0.75)
            cur_x = x_start
            for i, val in enumerate(row):
                text = format_value(val, is_currency_column(str(df.columns[i])), with_dollar=True)
                if _should_underline(val, i):
                    c.line(cur_x + 1, line_y, cur_x + col_widths[i] - 1, line_y)
                cur_x += col_widths[i]
        else:
            y -= extra_gap

        row_baseline = y
        c.setFont(BOLD_FONT if is_total else BASE_FONT, fs)

        cur_x = x_start
        for i, val in enumerate(row):
            col     = df.columns[i]
            is_curr = is_currency_column(str(col))
            align   = get_alignment(col)

            use_dollar = is_total or (not first_seen[col])
            text = format_value(val, is_curr, with_dollar=use_dollar)

            if text and is_curr and not is_total:
                first_seen[col] = True

            if align == "right":
                c.drawRightString(cur_x + col_widths[i] - 4, y, text)
            elif align == "center":
                c.drawCentredString(cur_x + col_widths[i] / 2, y, text)
            else:
                c.drawString(cur_x + 4, y, text)
            cur_x += col_widths[i]

        if is_total:
            dl_y1 = row_baseline - 3
            dl_y2 = dl_y1 - 2
            c.setLineWidth(0.5)

            cur_x = x_start
            for i, val in enumerate(row):
                text = format_value(val, is_currency_column(str(df.columns[i])), with_dollar=True)
                if _should_underline(val, i):
                    c.line(cur_x + 1, dl_y1, cur_x + col_widths[i] - 1, dl_y1)
                    c.line(cur_x + 1, dl_y2, cur_x + col_widths[i] - 1, dl_y2)
                cur_x += col_widths[i]

        y -= lh
        if is_total:
            y -= 8 * font_scale

    draw_footer_texts(c, footer_texts, x_start, y, table_width, font_scale)
    add_footer(c, width, page_num, total_pages, file_name)
    return page_num + 1

# ─────────────────────────────────────────────
# MAIN CONVERSION
# ─────────────────────────────────────────────

def excel_to_pdf(file_obj, file_name, author_name="Frank Varnuska", year="2025"):
    file_obj.seek(0)
    workbook     = load_workbook(file_obj)
    sheet_names  = workbook.sheetnames

    _buf        = io.BytesIO()
    measuring_c = canvas.Canvas(_buf, pagesize=A4)
    all_data, total_pages = [], 0

    for sheet in sheet_names:
        data_df, footer_texts = prepare_df(file_obj, sheet)
        
        raw_widths = calculate_col_widths(data_df, measuring_c)
        if sum(raw_widths) * 0.6 > (A4[0] - 1.0 * inch):
            sheet_width, sheet_height = A4[1], A4[0]
        else:
            sheet_width, sheet_height = A4[0], A4[1]
            
        pages = count_sheet_pages(data_df, sheet_width, sheet_height, measuring_c)
        all_data.append((data_df, footer_texts, sheet_width, sheet_height))
        total_pages += pages

    out_pdf = io.BytesIO()
    c        = canvas.Canvas(out_pdf, pagesize=A4)
    page_num = 1

    for idx, (data_df, footer_texts, sheet_width, sheet_height) in enumerate(all_data):
        c.setPageSize((sheet_width, sheet_height))
        create_header(c, sheet_width, sheet_height, data_df.name, author_name, year)
        page_num = draw_table(c, data_df, footer_texts, sheet_width, sheet_height,
                              file_name, page_num, total_pages, author_name, year)
        if idx < len(all_data) - 1:
            c.showPage()

    c.save()
    out_pdf.seek(0)
    return out_pdf.getvalue()
