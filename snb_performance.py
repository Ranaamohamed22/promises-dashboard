"""Independent SNB performance report: portfolio treatment and daily payments."""
from datetime import datetime
from hashlib import sha256
from io import BytesIO
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from snb_portfolio_tab import build_portfolio_summary, write_portfolio_sheet


PORTFOLIO_REQUIRED = ("Account Number", "مبلغ المعالجة")
PORTFOLIO_STATUS_COLUMNS = (
    "حالة المعالجة - التمويل",
)
PAYMENTS_REQUIRED = (
    "Customer Account Number", "Payment", "Date of Creation"
)


def _account_key(value):
    """Normalize matching keys without stripping meaningful leading zeros."""
    if pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, int):
        return str(value)
    value = str(value).strip()
    if value.endswith(".0") and value[:-2].isdigit():
        return value[:-2]
    return value


def _amounts(series, label):
    text = series.astype("string").str.strip()
    text = text.str.replace(",", "", regex=False).str.replace("٬", "", regex=False)
    empty = text.isna() | text.eq("")
    numeric = pd.to_numeric(text.mask(empty), errors="coerce")
    bad = ~empty & numeric.isna()
    if bad.any():
        raise ValueError(
            f"عمود {label} يحتوي على {int(bad.sum())} قيمة غير رقمية. "
            "راجعي القيم قبل تشغيل التقرير."
        )
    return numeric.fillna(0).astype(float)


def _creation_dates(series):
    """Handle Excel dates, Excel serials, and common text date formats."""
    def parse(value):
        if pd.isna(value) or str(value).strip() == "":
            return pd.NaT
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            if 20000 <= float(value) <= 90000:
                return pd.Timestamp("1899-12-30") + pd.to_timedelta(
                    float(value), unit="D"
                )
        raw = str(value).strip()
        if raw.isdigit() and len(raw) == 5 and 20000 <= int(raw) <= 90000:
            return pd.Timestamp("1899-12-30") + pd.to_timedelta(
                int(raw), unit="D"
            )
        return pd.to_datetime(value, errors="coerce", dayfirst=True)
    return series.map(parse)


def _export_excel(df, sheet_name, highlight_payment_treated=False):
    stream = BytesIO()
    df.to_excel(stream, sheet_name=sheet_name, index=False, engine="openpyxl")
    stream.seek(0)
    book = load_workbook(stream)
    sheet = book.active
    sheet.sheet_view.rightToLeft = False
    sheet.freeze_panes = "A2"
    if sheet.max_column:
        sheet.auto_filter.ref = (
            f"A1:{get_column_letter(sheet.max_column)}{max(sheet.max_row, 1)}"
        )
    header_fill = PatternFill("solid", fgColor="1F4373")
    green_fill = PatternFill("solid", fgColor="E2F3E5")
    for cell in sheet[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        # pandas assigns placeholder names to blank Excel header cells.
        if isinstance(cell.value, str) and cell.value.startswith("Unnamed: "):
            cell.value = None
    sheet.row_dimensions[1].height = 26
    for col_index in range(1, sheet.max_column + 1):
        col_letter = get_column_letter(col_index)
        values = [
            len(str(sheet.cell(row, col_index).value or ""))
            for row in range(1, min(sheet.max_row, 50) + 1)
        ]
        sheet.column_dimensions[col_letter].width = min(
            42, max(14, (max(values) if values else 14) + 3)
        )
    if highlight_payment_treated and "نوع المعالجة" in df.columns:
        type_column = list(df.columns).index("نوع المعالجة") + 1
        for row_index in range(2, sheet.max_row + 1):
            cell = sheet.cell(row_index, type_column)
            if cell.value == "المعالج بالسداد":
                cell.fill = green_fill
    output = BytesIO()
    for ws in book.worksheets:
        ws.sheet_view.rightToLeft = False
    book.save(output)
    return output.getvalue()


def build_snb_performance(portfolio_bytes, payments_bytes):
    """Build solely from the latest uploaded byte snapshots; never read old files."""
    portfolio = pd.read_excel(BytesIO(portfolio_bytes), dtype=object)
    payments = pd.read_excel(BytesIO(payments_bytes), dtype=object)
    for name, frame, required in (
        ("المحفظة", portfolio, PORTFOLIO_REQUIRED),
        ("السدادات", payments, PAYMENTS_REQUIRED),
    ):
        missing = [col for col in required if col not in frame.columns]
        if missing:
            raise ValueError(
                f"ملف {name} ناقص منه الأعمدة الأساسية: " + "، ".join(missing)
            )
    if "نوع المعالجة" in portfolio.columns:
        raise ValueError(
            "المحفظة تحتوي بالفعل على عمود «نوع المعالجة»؛ "
            "ارفعي المحفظة الأصلية قبل إنشاء التقرير."
        )

    # The portfolio processing status is the unprefixed column. Do not use
    # Claim/حالة المعالجة - التمويل (a different field in payment exports).
    status_column = next(
        (col for col in PORTFOLIO_STATUS_COLUMNS if col in portfolio.columns),
        None,
    )
    if status_column is None:
        raise ValueError(
            "ملف المحفظة ناقص منه عمود حالة المعالجة: "
            + " أو ".join(PORTFOLIO_STATUS_COLUMNS)
        )

    account_keys = portfolio["Account Number"].map(_account_key)
    payment_keys = payments["Customer Account Number"].map(_account_key)
    paid = _amounts(payments["Payment"], "Payment")
    status = (
        portfolio[status_column].astype("string").fillna("")
        .str.replace(r"[\u200f\u200e\u200b]", "", regex=True)
        .str.strip()
    )
    original_mask = status.isin(("معالج", "المعالج"))
    untreated_mask = status.isin(("غير معالج", "غير المعالج"))

    # Original processed accounts are included regardless of their amount cells.
    # Untreated rows with missing/non-numeric amounts cannot be safely compared:
    # never treat them as zero, and report their actual values from this upload.
    untreated_amount_text = (
        portfolio.loc[untreated_mask, "مبلغ المعالجة"]
        .astype("string").str.strip()
        .str.replace(",", "", regex=False)
        .str.replace("٬", "", regex=False)
    )
    untreated_amount_numeric = pd.to_numeric(
        untreated_amount_text, errors="coerce"
    )
    invalid_treatment_mask = untreated_amount_numeric.isna()
    invalid_treatment_rows = [
        int(idx) + 2
        for idx in untreated_amount_numeric.index[invalid_treatment_mask]
    ]
    invalid_treatment_values = [
        str(value) if pd.notna(value) else "(فارغ)"
        for value in portfolio.loc[
            untreated_amount_numeric.index[invalid_treatment_mask],
            "مبلغ المعالجة",
        ].head(5)
    ]
    treatment_amount = pd.Series(float("nan"), index=portfolio.index)
    treatment_amount.loc[untreated_mask] = untreated_amount_numeric.astype(float)
    totals = (
        pd.DataFrame({"account": payment_keys, "amount": paid})
        .query("account != ''")
        .groupby("account", sort=False)["amount"].sum()
    )
    collected_by_account = account_keys.map(totals).fillna(0)
    paid_mask = (
        untreated_mask
        & collected_by_account.gt(0)
        & collected_by_account.ge(treatment_amount)
    )
    original_rows = portfolio.loc[original_mask].copy()
    original_rows["نوع المعالجة"] = "المعالج الأصلي"
    payment_rows = portfolio.loc[paid_mask].copy()
    payment_rows["نوع المعالجة"] = "المعالج بالسداد"
    # concat preserves the original relative row order inside each group.
    processed = pd.concat([original_rows, payment_rows], ignore_index=True)

    today = datetime.now(ZoneInfo("Africa/Cairo")).date()
    today_mask = _creation_dates(payments["Date of Creation"]).dt.date.eq(today)
    # Boolean filtering preserves every matching payment row and original order.
    daily_payments = payments.loc[today_mask].copy()
    daily_total = float(paid.loc[today_mask].sum())
    return {
        "today": today,
        "status_column": status_column,
        "status_values": status.value_counts().head(5).to_dict(),
        "original_count": len(original_rows),
        "payment_count": len(payment_rows),
        "processed_count": len(processed),
        "daily_total": daily_total,
        "daily_count": len(daily_payments),
        "invalid_treatment_rows": invalid_treatment_rows,
        "invalid_treatment_values": invalid_treatment_values,
        "processed_bytes": _export_excel(
            processed, "المعالج", highlight_payment_treated=True
        ),
        "daily_bytes": _export_excel(daily_payments, "سدادات اليوم"),
    }


@st.cache_data(show_spinner=False, max_entries=6)
def build_combined_snb_performance_workbook(processed_bytes, portfolio_table):
    """Combine original, unchanged processed export with styled portfolio tab.

    Existing processed report bytes and business rules are unchanged.
    New output has exactly two Excel worksheets: المعالج and المحفظة.
    """
    book = load_workbook(BytesIO(processed_bytes))
    if book.sheetnames != ["المعالج"]:
        raise ValueError("تقرير المعالج لا يحتوي على الشيت المتوقع؛ تم إيقاف الدمج الآمن.")
    portfolio_sheet = book.create_sheet("المحفظة")
    write_portfolio_sheet(portfolio_sheet, portfolio_table)
    output = BytesIO()
    for ws in book.worksheets:
        ws.sheet_view.rightToLeft = False
    book.save(output)
    return output.getvalue()


@st.cache_data(show_spinner=False, max_entries=6)
def build_three_sheet_snb_performance_workbook(processed_bytes, daily_bytes, portfolio_table):
    """One workbook with three sheets in order: المعالج, سدادات اليوم, المحفظة.

    Re-uses the already built processed, daily and portfolio outputs as they are.
    The two-sheet builder above is called unchanged; the daily sheet is only
    copied (values, styles, widths, freeze panes, filter) into position 2.
    """
    from copy import copy
    book = load_workbook(BytesIO(build_combined_snb_performance_workbook(
        processed_bytes, portfolio_table
    )))
    daily_book = load_workbook(BytesIO(daily_bytes))
    if daily_book.sheetnames != ["سدادات اليوم"]:
        raise ValueError("ملف سدادات اليوم لا يحتوي على الشيت المتوقع؛ تم إيقاف الدمج الآمن.")
    source = daily_book["سدادات اليوم"]
    target = book.create_sheet("سدادات اليوم", 1)
    for row in source.iter_rows():
        for cell in row:
            copied = target.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                copied.font = copy(cell.font)
                copied.fill = copy(cell.fill)
                copied.border = copy(cell.border)
                copied.alignment = copy(cell.alignment)
                copied.number_format = cell.number_format
                copied.protection = copy(cell.protection)
    for key, dimension in source.column_dimensions.items():
        target.column_dimensions[key].width = dimension.width
    for key, dimension in source.row_dimensions.items():
        if dimension.height:
            target.row_dimensions[key].height = dimension.height
    target.freeze_panes = source.freeze_panes
    if source.auto_filter.ref:
        target.auto_filter.ref = source.auto_filter.ref
    output = BytesIO()
    for ws in book.worksheets:
        ws.sheet_view.rightToLeft = False
    book.save(output)
    return output.getvalue()


def render_snb_performance_page():
    # Keep existing uploader keys stable; files can be cleared or replaced
    # directly using Streamlit's built-in uploader controls.
    if "snb_perf_upload_generation" not in st.session_state:
        st.session_state["snb_perf_upload_generation"] = 0
    generation = st.session_state["snb_perf_upload_generation"]

    # Performance-only styles: out-specify the global Streamlit rules safely.
    # The upload widgets, their data, keys, and Excel exports are unchanged.
    st.markdown("""
    <style>
    html body .stApp .st-key-snb_performance_page{direction:rtl;color:var(--text)}
    html body .stApp .st-key-snb_perf_titlebar{margin:4px 0 24px;direction:rtl}
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stHorizontalBlock"]{
      direction:rtl!important;gap:12px!important;align-items:stretch!important}
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stColumn"]{
      min-width:0!important;flex:1 1 0!important}
    html body .stApp .st-key-snb_perf_titlebar :is(.st-key-upload_field_snb_perf_portfolio,.st-key-upload_field_snb_perf_payments){
      display:flex!important;gap:12px!important;align-items:center!important;width:100%!important;
      box-sizing:border-box!important;min-width:0!important;min-height:50px!important;
      padding:8px 12px!important;background:var(--card)!important;
      border:1px solid rgba(255,255,255,.2)!important;border-radius:14px!important;
      backdrop-filter:var(--blur)}
    html body .stApp .st-key-snb_perf_titlebar .upload-field-label{
      flex:0 0 auto;color:#fff!important;-webkit-text-fill-color:#fff!important;
      font:800 14px Cairo,sans-serif!important;white-space:nowrap!important;text-align:right!important}
    html body .stApp .st-key-snb_perf_titlebar [class*="st-key-upload_box_snb_perf_"]{
      flex:1 1 auto!important;min-width:0!important}
    html body .stApp .st-key-snb_perf_titlebar [class*="st-key-upload_box_snb_perf_"] [data-testid="stVerticalBlockBorderWrapper"]{
      background:transparent!important;border:0!important;box-shadow:none!important;
      padding:0!important;min-height:0!important;max-width:100%!important}
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stFileUploader"]{
      width:100%!important;min-width:0!important;max-width:100%!important}
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stFileUploader"] > section,
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"]{
      height:40px!important;min-height:40px!important;max-height:40px!important;
      padding:2px 8px!important;background:rgba(255,255,255,.06)!important;
      border:1px solid rgba(255,255,255,.2)!important;border-radius:11px!important;
      box-shadow:none!important;box-sizing:border-box!important}
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzoneInstructions"],
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stFileUploader"] small:not([data-testid$="DeleteBtn"]){
      display:none!important}
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stFileUploader"] section *,
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stFileUploaderFile"] *{
      color:#fff!important;-webkit-text-fill-color:#fff!important}
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stFileUploader"] button{
      min-height:30px!important;height:30px!important;padding:0 12px!important;
      background:var(--card)!important;color:#fff!important;-webkit-text-fill-color:#fff!important;
      border:1px solid #ffffff40!important;border-radius:10px!important;
      font:700 13px Cairo,sans-serif!important}
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stFileUploaderFile"]{
      display:flex!important;align-items:center!important;min-width:0!important;
      background:rgba(255,255,255,.1)!important;border:1px solid #ffffff33!important;
      border-radius:999px!important;margin-top:0!important;padding:3px 9px!important}
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stFileChip"]{
      min-width:0!important;max-width:100%!important;
      background:rgba(255,255,255,.1)!important;border-radius:999px!important}
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stFileChipName"]{
      display:block!important;max-width:220px!important;min-width:0!important;
      overflow:hidden!important;text-overflow:ellipsis!important;white-space:nowrap!important}
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stFileUploaderFile"]::after{
      content:"✓";color:#5be39a!important;font:800 15px Cairo,sans-serif;
      margin-inline-start:8px;flex-shrink:0}
    html body .stApp .st-key-snb_perf_titlebar [data-testid="stFileUploaderDeleteBtn"] button{
      width:22px!important;min-width:22px!important;height:22px!important;min-height:22px!important;
      border:0!important;padding:0!important;border-radius:50%!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [data-baseweb="tab-list"]{
      display:inline-flex!important;direction:rtl!important;width:max-content!important;max-width:100%!important;
      gap:2px!important;padding:4px!important;margin-bottom:18px!important;
      background:rgba(255,255,255,.05)!important;border:1px solid rgba(255,255,255,.14)!important;
      border-radius:999px!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"]{
      background:transparent!important;color:rgba(255,255,255,.65)!important;
      padding:8px 26px!important;border:0!important;border-radius:999px!important;
      font:700 14px Cairo,sans-serif!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"] p,
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"] *{
      margin:0!important;padding:0!important;white-space:nowrap!important;
      line-height:1.2!important;color:rgba(255,255,255,.65)!important;
      -webkit-text-fill-color:rgba(255,255,255,.65)!important;font:700 14px/1.2 Cairo,sans-serif!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"][aria-selected="true"]{
      background:linear-gradient(135deg,#2fb5a6,#5be39a)!important;
      color:#0E2A47!important;font-weight:800!important;
      box-shadow:0 3px 10px rgba(47,181,166,.35)!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"][aria-selected="true"] *,
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"][aria-selected="true"] p{
      color:#0E2A47!important;-webkit-text-fill-color:#0E2A47!important;font-weight:800!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] :is([data-baseweb="tab-highlight"],[data-baseweb="tab-border"]){
      display:none!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stAlert"]{
      border:1px solid #ffffff2e!important;border-radius:14px!important;
      background:var(--card)!important;padding:14px!important;color:#b9f5d8!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stAlert"] p{
      color:#b9f5d8!important;-webkit-text-fill-color:#b9f5d8!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_pills{
      direction:rtl!important;flex-wrap:wrap!important;gap:8px!important;align-items:center!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_pills [data-testid="stCaptionContainer"]{
      display:inline-flex!important;align-items:center!important;width:max-content!important;
      max-width:100%!important;white-space:normal!important;border:1px solid #ffffff2e!important;
      border-radius:999px!important;padding:4px 12px!important;background:var(--card)!important;
      color:#b9f5d8!important;font:400 12px Cairo,sans-serif!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_pills [data-testid="stCaptionContainer"]::before{
      content:"";width:7px;height:7px;border-radius:50%;background:#5be39a;
      box-shadow:0 0 7px #5be39a88;margin-inline-end:7px;align-self:center;flex-shrink:0}
    html body .stApp .st-key-snb_performance_page .snb-pr-performance-kpis{
      grid-template-columns:repeat(4,minmax(0,1fr))!important;direction:rtl!important;
      gap:10px!important;margin:18px 0 24px!important}
    html body .stApp .st-key-snb_performance_page .snb-pr-performance-kpis>div{
      background:var(--card)!important;border:1px solid var(--border)!important;
      border-radius:18px!important;box-shadow:var(--shadow)!important;
      padding:14px 8px!important;min-height:115px!important}
    html body .stApp .st-key-snb_performance_page .snb-pr-performance-kpis>div+div{
      border-inline-start:1px solid var(--border)!important}
    html body .stApp .st-key-snb_performance_page .snb-pr-performance-kpis span{
      color:var(--text)!important;font:700 14px Cairo,sans-serif!important}
    html body .stApp .st-key-snb_performance_page .snb-pr-performance-kpis strong{
      color:var(--text)!important;font:800 clamp(25px,4vw,44px)/1.2 Cairo,sans-serif!important}
    html body .stApp .st-key-snb_performance_page [class*="st-key-snb_perf_download_"] button,
    html body .stApp .st-key-snb_performance_page [class*="st-key-snb_perf_prepare_"] button{
      width:100%!important;min-height:50px!important;padding:0 18px!important;
      background:var(--card)!important;border:1px solid #ffffff40!important;
      border-radius:10px!important;color:#fff!important;-webkit-text-fill-color:#fff!important;
      font:700 16px Cairo,sans-serif!important}
    html body .stApp .st-key-snb_performance_page [class*="st-key-snb_perf_download_"] button *,
    html body .stApp .st-key-snb_performance_page [class*="st-key-snb_perf_prepare_"] button *{
      color:#fff!important;-webkit-text-fill-color:#fff!important;font-weight:700!important}
    html body .stApp .st-key-snb_performance_page [class*="st-key-snb_perf_download_"] button:disabled{
      opacity:.55!important}
    html body .stApp .st-key-snb_performance_page.st-key-snb_performance_page [class*="st-key-snb_perf_download_"][class*="st-key-snb_perf_download_"] button,
    html body .stApp .st-key-snb_performance_page.st-key-snb_performance_page [class*="st-key-snb_perf_download_"][class*="st-key-snb_perf_download_"] button:hover{
      width:auto!important;min-height:0!important;padding:10px 30px!important;
      background:linear-gradient(135deg,#2fb5a6,#5be39a)!important;border:0!important;
      border-radius:999px!important;box-shadow:0 3px 10px rgba(47,181,166,.35)!important;
      color:#0E2A47!important;-webkit-text-fill-color:#0E2A47!important}
    html body .stApp .st-key-snb_performance_page.st-key-snb_performance_page [class*="st-key-snb_perf_download_"][class*="st-key-snb_perf_download_"] button *{
      color:#0E2A47!important;-webkit-text-fill-color:#0E2A47!important;font:800 14px/1.2 Cairo,sans-serif!important}
    html body .stApp .st-key-snb_performance_page [class*="st-key-snb_perf_download_"]{
      direction:rtl!important;margin-bottom:14px!important}
    html body .stApp .st-key-snb_performance_page .snb-perf-date-line{
      color:#b9f5d8!important;font:700 15px Cairo,sans-serif!important;margin:0 0 8px}
    @media(max-width:850px){
      html body .stApp .st-key-snb_perf_titlebar [data-testid="stHorizontalBlock"]{flex-wrap:wrap!important}
    }

    /* EXTRA2: exact empty-uploader dimensions copied from Promises; Performance only. */
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is(.st-key-upload_field_snb_perf_portfolio,.st-key-upload_field_snb_perf_payments){
      display:flex!important;flex-direction:row!important;flex-wrap:nowrap!important;
      align-items:center!important;justify-content:flex-start!important;gap:14px!important;
      min-height:60px!important;padding:6px 14px!important;border-radius:16px!important;
      border:1px solid #ffffff33!important;background:var(--card)!important;
      backdrop-filter:var(--blur)!important;box-shadow:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar .upload-field-label{
      font:600 16px Cairo,sans-serif!important;flex:0 0 auto!important;
      white-space:nowrap!important;order:0!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stHorizontalBlock"]{
      display:flex!important;flex-wrap:nowrap!important;direction:rtl!important;
      gap:12px!important;width:100%!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stColumn"]{
      flex:1 1 0!important;min-width:0!important;width:50%!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [class*="st-key-upload_box_snb_perf_"],
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [class*="st-key-upload_box_snb_perf_"] [data-testid="stVerticalBlockBorderWrapper"],
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [class*="st-key-upload_box_snb_perf_"] [data-testid="stVerticalBlock"]{
      flex:1 1 auto!important;min-width:0!important;max-width:100%!important;
      background:transparent!important;border:0!important;box-shadow:none!important;
      padding:0!important;margin:0!important;min-height:0!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploader"]{
      position:relative!important;flex:1 1 auto!important;width:400px!important;
      min-width:0!important;max-width:100%!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploader"]>section,
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"]{
      direction:rtl!important;display:flex!important;flex-direction:row!important;
      flex-wrap:nowrap!important;align-items:center!important;justify-content:flex-start!important;
      gap:10px!important;height:46px!important;min-height:46px!important;max-height:46px!important;
      padding:0 10px!important;box-sizing:border-box!important;overflow:hidden!important;
      border:1px solid var(--border)!important;border-radius:12px!important;
      background:rgba(127,127,127,.12)!important;box-shadow:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploaderDropzone"]::before{
      content:"↑";display:grid;place-items:center;order:0;flex:none;
      box-sizing:border-box;width:28px;height:28px;border-radius:50%;
      border:2px solid var(--muted);color:var(--muted);
      font:800 15px/1 Cairo,sans-serif;direction:ltr}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploaderDropzone"]::after{
      content:"لسه مفيش ملف";order:1;flex:1 1 auto;min-width:0;
      color:var(--muted);font:600 13px Cairo,sans-serif;white-space:nowrap;text-align:right}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploaderDropzone"] button{
      order:2;flex:none;width:100px!important;min-width:100px!important;
      height:30px!important;min-height:30px!important;padding:0!important;
      border-radius:15px!important;background:var(--btn)!important;
      border:0!important;color:var(--btn-text)!important;
      -webkit-text-fill-color:var(--btn-text)!important;font:800 13px Cairo,sans-serif!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploaderDropzone"] button *{
      color:var(--btn-text)!important;-webkit-text-fill-color:var(--btn-text)!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploaderDropzone"] :is([data-testid="stFileUploaderDropzoneInstructions"],small:not([data-testid$="DeleteBtn"])){
      display:none!important}
    /* Retain the native file chip, its filename, and its working X on upload. */
    /* Hide the empty dropzone only for a populated native file chip. */
    /* An uploader becomes 'selected' only when its OWN native chip has a filename.
       The portfolio and payments cards do not share a state selector. */
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploader"]:has(
      :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])
      :is([data-testid="stFileChipName"],[data-testid="stFileUploaderFileName"]):not(:empty)
    ) [data-testid="stFileUploaderDropzone"]:not(:has([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])){display:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is([data-testid="stFileChips"],[data-testid="stFileUploaderFileList"]){
      display:flex!important;flex-direction:row!important;align-items:center!important;
      width:100%!important;min-width:0!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"]){
      display:flex!important;align-items:center!important;gap:10px!important;
      height:46px!important;min-height:46px!important;max-height:46px!important;
      min-width:0!important;max-width:100%!important;width:100%!important;
      background:rgba(127,127,127,.12)!important;
      padding:0 10px!important;margin:0!important;
      border:1px solid var(--border)!important;border-radius:12px!important;
      box-sizing:border-box!important;overflow:hidden!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])::before{
      content:"✓";display:grid;place-items:center;flex:none;width:28px;height:28px;
      border-radius:50%;background:var(--accent);color:var(--accent-text);
      font:900 15px/1 Cairo,sans-serif}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])::after{
      content:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is([data-testid="stFileChipName"],[data-testid="stFileUploaderFileName"]){
      display:block!important;flex:1 1 auto!important;min-width:0!important;
      max-width:220px!important;overflow:hidden!important;
      text-overflow:ellipsis!important;white-space:nowrap!important;
      color:#fff!important;-webkit-text-fill-color:#fff!important;
      font:700 14px Cairo,sans-serif!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is([data-testid="stFileChipDeleteBtn"],[data-testid="stFileUploaderDeleteBtn"]) button{
      display:grid!important;place-items:center!important;flex:none!important;
      width:25px!important;min-width:25px!important;height:25px!important;
      min-height:25px!important;padding:0!important;border:0!important;
      border-radius:50%!important;cursor:pointer!important}
    /* Native Streamlit tabs: remove both red underline and full-width divider. */
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"],
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [data-baseweb="tab-list"]{
      border-bottom:0!important;box-shadow:none!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [data-baseweb="tab-list"]{
      display:inline-flex!important;width:max-content!important;max-width:100%!important;
      flex-wrap:nowrap!important;direction:rtl!important;gap:2px!important;padding:4px!important;
      border:1px solid rgba(255,255,255,.14)!important;
      border-radius:999px!important;background:rgba(255,255,255,.05)!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [data-baseweb="tab-highlight"],
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [data-baseweb="tab-border"],
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"]::after,
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"]::before,
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [data-baseweb="tab-list"]::after,
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [data-baseweb="tab-list"]::before{
      display:none!important;height:0!important;border:0!important;background:none!important;
      box-shadow:none!important}
    /* Only one note box: transparency on all native Streamlit alert children. */
    html body .stApp .st-key-snb_performance_page [data-testid="stAlert"]{
      background:var(--card)!important;border:1px solid #ffffff2e!important;
      border-radius:14px!important;box-shadow:none!important;
      padding:14px!important;text-align:center!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stAlert"]
    :is([data-testid="stAlertContainer"],[data-testid="stMarkdownContainer"],div,p){
      background:transparent!important;border:0!important;box-shadow:none!important;
      padding:0!important;text-align:center!important;
      color:#b9f5d8!important;-webkit-text-fill-color:#b9f5d8!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stAlert"][data-type="warning"] :is(p,div){
      color:#ffd38a!important;-webkit-text-fill-color:#ffd38a!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stAlert"][data-type="error"] :is(p,div){
      color:#ffadad!important;-webkit-text-fill-color:#ffadad!important}
    @media(max-width:900px){
      html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stHorizontalBlock"]{
        flex-wrap:wrap!important}
      html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stColumn"]{
        width:100%!important;flex:1 1 100%!important}
    }

    /* FIX4: Promises-sized upload field, flex card, no percentage-based field sizing. */
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stHorizontalBlock"]{
      display:flex!important;flex-direction:row!important;flex-wrap:nowrap!important;
      gap:12px!important;align-items:stretch!important;direction:rtl!important;width:100%!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]{
      flex:1 1 0!important;width:50%!important;min-width:0!important;max-width:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is(.st-key-upload_field_snb_perf_portfolio,.st-key-upload_field_snb_perf_payments){
      display:flex!important;flex-direction:row!important;flex-wrap:nowrap!important;
      align-items:center!important;justify-content:flex-start!important;
      gap:14px!important;width:100%!important;min-width:0!important;
      min-height:60px!important;padding:6px 14px!important;
      background:var(--card)!important;border:1px solid #ffffff33!important;
      border-radius:16px!important;backdrop-filter:var(--blur)!important;
      box-sizing:border-box!important;overflow:visible!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is(.st-key-upload_field_snb_perf_portfolio,.st-key-upload_field_snb_perf_payments)
    .upload-field-label{
      flex:none!important;white-space:nowrap!important;font:600 16px Cairo,sans-serif!important}
    /* The column and the outer Streamlit wrapper AROUND each keyed card expand fully. */
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stColumn"] > :is([data-testid="stVerticalBlock"],[data-testid="stElementContainer"],[data-testid="stLayoutWrapper"]){
      width:100%!important;min-width:0!important;max-width:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is(.st-key-upload_field_snb_perf_portfolio,.st-key-upload_field_snb_perf_payments)
    :is([data-testid="stElementContainer"],[data-testid="stLayoutWrapper"]):has(.upload-field-label){
      flex:none!important;width:auto!important;min-width:0!important;max-width:none!important;
      margin:0!important;padding:0!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is(.st-key-upload_field_snb_perf_portfolio,.st-key-upload_field_snb_perf_payments)
    :is([data-testid="stElementContainer"],[data-testid="stLayoutWrapper"]):has([data-testid="stFileUploader"]){
      flex:none!important;width:auto!important;min-width:0!important;max-width:none!important;
      margin:0!important;padding:0!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [class*="st-key-upload_box_snb_perf_"],
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [class*="st-key-upload_box_snb_perf_"] :is([data-testid="stVerticalBlock"],
      [data-testid="stVerticalBlockBorderWrapper"],[data-testid="stElementContainer"],
      [data-testid="stLayoutWrapper"]){
      width:auto!important;min-width:0!important;max-width:none!important;
      flex:none!important;display:block!important;background:transparent!important;
      border:0!important;box-shadow:none!important;padding:0!important;margin:0!important;
      min-height:0!important;overflow:visible!important;visibility:visible!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploader"]{
      display:block!important;visibility:visible!important;opacity:1!important;
      flex:none!important;width:400px!important;min-width:400px!important;
      max-width:100%!important;min-height:46px!important;overflow:visible!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploaderDropzone"]{
      display:flex!important;visibility:visible!important;opacity:1!important;
      flex-direction:row!important;flex-wrap:nowrap!important;align-items:center!important;
      justify-content:flex-start!important;direction:rtl!important;
      width:400px!important;min-width:0!important;max-width:100%!important;
      height:46px!important;min-height:46px!important;max-height:46px!important;
      gap:10px!important;padding:0 10px!important;border:1px solid var(--border)!important;
      border-radius:12px!important;background:rgba(127,127,127,.12)!important;
      overflow:hidden!important;box-sizing:border-box!important}
    /* A populated chip hides the empty field independently inside THAT uploader. */
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploader"]:has(
      :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])
      :is([data-testid="stFileChipName"],[data-testid="stFileUploaderFileName"]):not(:empty)
    ) [data-testid="stFileUploaderDropzone"]:not(:has([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])){display:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is([data-testid="stFileChipDeleteBtn"],[data-testid="stFileUploaderDeleteBtn"]) button{
      font-size:0!important;min-width:0!important;width:auto!important;height:30px!important;
      min-height:30px!important;padding:0 4px!important;flex:none!important;
      background:transparent!important;border:0!important;box-shadow:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is([data-testid="stFileChipDeleteBtn"],[data-testid="stFileUploaderDeleteBtn"]) button *{
      font-size:0!important;display:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is([data-testid="stFileChipDeleteBtn"],[data-testid="stFileUploaderDeleteBtn"]) button::after{
      content:"تغيير";font:800 13px Cairo,sans-serif!important;
      color:var(--accent)!important;-webkit-text-fill-color:var(--accent)!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    :is([data-testid="stFileChipName"],[data-testid="stFileUploaderFileName"]){
      direction:ltr!important;text-align:right!important;font:700 14px Cairo,sans-serif!important;
      flex:1 1 auto!important;max-width:100%!important;min-width:0!important;
      text-overflow:ellipsis!important;white-space:nowrap!important;overflow:hidden!important}
    /* FIX6: size the Streamlit wrapper so the 400px field fits inside its card. */
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stElementContainer"]:has(>[data-testid="stFileUploader"]){flex:none!important;width:400px!important;min-width:400px!important;max-width:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar :is(.st-key-upload_field_snb_perf_portfolio,.st-key-upload_field_snb_perf_payments) > [data-testid="stElementContainer"]{flex:none!important;width:max-content!important;min-width:max-content!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar :is(.st-key-upload_field_snb_perf_portfolio,.st-key-upload_field_snb_perf_payments) > [data-testid="stElementContainer"]:has([data-testid="stFileUploader"]){width:400px!important;min-width:400px!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar :is(.st-key-upload_field_snb_perf_portfolio,.st-key-upload_field_snb_perf_payments){max-width:none!important;width:max-content!important;min-width:max-content!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar :is([data-testid="stLayoutWrapper"],[data-testid="stElementContainer"]):has(>:is(.st-key-upload_field_snb_perf_portfolio,.st-key-upload_field_snb_perf_payments)){flex:none!important;width:max-content!important;min-width:max-content!important;max-width:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileChipDeleteBtn"]{align-self:center!important;line-height:1!important;margin:0!important;padding:0!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileChipDeleteBtn"] button{display:flex!important;align-items:center!important;justify-content:center!important;line-height:1!important;height:30px!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileChipDeleteBtn"] button::after{line-height:1!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"] > div[data-testid="stFileUploaderDropzoneInstructions"],
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"] > div > [data-testid="stFileUploaderDropzoneInstructions"],
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"] > div:has([data-testid="stFileUploaderDropzoneInstructions"]):not(:has(button)){display:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"] [data-testid="stFileUploaderDropzoneInstructions"]{display:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"] > span:has(>button){display:contents!important}
    /* FIX6: when a file is selected, newer Streamlit puts the chip inside the dropzone. */
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"]:has([data-testid="stFileChip"])::before,
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"]:has([data-testid="stFileChip"])::after{display:none!important;content:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"] > div,
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"] [data-testid="stFileChips"],
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"] [data-testid="stFileChips"] > div,
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"] [data-testid="stFileChips"] > div > div{display:contents!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"] > div > button,
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-borderlessIcon"]{display:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"] [data-testid="stFileChip"]{flex:1 1 auto!important;height:100%!important;min-height:0!important;max-height:none!important;padding:0!important;border:0!important;background:transparent!important;border-radius:0!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileChip"] > div:first-child{display:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileChipName"]{order:1}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileChipName"] + div{display:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileChip"] > div:has([data-testid="stFileChipName"]){flex:1 1 auto!important;min-width:0!important;order:1}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileChipDeleteBtn"]{display:flex!important;order:2;flex:none}
    /* FIX6: remove the red active-tab line (newer Streamlit draws it with a selection indicator). */
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] :is([class*="SelectionIndicator"],[class*="selection-indicator"]){display:none!important;height:0!important;background:transparent!important}
    /* FIX7: one border only around an uploaded file, and cards sit next to each other. */
    html body .stApp .st-key-snb_performance_page.st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploader"][data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"][data-testid="stFileUploaderDropzone"] [data-testid="stFileChip"][data-testid="stFileChip"][data-testid="stFileChip"]{
      border:0!important;border-width:0!important;background:transparent!important;
      box-shadow:none!important;border-radius:0!important;padding:0!important;outline:0!important}
    html body .stApp .st-key-snb_performance_page.st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stFileUploaderDropzone"] [data-testid="stFileChips"]{
      border:0!important;background:transparent!important;box-shadow:none!important}
    html body .stApp .st-key-snb_performance_page.st-key-snb_performance_page .st-key-snb_perf_titlebar > [data-testid="stLayoutWrapper"] > [data-testid="stHorizontalBlock"]{
      justify-content:flex-start!important;gap:12px!important;flex-wrap:nowrap!important}
    html body .stApp .st-key-snb_performance_page.st-key-snb_performance_page .st-key-snb_perf_titlebar > [data-testid="stLayoutWrapper"] > [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]{
      flex:0 0 auto!important;width:max-content!important;min-width:0!important}
    /* Streamlit DOM versions use role=tablist, not always data-baseweb=tab-list. */
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"]
    :is([role="tablist"],[data-baseweb="tab-list"]){
      display:inline-flex!important;width:max-content!important;max-width:100%!important;
      flex-wrap:nowrap!important;align-items:center!important;direction:rtl!important;
      gap:2px!important;padding:4px!important;
      border:1px solid rgba(255,255,255,.14)!important;
      border-radius:999px!important;background:rgba(255,255,255,.05)!important;
      box-shadow:none!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"]
    :is([role="tablist"],[data-baseweb="tab-list"]) > :not([role="tab"]){
      display:none!important;height:0!important;border:0!important;background:none!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"]
    :is([role="tablist"],[data-baseweb="tab-list"]) :is([data-baseweb="tab-highlight"],[data-baseweb="tab-border"]){
      display:none!important;height:0!important;border:0!important;background:none!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"]{
      border:0!important;border-bottom:0!important;box-shadow:none!important;
      border-radius:999px!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"]::before,
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"]::after{
      display:none!important;height:0!important;border:0!important;background:none!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"],
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tabpanel"]{
      border-top:0!important;border-bottom:0!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"]
    [role="tab"][aria-selected="true"]{
      background:linear-gradient(135deg,#2fb5a6,#5be39a)!important;
      box-shadow:0 3px 10px rgba(47,181,166,.35)!important}
    @media(max-width:900px){
      html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stHorizontalBlock"]{
        flex-wrap:wrap!important}
      html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]{
        flex:1 1 100%!important;width:100%!important}
    }

    /* FIX3: one-file/independent state. All selected-state CSS is scoped to the
       particular native stFileUploader with a nonempty file name; never the row. */
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploader"]:not(:has(
      :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])
      :is([data-testid="stFileChipName"],[data-testid="stFileUploaderFileName"]):not(:empty)
    )) [data-testid="stFileUploaderDropzone"]{
      display:flex!important;visibility:visible!important;opacity:1!important;
      width:100%!important;height:46px!important;min-height:46px!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploader"]:has(
      :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])
      :is([data-testid="stFileChipName"],[data-testid="stFileUploaderFileName"]):not(:empty)
    ) [data-testid="stFileUploaderDropzone"]:not(:has([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])){display:none!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploader"]:has(
      :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])
      :is([data-testid="stFileChipName"],[data-testid="stFileUploaderFileName"]):not(:empty)
    ) :is([data-testid="stFileChips"],[data-testid="stFileUploaderFileList"]){
      display:flex!important;visibility:visible!important;min-width:0!important;
      width:100%!important;flex-direction:row!important;align-items:center!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploader"]:has(
      :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])
      :is([data-testid="stFileChipName"],[data-testid="stFileUploaderFileName"]):not(:empty)
    ) :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"]){
      display:flex!important;visibility:visible!important;width:100%!important;min-width:0!important;
      height:46px!important;min-height:46px!important;max-height:46px!important;
      align-items:center!important;gap:10px!important;padding:0 10px!important;
      background:rgba(127,127,127,.12)!important;border:1px solid var(--border)!important;
      border-radius:12px!important;overflow:hidden!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploader"]:has(
      :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])
      :is([data-testid="stFileChipName"],[data-testid="stFileUploaderFileName"]):not(:empty)
    ) :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])::before{
      content:"✓"!important;display:grid!important;place-items:center!important;
      flex:none!important;width:28px!important;height:28px!important;border-radius:50%!important;
      background:var(--accent)!important;color:var(--accent-text)!important;
      font:900 15px/1 Cairo,sans-serif!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploader"]:has(
      :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])
      :is([data-testid="stFileChipName"],[data-testid="stFileUploaderFileName"]):not(:empty)
    ) :is([data-testid="stFileChipName"],[data-testid="stFileUploaderFileName"]){
      display:block!important;flex:1 1 auto!important;min-width:0!important;max-width:none!important;
      direction:ltr!important;text-align:right!important;overflow:hidden!important;
      text-overflow:ellipsis!important;white-space:nowrap!important;font:700 14px Cairo,sans-serif!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploader"]:has(
      :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])
      :is([data-testid="stFileChipName"],[data-testid="stFileUploaderFileName"]):not(:empty)
    ) :is([data-testid="stFileChipDeleteBtn"],[data-testid="stFileUploaderDeleteBtn"]) button{
      display:inline-flex!important;align-items:center!important;justify-content:center!important;
      flex:none!important;width:auto!important;min-width:0!important;height:30px!important;
      min-height:30px!important;padding:0 4px!important;background:transparent!important;
      border:0!important;box-shadow:none!important;font-size:0!important}
    html body .stApp .st-key-snb_performance_page .st-key-snb_perf_titlebar
    [data-testid="stFileUploader"]:has(
      :is([data-testid="stFileChip"],[data-testid="stFileUploaderFile"])
      :is([data-testid="stFileChipName"],[data-testid="stFileUploaderFileName"]):not(:empty)
    ) :is([data-testid="stFileChipDeleteBtn"],[data-testid="stFileUploaderDeleteBtn"]) button::after{
      content:"تغيير"!important;color:var(--accent)!important;-webkit-text-fill-color:var(--accent)!important;
      font:800 13px Cairo,sans-serif!important}
    /* FIX4: Streamlit's active underline may live on inner spans/divs.
       Suppress tab-local red decoration, not the selected pill's green glow. */
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"]
    :is([role="tablist"],[data-baseweb="tab-list"]){
      position:relative!important;display:inline-flex!important;width:max-content!important;
      max-width:100%!important;border:1px solid rgba(255,255,255,.14)!important;
      border-bottom:1px solid rgba(255,255,255,.14)!important;
      background:rgba(255,255,255,.05)!important;border-radius:999px!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"]
    :is([role="tablist"],[data-baseweb="tab-list"]) :is([data-baseweb="tab-highlight"],[data-baseweb="tab-border"]){
      display:none!important;visibility:hidden!important;height:0!important;
      border:0!important;background:none!important;box-shadow:none!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"],
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"] :is(div,span,p){
      border-bottom:0!important;text-decoration:none!important;
      text-decoration-line:none!important;outline:0!important;
      background-image:none!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"] :is(div,span,p)::before,
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"] :is(div,span,p)::after{
      display:none!important;content:none!important;background:none!important;
      border:0!important;box-shadow:none!important}
    html body .stApp .st-key-snb_performance_page [data-testid="stTabs"] [role="tab"][aria-selected="true"]{
      background:linear-gradient(135deg,#2fb5a6,#5be39a)!important;
      box-shadow:0 3px 10px rgba(47,181,166,.35)!important}
    </style>
    """,unsafe_allow_html=True)
    with st.container(key="snb_performance_page"):
        with st.container(key="snb_perf_titlebar"):
            portfolio_col, payments_col = st.columns(2,gap="small",vertical_alignment="center")
            with portfolio_col, st.container(key="upload_field_snb_perf_portfolio"):
                st.markdown(
                    '<div class="upload-field-label">ارفعي ملف المحفظة</div>',
                    unsafe_allow_html=True,
                )
                with st.container(border=True, key="upload_box_snb_perf_portfolio"):
                    portfolio_file = st.file_uploader(
                        "رفع ملف المحفظة", type=["xlsx"],
                        label_visibility="collapsed",
                        key=f"snb_perf_portfolio_{generation}",
                    )
            with payments_col, st.container(key="upload_field_snb_perf_payments"):
                st.markdown(
                    '<div class="upload-field-label">ارفعي ملف السدادات</div>',
                    unsafe_allow_html=True,
                )
                with st.container(border=True, key="upload_box_snb_perf_payments"):
                    payments_file = st.file_uploader(
                        "رفع ملف السدادات", type=["xlsx"],
                        label_visibility="collapsed",
                        key=f"snb_perf_payments_{generation}",
                    )
            # علم للصفحة الرئيسية: هل فيه ملفات مرفوعة في التقرير ده (قراءة حالة فقط)
            st.session_state["snb_perf_has_file"] = bool(portfolio_file or payments_file)
        # One Performance page: the download pill sits at the top (where the old
        # tab toggle was), the KPI cards are below it. No tabs, no extra buttons.
        download_slot = st.container()
        processed_result = None
        portfolio_table = None
        if portfolio_file is None or payments_file is None:
            st.info("ارفعي ملف المحفظة وملف السدادات معًا لتشغيل تقرير المعالج.")
        else:
            processed_result = _render_original_snb_processed_report(
                portfolio_file, payments_file
            )
            try:
                # Same cached calculation the old المحفظة tab used; not displayed.
                portfolio_table, _portfolio_diagnostics = build_portfolio_summary(
                    portfolio_file.getvalue()
                )
            except Exception as exc:
                st.error(f"تعذر تجهيز جدول المحفظة: {exc}")
        # The only download on this page: one workbook, sheets in order
        # المعالج, سدادات اليوم, المحفظة. Built from the already computed outputs.
        if processed_result is not None and portfolio_table is not None:
            with download_slot:
                st.download_button(
                    "📥 ملف تحميل الأداء",
                    data=build_three_sheet_snb_performance_workbook(
                        processed_result["processed_bytes"],
                        processed_result["daily_bytes"], portfolio_table
                    ),
                    file_name=f"SNB_Performance_{processed_result['today'].isoformat()}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="snb_perf_download_combined",
                    use_container_width=False,
                    on_click="ignore",
                )


@st.cache_data(show_spinner=False, max_entries=6)
def _cached_snb_performance_result(portfolio_bytes, payments_bytes, cairo_day):
    # Day is part of the key because the original calculations use today's date.
    return build_snb_performance(portfolio_bytes, payments_bytes)


def _render_original_snb_processed_report(portfolio_file, payments_file):
    """Unchanged existing processed/download logic, moved intact below tabs."""
    if portfolio_file is None or payments_file is None:
        st.info("ارفعي ملف المحفظة وملف السدادات معًا لتشغيل تقرير الأداء.")
        return
    # Snapshot the *currently selected* uploader content on every Streamlit
    # rerun. This path uses no old sample files, filesystem reads or data cache.
    portfolio_bytes = portfolio_file.getvalue()
    payments_bytes = payments_file.getvalue()
    portfolio_version = sha256(portfolio_bytes).hexdigest()[:10]
    payments_version = sha256(payments_bytes).hexdigest()[:10]
    try:
        result = _cached_snb_performance_result(
            portfolio_bytes, payments_bytes,
            datetime.now(ZoneInfo("Africa/Cairo")).date().isoformat(),
        )
    except Exception as exc:
        st.error(f"تعذر تجهيز تقرير الأداء: {exc}")
        return

    if result["original_count"] == 0:
        examples = "، ".join(
            f"{value or '(فارغ)'} ({count})"
            for value, count in result["status_values"].items()
        )
        st.info(
            "لم يتم العثور على صفوف بحالة «معالج» أو «المعالج» "
            f"في العمود المحدد. القيم الموجودة فعلًا: {examples}"
        )

    kpi_items = (
        ("إجمالي المعالج", result["original_count"] + result["payment_count"], "#e1fff7"),
        ("عدد المعالج من المحفظة", result["original_count"], "#5be39a"),
        ("عدد المعالج من السداد", result["payment_count"], "#7fd6e0"),
        ("عدد سدادات اليوم", result["daily_count"], "#b9f2d8"),
    )
    kpi_cards = "".join(
        f'<div><span>{label}</span><strong>{count:,}</strong><i style="background:{color}"></i></div>'
        for label, count, color in kpi_items
    )
    st.markdown(
        '<section class="snb-ov-card snb-pr-kpi-sect"><div class="snb-pr-metrics snb-pr-performance-kpis" dir="rtl">'
        + kpi_cards + '</div></section>', unsafe_allow_html=True,
    )
    if result["daily_count"] == 0:
        st.info("لا توجد سدادات بتاريخ اليوم")
    return result
