import io
import os
import json
import requests
import pandas as pd
import streamlit as st
import plotly.express as px
import time
import re

st.set_page_config(
    page_title="Campaign Effectiveness & Learning Tool",
    page_icon="📊",
    layout="wide"
)

st.title("📊 Campaign Effectiveness & Learning Tool")
st.caption("AI-assisted campaign review | Executive overview + advanced analytics")

st.markdown("""
<style>
    .block-container {padding-top: 1.6rem; padding-bottom: 2rem;}
    div[data-testid="stMetric"] {background: #F4F7FA; border: 1px solid #DCE4EC; padding: 12px 14px; border-radius: 10px;}
    div[data-testid="stMetricLabel"] {color: #36536F;}
    h1, h2, h3 {color: #17365D;}
    div[data-testid="stExpander"] {border: 1px solid #DCE4EC; border-radius: 8px;}
</style>
""", unsafe_allow_html=True)

with st.sidebar:
    st.header("About this prototype")
    st.info(
        "Upload existing campaign reports to review objectives, KPIs and investment. "
        "Calculations are performed from the uploaded data. AI commentary is optional "
        "and requires a Gemini API key."
    )
    st.warning(
        "Use fictional or anonymised data only. Do not upload confidential company, "
        "HCP or patient information to this public demonstration."
    )

uploaded_files = st.file_uploader(
    "Upload campaign files (Excel, CSV, PDF or PowerPoint)",
    type=["xlsx", "xls", "csv", "pdf", "pptx"],
    accept_multiple_files=True,
    help="You can upload multiple files. For the first pilot, upload the campaign evaluation workbook."
)

def read_pdf(file):
    try:
        from pypdf import PdfReader
        reader = PdfReader(file)
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    except Exception as exc:
        return f"[Could not read PDF: {exc}]"

def read_pptx(file):
    try:
        from pptx import Presentation
        prs = Presentation(file)
        chunks = []
        for slide_no, slide in enumerate(prs.slides, start=1):
            texts = [shape.text for shape in slide.shapes if hasattr(shape, "text") and shape.text.strip()]
            if texts:
                chunks.append(f"Slide {slide_no}: " + " | ".join(texts))
        return "\n".join(chunks)
    except Exception as exc:
        return f"[Could not read PowerPoint: {exc}]"

def safe_number(value):
    return pd.to_numeric(value, errors="coerce")

def load_file(file):
    name = file.name
    ext = name.lower().split(".")[-1]
    if ext in ["xlsx", "xls"]:
        sheets = pd.read_excel(file, sheet_name=None)
        return {"type": "excel", "content": sheets}
    if ext == "csv":
        return {"type": "csv", "content": pd.read_csv(file)}
    if ext == "pdf":
        return {"type": "text", "content": read_pdf(file)}
    if ext == "pptx":
        return {"type": "text", "content": read_pptx(file)}
    return {"type": "text", "content": "Unsupported file"}

loaded = {}
if uploaded_files:
    for f in uploaded_files:
        try:
            loaded[f.name] = load_file(f)
        except Exception as exc:
            st.error(f"Could not process {f.name}: {exc}")

    st.success(f"{len(loaded)} file(s) uploaded and processed for this session.")

excel_sheets = {}
text_documents = {}
for fname, item in loaded.items():
    if item["type"] == "excel":
        for sheet, df in item["content"].items():
            excel_sheets[f"{fname} — {sheet}"] = df
    elif item["type"] == "csv":
        excel_sheets[f"{fname}"] = item["content"]
    else:
        text_documents[fname] = item["content"]

def find_sheet(keyword):
    for label, df in excel_sheets.items():
        if keyword.lower() in label.lower():
            return df.copy()
    return None

brief_df = find_sheet("campaign brief")
kpi_df = find_sheet("kpi data")
investment_df = find_sheet("investment")
observations_df = find_sheet("observations")

# Also allow uploaded Excel/CSV data to be inspected when the template sheet names differ.
with st.expander("Uploaded files and data preview", expanded=bool(uploaded_files)):
    if not uploaded_files:
        st.write("Upload one or more campaign files to begin.")
    else:
        for fname, item in loaded.items():
            st.markdown(f"**{fname}**")
            if item["type"] == "excel":
                for sheet, df in item["content"].items():
                    st.write(f"Sheet: {sheet} | {len(df)} rows × {len(df.columns)} columns")
                    st.dataframe(df.head(8), use_container_width=True)
            elif item["type"] == "csv":
                st.dataframe(item["content"].head(8), use_container_width=True)
            else:
                st.text((item["content"] or "")[:1800] or "No extractable text found.")

# Campaign brief
campaign_name = "Campaign review"
country = "Not specified"
campaign_type = "Not specified"
period = "Not specified"
if brief_df is not None and not brief_df.empty:
    # The template is a two-column field/value sheet.
    cols = list(brief_df.columns)
    if len(cols) >= 2:
        pairs = {}
        for _, row in brief_df.iterrows():
            key = str(row.iloc[0]).strip().lower()
            val = row.iloc[1]
            if key and key != "nan" and pd.notna(val):
                pairs[key] = str(val)
        campaign_name = pairs.get("campaign name", campaign_name)
        country = pairs.get("country", country)
        campaign_type = pairs.get("campaign type", campaign_type)
        period = pairs.get("campaign period", pairs.get("reporting period", period))

st.subheader("1. Campaign overview")
c1, c2, c3, c4 = st.columns(4)
c1.metric("Campaign", campaign_name[:35])
c2.metric("Country", country[:25])
c3.metric("Campaign type", campaign_type[:25])
c4.metric("Period", period[:25])

# KPI analysis
st.subheader("2. KPI performance")
kpi_results = pd.DataFrame()
if kpi_df is not None and not kpi_df.empty:
    kpi_results = kpi_df.copy()
    # Flexible column matching for the master template.
    col_lookup = {str(c).strip().lower(): c for c in kpi_results.columns}
    def col_match(*names):
        for n in names:
            if n.lower() in col_lookup:
                return col_lookup[n.lower()]
        return None

    kpi_col = col_match("KPI Name", "KPI", "Metric")
    target_col = col_match("Target")
    actual_col = col_match("Actual")
    direction_col = col_match("Direction")
    achievement_col = col_match("Achievement %")
    variance_col = col_match("Variance")

    if target_col and actual_col:
        kpi_results[target_col] = safe_number(kpi_results[target_col])
        kpi_results[actual_col] = safe_number(kpi_results[actual_col])
        if achievement_col is None:
            kpi_results["Calculated Achievement %"] = None
            achievement_col = "Calculated Achievement %"
        if variance_col is None:
            kpi_results["Calculated Variance"] = None
            variance_col = "Calculated Variance"

        for idx, row in kpi_results.iterrows():
            target = row[target_col]
            actual = row[actual_col]
            direction = str(row[direction_col]).lower() if direction_col else "higher is better"
            if pd.notna(target) and pd.notna(actual) and target != 0:
                if "lower" in direction:
                    achievement = (target / actual * 100) if actual != 0 else None
                else:
                    achievement = actual / target * 100
                variance = actual - target
                kpi_results.at[idx, achievement_col] = achievement
                kpi_results.at[idx, variance_col] = variance

        display_cols = [c for c in [kpi_col, target_col, actual_col, achievement_col, variance_col] if c]
        st.dataframe(kpi_results[display_cols], use_container_width=True)
        valid_ach = safe_number(kpi_results[achievement_col]).dropna()
        if len(valid_ach):
            avg_achievement = valid_ach.mean()
            st.metric("Average KPI achievement", f"{avg_achievement:.1f}%")
    else:
        st.warning("KPI sheet found, but Target and Actual columns could not both be identified. Please check the column headings.")
        st.dataframe(kpi_results, use_container_width=True)
else:
    st.info("No sheet named 'KPI Data' was detected. Upload the master campaign input workbook to enable KPI analysis.")

# Investment analysis
st.subheader("3. Investment analysis")
if investment_df is not None and not investment_df.empty:
    inv = investment_df.copy()
    cols_lower = {str(c).strip().lower(): c for c in inv.columns}
    planned_col = cols_lower.get("planned budget")
    actual_col = cols_lower.get("actual expenditure")
    currency_col = cols_lower.get("currency")
    component_col = cols_lower.get("cost component")
    if planned_col:
        inv[planned_col] = safe_number(inv[planned_col])
    if actual_col:
        inv[actual_col] = safe_number(inv[actual_col])
    planned_total = inv[planned_col].sum(min_count=1) if planned_col else None
    actual_total = inv[actual_col].sum(min_count=1) if actual_col else None
    currency = " ".join(inv[currency_col].dropna().astype(str).unique()) if currency_col else ""
    if currency_col and inv[currency_col].dropna().nunique() > 1:
        st.warning("Multiple currencies are present. Totals are shown as entered and must not be combined until currencies are converted consistently.")
    m1, m2, m3 = st.columns(3)
    m1.metric("Planned investment", f"{currency} {planned_total:,.2f}" if pd.notna(planned_total) else "Not available")
    m2.metric("Actual expenditure", f"{currency} {actual_total:,.2f}" if pd.notna(actual_total) else "Not available")
    utilisation = (actual_total / planned_total * 100) if pd.notna(planned_total) and planned_total else None
    m3.metric("Budget utilisation", f"{utilisation:.1f}%" if utilisation is not None else "Not available")
    st.dataframe(inv, use_container_width=True)
    if component_col and actual_col:
        chart_df = inv.dropna(subset=[actual_col])
        if not chart_df.empty:
            fig = px.bar(chart_df, x=component_col, y=actual_col, title="Actual expenditure by cost component")
            st.plotly_chart(fig, use_container_width=True)
else:
    st.info("No sheet named 'Investment' was detected. Investment analysis will appear when the workbook includes that sheet.")

# Observations
st.subheader("4. Country observations and learnings")
if observations_df is not None and not observations_df.empty:
    st.dataframe(observations_df, use_container_width=True)
else:
    st.info("No 'Observations' sheet detected. Add country-team observations to strengthen interpretation.")

# Data quality checks
st.subheader("5. Data validation")
checks = []
if uploaded_files:
    checks.append(("Files uploaded", f"{len(uploaded_files)} file(s)", "Available"))
    if kpi_df is None:
        checks.append(("KPI Data sheet", "Not detected", "Needs attention"))
    else:
        checks.append(("KPI Data sheet", f"{len(kpi_df)} row(s)", "Detected"))
        if "Target" in kpi_df.columns and "Actual" in kpi_df.columns:
            missing = int(kpi_df[["Target", "Actual"]].isna().any(axis=1).sum())
            checks.append(("Missing target/actual values", str(missing), "Review" if missing else "No missing values detected"))
    if investment_df is not None:
        checks.append(("Investment sheet", f"{len(investment_df)} row(s)", "Detected"))
    else:
        checks.append(("Investment sheet", "Not detected", "Needs attention"))
    validation_df = pd.DataFrame(checks, columns=["Validation check", "Result", "Status"])
    st.dataframe(validation_df, use_container_width=True)
else:
    st.write("Upload a campaign workbook to run validation checks.")


# Report export helpers: the dashboard calculations remain the source of truth.
def _clean_sheet_name(name):
    return re.sub(r'[\[\]\:\*\?\/\\]', '_', str(name))[:31] or "Data"


def _write_excel_sheet(writer, name, dataframe):
    if dataframe is None or not isinstance(dataframe, pd.DataFrame) or dataframe.empty:
        pd.DataFrame({"Information": ["No data available in this section."]}).to_excel(
            writer, sheet_name=_clean_sheet_name(name), index=False
        )
    else:
        dataframe.to_excel(writer, sheet_name=_clean_sheet_name(name), index=False)


def create_excel_report():
    output = io.BytesIO()
    overview = pd.DataFrame([
        ["Campaign", campaign_name],
        ["Country", country],
        ["Campaign type", campaign_type],
        ["Period", period],
        ["Report generated", pd.Timestamp.now().strftime("%Y-%m-%d %H:%M")],
    ], columns=["Field", "Value"])

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        overview.to_excel(writer, sheet_name="Campaign Overview", index=False)
        _write_excel_sheet(writer, "KPI Performance", kpi_results)
        _write_excel_sheet(writer, "Investment", investment_df)
        _write_excel_sheet(writer, "Validation", validation_df)
        _write_excel_sheet(writer, "Observations", observations_df)

        ai_text = st.session_state.get("campaign_ai_review", "")
        ai_lines = ai_text.splitlines() if ai_text else [
            "AI analysis has not been generated for this session."
        ]
        pd.DataFrame({"AI Campaign Review": ai_lines}).to_excel(
            writer, sheet_name="AI Insights", index=False
        )

        workbook = writer.book
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter

        for worksheet in workbook.worksheets:
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions
            for cell in worksheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="17365D")
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            worksheet.row_dimensions[1].height = 28
            for column_cells in worksheet.columns:
                max_length = 0
                column_letter = get_column_letter(column_cells[0].column)
                for cell in column_cells[:100]:
                    value = "" if cell.value is None else str(cell.value)
                    max_length = max(max_length, min(len(value), 55))
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                worksheet.column_dimensions[column_letter].width = min(max(max_length + 2, 14), 55)

    output.seek(0)
    return output.getvalue()


def create_pdf_report():
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_LEFT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import (
        SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
        PageBreak, KeepTogether
    )
    from xml.sax.saxutils import escape

    output = io.BytesIO()
    doc = SimpleDocTemplate(
        output, pagesize=A4, rightMargin=16*mm, leftMargin=16*mm,
        topMargin=17*mm, bottomMargin=17*mm
    )
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(
        name="ReportTitle", parent=styles["Title"], fontSize=20,
        leading=24, textColor=colors.HexColor("#17365D"), alignment=TA_LEFT,
        spaceAfter=8
    ))
    styles.add(ParagraphStyle(
        name="SectionHeading", parent=styles["Heading2"],
        textColor=colors.HexColor("#17365D"), spaceBefore=10, spaceAfter=5
    ))
    styles.add(ParagraphStyle(
        name="SmallBody", parent=styles["BodyText"], fontSize=8.2,
        leading=11, spaceAfter=3
    ))

    story = [
        Paragraph("Campaign Effectiveness &amp; Learning Report", styles["ReportTitle"]),
        Paragraph("Executive overview and advanced campaign analysis", styles["Normal"]),
        Spacer(1, 8),
    ]

    overview_rows = [
        ["Campaign", str(campaign_name)],
        ["Country", str(country)],
        ["Campaign type", str(campaign_type)],
        ["Period", str(period)],
        ["Generated", pd.Timestamp.now().strftime("%d %b %Y, %H:%M")],
    ]
    overview_table = Table(overview_rows, colWidths=[38*mm, 135*mm])
    overview_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#EAF0F6")),
        ("TEXTCOLOR", (0, 0), (0, -1), colors.HexColor("#17365D")),
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 0), (-1, -1), 8.5),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#D5DDE5")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("PADDING", (0, 0), (-1, -1), 6),
    ]))
    story.extend([overview_table, Spacer(1, 10)])

    def add_dataframe_section(title, frame, max_rows=35):
        story.append(Paragraph(escape(title), styles["SectionHeading"]))
        if frame is None or not isinstance(frame, pd.DataFrame) or frame.empty:
            story.append(Paragraph("No data available in this section.", styles["SmallBody"]))
            return
        display = frame.head(max_rows).copy()
        display = display.where(pd.notna(display), "")
        data = [[Paragraph(escape(str(col)), styles["SmallBody"]) for col in display.columns]]
        for row in display.itertuples(index=False, name=None):
            data.append([
                Paragraph(escape(str(value))[:500], styles["SmallBody"])
                for value in row
            ])
        available_width = A4[0] - 32*mm
        col_width = available_width / max(len(display.columns), 1)
        table = Table(data, colWidths=[col_width] * len(display.columns), repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#17365D")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#CCD5DF")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1),
             [colors.white, colors.HexColor("#F4F7FA")]),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        story.append(table)
        if len(frame) > max_rows:
            story.append(Paragraph(
                f"Showing first {max_rows} of {len(frame)} rows. See the Excel report for the full dataset.",
                styles["SmallBody"]
            ))
        story.append(Spacer(1, 5))

    add_dataframe_section("KPI Performance", kpi_results)
    add_dataframe_section("Investment Analysis", investment_df)
    add_dataframe_section("Data Validation", validation_df)
    add_dataframe_section("Country Observations", observations_df)

    ai_text = st.session_state.get("campaign_ai_review", "")
    story.append(Paragraph("AI-Assisted Strategic Interpretation", styles["SectionHeading"]))
    if ai_text:
        for raw_line in ai_text.splitlines():
            line = raw_line.strip()
            if not line:
                story.append(Spacer(1, 3))
            elif line.startswith("#"):
                heading = line.lstrip("#").strip()
                story.append(Paragraph(escape(heading), styles["Heading3"]))
            elif line.startswith(("-", "*", "•")):
                story.append(Paragraph("&#8226; " + escape(line[1:].strip()), styles["SmallBody"]))
            else:
                story.append(Paragraph(escape(line), styles["SmallBody"]))
    else:
        story.append(Paragraph(
            "AI analysis was not generated. Generate AI campaign insights in the dashboard "
            "to include strategic interpretation in the report.",
            styles["SmallBody"]
        ))

    story.append(Spacer(1, 10))
    story.append(Paragraph(
        "Important: This report supports campaign review and learning. It does not establish "
        "causality, clinical claims, commercial ROI or compliance approval. Human review is "
        "required before using outputs for business decisions.",
        styles["SmallBody"]
    ))

    def add_page_number(canvas, document):
        canvas.saveState()
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(colors.HexColor("#667788"))
        canvas.drawString(16*mm, 9*mm, "Campaign Effectiveness & Learning Tool")
        canvas.drawRightString(A4[0] - 16*mm, 9*mm, f"Page {document.page}")
        canvas.restoreState()

    doc.build(story, onFirstPage=add_page_number, onLaterPages=add_page_number)
    output.seek(0)
    return output.getvalue()



# AI analysis via Gemini REST API (optional)
st.subheader("6. AI-assisted campaign interpretation")
st.caption(
    "AI interpretation is optional. Uses Gemini 3.8 Flash through the API key "
    "stored in Streamlit Cloud Secrets. KPI arithmetic above is calculated "
    "by the application, not by the language model."
)

# Read the centrally stored API key safely.
try:
    api_key = st.secrets.get("GEMINI_API_KEY", "")
except Exception:
    api_key = ""


def generate_gemini_review(prompt_text, key):
    endpoint = (
        "https://generativelanguage.googleapis.com/v1beta/models/"
        "gemini-3.8-flash:generateContent"
    )

    request_body = {
        "contents": [{"parts": [{"text": prompt_text}]}],
        "generationConfig": {"maxOutputTokens": 4096}
    }

    last_error = None

    # Retry temporary server overload, rate limits and network timeouts.
    for attempt in range(3):
        try:
            response = requests.post(
                endpoint,
                headers={
                    "Content-Type": "application/json",
                    "x-goog-api-key": key
                },
                json=request_body,
                timeout=(20, 180)
            )

            if response.status_code in [429, 500, 502, 503, 504]:
                last_error = (
                    f"Gemini returned HTTP {response.status_code}: "
                    f"{response.text[:1000]}"
                )
                if attempt < 2:
                    time.sleep(5 * (2 ** attempt))
                    continue

            response.raise_for_status()
            payload = response.json()

            candidates = payload.get("candidates", [])
            if not candidates:
                raise RuntimeError(
                    "Gemini returned no response candidate. "
                    "Check API availability and response details."
                )

            parts = candidates[0].get("content", {}).get("parts", [])
            answer_text = "\\n".join(
                part.get("text", "")
                for part in parts
                if part.get("text")
            )

            if not answer_text.strip():
                raise RuntimeError("Gemini returned an empty text response.")

            return answer_text

        except (requests.Timeout, requests.ConnectionError) as exc:
            last_error = str(exc)
            if attempt < 2:
                time.sleep(5 * (2 ** attempt))
                continue
            raise RuntimeError(
                f"Gemini request timed out or could not connect: {last_error}"
            ) from exc

        except requests.HTTPError as exc:
            response_text = ""
            if exc.response is not None:
                response_text = exc.response.text[:1500]
            raise RuntimeError(
                f"Gemini API HTTP error: {exc}. {response_text}"
            ) from exc

    raise RuntimeError(
        last_error or "Gemini could not complete the request after retries."
    )


if st.button(
    "Generate AI campaign insights",
    type="primary",
    disabled=not bool(uploaded_files)
):
    if not api_key:
        st.warning(
            "The Gemini API key is not configured in Streamlit Cloud Secrets. "
            "Please contact the app administrator."
        )
    else:
        summary_parts = [
            f"Campaign: {campaign_name}",
            f"Country: {country}",
            f"Campaign type: {campaign_type}",
            f"Period: {period}"
        ]

        if kpi_df is not None:
            summary_parts.append(
                "KPI data:\\n" + kpi_df.head(100).to_string(index=False)
            )
        if investment_df is not None:
            summary_parts.append(
                "Investment data:\\n"
                + investment_df.head(100).to_string(index=False)
            )
        if observations_df is not None:
            summary_parts.append(
                "Country observations:\\n"
                + observations_df.head(50).to_string(index=False)
            )
        for fname, content in text_documents.items():
            summary_parts.append(
                f"Document {fname}:\\n{(content or '')[:5000]}"
            )

        prompt = (
            "You are assisting with a pharmaceutical marketing campaign review. "
            "Use only the information provided. Separate observed facts from hypotheses. "
            "Do not claim causality or ROI unless the supplied data supports it. "
            "Do not invent missing values. Identify data gaps. Assess performance against "
            "stated objectives, discuss investment cautiously, explain what worked and "
            "what underperformed, and provide practical recommendations. "
            "Flag any conclusions requiring country-team or human validation. "
            "Return headings: Executive summary; What worked; Gaps and underperformance; "
            "Investment observations; Data limitations; Recommendations; Questions for country team.\\n\\n"
            + "\\n\\n".join(summary_parts)
        )

        with st.spinner(
            "Generating campaign insights. This may take a few minutes..."
        ):
            try:
                answer = generate_gemini_review(prompt, api_key)
                st.session_state["campaign_ai_review"] = answer
                st.success("AI campaign insights generated successfully.")
                st.markdown(answer)
                st.download_button(
                    "Download AI review as text",
                    data=answer,
                    file_name="campaign_ai_review.txt",
                    mime="text/plain"
                )
            except Exception as exc:
                st.error(f"AI request could not be completed: {exc}")
                st.info(
                    "Your uploaded data and dashboard remain available. "
                    "You can retry later."
                )

# Downloadable reporting outputs
st.subheader("7. Download campaign reports")
st.caption(
    "Both reports use the uploaded source data and the latest AI review generated in this session. "
    "The Excel workbook retains the detailed tables; the PDF is formatted for management review."
)
if uploaded_files:
    download_col1, download_col2 = st.columns(2)
    with download_col1:
        try:
            pdf_bytes = create_pdf_report()
            st.download_button(
                "Download Executive Report (PDF)",
                data=pdf_bytes,
                file_name="campaign_effectiveness_executive_report.pdf",
                mime="application/pdf",
                use_container_width=True,
            )
        except Exception as exc:
            st.error(f"PDF report could not be prepared: {exc}")
    with download_col2:
        try:
            excel_bytes = create_excel_report()
            st.download_button(
                "Download Detailed Analysis (Excel)",
                data=excel_bytes,
                file_name="campaign_effectiveness_analysis.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        except Exception as exc:
            st.error(f"Excel report could not be prepared: {exc}")
else:
    st.info("Upload campaign files to enable PDF and Excel reporting.")

st.divider()
st.caption(
    "Prototype note: This tool supports structured review and learning. It does not establish "
    "causality, clinical claims, ROI or compliance approval. Human review is required before "
    "using any output for business decisions."
)
