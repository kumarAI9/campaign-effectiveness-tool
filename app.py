import io
import os
import json
import requests
import pandas as pd
import streamlit as st
import plotly.express as px
import time

st.set_page_config(
    page_title="Campaign Effectiveness & Learning Tool",
    page_icon="📊",
    layout="wide"
)

st.title("📊 Campaign Effectiveness & Learning Tool")
st.caption("AI-assisted campaign review | Prototype for campaign planning, evaluation and learning")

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

st.divider()
st.caption(
    "Prototype note: This tool supports structured review and learning. It does not establish "
    "causality, clinical claims, ROI or compliance approval. Human review is required before "
    "using any output for business decisions."
)
