import sys
import re
import math
import requests
import pandas as pd
import streamlit as st
from io import StringIO, BytesIO
from datetime import datetime
from bs4 import BeautifulSoup
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_TICK_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

DARK_BLUE = RGBColor(22, 62, 100)
LIGHT_BLUE = RGBColor(0, 160, 223)
GOLD = RGBColor(255, 192, 0)
GREEN = RGBColor(112, 173, 71)
RED = RGBColor(192, 0, 0)
GRAY_TEXT = RGBColor(89, 89, 89)

SERIES_COLORS = [DARK_BLUE, LIGHT_BLUE, GOLD, GREEN, RED]


def clean_numeric_value(val):
    """Convert strings like '47.4%', '$ 37,419,255,000', or 'no data' to floats."""
    if pd.isna(val):
        return None
    s = str(val).strip()
    if s.lower() in ["no data", "-", "..", "...", "x", "f", ""]:
        return None
    s = s.replace("%", "").replace("$", "").replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return None


def detect_chart_type(categories, series_dict, num_format):
    """
    1. Pie Chart - if percentages in every series sum to ~100%
    2. Line Chart - if x-axis categories are mostly 4-digit years
    3. Otherwise, default to Clustered column
    """
    if num_format == '0.0"%"' and len(categories) >= 2:
        all_sum_to_100 = True
        for vals in series_dict.values():
            valid = [v for v in vals if v is not None]
            if not valid or not (98.5 <= sum(valid) <= 101.5):
                all_sum_to_100 = False
                break
        if all_sum_to_100:
            return XL_CHART_TYPE.PIE

    year_matches = sum(1 for c in categories if re.fullmatch(r"(19|20)\d{2}", str(c).strip()))
    if len(categories) > 3 and year_matches >= len(categories) * 0.7:
        return XL_CHART_TYPE.LINE

    return XL_CHART_TYPE.COLUMN_CLUSTERED

def compute_axis_bounds(series_dict, num_format):
    """Calculate tight, clean Y-axis min/max bounds rounded to nice increments."""
    all_vals = [
        v for vals in series_dict.values()
        for v in vals if v is not None
    ]
    if not all_vals:
        return None, None

    raw_min, raw_max = min(all_vals), max(all_vals)

    if num_format == '0.0"%"':
        # Round down to nearest 5% (or 10% for wide ranges) with a small buffer
        step = 10 if (raw_max - raw_min) > 25 else 5
        min_bound = max(0.0, math.floor((raw_min - 1.5) / step) * step)
        max_bound = min(100.0, math.ceil((raw_max + 1.5) / step) * step)
        return float(min_bound), float(max_bound)

    return 0.0, None

@st.cache_data(show_spinner=False)

def scrape_webpage_tables(url):
    """Fetch webpage and parse all HTML tables into chart-ready dictionaries."""
    headers = {"User-Agent": "Mozilla/5.0"}
    response = requests.get(url, headers=headers, timeout=15)
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")
    page_title = soup.find("h1").get_text(strip=True) if soup.find("h1") else "Web Report"
    table_tags = soup.find_all("table")

    try:
        raw_tables = pd.read_html(StringIO(response.text))
    except ValueError:
        return page_title, []

    extracted_charts = []
    for idx, df in enumerate(raw_tables):
        # Flatten multi-level column headers if present (common on StatCan)
        if isinstance(df.columns, pd.MultiIndex):
            df.columns = [
                " ".join(str(lvl) for lvl in col if "Unnamed" not in str(lvl)).strip()
                for col in df.columns
            ]
        else:
            df.columns = [str(c).strip() for c in df.columns]

        if df.shape[1] < 2 or df.empty:
            continue

        category_col = df.columns[0]
        categories = df[category_col].astype(str).str.strip().tolist()

        series_dict = {}
        for col in df.columns[1:]:
            cleaned_vals = [clean_numeric_value(v) for v in df[col]]
            if any(v is not None for v in cleaned_vals):
                series_dict[col] = cleaned_vals

        if not series_dict:
            continue

        caption = f"Table / Chart {idx + 1}"
        if idx < len(table_tags) and table_tags[idx].find("caption"):
            caption = table_tags[idx].find("caption").get_text(strip=True)

        sample_cells = df.iloc[:, 1:].astype(str).values.flatten()
        if any("%" in cell for cell in sample_cells):
            num_format = '0.0"%"'
        elif any("$" in cell for cell in sample_cells):
            num_format = "$#,##0"
        else:
            num_format = "#,##0"
            
        chart_type = detect_chart_type(categories, series_dict, num_format)
        y_min, y_max = compute_axis_bounds(series_dict, num_format)

        extracted_charts.append({
            "title": caption,
            "categories": categories,
            "series": series_dict,
            "chart_type": chart_type,
            "num_format": num_format,
            "y_min": y_min,
            "y_max": y_max,
        })

    return page_title, extracted_charts


def build_presentation(page_title, charts_data, source_label):
    """Generate native PowerPoint deck and save it to disk."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    for slide_num, item in enumerate(charts_data, start=1):
        slide = prs.slides.add_slide(blank_layout)

        # Title & Subtitle
        title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.45), Inches(11.7), Inches(1.25))
        tf = title_box.text_frame
        tf.word_wrap = True

        p_title = tf.paragraphs[0]
        p_title.text = item["title"]
        p_title.font.name = "Calibri"
        p_title.font.size = Pt(28)
        p_title.font.bold = True
        p_title.font.color.rgb = DARK_BLUE
        p_title.space_after = Pt(8)

        p_sub = tf.add_paragraph()
        p_sub.text = page_title
        p_sub.font.name = "Calibri"
        p_sub.font.size = Pt(14)
        p_sub.font.color.rgb = LIGHT_BLUE

        xl_type = item["chart_type"]

        if xl_type == XL_CHART_TYPE.PIE:
            series_items = list(item["series"].items())
            num_pies = len(series_items)
            total_width = 11.7
            gap = 0.4
            pie_width = (total_width - gap * (num_pies - 1)) / num_pies

            for p_idx, (s_name, s_vals) in enumerate(series_items):
                pie_data = CategoryChartData()
                pie_data.categories = item["categories"]
                pie_data.add_series(s_name, s_vals)

                px = Inches(0.8 + p_idx * (pie_width + gap))
                chart_shape = slide.shapes.add_chart(
                    XL_CHART_TYPE.PIE, px, Inches(1.85), Inches(pie_width), Inches(4.2), pie_data
                )
                chart = chart_shape.chart
                chart.has_title = True
                chart.chart_title.text_frame.text = str(s_name)
                chart.chart_title.text_frame.paragraphs[0].font.name = "Calibri"
                chart.chart_title.text_frame.paragraphs[0].font.size = Pt(16)
                chart.chart_title.text_frame.paragraphs[0].font.bold = True
                chart.chart_title.text_frame.paragraphs[0].font.color.rgb = DARK_BLUE

                # Turn off built-in legends
                chart.has_legend = False

                plot = chart.plots[0]
                plot.has_data_labels = True
                plot.data_labels.show_value = True
                plot.data_labels.show_percentage = False
                plot.data_labels.number_format = '0"%"'
                plot.data_labels.font.name = "Calibri"
                plot.data_labels.font.size = Pt(11)
                plot.data_labels.font.bold = True

                for pt_idx, point in enumerate(chart.series[0].points):
                    point.format.fill.solid()
                    point.format.fill.fore_color.rgb = SERIES_COLORS[pt_idx % len(SERIES_COLORS)]

            legend_box = slide.shapes.add_textbox(Inches(0.8), Inches(6.15), Inches(11.7), Inches(0.45))
            tf_leg = legend_box.text_frame
            tf_leg.word_wrap = True
            p_leg = tf_leg.paragraphs[0]
            p_leg.alignment = 2  # PP_ALIGN.CENTER

            for cat_idx, cat_name in enumerate(item["categories"]):
                run_swatch = p_leg.add_run()
                run_swatch.text = "■ "
                run_swatch.font.name = "Calibri"
                run_swatch.font.size = Pt(12)
                run_swatch.font.color.rgb = SERIES_COLORS[cat_idx % len(SERIES_COLORS)]

                run_label = p_leg.add_run()
                run_label.text = f"{cat_name}    "
                run_label.font.name = "Calibri"
                run_label.font.size = Pt(11)
                run_label.font.color.rgb = GRAY_TEXT

        else:
            chart_data = CategoryChartData()
            chart_data.categories = item["categories"]
            for s_name, s_vals in item["series"].items():
                chart_data.add_series(s_name, s_vals)

            x, y, cx, cy = Inches(0.8), Inches(1.9), Inches(11.7), Inches(4.7)
            chart_shape = slide.shapes.add_chart(xl_type, x, y, cx, cy, chart_data)
            chart = chart_shape.chart

            # Legend
            chart.has_legend = True
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            chart.legend.font.name = "Calibri"
            chart.legend.font.size = Pt(11)

            val_axis = chart.value_axis
            if item.get("y_max") is not None:
                val_axis.maximum_scale = float(item["y_max"])
            if xl_type == XL_CHART_TYPE.LINE and item.get("y_min") is not None:
                val_axis.minimum_scale = float(item["y_min"])
            else:
                val_axis.minimum_scale = 0.0

            val_axis.has_major_gridlines = True
            val_axis.tick_labels.font.size = Pt(10)
            val_axis.tick_labels.font.color.rgb = GRAY_TEXT
            val_axis.tick_labels.number_format = item["num_format"]

            chart.category_axis.tick_labels.font.size = Pt(10)
            chart.category_axis.tick_labels.font.color.rgb = GRAY_TEXT
            chart.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW

            for idx, series in enumerate(chart.series):
                color = SERIES_COLORS[idx % len(SERIES_COLORS)]
                if xl_type == XL_CHART_TYPE.LINE:
                    series.format.line.color.rgb = color
                    series.format.line.width = Pt(2.5)
                else:
                    series.format.fill.solid()
                    series.format.fill.fore_color.rgb = color

        # Footer & Page Number
        footer_box = slide.shapes.add_textbox(Inches(0.8), Inches(6.85), Inches(10.5), Inches(0.4))
        p_foot = footer_box.text_frame.paragraphs[0]
        p_foot.text = f"Source: {source_label}"
        p_foot.font.name = "Calibri"
        p_foot.font.size = Pt(11)
        p_foot.font.color.rgb = DARK_BLUE

        page_box = slide.shapes.add_textbox(Inches(11.5), Inches(6.85), Inches(1.0), Inches(0.4))
        p_page = page_box.text_frame.paragraphs[0]
        p_page.text = str(slide_num)
        p_page.font.name = "Calibri"
        p_page.font.size = Pt(11)
        p_page.font.color.rgb = DARK_BLUE

    ppt_buffer = BytesIO()
    prs.save(ppt_buffer)
    ppt_buffer.seek(0)
    return ppt_buffer

st.set_page_config(page_title="Registered Pension Plans (RPP) PresentationGenerator", layout="centered")
st.title("Registered Pension Plans (RPP) Presentation Generator")
st.write("Paste the Registered Pension Plans (RPP) URL below to extract tables into PowerPoint slides.")

url = st.text_input("Webpage URL")

if url.strip():
    try:
        with st.spinner("Fetching tables from webpage..."):
            page_title, charts_data = scrape_webpage_tables(url.strip())

        if not charts_data:
            st.warning("No numeric data tables found on this webpage.")
        else:
            st.success(f"Found {len(charts_data)} table(s) on **{page_title}**")

            chart_titles = [f"{i}. {c['title']}" for i, c in enumerate(charts_data, start=1)]
            selected_titles = st.multiselect(
                "Choose tables/charts to include:",
                options=chart_titles,
                default=chart_titles
            )

            if st.button("Generate PowerPoint Deck", disabled=not selected_titles):
                with st.spinner("Building PowerPoint slides..."):
                    selected_charts = [
                        c for i, c in enumerate(charts_data, start=1)
                        if f"{i}. {c['title']}" in selected_titles
                    ]

                    domain_match = re.search(r"https?://([^/]+)", url.strip())
                    source_domain = domain_match.group(1) if domain_match else url.strip()

                    year_match = re.search(r"\b(19|20)\d{2}\b", page_title)
                    report_year = year_match.group(0) if year_match else str(datetime.now().year)

                    safe_title = re.sub(r"[^\w\s-]", "", page_title).strip()
                    safe_title = re.sub(rf"\s*{report_year}\s*$", "", safe_title)[:45].strip() or "Web_Charts"
                    output_filename = f"{safe_title} - {report_year}.pptx"

                    ppt_buffer = build_presentation(page_title, selected_charts, source_domain)

                    st.download_button(
                        label="Download Generated PowerPoint Deck",
                        data=ppt_buffer,
                        file_name=output_filename,
                        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                    )

    except requests.exceptions.RequestException as e:
        st.error(f"Error accessing URL: {e}")