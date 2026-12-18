import streamlit as st
import pdfplumber
import pandas as pd
import re
import hashlib
from datetime import datetime
from io import BytesIO
from pathlib import Path
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_TICK_LABEL_POSITION
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.xmlchemy import OxmlElement

DARK_BLUE = RGBColor(22, 62, 100)
LIGHT_BLUE = RGBColor(0, 160, 223)
GOLD = RGBColor(255, 192, 0)
GRAY_TEXT = RGBColor(89, 89, 89)
DARK_TEXT = RGBColor(38, 38, 38)
WHITE = RGBColor(255, 255, 255)
BORDER_GRAY = "8C8C8C"
LOGO_PATH = Path(__file__).resolve().parent / "assets" / "prl_logo.png"

def add_slide_logo(slide):
    """Place the PRL logo in the bottom-right corner of a slide."""
    slide.shapes.add_picture(
        str(LOGO_PATH),
        Inches(12.4),
        Inches(6.55),
        width=Inches(0.7),
        height=Inches(0.7)
    )

def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    """Apply visible borders to a python-pptx table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    for side, color in [('lnT', top), ('lnB', bottom), ('lnL', left), ('lnR', right)]:
        existing = tcPr.find(f'{{http://openxmlformats.org}}{side}')
        if existing is not None:
            tcPr.remove(existing)
        ln = OxmlElement(f'a:{side}')
        ln.set('w', '15875')
        ln.set('cap', 'flat')
        ln.set('cmpd', 'sng')
        ln.set('algn', 'ctr')
        if color:
            solidFill = OxmlElement('a:solidFill')
            srgbClr = OxmlElement('a:srgbClr')
            srgbClr.set('val', color)
            solidFill.append(srgbClr)
            ln.append(solidFill)
        else:
            noFill = OxmlElement('a:noFill')
            ln.append(noFill)
        tcPr.append(ln)

def create_summary_slide(prs, company_name):
    """Create the Benchmarking Summary slide as Slide 1."""
    blank_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank_layout)

    # Main Title
    title_box = slide.shapes.add_textbox(Inches(0.72), Inches(0.45), Inches(11.5), Inches(0.8))
    tf_title = title_box.text_frame
    tf_title.word_wrap = True
    p_title = tf_title.paragraphs[0]
    p_title.text = "Benchmarking Summary"
    p_title.font.name = "Calibri"
    p_title.font.size = Pt(40)
    p_title.font.bold = True
    p_title.font.color.rgb = DARK_BLUE

    # Subtitle
    sub_box = slide.shapes.add_textbox(Inches(0.72), Inches(1.35), Inches(11.5), Inches(0.45))
    tf_sub = sub_box.text_frame
    tf_sub.word_wrap = True
    p_sub = tf_sub.paragraphs[0]
    p_sub.text = f"Where {company_name} sits against similar employers"
    p_sub.font.name = "Calibri"
    p_sub.font.size = Pt(18)
    p_sub.font.color.rgb = LIGHT_BLUE

    # Table Data
    headers = [
        "Benefit",
        company_name,
        "Most Common Among Peers",
        f"{company_name} vs. Market"
    ]
    benefits = [
        "Health & dental waiting period",
        "LTD waiting period",
        "Hearing aids",
        "Deductibles (health & dental)",
        "Drug & basic dental coinsurance",
        "Paramedical maximum",
        "LTD design",
        "Basic dental annual maximum",
        "Major dental",
        "Vision",
        "Medical services & out-of-province coinsurance",
    ]

    rows_count = len(benefits) + 1
    cols_count = 4
    table_shape = slide.shapes.add_table(
        rows_count, cols_count, Inches(0.72), Inches(2.05), Inches(11.9), Inches(4.3)
    )
    table = table_shape.table

    # Column widths
    col_widths = [Inches(3.75), Inches(2.8), Inches(3.5), Inches(1.85)]
    for idx, width in enumerate(col_widths):
        table.columns[idx].width = width

    # Header Row (Row 0)
    table.rows[0].height = Inches(0.42)
    for col_idx, text in enumerate(headers):
        cell = table.cell(0, col_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = DARK_BLUE
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.1)
        cell.margin_right = Inches(0.1)
        cell.margin_top = Inches(0.04)
        cell.margin_bottom = Inches(0.04)

        p = cell.text_frame.paragraphs[0]
        p.text = text
        p.font.name = "Calibri"
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.CENTER if col_idx == 3 else PP_ALIGN.LEFT

        set_cell_borders(
            cell,
            top="163E64",
            bottom=BORDER_GRAY,
            left=BORDER_GRAY if col_idx > 0 else "163E64",
            right="163E64" if col_idx == 3 else BORDER_GRAY
        )

    # Data Rows
    for row_idx, benefit_name in enumerate(benefits, start=1):
        table.rows[row_idx].height = Inches(0.35)
        for col_idx in range(cols_count):
            cell = table.cell(row_idx, col_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.1)
            cell.margin_right = Inches(0.1)
            cell.margin_top = Inches(0.02)
            cell.margin_bottom = Inches(0.02)

            p = cell.text_frame.paragraphs[0]
            p.text = benefit_name if col_idx == 0 else ""
            p.font.name = "Calibri"
            p.font.size = Pt(11)
            p.font.bold = (col_idx == 0)
            p.font.color.rgb = DARK_TEXT
            p.alignment = PP_ALIGN.CENTER if col_idx == 3 else PP_ALIGN.LEFT

            set_cell_borders(
                cell,
                top=BORDER_GRAY,
                bottom=BORDER_GRAY,
                left=BORDER_GRAY,
                right=BORDER_GRAY
            )

    # Footer Source
    footer_box = slide.shapes.add_textbox(Inches(0.72), Inches(6.85), Inches(6.0), Inches(0.4))
    p_foot = footer_box.text_frame.paragraphs[0]
    p_foot.text = "Source: Sun Life Plan InSite Benchmarking, August 2026"
    p_foot.font.name = "Calibri"
    p_foot.font.size = Pt(12)
    p_foot.font.bold = True
    p_foot.font.color.rgb = DARK_BLUE

    # Page Number (1)
    page_box = slide.shapes.add_textbox(Inches(6.4), Inches(6.85), Inches(0.6), Inches(0.4))
    p_page = page_box.text_frame.paragraphs[0]
    p_page.text = "1"
    p_page.font.name = "Calibri"
    p_page.font.size = Pt(11)
    p_page.font.color.rgb = DARK_BLUE

def normalize_extracted_text(text):
    """
    Convert Private Use Area characters produced by some
    Microsoft Print to PDF documents back to normal characters.
    """
    if not text:
        return ""

    return "".join(
        chr(ord(char) - 0xF000)
        if 0xF000 <= ord(char) <= 0xF0FF
        else char
        for char in text
    )

def extract_pdf_data(uploaded_file, filename=None):
    filename_lower = (filename or uploaded_file.name).lower()

    if "ltd" in filename_lower:
        benefit_type = "ltd"
    elif "dental" in filename_lower:
        benefit_type = "dental"
    elif "std" in filename_lower:
        benefit_type = "std"
    else:
        benefit_type = "ehc"

    all_pages_data = []
    company_name = "Benchmarking Client"

    with pdfplumber.open(uploaded_file) as pdf:
        first_page_raw_text = pdf.pages[0].extract_text() or ""
        first_page_text = normalize_extracted_text(first_page_raw_text).splitlines()
        for i, line in enumerate(first_page_text):
            if line.startswith("Active as of:") and (i + 1 < len(first_page_text)):
                company_name = first_page_text[i + 1].strip()
                break
        
        if not company_name or company_name.lower() == "unknown":
            company_name = "Benchmarking Client"

        # Double check benefit type inside text content
        for line in first_page_text:
            if "Benefit:" in line:
                b_text = line.split("Benefit:")[-1].lower()
                if "disability" in b_text or "ltd" in b_text:
                    benefit_type = "ltd"
                elif "dental" in b_text:
                    benefit_type = "dental"
                elif "std" in b_text:
                    benefit_type = "std"

        # Parse data tables page by page
        for pn, page in enumerate(pdf.pages):
            raw_text = normalize_extracted_text(page.extract_text() or "")
            table_rows = []
            is_inside_table = False        
            expense_type = "Unknown Expense"
            attribute = "Unknown Attribute"

            for line in raw_text.split("\n"):
                if "Expense Type:" in line:
                    expense_type = line.split("Expense Type:")[-1].split("|")[0].replace(" / All", "").strip()
                if "Attribute:" in line:
                    attribute = line.split("Attribute:")[-1].split("|")[0].strip()
                if "Attribute Range Value" in line:
                    is_inside_table = True
                    continue
                if "Totals" in line and is_inside_table:
                    cleaned_total = re.sub(r'\s{2,}', '  ', line.strip())
                    table_rows.append(cleaned_total.rsplit(maxsplit=3))
                    break
                if is_inside_table:
                    cleaned_line = line.strip()
                    if not cleaned_line:
                        continue
                    cleaned_line = re.sub(r'\s{2,}', '  ', cleaned_line)
                    parts = cleaned_line.rsplit(maxsplit=3)
                    if len(parts) == 4:
                        table_rows.append(parts)

            if table_rows:
                columns = ["Attribute Range Value", "Number of Contracts", "Number of Plans", "Percentage of Plans"]
                df = pd.DataFrame(table_rows, columns=columns)
                all_pages_data.append({
                    "page_num": pn + 1,
                    "expense_type": expense_type,
                    "attribute": attribute,
                    "df": df
                })

    return all_pages_data, company_name, benefit_type


@st.cache_data
def extract_pdf_data_cached(filename, file_contents):
    return extract_pdf_data(BytesIO(file_contents), filename)


def toggle_all_slides():
    selected = st.session_state["select_all_slides"]
    for option_index in range(len(st.session_state["slide_selection_options"])):
        st.session_state[f"slide_option_{option_index}"] = selected


def sync_select_all_state():
    options = st.session_state["slide_selection_options"]
    st.session_state["select_all_slides"] = bool(options) and all(
        st.session_state.get(f"slide_option_{option_index}", False)
        for option_index in range(len(options))
    )


# Streamlit App Configurations
st.set_page_config(page_title="Benchmarking Report Generator", layout="centered")
st.title("Benchmarking Report Generator")
st.write("Upload a benchmarking PDF report below to automatically generate your presentation.")

uploaded_files = st.file_uploader(
    "Choose Benchmarking PDF files",
    type=["pdf"],
    accept_multiple_files=True
)

if uploaded_files:
    all_pages_data = []
    company_name = "Benchmarking Client"
    benefit_type = "ehc"
    uploaded_file_contents = [
        (uploaded_file.name, uploaded_file.getvalue())
        for uploaded_file in uploaded_files
    ]
    upload_signature = tuple(
        (filename, hashlib.sha256(file_contents).hexdigest())
        for filename, file_contents in uploaded_file_contents
    )

    for file_index, (filename, file_contents) in enumerate(uploaded_file_contents):
        file_pages_data, file_company_name, file_benefit_type = extract_pdf_data_cached(
            filename,
            file_contents
        )
        display_filename = filename[:-4] if filename.lower().endswith(".pdf") else filename
        for page_data in file_pages_data:
            page_data["source_filename"] = filename
            page_data["selection_label"] = (
                f"{display_filename}: "
                f"{page_data['attribute']} - {page_data['expense_type']} "
                f"(p.{page_data['page_num']})"
            )
            all_pages_data.append(page_data)

        if file_index == 0:
            company_name = file_company_name
            benefit_type = file_benefit_type

    if len(uploaded_files) == 1:
        st.info(f"Detected benefit type: **{benefit_type.upper()}**.")
    else:
        st.info(f"Combining {len(uploaded_files)} PDF files into one presentation...")

    slide_options = [page_data["selection_label"] for page_data in all_pages_data]
    if (
        st.session_state.get("uploaded_files_signature") != upload_signature
        or st.session_state.get("slide_selection_options") != slide_options
    ):
        st.session_state["uploaded_files_signature"] = upload_signature
        for option_index in range(len(slide_options)):
            st.session_state[f"slide_option_{option_index}"] = False
        st.session_state["select_all_slides"] = False
    st.session_state["slide_selection_options"] = slide_options

    selected_slide_labels = [
        label
        for option_index, label in enumerate(slide_options)
        if st.session_state.get(f"slide_option_{option_index}", False)
    ]
    with st.popover(f"Choose slides to include ({len(selected_slide_labels)} selected)"):
        st.checkbox(
            "Select all",
            key="select_all_slides",
            on_change=toggle_all_slides,
            disabled=not slide_options
        )
        for option_index, label in enumerate(slide_options):
            st.checkbox(
                label,
                key=f"slide_option_{option_index}",
                on_change=sync_select_all_state
            )

    selected_slide_labels = [
        label
        for option_index, label in enumerate(slide_options)
        if st.session_state.get(f"slide_option_{option_index}", False)
    ]

    if st.button(
        "Generate Benchmarking PowerPoint Report",
        disabled=not selected_slide_labels
    ):
        with st.spinner("Generating report..."):
            selected_pages = [
                page_data
                for page_data in all_pages_data
                if page_data["selection_label"] in selected_slide_labels
            ]

            # 3. Generate Native PPTX File in Memory Buffer
            if selected_pages:
                prs = Presentation()
                prs.slide_width = Inches(13.333)
                prs.slide_height = Inches(7.5)
                blank_layout = prs.slide_layouts[6]

                create_summary_slide(prs, company_name)

                for page_data in selected_pages:
                    df = page_data["df"]
                    expense_type = page_data["expense_type"]
                    attribute = page_data["attribute"]

                    df_filtered = df[df["Attribute Range Value"] != "Totals"].copy()
                    df_filtered["Percentage of Plans"] = pd.to_numeric(df_filtered["Percentage of Plans"], errors='coerce')
                    df_filtered = df_filtered.dropna(subset=["Percentage of Plans"])
                    df_filtered["Attribute Range Value"] = df_filtered["Attribute Range Value"].astype(str).str.strip()
                    df_filtered = df_filtered[df_filtered["Attribute Range Value"] != ""]

                    categories_list = [str(cat).strip() for cat in df_filtered["Attribute Range Value"].tolist()]
                    percentages_list = df_filtered["Percentage of Plans"].tolist()

                    if not categories_list or not percentages_list:
                        continue

                    slide_idx = len(prs.slides) + 1
                    slide = prs.slides.add_slide(blank_layout)
                    slide.notes_slide.notes_text_frame.text = (
                        f"{page_data['source_filename']}"
                    )

                    # Slide Header
                    title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(11), Inches(1.5))
                    tf = title_box.text_frame
                    tf.word_wrap = True

                    p_title = tf.paragraphs[0]
                    p_title.text = f"{attribute} - {expense_type}"
                    p_title.font.name = "Calibri"
                    p_title.font.size = Pt(36)
                    p_title.font.bold = True
                    p_title.font.color.rgb = DARK_BLUE
                    p_title.space_after = Pt(20)

                    p_sub = tf.add_paragraph()
                    p_sub.text = f"% of Plans Offering {expense_type}"
                    p_sub.font.name = "Calibri"
                    p_sub.font.size = Pt(18)
                    p_sub.font.color.rgb = LIGHT_BLUE

                    chart_data = CategoryChartData()
                    chart_data.categories = categories_list
                    chart_data.add_series("Percentage of Plans", percentages_list)

                    x, y, cx, cy = Inches(0.8), Inches(2.2), Inches(11.5), Inches(4.5)
                    chart_shape = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, cx, cy, chart_data)
                    chart = chart_shape.chart
                    chart.has_legend = False

                    chart.value_axis.minimum_scale = 0
                    chart.value_axis.has_major_gridlines = True
                    chart.value_axis.tick_labels.font.size = Pt(11)
                    chart.value_axis.tick_labels.font.color.rgb = GRAY_TEXT

                    chart.category_axis.tick_labels.font.size = Pt(11)
                    chart.category_axis.tick_labels.font.color.rgb = GRAY_TEXT
                    chart.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW

                    plot = chart.plots[0]
                    plot.has_data_labels = True
                    plot.data_labels.font.size = Pt(10)
                    plot.data_labels.font.color.rgb = GRAY_TEXT
                    plot.data_labels.number_format = '0.0"%"'

                    series = chart.series[0]
                    for idx, point in enumerate(series.points):
                        fill = point.format.fill
                        fill.solid()
                        if str(categories_list[idx]).endswith("*"):
                            fill.fore_color.rgb = GOLD
                        else:
                            fill.fore_color.rgb = DARK_BLUE

                    # Structural Layout Footers
                    footer_box = slide.shapes.add_textbox(Inches(0.8), Inches(6.8), Inches(11), Inches(0.4))
                    footer_box.text_frame.paragraphs[0].text = "Source: Sun Life Plan InSite Benchmarking, August 2026"
                    footer_box.text_frame.paragraphs[0].font.size = Pt(11)
                    footer_box.text_frame.paragraphs[0].font.color.rgb = DARK_BLUE

                    page_box = slide.shapes.add_textbox(Inches(11.5), Inches(6.8), Inches(1.0), Inches(0.4))
                    page_box.text_frame.paragraphs[0].text = str(slide_idx)
                    page_box.text_frame.paragraphs[0].font.size = Pt(11)
                    page_box.text_frame.paragraphs[0].font.color.rgb = DARK_BLUE

                for slide in prs.slides:
                    add_slide_logo(slide)

                # Save active presentation out to bytes stream
                ppt_buffer = BytesIO()
                prs.save(ppt_buffer)
                ppt_buffer.seek(0)

                current_year = datetime.now().year
                if len(uploaded_files) == 1:
                    ppt_filename = f"{company_name} - {benefit_type.upper()} Benchmarking {current_year}.pptx"
                else:
                    ppt_filename = f"{company_name} - Benchmarking {current_year}.pptx"

                st.success("Slide generation completed.")

                # 4. Interactive File Download Trigger Button
                st.download_button(
                    label="Download Generated PowerPoint Deck",
                    data=ppt_buffer,
                    file_name=ppt_filename,
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )
            else:
                st.error("Select at least one slide to generate the presentation.")
    elif not all_pages_data:
        st.error("Could not parse data out of the selected document(s).")
else:
    st.session_state["uploaded_files_signature"] = None
    st.session_state["slide_selection_options"] = []
    st.session_state["select_all_slides"] = False