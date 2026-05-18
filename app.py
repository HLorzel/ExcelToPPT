import streamlit as st
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from io import BytesIO

def get_data_from_sheet(ws):
    """Find the bounding box of cells with data and return as list of lists (trimming empty borders)."""
    min_row = min_col = max_row = max_col = None
    for row_idx, row in enumerate(ws.iter_rows(), 1):
        for col_idx, cell in enumerate(row, 1):
            if cell.value is not None:
                if min_row is None or row_idx < min_row:
                    min_row = row_idx
                if max_row is None or row_idx > max_row:
                    max_row = row_idx
                if min_col is None or col_idx < min_col:
                    min_col = col_idx
                if max_col is None or col_idx > max_col:
                    max_col = col_idx
    if min_row is None:
        return []
    data = []
    for row in ws.iter_rows(
        min_row=min_row, max_row=max_row,
        min_col=min_col, max_col=max_col,
        values_only=True
    ):
        data.append([cell if cell is not None else "" for cell in row])
    return data

def create_ppt_from_excel(file_bytes):
    """Create a PPTX with dark mode slides. Tries to preserve Excel formatting, column/row sizes, fonts and colors."""
    wb = load_workbook(BytesIO(file_bytes), data_only=True)
    prs = Presentation()

    # Dark mode colors
    DARK_BG = RGBColor(30, 30, 30)          # near black
    TITLE_COLOR = RGBColor(240, 240, 240)   # light gray/white

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        data = get_data_from_sheet(ws)

        if not data or len(data[0]) == 0:
            continue

        rows = len(data)
        cols = len(data[0])
        min_row, min_col = None, None

        # Recompute bounds so we can access original cells for formatting
        for row_idx, row in enumerate(ws.iter_rows(), 1):
            for col_idx, cell in enumerate(row, 1):
                if cell.value is not None:
                    if min_row is None or row_idx < min_row: min_row = row_idx
                    if min_col is None or col_idx < min_col: min_col = col_idx

        # Create slide + dark background
        blank_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(blank_layout)
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = DARK_BG

        # Title (light color for dark mode)
        title_shape = slide.shapes.add_textbox(
            Inches(0.4), Inches(0.2), Inches(12.5), Inches(0.55)
        )
        tf = title_shape.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = sheet_name
        p.font.size = Pt(24)
        p.font.bold = True
        p.font.color.rgb = TITLE_COLOR

        # === Calculate good table size that fits the slide ===
        slide_width = prs.slide_width
        slide_height = prs.slide_height
        margin = Inches(0.35)
        title_space = Inches(0.85)
        available_width = slide_width - 2 * margin
        available_height = slide_height - title_space - margin

        avail_w_inch = available_width.inches if hasattr(available_width, "inches") else float(available_width)
        avail_h_inch = available_height.inches if hasattr(available_height, "inches") else float(available_height)

        table_width_inch = min(avail_w_inch, 12.0)
        table_height_inch = min(avail_h_inch, 0.42 * rows + 0.3)

        table_shape = slide.shapes.add_table(
            rows, cols,
            margin, title_space,
            Inches(table_width_inch), Inches(table_height_inch)
        )
        table = table_shape.table

        # === Fill table + copy formatting from Excel ===
        for i in range(rows):
            excel_row = min_row + i
            for j in range(cols):
                excel_col = min_col + j
                cell = ws.cell(row=excel_row, column=excel_col)
                value = cell.value

                ppt_cell = table.cell(i, j)
                ppt_cell.text = "" if value is None else str(value)

                # Copy font properties (bold, italic, size, color)
                try:
                    if cell.font:
                        for paragraph in ppt_cell.text_frame.paragraphs:
                            for run in paragraph.runs:
                                if cell.font.bold:
                                    run.font.bold = True
                                if cell.font.italic:
                                    run.font.italic = True
                                if cell.font.size:
                                    size = cell.font.size.pt if hasattr(cell.font.size, "pt") else float(cell.font.size)
                                    if size:
                                        run.font.size = Pt(size)
                                if cell.font.color and cell.font.color.rgb:
                                    rgb = str(cell.font.color.rgb)
                                    if len(rgb) == 6:
                                        r, g, b = int(rgb[0:2], 16), int(rgb[2:4], 16), int(rgb[4:6], 16)
                                        run.font.color.rgb = RGBColor(r, g, b)
                except Exception:
                    pass

                # Copy cell background color
                try:
                    if cell.fill and cell.fill.patternType == "solid":
                        fg = cell.fill.fgColor
                        if fg and fg.rgb and str(fg.rgb) not in ("00000000", "None"):
                            rgb = str(fg.rgb)
                            if len(rgb) == 6:
                                r, g, b = int(rgb[0:2], 16), int(rgb[2:4], 16), int(rgb[4:6], 16)
                                ppt_cell.fill.solid()
                                ppt_cell.fill.fore_color.rgb = RGBColor(r, g, b)
                except Exception:
                    pass

        # === Preserve column widths from Excel (auto-scaled to fit) ===
        total_desired_width = 0
        col_widths = []
        for j in range(cols):
            col_letter = get_column_letter(min_col + j)
            col_dim = ws.column_dimensions.get(col_letter)
            if col_dim and col_dim.width:
                w = float(col_dim.width) * 0.11
            else:
                max_len = max(len(str(data[i][j])) for i in range(rows)) if rows > 0 else 8
                w = max(0.6, min(max_len * 0.13, 3.5))
            col_widths.append(w)
            total_desired_width += w

        if total_desired_width > table_width_inch:
            scale = table_width_inch / total_desired_width
            col_widths = [w * scale for w in col_widths]

        for j, w in enumerate(col_widths):
            table.columns[j].width = Inches(w)

        # === Preserve row heights from Excel ===
        for i in range(rows):
            excel_row = min_row + i
            row_dim = ws.row_dimensions.get(excel_row)
            if row_dim and row_dim.height:
                table.rows[i].height = Pt(float(row_dim.height))
            else:
                table.rows[i].height = Pt(16)

    if len(prs.slides) == 0:
        return None, 0, "No sheets with data were found in the Excel file."

    output = BytesIO()
    prs.save(output)
    output.seek(0)
    return output, len(prs.slides), None


# ---------------- Streamlit UI ----------------
st.set_page_config(
    page_title="Excel → PowerPoint",
    page_icon="📊",
    layout="centered"
)

st.title("📊 Excel Sheets → PowerPoint Slides")
st.markdown(
    "Upload an Excel file. Each sheet with data will become one slide with a title + table "
    "(only the used data range is copied, empty borders are trimmed)."
)

uploaded_file = st.file_uploader(
    "Upload your Excel file",
    type=["xlsx", "xls", "xlsm"],
    help="Supports .xlsx, .xls, .xlsm (formulas will use cached values if available)"
)

if uploaded_file is not None:
    st.info(f"File loaded: **{uploaded_file.name}** ({uploaded_file.size / 1024:.1f} KB)")
    
    if st.button("🚀 Generate PowerPoint", type="primary", use_container_width=True):
        with st.spinner("Processing sheets and building slides..."):
            try:
                file_bytes = uploaded_file.getvalue()
                ppt_buffer, num_slides, error = create_ppt_from_excel(file_bytes)
                
                if error:
                    st.error(error)
                else:
                    st.success(f"✅ PowerPoint generated successfully with **{num_slides}** slide(s)!")
                    
                    st.download_button(
                        label="⬇️ Download PowerPoint (.pptx)",
                        data=ppt_buffer,
                        file_name=f"{uploaded_file.name.rsplit('.', 1)[0]}_slides.pptx",
                        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                        use_container_width=True
                    )
            except Exception as e:
                st.error(f"Something went wrong: {str(e)}")
                st.exception(e)

st.markdown("---")
st.caption(
    "Dark mode slides • Preserves Excel fonts, colors, column widths & row heights where possible • "
    "Large tables are auto-scaled to fit the slide."
)
