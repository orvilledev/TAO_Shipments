import io
import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

st.set_page_config(page_title="TAO Shipments – Carton Totals", layout="centered")
st.title("TAO Shipments – Carton Quantity Tool")
st.markdown(
    "Upload an Excel file. The app reads **Column E** (UPC), **Column F** (Quantity), "
    "and **Column H** (Carton), forward-fills blank carton cells, then lets you download "
    "the cleaned output."
)

uploaded_file = st.file_uploader("Upload Excel file", type=["xlsx", "xls"])

if uploaded_file is not None:
    df = pd.read_excel(uploaded_file, header=0)

    if df.shape[1] < 8:
        st.error(
            f"The uploaded file only has {df.shape[1]} columns. "
            "At least 8 columns (A–H) are required."
        )
        st.stop()

    col_e = df.columns[4]  # UPC
    col_f = df.columns[5]  # Quantity
    col_h = df.columns[7]  # Carton

    df[col_h] = df[col_h].ffill()

    output_df = df[[col_e, col_f, col_h]].copy()
    output_df.columns = ["UPC", "Quantity", "Carton"]
    output_df["UPC"] = output_df["UPC"].apply(
        lambda x: str(int(x)) if pd.notna(x) and isinstance(x, float) else str(x)
    )
    output_df["UPC"] = output_df["UPC"].replace("nan", "")
    output_df = output_df[output_df["UPC"].str.strip() != ""].reset_index(drop=True)
    output_df["Quantity"] = pd.to_numeric(output_df["Quantity"], errors="coerce").fillna(0).astype(int)
    output_df["Carton"] = output_df["Carton"].apply(
        lambda x: int(x) if pd.notna(x) and isinstance(x, float) else x
    )
    output_df["Carton"] = output_df["Carton"].fillna("").astype(str).replace("nan", "")

    pivot_data = output_df[output_df["Carton"] != ""].copy()
    pivot_df = pivot_data.pivot_table(
        index="UPC", columns="Carton", values="Quantity", aggfunc="sum", fill_value=0
    )
    carton_cols = sorted(pivot_df.columns, key=lambda x: int(x) if str(x).isdigit() else x)
    pivot_df = pivot_df[carton_cols]
    pivot_df = pivot_df.reset_index()

    total_units = output_df["Quantity"].sum()
    total_cartons = output_df.loc[output_df["Carton"] != "", "Carton"].nunique()

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        output_df.to_excel(writer, index=False, sheet_name="Box Contents")
        ws = writer.sheets["Box Contents"]
        ws.column_dimensions["A"].width = 20

        thin = Side(style="thin")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        bold = Font(bold=True)
        header_fill = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")

        for cell in ws[1]:
            cell.font = bold
            cell.fill = header_fill

        detail_summary_row = len(output_df) + 2
        ws.cell(row=detail_summary_row, column=1, value="Total Units").font = bold
        ws.cell(row=detail_summary_row, column=2, value=total_units).font = bold

        start_col = 5
        hdr = ws.cell(row=1, column=start_col, value="UPC")
        hdr.font = bold
        hdr.fill = header_fill
        for ci, carton in enumerate(carton_cols):
            hdr = ws.cell(row=1, column=start_col + 1 + ci, value=f"Carton {carton}")
            hdr.font = bold
            hdr.fill = header_fill
        for ri, row_data in enumerate(pivot_df.itertuples(index=False), start=2):
            ws.cell(row=ri, column=start_col, value=row_data[0])
            for ci in range(len(carton_cols)):
                val = row_data[1 + ci]
                ws.cell(row=ri, column=start_col + 1 + ci, value=val if val != 0 else None)

        ws.column_dimensions["E"].width = 20
        from openpyxl.utils import get_column_letter
        for ci in range(len(carton_cols)):
            col_letter = get_column_letter(start_col + 1 + ci)
            ws.column_dimensions[col_letter].width = 12

        summary_row = len(pivot_df) + 3
        ws.cell(row=summary_row, column=start_col, value="Total Cartons").font = bold
        ws.cell(row=summary_row, column=start_col + 1, value=total_cartons).font = bold

        center = Alignment(horizontal="center", vertical="center")
        total_cols = start_col + len(carton_cols)
        total_rows = max(ws.max_row, summary_row)

        detail_last_row = len(output_df) + 1
        for row in ws.iter_rows(min_row=1, max_row=detail_last_row, min_col=1, max_col=3):
            for cell in row:
                cell.alignment = center
                cell.border = border

        for cell in [ws.cell(row=detail_summary_row, column=1), ws.cell(row=detail_summary_row, column=2)]:
            cell.alignment = center
            cell.border = border

        pivot_last_row = len(pivot_df) + 1
        for row in ws.iter_rows(min_row=1, max_row=pivot_last_row, min_col=start_col, max_col=total_cols):
            for cell in row:
                cell.alignment = center
                cell.border = border

        for cell in [ws.cell(row=summary_row, column=start_col), ws.cell(row=summary_row, column=start_col + 1)]:
            cell.alignment = center
            cell.border = border

        wb = writer.book
        ws2 = wb.create_sheet("Dimensions")
        ws2.cell(row=1, column=1, value="Carton")
        ws2.cell(row=1, column=2, value="Length")
        ws2.cell(row=1, column=3, value="Width")
        ws2.cell(row=1, column=4, value="Height")
        ws2.cell(row=1, column=5, value="Weight")
        for cell in ws2[1]:
            cell.font = bold
            cell.fill = header_fill
            cell.alignment = center
            cell.border = border
        ws2.column_dimensions["A"].width = 12
        ws2.column_dimensions["B"].width = 12
        ws2.column_dimensions["C"].width = 12
        ws2.column_dimensions["D"].width = 12
        ws2.column_dimensions["E"].width = 12
    buf.seek(0)

    st.download_button(
        label="Download Output Excel",
        data=buf,
        file_name="carton_output.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
