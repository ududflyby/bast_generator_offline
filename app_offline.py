import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from datetime import datetime
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.pdfgen import canvas
import io
import os

# canvas numbering
class NumberedCanvas(canvas.Canvas):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._saved = []

    def showPage(self):
        self._saved.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        total = len(self._saved)
        for state in self._saved:
            self.__dict__.update(state)
            self.draw_page_number(total)
            super().showPage()
        super().save()

    def draw_page_number(self, total):
        page = self.getPageNumber()
        text = f"{page}/{total}"
        self.setFont("Helvetica", 9)
        self.drawRightString(A4[0] - 40, 0.5 * inch, text)

# pdf generator
def generate_pdf(df, tanggal, warehouse, courier, driver, police, total_koli, save_path):

    margin = 0.5 * inch
    doc = SimpleDocTemplate(
        save_path, pagesize=A4,
        leftMargin=margin, rightMargin=margin,
        topMargin=margin, bottomMargin=margin
    )

    styles = getSampleStyleSheet()
    elements = []

    # header frame
    title_style = ParagraphStyle(
        "CenteredTitle",
        parent=styles["Title"],
        alignment=1,
        fontSize=18,
        spaceAfter=10
    )
    elements.append(Paragraph("<b>BERITA ACARA SERAH TERIMA</b>", title_style))
    elements.append(Spacer(1, 10))

    # header
    tanggal_str = tanggal.strftime('%d/%m/%Y %H:%M:%S')
    header_left = f"""
        <b>Tanggal:</b> {tanggal_str}<br/>
        <b>Warehouse:</b> {warehouse}<br/>
        <b>Courier Name:</b> {courier}<br/>
        <b>Driver Name:</b> {driver}<br/>
        <b>Police Number:</b> {police}<br/>
    """

    # logic hitung total qty

    koli_style = ParagraphStyle("Koli", parent=styles["Normal"], alignment=1, fontSize=20)
    label_style = ParagraphStyle("Label", parent=styles["Normal"], alignment=1, fontSize=12)

    total_box = Table(
        [
            [Paragraph("<b>TOTAL KOLI</b>", label_style)],
            [Paragraph(f"<b>{total_koli}</b>", koli_style)]
        ],
        colWidths=[150],
        rowHeights=[25, 35]
    )

    total_box.setStyle(TableStyle([
        ("BOX", (0,0), (-1,-1), 2, colors.black),
        ("BACKGROUND", (0,0), (-1,0), colors.whitesmoke),
        ("ALIGN", (0,0), (-1,-1), "CENTER"),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
    ]))

    page_width = A4[0] - (margin * 2)
    header_width = page_width - 150

    header_table = Table([[Paragraph(header_left, styles["Normal"]), total_box]],
                         colWidths=[header_width, 150])

    elements.append(header_table)
    elements.append(Spacer(1, 10))

    # data frame cleaner start here
    expected_order = ["NO", "DELIVERY ORDER", "AIRWAYBILL", "STATE", "PROVIDER", "KOLI QTY"]
    df_clean = df.copy().fillna("")
    df_clean = df_clean[expected_order]

    header = list(df_clean.columns)
    data = df_clean.values.tolist()

    column_width_percent = {
        "NO": 0.05,
        "DELIVERY ORDER": 0.20,
        "AIRWAYBILL": 0.25,
        "STATE": 0.10,
        "PROVIDER": 0.20,
        "KOLI QTY": 0.08
    }

    col_widths = [page_width * column_width_percent[c] for c in header]

    table = Table([header] + data, repeatRows=1, colWidths=col_widths)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.darkgrey),
        ("TEXTCOLOR", (0,0), (-1,0), colors.whitesmoke),
        ("GRID", (0,0), (-1,-1), 0.3, colors.black),
        ("FONTSIZE", (0,0), (-1,-1), 8),
        ("ALIGN", (0,0), (-1,-1), "CENTER"),
    ]))

    elements.append(table)
    elements.append(Spacer(1, 15))

    sign = Table(
        [
            ["Diperiksa oleh", "Diserahkan oleh", "Diterima oleh"],
            ["", "", ""], ["", "", ""], ["", "", ""],
            ["__________________", "__________________", "__________________"],
            ["(Security WH)", "(Dispatcher WH)", "(Driver Courier)"],
        ],
        colWidths=[page_width/3]*3
    )

    sign.setStyle(TableStyle([("ALIGN", (0,0), (-1,-1), "CENTER")]))

    elements.append(sign)
    doc.build(elements, canvasmaker=NumberedCanvas)

#conversion & validator

def select_file():
    file_path = filedialog.askopenfilename(
        title="Select CSV or Excel",
        filetypes=[("CSV Files", "*.csv"), ("Excel Files", "*.xlsx *.xls")]
    )
    entry_file.delete(0, tk.END)
    entry_file.insert(0, file_path)

def run_generate():
    try:
        file_path = entry_file.get()
        if not os.path.exists(file_path):
            messagebox.showerror("Error", "Please select a valid file")
            return

        # buat baca file
        if file_path.lower().endswith(".csv"):
            df = pd.read_csv(file_path)
        else:
            df = pd.read_excel(file_path)

        if "KOLI QTY" not in df.columns:
            messagebox.showerror("Error", "Missing column: KOLI QTY")
            return

        total_koli = int(pd.to_numeric(df["KOLI QTY"], errors="coerce").fillna(0).sum())

        # ambil data dari input
        tanggal = datetime.now()
        warehouse = entry_warehouse.get()
        courier = entry_courier.get()
        driver = entry_driver.get()
        police = entry_police.get()

        save_path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF Files", "*.pdf")],
            initialfile=f"BAST_{warehouse}_{courier}_{police}.pdf"
        )

        if not save_path:
            return

        generate_pdf(df, tanggal, warehouse, courier, driver, police, total_koli, save_path)
        messagebox.showinfo("Success", "PDF successfully generated!")

    except Exception as e:
        messagebox.showerror("Error", str(e))

# GUI code start here

root = tk.Tk()
root.title("BAST Generator (Offline Version)")
root.geometry("500x450")

tk.Label(root, text="Warehouse").pack()
entry_warehouse = tk.Entry(root, width=40)
entry_warehouse.pack()

tk.Label(root, text="Courier Name").pack()
entry_courier = tk.Entry(root, width=40)
entry_courier.pack()

tk.Label(root, text="Driver Name").pack()
entry_driver = tk.Entry(root, width=40)
entry_driver.pack()

tk.Label(root, text="Police Number").pack()
entry_police = tk.Entry(root, width=40)
entry_police.pack()

tk.Label(root, text="Select CSV/XLSX File").pack(pady=5)
entry_file = tk.Entry(root, width=40)
entry_file.pack()
tk.Button(root, text="Browse...", command=select_file).pack(pady=5)

tk.Button(root, text="Generate PDF", command=run_generate, height=2).pack(pady=20)

root.mainloop()
