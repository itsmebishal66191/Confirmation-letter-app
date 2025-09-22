import pandas as pd
import os
import io
from datetime import datetime
import zipfile
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
import streamlit as st

# --------------------------
# PDF generation functions
# --------------------------
def format_amount(value):
    if value == "-" or pd.isna(value):
        return "-"
    try:
        return f"{float(value):,.2f}"
    except:
        return str(value)

def generate_confirmation_pdfs(df):
    df.fillna("-", inplace=True)

    output_folder = "temp_confirmation_letters"
    os.makedirs(output_folder, exist_ok=True)
    
    # PDF styles
    styles = getSampleStyleSheet()
    large_normal = ParagraphStyle(
        'large_normal',
        parent=styles['Normal'],
        fontSize=9,
        leading=12
    )

    generated_files = []

    for index, row in df.iterrows():
        # Skip if essential columns missing
        essential_cols = ["Tradename", "Sender Company's Name", "PAN", "Sender Company's PAN No.", "Sender Company's Address"]
        if any(row.get(col, "-") == "-" for col in essential_cols):
            continue

        filename = os.path.join(output_folder, f"Confirmation_{str(row['Tradename']).replace(' ', '_')}.pdf")
        doc = SimpleDocTemplate(filename, pagesize=A4, topMargin=20, bottomMargin=20, leftMargin=20, rightMargin=20)

        elements = []

        # Receiver info
        elements.append(Paragraph("To,", large_normal))
        elements.append(Paragraph(str(row["Tradename"]), large_normal))
        elements.append(Paragraph("Vat/Pan No.: " + str(row["PAN"]), large_normal))
        elements.append(Paragraph(str(row.get("Receiver Company's Address", "-")), large_normal))
        elements.append(Spacer(1, 8))

        # Subject
        subject_text = (
            "<b>Subject: Balance Confirmation and Transaction details between "
            + str(row["Sender Company's Name"])
            + " and "
            + str(row["Tradename"])
            + " for FY 2081/82.</b>"
        )
        elements.append(Paragraph(subject_text, large_normal))
        elements.append(Spacer(1, 8))

        # Greeting
        intro_text = (
            "Dear Sir/Ma’am,<br/><br/>"
            "We would like to request you to check and confirm the transactions entered between us "
            "during FY 2081/82 and closing balance as per following details:"
        )
        elements.append(Paragraph(intro_text, large_normal))
        elements.append(Spacer(1, 8))

        # Transaction table
        data = [
            ["Particulars", "Amount (Rs)"],
            ["Opening Balance (" + str(row.get("Opening Dr/Cr", "-")) + ")", format_amount(row.get("OpeningBalance"))],
            ["Service Purchase - Capital", format_amount(row.get("ServicePurchaseCapital"))],
            ["Service Purchase - Others", format_amount(row.get("ServicePurchaseOthers"))],
            ["Goods Purchase - Capital", format_amount(row.get("GoodPurchaseCapital"))],
            ["Goods Purchase - Others", format_amount(row.get("GoodPurchaseOthers"))],
            ["VAT on Purchase", format_amount(row.get("VAT on Purchase"))],
            ["Exempt Purchase", format_amount(row.get("Exempt Purchase"))],
            ["Purchase Return", format_amount(row.get("Purchase Return"))],
            ["Service Sales", format_amount(row.get("ServiceSales"))],
            ["Goods Sales", format_amount(row.get("GoodSales"))],
            ["VAT on Sales", format_amount(row.get("VAT on Sales"))],
            ["Exempt Sales", format_amount(row.get("Exempt Sales"))],
            ["Sales Return", format_amount(row.get("Sales Return"))],
            ["TDS Deducted By Party", format_amount(row.get("TDS Deducted By Party"))],
            ["TDS Deducted By Us", format_amount(row.get("TDS Deducted By Us"))],
            ["Retention Money", format_amount(row.get("Retention Money"))],
            ["Closing Balance (" + str(row.get("Closing Dr/Cr", "-")) + ")", format_amount(row.get("ClosingBalance"))],
        ]

        table = Table(data, colWidths=[A4[0]*0.6, A4[0]*0.35])
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.black),
            ("ALIGN", (0, 0), (-1, -1), "LEFT"),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 8.5),
            ("BOTTOMPADDING", (0, 0), (-1, 0), 6),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.black),
        ]))
        elements.append(table)
        elements.append(Spacer(1, 10))

        # Closing text
        closing_text = (
            "Please add your confirmation or return us received copy with sign and official stamp on this letter within 15 days of its receipt, "
            "else we will assume that you have accepted our confirmation."
        )
        elements.append(Paragraph(closing_text, large_normal))
        elements.append(Spacer(1, 12))

        # Footer signatures
        elements.append(Paragraph("From " + str(row["Sender Company's Name"]), large_normal))
        elements.append(Paragraph(
            "(Sign and Stamp)<br/>Name:<br/>Designation:<br/>Vat/Pan no.: "
            + str(row["Sender Company's PAN No."])
            + "<br/>"
            + str(row["Sender Company's Address"]),
            large_normal
        ))
        elements.append(Spacer(1, 15))
        elements.append(Paragraph("For " + str(row["Tradename"]), large_normal))
        elements.append(Paragraph(
            "(Sign and Stamp)<br/>Name:<br/>Designation:<br/>Vat/Pan no.: "
            + str(row["PAN"]),
            large_normal
        ))

        doc.build(elements)
        generated_files.append(filename)

    return generated_files

# --------------------------
# Streamlit UI
# --------------------------
st.title("Confirmation Letter PDF Generator")
st.write("Upload an Excel file (.xlsx) and generate all confirmation letters as PDF.")

uploaded_file = st.file_uploader("Choose an Excel file", type="xlsx")

if uploaded_file:
    try:
        df = pd.read_excel(uploaded_file)
        st.success(f"✅ Excel file '{uploaded_file.name}' loaded successfully!")
        
        if st.button("Generate PDFs"):
            with st.spinner("Generating confirmation letters..."):
                pdf_files = generate_confirmation_pdfs(df)

                # Zip all PDFs
                zip_buffer = io.BytesIO()
                with zipfile.ZipFile(zip_buffer, "w") as zip_file:
                    for file_path in pdf_files:
                        zip_file.write(file_path, os.path.basename(file_path))
                zip_buffer.seek(0)

                st.success(f"🎉 {len(pdf_files)} confirmation letters generated!")
                st.download_button(
                    label="Download all PDFs as ZIP",
                    data=zip_buffer,
                    file_name=f"Confirmation_Letters_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip",
                    mime="application/zip"
                )
    except Exception as e:
        st.error(f"❌ Error: {e}")
