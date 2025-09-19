
"""
Arancia Quotation Generator - Streamlit app (single-file)
Requirements:
  pip install streamlit pandas reportlab openpyxl

Run:
  streamlit run app.py

Place the Excel file "ARANCIA PRICE CLCULATORR 18.8.25.xlsx" in the same folder.

This app:
 - Loads sheets "SEMI MODULAR" and "FULL MODULAR"
 - Lets you search and add items to a quotation
 - Fill customer details
 - Generate a PDF quotation
"""
import streamlit as st
import pandas as pd
import os
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas
from datetime import datetime

EXCEL_FILE = "ARANCIA PRICE CLCULATORR 18.8.25.xlsx"

st.set_page_config(page_title="Arancia Quotation Generator", layout="wide")

st.title("Arancia Quotation Generator")

# Load data
@st.cache_data
def load_data():
    if not os.path.exists(EXCEL_FILE):
        st.error(f'Excel file not found: {EXCEL_FILE}. Upload it to the app folder.')
        return {}
    xls = pd.ExcelFile(EXCEL_FILE)
    sheets = {}
    for s in xls.sheet_names:
        df = xls.parse(s)
        # Normalize columns
        df = df.rename(columns=lambda x: str(x).strip())
        # Ensure price column exists
        price_cols = [c for c in df.columns if "PRICE" in str(c).upper()]
        price_col = price_cols[0] if price_cols else None
        if price_col:
            df["__price__"] = pd.to_numeric(df[price_col], errors="coerce").fillna(0)
        else:
            df["__price__"] = 0
        # Description column
        desc_cols = [c for c in df.columns if "PARTICULAR" in str(c).upper() or "ITEM" in str(c).upper()]
        desc_col = desc_cols[0] if desc_cols else df.columns[0]
        df["__desc__"] = df[desc_col].fillna("").astype(str)
        df["__key__"] = s + " - " + df.index.astype(str)
        sheets[s] = df.reset_index(drop=True)
    return sheets

sheets = load_data()
if not sheets:
    st.stop()

# Sidebar: customer info
st.sidebar.header("Customer details")
customer_name = st.sidebar.text_input("Customer name")
customer_address = st.sidebar.text_area("Customer address", height=100)
quotation_no = st.sidebar.text_input("Quotation number", value=f"AR-{datetime.now().strftime('%Y%m%d%H%M')}")
validity_days = st.sidebar.number_input("Quotation valid for (days)", value=30, min_value=1)
gst_percent = st.sidebar.number_input("GST %", value=18.0, min_value=0.0, step=0.5)

# Select sheet
sheet_names = list(sheets.keys())
tab = st.selectbox("Select catalog", sheet_names)

df = sheets[tab].copy()

# Search and add items
st.subheader(f"Catalog: {tab}")
col1, col2 = st.columns([3,1])
with col1:
    q = st.text_input("Search description or item", key="search")
filtered = df[df["__desc__"].str.contains(q, case=False, na=False)] if q else df

st.dataframe(filtered[["__desc__", "__price__"]].rename(columns={"__desc__":"Description","__price__":"Price (Rs)"}), use_container_width=True)

st.markdown("### Add item to quotation")
selected_index = st.number_input("Row index (from displayed table) — use the table row number", min_value=0, max_value=len(filtered)-1, value=0, step=1)
qty = st.number_input("Quantity", min_value=1, value=1, step=1)
add_btn = st.button("Add to quotation")
if add_btn:
    # map displayed index to actual df index
    real_idx = filtered.index[selected_index]
    item = df.loc[real_idx]
    if "cart" not in st.session_state:
        st.session_state.cart = []
    st.session_state.cart.append({
        "catalog": tab,
        "desc": item["__desc__"],
        "unit_price": float(item["__price__"]),
        "qty": int(qty),
        "amount": float(item["__price__"])*int(qty)
    })
    st.success("Item added to quotation")

# Cart display
st.subheader("Quotation items")
if "cart" not in st.session_state or len(st.session_state.cart)==0:
    st.info("No items added yet. Use the catalog above to add items.")
    cart = []
else:
    cart = st.session_state.cart
    cart_df = pd.DataFrame(cart)
    cart_df.index = range(1, len(cart_df)+1)
    st.dataframe(cart_df[['catalog','desc','unit_price','qty','amount']].rename(columns={
        'catalog':'Catalog','desc':'Description','unit_price':'Unit Price (Rs)','qty':'Qty','amount':'Amount (Rs)'
    }), use_container_width=True)

# Totals
subtotal = sum(item['amount'] for item in cart) if cart else 0.0
gst_amt = subtotal * (gst_percent/100.0)
total = subtotal + gst_amt

st.metric("Subtotal (Rs)", f"{subtotal:,.2f}")
st.metric(f"GST ({gst_percent:.1f}%)", f"{gst_amt:,.2f}")
st.metric("Total (Rs)", f"{total:,.2f}")

# Buttons to edit cart
col_a, col_b = st.columns(2)
with col_a:
    if st.button("Clear cart"):
        st.session_state.cart = []
        st.experimental_rerun()

# Generate PDF
st.markdown("### Generate PDF quotation")
if st.button("Generate PDF"):
    if not customer_name:
        st.error("Please fill customer name in the sidebar.")
    elif not cart:
        st.error("Add at least one item to the quotation.")
    else:
        # create pdf
        filename = f"Quotation_{quotation_no}.pdf"
        filepath = os.path.join(os.getcwd(), filename)
        c = canvas.Canvas(filepath, pagesize=A4)
        width, height = A4

        margin = 20*mm
        x = margin
        y = height - margin

        # Header
        c.setFont("Helvetica-Bold", 14)
        c.drawString(x, y, "ARANCIA")
        c.setFont("Helvetica", 10)
        c.drawString(x, y-16, "Quotation")
        c.setFont("Helvetica", 9)
        c.drawString(x, y-32, f"Quotation No: {quotation_no}")
        c.drawString(x+300, y-32, f"Date: {datetime.now().strftime('%d-%b-%Y')}")

        # Customer
        c.setFont("Helvetica-Bold", 10)
        c.drawString(x, y-58, "To:")
        c.setFont("Helvetica", 9)
        text = c.beginText(x, y-72)
        text.textLine(customer_name)
        for line in customer_address.splitlines():
            text.textLine(line)
        c.drawText(text)

        # Table header
        y_table = y-140
        c.setFont("Helvetica-Bold", 9)
        c.drawString(x, y_table, "S.No")
        c.drawString(x+40, y_table, "Description")
        c.drawString(x+340, y_table, "Unit Price")
        c.drawString(x+420, y_table, "Qty")
        c.drawString(x+460, y_table, "Amount")
        c.line(x, y_table-2, width-margin, y_table-2)

        c.setFont("Helvetica", 9)
        y_pos = y_table - 16
        for i, it in enumerate(cart, start=1):
            if y_pos < margin + 80:
                c.showPage()
                y_pos = height - margin - 40
            c.drawString(x, y_pos, str(i))
            desc = (it['desc'][:60] + '...') if len(it['desc'])>60 else it['desc']
            c.drawString(x+40, y_pos, desc)
            c.drawRightString(x+420, y_pos, f"{it['unit_price']:,.2f}")
            c.drawRightString(x+480, y_pos, str(it['qty']))
            c.drawRightString(width-margin, y_pos, f"{it['amount']:,.2f}")
            y_pos -= 14

        # Totals
        y_tot = y_pos - 20
        c.line(x, y_tot+12, width-margin, y_tot+12)
        c.drawRightString(width-margin, y_tot, f"Subtotal: {subtotal:,.2f}")
        c.drawRightString(width-margin, y_tot-16, f"GST ({gst_percent:.1f}%): {gst_amt:,.2f}")
        c.setFont("Helvetica-Bold", 10)
        c.drawRightString(width-margin, y_tot-36, f"Total: {total:,.2f}")

        # Footer
        c.setFont("Helvetica", 8)
        c.drawString(x, margin+20, f"Validity: {validity_days} days from date of quotation.")
        c.drawString(x, margin+6, "Thank you for considering Arancia.")

        c.save()
        st.success(f"PDF generated: {filename}")
        with open(filepath, "rb") as f:
            st.download_button("Download PDF", f, file_name=filename, mime="application/pdf")
