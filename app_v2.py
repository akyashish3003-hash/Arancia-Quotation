
'''
Arancia Quotation System - Version 2
Features:
 - SQLite storage for customers and saved quotations
 - Load catalog from Excel (two sheets: SEMI MODULAR, FULL MODULAR)
 - Customer management (add / search)
 - Build quotation from catalog items and custom items
 - Professional PDF generator (logo, header, project details, terms, signature)
Requirements:
  pip install streamlit pandas reportlab openpyxl sqlalchemy pillow
Run:
  streamlit run app_v2.py
Place "ARANCIA PRICE CLCULATORR 18.8.25.xlsx" in the same folder as this file.
You can also upload a company logo in the app.
'''
import streamlit as st
import pandas as pd
import sqlite3, os
from datetime import datetime
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader
from PIL import Image
import io
import json

DB_FILE = "arancia.db"
EXCEL_FILE = "ARANCIA PRICE CLCULATORR 18.8.25.xlsx"

st.set_page_config(page_title="Arancia Quotation System", layout="wide")

st.title("Arancia Quotation System — Professional")

# ---------------------
# Database helpers
# ---------------------
def init_db():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute(\"\"\"
    CREATE TABLE IF NOT EXISTS customers (
        id INTEGER PRIMARY KEY,
        name TEXT,
        phone TEXT,
        email TEXT,
        address TEXT,
        meta TEXT,
        created_at TEXT
    )
    \"\"\")
    c.execute(\"\"\"
    CREATE TABLE IF NOT EXISTS quotations (
        id INTEGER PRIMARY KEY,
        quote_no TEXT,
        customer_id INTEGER,
        data TEXT,
        subtotal REAL,
        gst REAL,
        total REAL,
        status TEXT,
        created_at TEXT,
        FOREIGN KEY(customer_id) REFERENCES customers(id)
    )
    \"\"\")
    conn.commit()
    conn.close()

def add_customer(name, phone, email, address):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    now = datetime.now().isoformat()
    c.execute('INSERT INTO customers (name,phone,email,address,meta,created_at) VALUES (?,?,?,?,?,?)',
              (name, phone, email, address, "", now))
    conn.commit()
    cid = c.lastrowid
    conn.close()
    return cid

def search_customers(q):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    qlike = f\"%{q}%\"
    c.execute('SELECT id,name,phone,email,address,created_at FROM customers WHERE name LIKE ? OR phone LIKE ? OR email LIKE ?',
              (qlike, qlike, qlike))
    rows = c.fetchall()
    conn.close()
    return rows

def get_customer(cid):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute('SELECT id,name,phone,email,address,meta,created_at FROM customers WHERE id=?',(cid,))
    row = c.fetchone()
    conn.close()
    return row

def save_quotation(quote_no, customer_id, data_dict, subtotal, gst, total, status=\"Draft\"):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    now = datetime.now().isoformat()
    c.execute('INSERT INTO quotations (quote_no,customer_id,data,subtotal,gst,total,status,created_at) VALUES (?,?,?,?,?,?,?,?)',
              (quote_no, customer_id, json.dumps(data_dict), subtotal, gst, total, status, now))
    conn.commit()
    qid = c.lastrowid
    conn.close()
    return qid

def list_quotations(limit=50):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute('SELECT q.id,q.quote_no,c.name,q.subtotal,q.gst,q.total,q.status,q.created_at FROM quotations q LEFT JOIN customers c ON q.customer_id=c.id ORDER BY q.created_at DESC LIMIT ?',(limit,))
    rows = c.fetchall()
    conn.close()
    return rows

def get_quotation(qid):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute('SELECT id,quote_no,customer_id,data,subtotal,gst,total,status,created_at FROM quotations WHERE id=?',(qid,))
    row = c.fetchone()
    conn.close()
    if row:
        d = list(row)
        d[3] = json.loads(d[3])
        return d
    return None

# ---------------------
# Load catalog
# ---------------------
@st.cache_data
def load_catalog():
    if not os.path.exists(EXCEL_FILE):
        return {}
    xls = pd.ExcelFile(EXCEL_FILE)
    sheets = {}
    for s in xls.sheet_names:
        df = xls.parse(s)
        df = df.rename(columns=lambda x: str(x).strip())
        price_cols = [c for c in df.columns if \"PRICE\" in str(c).upper()]
        price_col = price_cols[0] if price_cols else None
        if price_col:
            df[\"__price__\"] = pd.to_numeric(df[price_col], errors=\"coerce\").fillna(0)
        else:
            df[\"__price__\"] = 0
        desc_cols = [c for c in df.columns if \"PARTICULAR\" in str(c).upper() or \"ITEM\" in str(c).upper()]
        desc_col = desc_cols[0] if desc_cols else df.columns[0]
        df[\"__desc__\"] = df[desc_col].fillna(\"\").astype(str)
        df[\"__key__\"] = s + \" - \" + df.index.astype(str)
        sheets[s] = df.reset_index(drop=True)
    return sheets

init_db()
catalog = load_catalog()

# ---------------------
# Sidebar: company info and logo
# ---------------------
st.sidebar.header(\"Company & App Settings\")
company_name = st.sidebar.text_input(\"Company name\", value=\"ARANCIA\")
company_address = st.sidebar.text_area(\"Company address\", value=\"Your company address here\")
company_cin = st.sidebar.text_input(\"CIN / GST\", value=\"\")
logo_file = st.sidebar.file_uploader(\"Upload company logo (PNG/JPG, optional)\", type=['png','jpg','jpeg'])

logo_image = None
if logo_file:
    logo_image = Image.open(logo_file)

# ---------------------
# Main navigation
# ---------------------
page = st.sidebar.selectbox(\"Go to\", [\"Customers\", \"Build Quotation\", \"Quotation History\", \"View Quotation\"])

# ---------------------
# Customers page
# ---------------------
if page == \"Customers\":
    st.header(\"Customers\")
    with st.form(\"add_customer\"):
        st.subheader(\"Add new customer\")
        cname = st.text_input(\"Name\")
        cphone = st.text_input(\"Phone\")
        cemail = st.text_input(\"Email\")
        caddr = st.text_area(\"Address\")
        submitted = st.form_submit_button(\"Add customer\")
        if submitted:
            if not cname:
                st.error(\"Name required\")
            else:
                cid = add_customer(cname, cphone, cemail, caddr)
                st.success(f\"Customer added (ID: {cid})\")
    st.markdown(\"---\")
    st.subheader(\"Search customers\")
    q = st.text_input(\"Search by name/phone/email\")
    if q:
        rows = search_customers(q)
        if rows:
            for r in rows:
                st.write(f\"ID: {r[0]} • **{r[1]}** — {r[2]} — {r[3]}\")
                st.caption(r[4] or \"\")
        else:
            st.info(\"No matches found\")

# ---------------------
# Build Quotation page
# ---------------------
if page == \"Build Quotation\":
    st.header(\"Build Quotation\")
    # select or create customer
    st.subheader(\"Select customer\")
    col1,col2 = st.columns([2,1])
    with col1:
        cust_q = st.text_input(\"Search customer (name/phone/email)\")
        cust_list = search_customers(cust_q) if cust_q else []
        cust_map = {r[0]: r[1] for r in cust_list}
        sel_cid = st.number_input(\"Or enter Customer ID (for existing)\", min_value=0, value=0, step=1)
        if sel_cid==0:
            st.info(\"Or add a new customer below\")
    with col2:
        if st.button(\"Pick first search result\") and cust_list:
            sel_cid = cust_list[0][0]
            st.success(f\"Selected customer ID {sel_cid}\")

    st.subheader(\"Or add a quick customer\")
    quick_name = st.text_input(\"Quick name\")
    quick_add_btn = st.button(\"Add quick customer\")
    if quick_add_btn and quick_name:
        sel_cid = add_customer(quick_name, \"\", \"\", \"\")
        st.success(f\"Added customer ID {sel_cid}\")

    # quotation metadata
    st.subheader(\"Quotation details\")
    quote_no = st.text_input(\"Quotation number\", value=f\"AR-{datetime.now().strftime('%Y%m%d%H%M%S')}\")
    prop_name = st.text_input(\"Property / Project name\")
    built_area = st.text_input(\"Built-up area (e.g. 1243 Sq.ft)\")
    config = st.text_input(\"Property config (e.g. 3 BHK)\")
    design_expert = st.text_input(\"Design expert\")
    quote_validity = st.date_input(\"Valid till\", value=datetime.now().date())

    # Catalog selection
    st.subheader(\"Catalog / Items\")
    cart = st.session_state.get(\"cart\", [])

    if catalog:
        sheet = st.selectbox(\"Catalog sheet\", list(catalog.keys()))
        df = catalog[sheet]
        qsearch = st.text_input(\"Search catalog items (description)\")
        filtered = df[df[\"__desc__\"].str.contains(qsearch, case=False, na=False)] if qsearch else df
        st.dataframe(filtered[[\"__desc__\",\"__price__\"]].rename(columns={\"__desc__\":\"Description\",\"__price__\":\"Price (Rs)\"}), use_container_width=True)
        sel_idx = st.number_input(\"Row index (from displayed table) — use the table row number\", min_value=0, max_value=max(0,len(filtered)-1), value=0, step=1)
        qty = st.number_input(\"Qty\", min_value=1, value=1, step=1)
        add_item = st.button(\"Add selected item to cart\")
        if add_item:
            real_idx = filtered.index[sel_idx]
            item = df.loc[real_idx]
            itm = {
                \"desc\": item[\"__desc__\"],
                \"unit_price\": float(item[\"__price__\"]),
                \"qty\": int(qty),
                \"amount\": float(item[\"__price__\"])*int(qty)
            }
            cart.append(itm)
            st.session_state.cart = cart
            st.success(\"Item added\")

    st.markdown(\"### Manual / Custom item\")
    with st.form(\"custom_item\"):
        cdesc = st.text_input(\"Description\")
        cup = st.number_input(\"Unit price\", value=0.0, step=1.0)
        cqty = st.number_input(\"Qty\", value=1, step=1)
        added = st.form_submit_button(\"Add custom item\")
        if added:
            itm = {\"desc\": cdesc,\"unit_price\": float(cup),\"qty\": int(cqty),\"amount\": float(cup)*int(cqty)}
            cart.append(itm)
            st.session_state.cart = cart
            st.success(\"Custom item added\")

    st.markdown(\"### Cart / Quotation preview\")
    if cart:
        dfc = pd.DataFrame(cart)
        dfc.index = range(1,len(dfc)+1)
        st.dataframe(dfc.rename(columns={\"desc\":\"Description\",\"unit_price\":\"Unit Price (Rs)\",\"qty\":\"Qty\",\"amount\":\"Amount (Rs)\"}), use_container_width=True)

    subtotal = sum(i['amount'] for i in cart) if cart else 0.0
    gst_percent = st.number_input(\"GST %\", value=18.0, min_value=0.0, step=0.5)
    gst_amt = subtotal * (gst_percent/100.0)
    total = subtotal + gst_amt

    st.metric(\"Subtotal (Rs)\", f\"{subtotal:,.2f}\")
    st.metric(f\"GST ({gst_percent:.1f}%)\", f\"{gst_amt:,.2f}\")
    st.metric(\"Total (Rs)\", f\"{total:,.2f}\")

    if st.button(\"Save quotation\"):
        if sel_cid==0:
            st.error(\"Please select or add a customer first (Use search or add quick customer).\")
        elif not cart:
            st.error(\"Cart is empty.\")
        else:
            data = {
                \"quote_no\": quote_no,
                \"project\": {\"name\": prop_name, \"area\": built_area, \"config\": config, \"design_expert\": design_expert, \"valid_till\": str(quote_validity)},
                \"items\": cart
            }
            qid = save_quotation(quote_no, sel_cid, data, subtotal, gst_amt, total, status=\"Active\")
            st.success(f\"Quotation saved (ID: {qid})\")
            st.session_state.cart = []

    # Generate PDF
    st.markdown(\"### Generate professional PDF\")
    terms = st.text_area(\"Terms & Conditions\", value=\"This quotation is valid for 30 days. Terms apply as per the contract.\")
    signature_image = st.file_uploader(\"Upload signature image (optional)\", type=['png','jpg','jpeg'])
    if st.button(\"Generate PDF for preview\"):
        if sel_cid==0:
            st.error(\"Select a customer first.\")
        elif not quote_no:
            st.error(\"Quotation number required.\")
        else:
            # Build pdf in memory
            customer = get_customer(sel_cid)
            cust_name = customer[1] if customer else \"\"
            cust_addr = customer[4] if customer else \"\"
            pdf_bytes = generate_pdf_bytes(
                quote_no=quote_no,
                company_name=company_name,
                company_address=company_address,
                company_cin=company_cin,
                logo_image=logo_image,
                signature=signature_image,
                customer_name=cust_name,
                customer_address=cust_addr,
                project={\"name\":prop_name,\"area\":built_area,\"config\":config,\"design_expert\":design_expert,\"valid_till\":str(quote_validity)},
                items=cart,
                subtotal=subtotal,
                gst=gst_amt,
                total=total,
                terms=terms
            )
            st.download_button(\"Download quotation PDF\", pdf_bytes, file_name=f\"{quote_no}.pdf\", mime=\"application/pdf\")

# ---------------------
# Quotation History
# ---------------------
if page == \"Quotation History\":
    st.header(\"Quotation History\")
    rows = list_quotations(200)
    if rows:
        for r in rows:
            st.write(f\"ID: {r[0]} • **{r[1]}** • Customer: {r[2]} • Total: ₹{r[4]:,.2f} • Status: {r[5]} • Date: {r[6]}\")
            cols = st.columns([1,1,1,1])
            if cols[0].button(\"View\", key=f\"view_{r[0]}\"):
                q = get_quotation(r[0])
                st.json(q[3])
            if cols[1].button(\"Generate PDF\", key=f\"pdf_{r[0]}\"):
                q = get_quotation(r[0])
                cust = get_customer(q[2])
                pdf_bytes = generate_pdf_bytes(
                    quote_no=q[1],
                    company_name=company_name,
                    company_address=company_address,
                    company_cin=company_cin,
                    logo_image=logo_image,
                    signature=None,
                    customer_name=cust[1] if cust else \"\",
                    customer_address=cust[4] if cust else \"\",
                    project=q[3].get(\"project\",{}),
                    items=q[3].get(\"items\",[]),
                    subtotal=q[4],
                    gst=q[5],
                    total=q[6],
                    terms=terms if 'terms' in locals() else \"\"
                )
                st.download_button(\"Download PDF\", pdf_bytes, file_name=f\"{q[1]}.pdf\", mime=\"application/pdf\")
    else:
        st.info(\"No quotations saved yet.\")

# ---------------------
# View Quotation (by ID)
# ---------------------
if page == \"View Quotation\":
    st.header(\"View saved quotation\")
    qid = st.number_input(\"Enter quotation ID\", min_value=0, value=0, step=1)
    if qid>0:
        q = get_quotation(qid)
        if q:
            st.subheader(f\"Quotation {q[1]}\")
            st.json(q[3])
            cust = get_customer(q[2])
            st.write(\"Customer:\", cust[1] if cust else \"\")
            if st.button(\"Download PDF of this quotation\"):
                pdf_bytes = generate_pdf_bytes(
                    quote_no=q[1],
                    company_name=company_name,
                    company_address=company_address,
                    company_cin=company_cin,
                    logo_image=logo_image,
                    signature=None,
                    customer_name=cust[1] if cust else \"\",
                    customer_address=cust[4] if cust else \"\",
                    project=q[3].get(\"project\",{}),
                    items=q[3].get(\"items\",[]),
                    subtotal=q[4],
                    gst=q[5],
                    total=q[6],
                    terms=terms if 'terms' in locals() else \"\"
                )
                st.download_button(\"Download PDF\", pdf_bytes, file_name=f\"{q[1]}.pdf\", mime=\"application/pdf\")
        else:
            st.error(\"Quotation not found.\")

# ---------------------
# PDF generation helper
# ---------------------
def generate_pdf_bytes(quote_no, company_name, company_address, company_cin, logo_image,
                       signature, customer_name, customer_address, project, items, subtotal, gst, total, terms):
    buffer = io.BytesIO()
    c = canvas.Canvas(buffer, pagesize=A4)
    width, height = A4
    margin = 18*mm
    x = margin
    y = height - margin

    # Header: logo and company
    if logo_image:
        try:
            logo_image.thumbnail((150,80))
            img_buf = io.BytesIO()
            logo_image.save(img_buf, format=\"PNG\")
            img_buf.seek(0)
            c.drawImage(ImageReader(img_buf), x, y-40, width=120, preserveAspectRatio=True, mask='auto')
        except Exception as e:
            pass
    c.setFont(\"Helvetica-Bold\", 14)
    c.drawString(x+140, y-10, company_name)
    c.setFont(\"Helvetica\", 9)
    c.drawString(x+140, y-26, company_address)
    if company_cin:
        c.drawString(x+140, y-40, company_cin)
    c.setFont(\"Helvetica-Bold\", 12)
    c.drawRightString(width-margin, y-10, \"Quotation\")
    c.setFont(\"Helvetica\", 9)
    c.drawRightString(width-margin, y-26, f\"Quote No: {quote_no}\")
    c.drawRightString(width-margin, y-40, f\"Date: {datetime.now().strftime('%d-%b-%Y')}\")
    # Customer & Project
    y = y-80
    c.setFont(\"Helvetica-Bold\", 10)
    c.drawString(x, y, f\"To: {customer_name}\")
    c.setFont(\"Helvetica\", 9)
    text = c.beginText(x, y-14)
    for line in str(customer_address).splitlines():
        text.textLine(line)
    c.drawText(text)
    # Project details box
    box_x = x+320
    box_y = y
    c.roundRect(box_x-6, box_y-6, 240, 70, 6)
    c.setFont(\"Helvetica-Bold\", 9)
    c.drawString(box_x, box_y+40, \"Project Details\")
    c.setFont(\"Helvetica\", 8)
    pj = project or {}
    c.drawString(box_x, box_y+24, f\"Property: {pj.get('name','')}\")
    c.drawString(box_x, box_y+10, f\"Area: {pj.get('area','')}\")
    c.drawString(box_x, box_y-4, f\"Config: {pj.get('config','')}\")
    c.drawString(box_x, box_y-18, f\"Design Expert: {pj.get('design_expert','')}\")
    # Table header
    y_table = y-90
    c.setFont(\"Helvetica-Bold\", 9)
    c.drawString(x, y_table, \"S.No\")
    c.drawString(x+40, y_table, \"Description\")
    c.drawString(x+360, y_table, \"Unit Price\")
    c.drawString(x+440, y_table, \"Qty\")
    c.drawString(x+490, y_table, \"Amount\")
    c.line(x, y_table-2, width-margin, y_table-2)
    c.setFont(\"Helvetica\", 9)
    y_pos = y_table - 16
    for i, it in enumerate(items, start=1):
        if y_pos < margin + 80:
            c.showPage()
            y_pos = height - margin - 40
        c.drawString(x, y_pos, str(i))
        desc = (it.get('desc','')[:80] + '...') if len(it.get('desc',''))>80 else it.get('desc','')
        c.drawString(x+40, y_pos, desc)
        c.drawRightString(x+430, y_pos, f\"{it.get('unit_price',0):,.2f}\")
        c.drawRightString(x+480, y_pos, str(it.get('qty',0)))
        c.drawRightString(width-margin, y_pos, f\"{it.get('amount',0):,.2f}\")
        y_pos -= 14
    # Totals
    y_tot = y_pos - 14
    c.line(x, y_tot+12, width-margin, y_tot+12)
    c.setFont(\"Helvetica\", 9)
    c.drawRightString(width-margin, y_tot, f\"Subtotal: {subtotal:,.2f}\")
    c.drawRightString(width-margin, y_tot-16, f\"GST: {gst:,.2f}\")
    c.setFont(\"Helvetica-Bold\", 10)
    c.drawRightString(width-margin, y_tot-36, f\"Total: {total:,.2f}\")
    # Payment options sample (simple)
    c.setFont(\"Helvetica-Bold\", 9)
    c.drawString(x, y_tot-70, \"Payment Options\")
    c.setFont(\"Helvetica\", 8)
    c.drawString(x, y_tot-86, f\"Booking Amount: {total*0.05:,.2f}\")
    c.drawString(x, y_tot-100, f\"20% of Order Value: {total*0.20:,.2f}\")
    # Terms & signature
    tbox_y = y_tot-140
    c.setFont(\"Helvetica-Bold\", 9)
    c.drawString(x, tbox_y+40, \"Terms & Conditions\")
    c.setFont(\"Helvetica\", 8)
    text = c.beginText(x, tbox_y+20)
    for line in str(terms).splitlines():
        text.textLine(line)
    c.drawText(text)
    if signature:
        try:
            sig = Image.open(signature)
            sig.thumbnail((160,80))
            sb = io.BytesIO()
            sig.save(sb, format=\"PNG\")
            sb.seek(0)
            c.drawImage(ImageReader(sb), width-120, tbox_y-10, width=90, preserveAspectRatio=True, mask='auto')
            c.drawString(width-120, tbox_y-20, \"Authorized Signatory\")
        except Exception:
            pass
    c.showPage()
    c.save()
    buffer.seek(0)
    return buffer.read()
