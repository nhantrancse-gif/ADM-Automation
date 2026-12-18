from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from hashlib import sha256
from io import BytesIO
from pathlib import Path
import re
import unicodedata

import pandas as pd
import streamlit as st
from docx import Document


SHEET_NAME = "Master customer"
DEFAULT_TEMPLATE_PATH = Path("templates/warehouse_agreement_template.docx")
CUSTOMER_COLUMNS = [
    "Company ID", "Company Name", "Tax ID", "Phone", "Vietnamese Full Address"
]
WAREHOUSE_COLUMNS = ["Warehouse", "English Address State", "Area (m2)"]
REQUIRED_COLUMNS = CUSTOMER_COLUMNS + WAREHOUSE_COLUMNS
COMMODITIES = {
    "SBM": "khô dầu đậu tương (dạng bột, thô)",
    "Corn": "Ngô hạt",
    "Wheat": "Hạt lúa mì",
    "CGM": "Bột gluten ngô",
    "Canola Meal": "Khô dầu hạt cải",
}
PLACEHOLDERS = [
    "COMPANY_NAME", "TAX_ID", "PHONE", "ADDRESS",
    "WAREHOUSE_ADDRESS", "WAREHOUSE_AREA", "BORROW_DAYS",
    "BORROW_DAYS_TEXT", "START_DATE", "END_DATE", "HANDOVER_DATE",
    "QUANTITY", "COMMODITY", "CONTRACT_NO", "CONTRACT_DATE", "AGREEMENT_DATE"
]
REPEATED_FIELDS = ["QUANTITY", "COMMODITY", "CONTRACT_NO", "CONTRACT_DATE"]


def clean_text(value):
    if value is None or pd.isna(value):
        return ""
    value = str(value).strip()
    return re.sub(r"(?<=\d)\.0$", "", value) if re.fullmatch(r"-?\d+\.0", value) else value


def normalize_column_name(value):
    return re.sub(r"\s+", " ", clean_text(value)).casefold()


def normalize_search_text(value):
    value = unicodedata.normalize("NFD", clean_text(value).casefold())
    value = "".join(c for c in value if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", value.replace("đ", "d")).strip()


def find_required_columns(dataframe):
    actual = {normalize_column_name(c): c for c in dataframe.columns}
    missing = [c for c in REQUIRED_COLUMNS if normalize_column_name(c) not in actual]
    if missing:
        raise ValueError(f"Sheet '{SHEET_NAME}' thiếu cột: {', '.join(missing)}")
    return {c: actual[normalize_column_name(c)] for c in REQUIRED_COLUMNS}


@st.cache_data(show_spinner=False)
def read_customer_master(file_bytes):
    df = pd.read_excel(BytesIO(file_bytes), sheet_name=SHEET_NAME,
                       dtype=str, engine="openpyxl")
    mapping = find_required_columns(df)
    data = pd.DataFrame({c: df[mapping[c]].map(clean_text) for c in REQUIRED_COLUMNS})
    data["Excel Row"] = df.index + 2
    data = data[data["Company Name"] != ""].copy()
    # Company ID là khóa chính; không nhóm các pháp nhân chỉ vì trùng tên.
    data["_customer_key"] = data.apply(
        lambda r: ("id:" + r["Company ID"].casefold()) if r["Company ID"]
        else ("tax:" + r["Tax ID"] + "|" + normalize_search_text(r["Company Name"]))
        if r["Tax ID"] else ("row:" + str(r["Excel Row"])), axis=1
    )
    # MST Việt Nam có 10 chữ số. Excel đang lưu một số MST mất số 0 đầu.
    # Không tự suy đoán cho các công ty nước ngoài; giữ dữ liệu nguồn.
    return data.reset_index(drop=True)


def first_nonempty(series):
    return next((clean_text(v) for v in series if clean_text(v)), "")


def build_customer_index(data):
    records = []
    for key, rows in data.groupby("_customer_key", sort=False):
        record = {c: first_nonempty(rows[c]) for c in CUSTOMER_COLUMNS}
        record["_customer_key"] = key
        record["_search_text"] = normalize_search_text(" ".join(
            str(v) for c in CUSTOMER_COLUMNS + WAREHOUSE_COLUMNS for v in rows[c]
        ))
        records.append(record)
    return pd.DataFrame(records).set_index("_customer_key", drop=False) if records else pd.DataFrame()


def get_warehouses(data, customer_key):
    rows = data[data["_customer_key"] == customer_key].copy()
    # English Address State cũng chứa tỉnh/bang thông thường ở các dòng
    # không có kho. Chỉ lấy dòng có Warehouse hoặc diện tích kho.
    rows = rows[(rows["Warehouse"] != "") | (rows["Area (m2)"] != "")]
    rows = rows.drop_duplicates(subset=WAREHOUSE_COLUMNS)
    return rows.set_index("Excel Row", drop=False)


def positive_decimal(value, field):
    value = clean_text(value)
    try:
        number = Decimal(value.replace(",", "."))
        if not number.is_finite() or number <= 0:
            raise ValueError
    except (InvalidOperation, ValueError):
        raise ValueError(f"{field} phải là số lớn hơn 0. Không nhập dấu phân cách hàng nghìn.")
    return number


def format_number(value):
    number = Decimal(str(value))
    return format(number, "f").rstrip("0").rstrip(".") if number != number.to_integral_value() else format(number.quantize(Decimal(1)), "f")


def number_to_vietnamese(n):
    digits = ("không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín")
    n = int(n)
    if n < 0 or n > 9999:
        raise ValueError("Thời hạn phải từ 0 đến 9999 ngày.")
    if n < 10:
        return digits[n]
    if n < 100:
        tens, units = divmod(n, 10)
        text = "mười" if tens == 1 else digits[tens] + " mươi"
        if units:
            text += " " + ("mốt" if units == 1 and tens > 1 else "lăm" if units == 5 else digits[units])
        return text
    if n < 1000:
        hundreds, rest = divmod(n, 100)
        return digits[hundreds] + " trăm" + ((" lẻ " + digits[rest]) if 0 < rest < 10 else (" " + number_to_vietnamese(rest)) if rest else "")
    thousands, rest = divmod(n, 1000)
    text = digits[thousands] + " nghìn"
    if rest:
        text += " " + (("không trăm lẻ " + digits[rest]) if rest < 10 else ("không trăm " + number_to_vietnamese(rest)) if rest < 100 else number_to_vietnamese(rest))
    return text


def uppercase_contract():
    st.session_state["warehouse_contract_no"] = st.session_state.get("warehouse_contract_no", "").strip().upper()


def format_date(value):
    return value.strftime("%d/%m/%Y")


def iter_document_paragraphs(document):
    # Duyệt cả bảng lồng nhau và header/footer, tránh lặp ở ô merge.
    seen = set()
    def walk(container):
        for p in container.paragraphs:
            if p._p not in seen:
                seen.add(p._p)
                yield p
        for table in container.tables:
            for row in table.rows:
                for cell in row.cells:
                    yield from walk(cell)
    yield from walk(document)
    for section in document.sections:
        for part in (section.header, section.first_page_header, section.even_page_header,
                     section.footer, section.first_page_footer, section.even_page_footer):
            if not part.is_linked_to_previous:
                yield from walk(part)


def replace_placeholders_in_paragraph(paragraph, replacements):
    # Chỉ sửa các run giao với placeholder, giữ nguyên formatting lân cận.
    runs = paragraph.runs
    original = "".join(r.text for r in runs)
    if not original or not replacements:
        return
    pattern = re.compile("|".join(re.escape(k) for k in sorted(replacements, key=len, reverse=True)))
    matches = list(pattern.finditer(original))
    if not matches:
        return
    spans = []
    offset = 0
    for run in runs:
        spans.append((offset, offset + len(run.text)))
        offset += len(run.text)
    for match in reversed(matches):
        start, end = match.span()
        first = next(i for i, (a, b) in enumerate(spans) if a <= start < b)
        last = next(i for i, (a, b) in enumerate(spans) if a < end <= b)
        left = start - spans[first][0]
        right = end - spans[last][0]
        replacement = replacements[match.group()]
        if first == last:
            text = runs[first].text
            runs[first].text = text[:left] + replacement + text[right:]
        else:
            runs[first].text = runs[first].text[:left] + replacement
            for i in range(first + 1, last):
                runs[i].text = ""
            runs[last].text = runs[last].text[right:]


def current_vietnam_date():
    """Ngày hiện tại theo múi giờ Việt Nam, kể cả khi host chạy UTC."""
    return datetime.now(timezone(timedelta(hours=7))).date()


def make_replacements(customer, agreement, agreement_date=None):
    agreement_date = agreement_date or current_vietnam_date()
    return {
        "{{AGREEMENT_DATE}}": (
            f"ngày {agreement_date.day:02d} tháng {agreement_date.month:02d} năm {agreement_date.year}"
        ),
        "{{COMPANY_NAME}}": clean_text(customer.get("Company Name")),
        "{{TAX_ID}}": clean_text(customer.get("Tax ID")),
        "{{PHONE}}": clean_text(customer.get("Phone")),
        "{{ADDRESS}}": clean_text(customer.get("Vietnamese Full Address")),
        "{{WAREHOUSE_NAME}}": agreement["warehouse_name"],
        "{{WAREHOUSE_ADDRESS}}": agreement["warehouse_address"],
        "{{WAREHOUSE_AREA}}": format_number(agreement["warehouse_area"]),
        "{{BORROW_DAYS}}": str(agreement["borrow_days"]),
        "{{BORROW_DAYS_TEXT}}": number_to_vietnamese(agreement["borrow_days"]),
        "{{START_DATE}}": format_date(agreement["start_date"]),
        "{{END_DATE}}": format_date(agreement["start_date"] + timedelta(days=agreement["borrow_days"])),
        "{{HANDOVER_DATE}}": format_date(agreement["handover_date"]),
        "{{QUANTITY}}": format_number(agreement["quantity"]),
        "{{COMMODITY}}": COMMODITIES[agreement["commodity"]],
        "{{CONTRACT_NO}}": agreement["contract_no"].strip().upper(),
        "{{CONTRACT_DATE}}": format_date(agreement["contract_date"]),
    }


def generate_warehouse_agreement(template_bytes, customer, agreement, agreement_date=None):
    document = Document(BytesIO(template_bytes))
    replacements = make_replacements(customer, agreement, agreement_date)
    paragraphs = list(iter_document_paragraphs(document))
    text = "\n".join("".join(r.text for r in p.runs) for p in paragraphs)
    missing = ["{{" + name + "}}" for name in PLACEHOLDERS if "{{" + name + "}}" not in text]
    repeated_missing = ["{{" + name + "}}" for name in REPEATED_FIELDS if text.count("{{" + name + "}}") < 2]
    if missing or repeated_missing:
        errors = []
        if missing:
            errors.append("Thiếu placeholder: " + ", ".join(missing))
        if repeated_missing:
            errors.append("Các placeholder sau cần xuất hiện ở cả Điều 2.3 và Điều 5.1: " + ", ".join(repeated_missing))
        raise ValueError("Word mẫu chưa được cập nhật. " + " | ".join(errors))
    for paragraph in paragraphs:
        replace_placeholders_in_paragraph(paragraph, replacements)
    remaining = re.findall(r"\{\{[^{}\n]+\}\}", "\n".join(p.text for p in paragraphs))
    if remaining:
        raise ValueError("Word còn placeholder chưa điền: " + ", ".join(sorted(set(remaining))))
    output = BytesIO()
    document.save(output)
    return output.getvalue()


def safe_filename(value):
    value = re.sub(r'[<>:"/\\|?*]', "_", clean_text(value))
    return re.sub(r"\s+", " ", value).strip().rstrip(".")[:100] or "Customer"


def load_default_template():
    return DEFAULT_TEMPLATE_PATH.read_bytes() if DEFAULT_TEMPLATE_PATH.exists() else None


def show():
    st.title("Tạo thỏa thuận mượn kho")
    st.markdown("### 1. Upload file master customer")
    master_file = st.file_uploader("Chọn file CustomerLocations", type=["xlsx", "xlsm"],
                                   key="warehouse_customer_master")
    if master_file is None:
        st.warning("Vui lòng upload file Excel master customer.")
        return
    master_bytes = master_file.getvalue()
    master_key = sha256(master_bytes).hexdigest()[:12]
    try:
        data = read_customer_master(master_bytes)
        customers = build_customer_index(data)
    except Exception as error:
        st.error(f"Không đọc được Excel: {error}")
        return
    if customers.empty:
        st.warning("Không có customer hợp lệ.")
        return
    st.success(f"Đã đọc {len(customers):,} customer từ {len(data):,} dòng Excel.")

    st.markdown("### 2. Tìm và chọn customer")
    query = st.text_input("Tìm theo tên công ty, mã số thuế, số điện thoại, địa chỉ hoặc kho",
                          placeholder="Ví dụ: Sinh Hóa, Đồng Nai...", key="warehouse_customer_search")
    filtered = customers
    if query.strip():
        filtered = customers[customers["_search_text"].str.contains(normalize_search_text(query), regex=False, na=False)]
    if filtered.empty:
        st.warning("Không tìm thấy customer phù hợp.")
        return
    st.caption(f"Tìm thấy {len(filtered):,} customer" + (" — hiển thị 500 kết quả đầu tiên." if len(filtered) > 500 else "."))
    def format_customer(key):
        row = customers.loc[key]
        return f"{row['Company Name']} | MST: {row['Tax ID'] or 'Chưa có'} | {row['Company ID']}"
    customer_key = st.selectbox("Chọn customer", filtered.head(500).index.tolist(),
                               format_func=format_customer, key=f"warehouse_customer_{master_key}")
    customer = customers.loc[customer_key].to_dict()
    customer_widget_key = sha256(f"{master_key}:{customer_key}".encode()).hexdigest()[:16]
    st.markdown("#### Thông tin Bên A")
    left, right = st.columns(2)
    with left:
        st.text_input("Tên Bên A", value=customer["Company Name"], disabled=True)
        st.text_input("Mã số thuế", value=customer["Tax ID"], disabled=True)
    with right:
        st.text_input("Số điện thoại", value=customer["Phone"], disabled=True)
        st.text_area("Địa chỉ công ty", value=customer["Vietnamese Full Address"], disabled=True, height=100)

    st.markdown("### 3. Thông tin kho")
    warehouses = get_warehouses(data, customer_key)
    manual = warehouses.empty
    if manual:
        st.warning("Customer chưa có thông tin kho trong Excel. Vui lòng nhập thủ công hoặc cập nhật Excel.")
        warehouse_name = st.text_input("Tên kho", key=f"wh_name_{customer_widget_key}")
        warehouse_address = st.text_area("Địa chỉ kho", key=f"wh_address_{customer_widget_key}")
        area_input = st.text_input("Diện tích kho (m²)", key=f"wh_area_{customer_widget_key}")
        warehouse_row = None
    else:
        def format_warehouse(index):
            row = warehouses.loc[index]
            return f"{row['Warehouse'] or 'Kho'} | {row['English Address State'] or 'Chưa có địa chỉ'} | {row['Area (m2)'] or '?'} m²"
        warehouse_row = st.selectbox("Chọn kho", warehouses.index.tolist(), format_func=format_warehouse,
                                     key=f"wh_selected_{customer_widget_key}")
        selected = warehouses.loc[warehouse_row]
        warehouse_name = selected["Warehouse"]
        col1, col2 = st.columns([2, 1])
        with col1:
            warehouse_address = selected["English Address State"]
            st.text_area("Địa chỉ kho", value=warehouse_address, disabled=True, height=100)
        with col2:
            area_input = selected["Area (m2)"]
            st.text_input("Diện tích kho (m²)", value=area_input, disabled=True)
        with st.expander("Xem dòng kho trong Excel"):
            st.dataframe(warehouses.loc[[warehouse_row], WAREHOUSE_COLUMNS + ["Excel Row"]],
                         hide_index=True, use_container_width=True)
        if not warehouse_address or not area_input:
            st.warning("Kho được chọn thiếu địa chỉ hoặc diện tích. Cập nhật dữ liệu Excel trước khi xuất Word.")

    st.markdown("### 4. Thông tin hợp đồng và thời hạn")
    left, right = st.columns(2)
    with left:
        commodity = st.selectbox("Mặt hàng", list(COMMODITIES),
                                 format_func=lambda x: f"{x}: {COMMODITIES[x]}",
                                 index=None, placeholder="Chọn mặt hàng", key="warehouse_commodity")
        quantity_input = st.text_input("Số lượng (tấn)", placeholder="Ví dụ: 3000", key="warehouse_quantity")
        contract_no = st.text_input("Số hợp đồng", placeholder="SC624041",
                                    key="warehouse_contract_no", on_change=uppercase_contract).strip().upper()
        contract_date = st.date_input("Ngày hợp đồng", value=None, format="DD/MM/YYYY",
                                      key="warehouse_contract_date")
    with right:
        borrow_days = int(st.number_input("Thời hạn mượn (ngày)", min_value=1, max_value=3650,
                                          value=10, step=1, key="warehouse_borrow_days"))
        start_date = st.date_input("Ngày bắt đầu mượn", value=None, format="DD/MM/YYYY",
                                   key="warehouse_start_date")
        end_date = start_date + timedelta(days=borrow_days) if start_date else None
        st.text_input("Ngày kết thúc (tự động)", value=format_date(end_date) if end_date else "", disabled=True)
        handover_date = st.date_input("Ngày nhận bàn giao kho", value=None, format="DD/MM/YYYY",
                                      key="warehouse_handover_date")
    st.caption("Ngày kết thúc = ngày bắt đầu + số ngày mượn (theo ví dụ 07/12 + 10 ngày = 17/12).")

    st.markdown("### 5. Chọn file Word mẫu")
    default_template_bytes = load_default_template()
    if default_template_bytes is not None:
        st.success(f"Đã tìm thấy file mẫu: {DEFAULT_TEMPLATE_PATH}")
        use_uploaded = st.checkbox("Upload file Word mẫu khác", key="warehouse_use_custom_template")
    else:
        use_uploaded = True
    if use_uploaded:
        uploaded = st.file_uploader("Upload file Word mẫu", type=["docx"], key="warehouse_word_template")
        if not uploaded:
            st.warning("Vui lòng upload file Word mẫu đã có placeholder.")
            return
        template_bytes = uploaded.getvalue()
    else:
        template_bytes = default_template_bytes
    with st.expander("Danh sách placeholder cần có trong Word mẫu"):
        st.code("  ".join("{{" + p + "}}" for p in PLACEHOLDERS), language=None)
        st.caption("QUANTITY, COMMODITY, CONTRACT_NO và CONTRACT_DATE phải có ở Điều 2.3 và 5.1.")

    st.markdown("### 6. Xuất file Word")
    # Chỉ hiện bản tải xuống tương ứng với thông tin hiện tại.
    agreement_date = current_vietnam_date()
    raw_signature = repr((agreement_date, master_key, customer_key, warehouse_row, warehouse_name,
                         warehouse_address, area_input, commodity, quantity_input, contract_no,
                         contract_date, borrow_days, start_date, handover_date))
    signature = sha256(raw_signature.encode() + template_bytes).hexdigest()
    if st.button("Tạo thỏa thuận mượn kho", type="primary", use_container_width=True,
                 key="warehouse_generate_document"):
        st.session_state.pop("warehouse_output", None)
        try:
            if not warehouse_address.strip():
                raise ValueError("Vui lòng cung cấp địa chỉ kho.")
            if not commodity:
                raise ValueError("Vui lòng chọn mặt hàng.")
            if not re.fullmatch(r"[A-Z0-9][A-Z0-9/-]*", contract_no):
                raise ValueError("Vui lòng nhập số hợp đồng hợp lệ, ví dụ SC624041.")
            if not all((contract_date, start_date, handover_date)):
                raise ValueError("Vui lòng nhập ngày hợp đồng, ngày bắt đầu và ngày nhận bàn giao.")
            agreement = {
                "warehouse_name": warehouse_name, "warehouse_address": warehouse_address.strip(),
                "warehouse_area": positive_decimal(area_input, "Diện tích kho"),
                "commodity": commodity, "quantity": positive_decimal(quantity_input, "Số lượng"),
                "contract_no": contract_no, "contract_date": contract_date,
                "borrow_days": borrow_days, "start_date": start_date, "handover_date": handover_date,
            }
            output = generate_warehouse_agreement(template_bytes, customer, agreement, agreement_date)
            filename = f"Thoa_thuan_muon_kho_{safe_filename(customer['Company Name'])}_{safe_filename(contract_no)}.docx"
            st.session_state["warehouse_output"] = (signature, output, filename)
            st.success("Đã tạo file Word thành công.")
        except ValueError as error:
            st.error(str(error))
        except Exception as error:
            st.error(f"Không thể tạo file Word: {error}")
    saved = st.session_state.get("warehouse_output")
    if saved and saved[0] == signature:
        st.download_button("Tải file Word đã điền", data=saved[1], file_name=saved[2],
                           mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                           use_container_width=True, key="warehouse_download_document")


# Chạy trực tiếp hoặc import show() từ app.py hiện có.
if __name__ == "__main__":
    show()
