from io import BytesIO
from pathlib import Path
import re
import unicodedata

import pandas as pd
import streamlit as st
from docx import Document


SHEET_NAME = "Master customer"

COLUMN_COMPANY_NAME = "Company Name"
COLUMN_TAX_ID = "Tax ID"
COLUMN_PHONE = "Phone"
COLUMN_ADDRESS = "Vietnamese Full Address"

REQUIRED_COLUMNS = [
    COLUMN_COMPANY_NAME,
    COLUMN_TAX_ID,
    COLUMN_PHONE,
    COLUMN_ADDRESS,
]


# Nếu muốn dùng một file Word cố định đặt trong project,
# hãy đặt file vào thư mục templates và khai báo đường dẫn tại đây.
DEFAULT_TEMPLATE_PATH = Path("templates/warehouse_agreement_template.docx")


def clean_text(value) -> str:
    """
    Chuyển dữ liệu Excel thành chuỗi sạch.

    Xử lý:
    - NaN thành chuỗi rỗng.
    - Loại bỏ khoảng trắng thừa.
    - Loại bỏ .0 ở cuối nếu Excel đọc số thành float.
    """
    if value is None or pd.isna(value):
        return ""

    text = str(value).strip()

    if re.fullmatch(r"-?\d+\.0", text):
        text = text[:-2]

    return text


def normalize_column_name(value: str) -> str:
    """
    Chuẩn hóa tên cột để tìm cột không phân biệt:
    - Chữ hoa/chữ thường.
    - Khoảng trắng thừa.
    - Ký tự xuống dòng.
    """
    value = clean_text(value)
    value = value.replace("\n", " ")
    value = re.sub(r"\s+", " ", value)

    return value.casefold()


def normalize_search_text(value: str) -> str:
    """
    Chuẩn hóa dữ liệu để tìm kiếm không phân biệt dấu tiếng Việt.
    """
    value = clean_text(value).casefold()

    value = unicodedata.normalize("NFD", value)
    value = "".join(
        character
        for character in value
        if unicodedata.category(character) != "Mn"
    )

    value = value.replace("đ", "d")
    value = re.sub(r"\s+", " ", value)

    return value.strip()


def find_required_columns(dataframe: pd.DataFrame) -> dict:
    """
    Tìm tên cột thực tế trong Excel dựa trên tên cột yêu cầu.
    """
    actual_columns = {
        normalize_column_name(column): column
        for column in dataframe.columns
    }

    column_mapping = {}
    missing_columns = []

    for required_column in REQUIRED_COLUMNS:
        normalized_required_column = normalize_column_name(required_column)

        if normalized_required_column in actual_columns:
            column_mapping[required_column] = actual_columns[
                normalized_required_column
            ]
        else:
            missing_columns.append(required_column)

    if missing_columns:
        raise ValueError(
            "Không tìm thấy các cột bắt buộc trong sheet "
            f"'{SHEET_NAME}': {', '.join(missing_columns)}"
        )

    return column_mapping


@st.cache_data(show_spinner=False)
def read_customer_master(file_bytes: bytes) -> pd.DataFrame:
    """
    Đọc sheet Master customer từ file Excel người dùng upload.

    dtype=str giúp giữ nguyên:
    - Mã số thuế có số 0 ở đầu.
    - Số điện thoại.
    - Company ID.
    """
    dataframe = pd.read_excel(
        BytesIO(file_bytes),
        sheet_name=SHEET_NAME,
        dtype=str,
        engine="openpyxl",
    )

    dataframe.columns = [
        clean_text(column)
        for column in dataframe.columns
    ]

    dataframe = dataframe.dropna(how="all").copy()

    column_mapping = find_required_columns(dataframe)

    result = pd.DataFrame(
        {
            "Company Name": dataframe[
                column_mapping[COLUMN_COMPANY_NAME]
            ].map(clean_text),

            "Tax ID": dataframe[
                column_mapping[COLUMN_TAX_ID]
            ].map(clean_text),

            "Phone": dataframe[
                column_mapping[COLUMN_PHONE]
            ].map(clean_text),

            "Vietnamese Full Address": dataframe[
                column_mapping[COLUMN_ADDRESS]
            ].map(clean_text),
        }
    )

    # Bỏ những dòng hoàn toàn không có tên công ty.
    result = result[
        result["Company Name"].str.strip() != ""
    ].copy()

    result = result.reset_index(drop=True)

    # Lưu số dòng Excel để người dùng dễ kiểm tra.
    # Dòng dữ liệu bắt đầu từ dòng 2 vì dòng 1 là header.
    result["Excel Row"] = result.index + 2

    # Tạo cột tìm kiếm nội bộ.
    result["_search_text"] = (
        result["Company Name"]
        + " "
        + result["Tax ID"]
        + " "
        + result["Phone"]
        + " "
        + result["Vietnamese Full Address"]
    ).map(normalize_search_text)

    return result


def set_paragraph_text(paragraph, new_text: str) -> None:
    """
    Thay toàn bộ nội dung paragraph nhưng cố gắng giữ formatting
    của run đầu tiên.

    Hàm này dùng khi placeholder bị Word chia thành nhiều run.
    """
    if paragraph.runs:
        first_run = paragraph.runs[0]
        first_run.text = new_text

        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(new_text)


def replace_placeholders_in_paragraph(
    paragraph,
    replacements: dict,
) -> None:
    """
    Thay placeholder trong một paragraph.

    Xử lý được cả trường hợp Word chia placeholder thành nhiều run.
    """
    original_text = paragraph.text

    if not original_text:
        return

    new_text = original_text

    for placeholder, replacement_value in replacements.items():
        new_text = new_text.replace(
            placeholder,
            replacement_value,
        )

    if new_text == original_text:
        return

    # Trường hợp đơn giản: placeholder nằm hoàn toàn trong một run.
    # Cách này giữ formatting tốt nhất.
    replaced_in_runs = False

    for run in paragraph.runs:
        run_original_text = run.text
        run_new_text = run_original_text

        for placeholder, replacement_value in replacements.items():
            run_new_text = run_new_text.replace(
                placeholder,
                replacement_value,
            )

        if run_new_text != run_original_text:
            run.text = run_new_text
            replaced_in_runs = True

    # Nếu placeholder bị chia thành nhiều run,
    # nội dung sau khi thay trong từng run vẫn không đúng.
    current_text = paragraph.text

    if current_text != new_text:
        set_paragraph_text(paragraph, new_text)

    elif not replaced_in_runs:
        set_paragraph_text(paragraph, new_text)


def replace_placeholders_in_table(
    table,
    replacements: dict,
) -> None:
    """
    Thay placeholder trong bảng Word, bao gồm cả bảng lồng nhau.
    """
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_placeholders_in_paragraph(
                    paragraph,
                    replacements,
                )

            for nested_table in cell.tables:
                replace_placeholders_in_table(
                    nested_table,
                    replacements,
                )


def replace_placeholders_in_document(
    document: Document,
    replacements: dict,
) -> None:
    """
    Thay placeholder toàn bộ file Word:
    - Nội dung chính.
    - Bảng.
    - Header.
    - Footer.
    """
    # Nội dung chính.
    for paragraph in document.paragraphs:
        replace_placeholders_in_paragraph(
            paragraph,
            replacements,
        )

    for table in document.tables:
        replace_placeholders_in_table(
            table,
            replacements,
        )

    # Header và footer của từng section.
    for section in document.sections:
        for paragraph in section.header.paragraphs:
            replace_placeholders_in_paragraph(
                paragraph,
                replacements,
            )

        for table in section.header.tables:
            replace_placeholders_in_table(
                table,
                replacements,
            )

        for paragraph in section.footer.paragraphs:
            replace_placeholders_in_paragraph(
                paragraph,
                replacements,
            )

        for table in section.footer.tables:
            replace_placeholders_in_table(
                table,
                replacements,
            )


def generate_warehouse_agreement(
    template_bytes: bytes,
    customer: dict,
) -> bytes:
    """
    Điền thông tin customer vào file Word mẫu và trả về DOCX bytes.
    """
    document = Document(BytesIO(template_bytes))

    replacements = {
        "{{COMPANY_NAME}}": clean_text(
            customer.get("Company Name")
        ),
        "{{TAX_ID}}": clean_text(
            customer.get("Tax ID")
        ),
        "{{PHONE}}": clean_text(
            customer.get("Phone")
        ),
        "{{ADDRESS}}": clean_text(
            customer.get("Vietnamese Full Address")
        ),
    }

    replace_placeholders_in_document(
        document,
        replacements,
    )

    output = BytesIO()
    document.save(output)
    output.seek(0)

    return output.getvalue()


def safe_filename(value: str) -> str:
    """
    Tạo tên file an toàn, không chứa ký tự cấm của Windows.
    """
    value = clean_text(value)

    invalid_characters = r'[<>:"/\\|?*]'
    value = re.sub(invalid_characters, "_", value)
    value = re.sub(r"\s+", " ", value).strip()
    value = value.rstrip(".")

    if not value:
        value = "Customer"

    return value[:100]


def load_default_template() -> bytes | None:
    """
    Đọc template cố định trong project nếu file tồn tại.
    """
    if DEFAULT_TEMPLATE_PATH.exists():
        return DEFAULT_TEMPLATE_PATH.read_bytes()

    return None


def show():
    st.title("Tạo thỏa thuận mượn kho")

    st.info(
        "Upload file master customer, chọn customer cần điền, "
        "sau đó xuất file Word hoàn chỉnh."
    )

    st.markdown("### 1. Upload file master customer")

    master_file = st.file_uploader(
        "Chọn file CustomerLocations",
        type=["xlsx", "xlsm"],
        key="warehouse_customer_master",
        help=(
            "Hệ thống sẽ đọc dữ liệu từ sheet "
            f"'{SHEET_NAME}'."
        ),
    )

    if master_file is None:
        st.warning("Vui lòng upload file Excel master customer.")
        return

    try:
        customer_dataframe = read_customer_master(
            master_file.getvalue()
        )
    except ValueError as error:
        st.error(str(error))
        return
    except Exception as error:
        st.error(
            "Không đọc được file Excel. "
            "Vui lòng kiểm tra file có đúng định dạng và có sheet "
            f"'{SHEET_NAME}' hay không."
        )

        with st.expander("Xem chi tiết lỗi"):
            st.exception(error)

        return

    if customer_dataframe.empty:
        st.warning(
            f"Sheet '{SHEET_NAME}' không có customer hợp lệ."
        )
        return

    st.success(
        f"Đã đọc {len(customer_dataframe):,} customer "
        f"từ sheet '{SHEET_NAME}'."
    )

    st.markdown("### 2. Tìm và chọn customer")

    search_keyword = st.text_input(
        "Tìm theo tên công ty, mã số thuế, số điện thoại hoặc địa chỉ",
        placeholder="Ví dụ: Sinh Hóa, 0101298907...",
        key="warehouse_customer_search",
    )

    filtered_dataframe = customer_dataframe.copy()

    if search_keyword.strip():
        normalized_keyword = normalize_search_text(search_keyword)

        filtered_dataframe = filtered_dataframe[
            filtered_dataframe["_search_text"].str.contains(
                normalized_keyword,
                na=False,
                regex=False,
            )
        ].copy()

    if filtered_dataframe.empty:
        st.warning("Không tìm thấy customer phù hợp.")
        return

    if len(filtered_dataframe) > 500:
        st.caption(
            f"Tìm thấy {len(filtered_dataframe):,} customer. "
            "Danh sách đang hiển thị 500 kết quả đầu tiên. "
            "Hãy nhập thêm từ khóa để thu hẹp kết quả."
        )

        filtered_dataframe = filtered_dataframe.head(500)

    customer_indexes = filtered_dataframe.index.tolist()

    def format_customer_option(index: int) -> str:
        row = customer_dataframe.loc[index]

        company_name = row["Company Name"]
        tax_id = row["Tax ID"]
        excel_row = row["Excel Row"]

        tax_text = tax_id if tax_id else "Không có MST"

        return (
            f"{company_name} | MST: {tax_text} | "
            f"Dòng Excel: {excel_row}"
        )

    selected_index = st.selectbox(
        "Chọn customer",
        options=customer_indexes,
        format_func=format_customer_option,
        key="warehouse_selected_customer",
    )

    selected_customer = customer_dataframe.loc[
        selected_index
    ].to_dict()

    st.markdown("#### Thông tin sẽ điền vào file Word")

    col1, col2 = st.columns(2)

    with col1:
        st.text_input(
            "Tên Bên A",
            value=selected_customer["Company Name"],
            disabled=True,
        )

        st.text_input(
            "Mã số thuế",
            value=selected_customer["Tax ID"],
            disabled=True,
        )

    with col2:
        st.text_input(
            "Số điện thoại",
            value=selected_customer["Phone"],
            disabled=True,
        )

        st.text_area(
            "Địa chỉ",
            value=selected_customer[
                "Vietnamese Full Address"
            ],
            disabled=True,
            height=100,
        )

    with st.expander("Xem dòng dữ liệu đã chọn"):
        st.dataframe(
            pd.DataFrame(
                [
                    {
                        "Tên Bên A": selected_customer[
                            "Company Name"
                        ],
                        "Mã số thuế": selected_customer[
                            "Tax ID"
                        ],
                        "Số điện thoại": selected_customer[
                            "Phone"
                        ],
                        "Địa chỉ": selected_customer[
                            "Vietnamese Full Address"
                        ],
                        "Dòng Excel": selected_customer[
                            "Excel Row"
                        ],
                    }
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )

    st.markdown("### 3. Chọn file Word mẫu")

    default_template_bytes = load_default_template()

    if default_template_bytes is not None:
        st.success(
            "Đã tìm thấy file Word mẫu mặc định: "
            f"{DEFAULT_TEMPLATE_PATH}"
        )

        use_uploaded_template = st.checkbox(
            "Upload file Word mẫu khác",
            value=False,
            key="warehouse_use_custom_template",
        )
    else:
        use_uploaded_template = True

        st.warning(
            "Không tìm thấy file Word mẫu mặc định tại "
            f"'{DEFAULT_TEMPLATE_PATH}'. "
            "Vui lòng upload file Word mẫu."
        )

    uploaded_template = None

    if use_uploaded_template:
        uploaded_template = st.file_uploader(
            "Upload file Word mẫu",
            type=["docx"],
            key="warehouse_word_template",
            help=(
                "File Word cần chứa các placeholder: "
                "{{COMPANY_NAME}}, {{TAX_ID}}, "
                "{{PHONE}}, {{ADDRESS}}."
            ),
        )

    if use_uploaded_template:
        if uploaded_template is None:
            st.warning("Vui lòng upload file Word mẫu.")
            return

        template_bytes = uploaded_template.getvalue()
    else:
        template_bytes = default_template_bytes

    st.markdown("### 4. Xuất file Word")

    if st.button(
        "Tạo thỏa thuận mượn kho",
        type="primary",
        use_container_width=True,
        key="warehouse_generate_document",
    ):
        try:
            output_bytes = generate_warehouse_agreement(
                template_bytes=template_bytes,
                customer=selected_customer,
            )

            company_filename = safe_filename(
                selected_customer["Company Name"]
            )

            output_filename = (
                f"Thoa_thuan_muon_kho_{company_filename}.docx"
            )

            # Lưu vào session_state để nút download không mất
            # khi Streamlit rerun.
            st.session_state[
                "warehouse_output_bytes"
            ] = output_bytes

            st.session_state[
                "warehouse_output_filename"
            ] = output_filename

            st.success("Đã tạo file Word thành công.")

        except Exception as error:
            st.error(
                "Không thể tạo file Word. "
                "Vui lòng kiểm tra lại file Word mẫu."
            )

            with st.expander("Xem chi tiết lỗi"):
                st.exception(error)

    output_bytes = st.session_state.get(
        "warehouse_output_bytes"
    )

    output_filename = st.session_state.get(
        "warehouse_output_filename"
    )

    if output_bytes and output_filename:
        st.download_button(
            label="Tải file Word đã điền",
            data=output_bytes,
            file_name=output_filename,
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "wordprocessingml.document"
            ),
            use_container_width=True,
            key="warehouse_download_document",
        )