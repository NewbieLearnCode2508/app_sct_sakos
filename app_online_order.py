import streamlit as st
import pandas as pd
import io

st.set_page_config(page_title="Tra cứu đơn hàng online", layout="wide")
st.title("📦 Tra cứu Số chứng từ & Trạng thái đơn theo Mã đơn")

uploaded_file = st.file_uploader("Tải lên file Excel (đúng cấu trúc)", type=["xlsx"])

if uploaded_file:
    # Đọc file Excel
    excel_data = pd.ExcelFile(uploaded_file)
    
    # Kiểm tra sheet cần thiết
    if "ĐƠN HÀNG BÁN ONLINE" not in excel_data.sheet_names:
        st.error("Sheet 'ĐƠN HÀNG BÁN ONLINE' không tồn tại trong file!")
        st.stop()
    
    df_orders = pd.read_excel(excel_data, sheet_name="ĐƠN HÀNG BÁN ONLINE", header=None)
    
    # Xác định dòng tiêu đề (dòng bắt đầu có "Số" ở cột A)
    header_row = None
    for i, row in df_orders.iterrows():
        if pd.notna(row[0]) and str(row[0]).strip() == "Số":
            header_row = i
            break
    
    if header_row is None:
        st.error("Không tìm thấy dòng tiêu đề (cột A chứa 'Số') trong sheet.")
        st.stop()
    
    # Đọc lại với header đúng
    df_orders = pd.read_excel(excel_data, sheet_name="ĐƠN HÀNG BÁN ONLINE", header=header_row)
    
    # Kiểm tra các cột cần thiết
    required_cols = {"Số", "Diễn giải", "Trạng thái"}
    if not required_cols.issubset(df_orders.columns):
        st.error(f"Thiếu cột: {required_cols - set(df_orders.columns)}")
        st.stop()
    
    # Đọc sheet "code" (chứa danh sách MÃ ĐƠN cần tra)
    if "code" not in excel_data.sheet_names:
        st.error("Sheet 'code' không tồn tại. Hãy tạo sheet 'code' với cột A là 'MÃ ĐƠN'.")
        st.stop()
    
    df_code = pd.read_excel(excel_data, sheet_name="code")
    if "MÃ ĐƠN" not in df_code.columns:
        st.error("Sheet 'code' phải có cột tên 'MÃ ĐƠN'.")
        st.stop()
    
    # Tạo cột kết quả
    results = []
    for idx, row in df_code.iterrows():
        ma_don = str(row["MÃ ĐƠN"]).strip()
        if pd.isna(ma_don) or ma_don == "":
            continue
        
        # Tìm dòng đầu tiên trong df_orders mà Diễn giải chứa ma_don
        mask = df_orders["Diễn giải"].astype(str).str.contains(ma_don, na=False, regex=False)
        matched_rows = df_orders[mask]
        
        if not matched_rows.empty:
            first_match = matched_rows.iloc[0]
            so_chung_tu = first_match["Số"]
            trang_thai = first_match["Trạng thái"]
        else:
            so_chung_tu = ""
            trang_thai = ""
        
        results.append({
            "MÃ ĐƠN": ma_don,
            "SỐ CHỨNG TỪ": so_chung_tu,
            "TRẠNG THÁI": trang_thai
        })
    
    df_result = pd.DataFrame(results)
    
    st.subheader("📋 Kết quả tra cứu")
    st.dataframe(df_result, use_container_width=True)
    
    # Nút tải xuống
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_result.to_excel(writer, sheet_name="KetQua", index=False)
    st.download_button(
        label="⬇️ Tải kết quả Excel",
        data=output.getvalue(),
        file_name="ket_qua_tra_cuu.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    
    # Thống kê
    st.subheader("📊 Thống kê")
    col1, col2, col3 = st.columns(3)
    col1.metric("Tổng số MÃ ĐƠN", len(df_result))
    col2.metric("Tìm thấy SỐ CHỨNG TỪ", df_result["SỐ CHỨNG TỪ"].astype(bool).sum())
    col3.metric("Tỷ lệ thành công", f"{df_result['SỐ CHỨNG TỪ'].astype(bool).sum() / len(df_result) * 100:.1f}%")
else:
    st.info("⬅️ Hãy tải lên file Excel (cấu trúc như mẫu) để bắt đầu.")
