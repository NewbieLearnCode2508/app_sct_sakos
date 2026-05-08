import streamlit as st
import pandas as pd
import io

st.set_page_config(page_title="Tra cứu đơn hàng online", layout="wide")
st.title("📦 Tra cứu Số chứng từ & Trạng thái đơn theo Mã đơn")

# ------------------------------
# 1. Upload file Excel (chỉ cần sheet "ĐƠN HÀNG BÁN ONLINE")
# ------------------------------
uploaded_file = st.file_uploader("Tải lên file Excel (chứa sheet 'ĐƠN HÀNG BÁN ONLINE')", type=["xlsx"])

if uploaded_file:
    excel_data = pd.ExcelFile(uploaded_file)
    
    if "ĐƠN HÀNG BÁN ONLINE" not in excel_data.sheet_names:
        st.error("Sheet 'ĐƠN HÀNG BÁN ONLINE' không tồn tại trong file!")
        st.stop()
    
    # Đọc sheet chính, chưa biết header ở dòng nào
    df_orders_raw = pd.read_excel(excel_data, sheet_name="ĐƠN HÀNG BÁN ONLINE", header=None)
    
    # Tìm dòng tiêu đề (cột A = "Số")
    header_row = None
    for i, row in df_orders_raw.iterrows():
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
    
    st.success("✅ Đã tải thành công sheet ĐƠN HÀNG BÁN ONLINE")
    
    # ------------------------------
    # 2. Nhập danh sách MÃ ĐƠN trực tiếp trên giao diện
    # ------------------------------
    st.subheader("📝 Nhập danh sách MÃ ĐƠN cần tra")
    st.markdown("Mỗi dòng là một mã đơn (có thể copy từ Excel hoặc nhập tay)")
    
    ma_don_input = st.text_area(
        "Danh sách MÃ ĐƠN (mỗi dòng một mã)",
        height=200,
        placeholder="VD:\nSPXVN066212045845\nSPXVN060934247065\n260505K9KBE1AW\nGYWAUBHF"
    )
    
    if st.button("🔍 Tra cứu", type="primary"):
        if not ma_don_input.strip():
            st.warning("Vui lòng nhập ít nhất một MÃ ĐƠN.")
            st.stop()
        
        # Xử lý danh sách mã: tách theo dòng, bỏ dòng trống
        ma_don_list = [line.strip() for line in ma_don_input.splitlines() if line.strip()]
        
        if not ma_don_list:
            st.warning("Không có mã hợp lệ nào được nhập.")
            st.stop()
        
        st.info(f"Đang tra cứu cho {len(ma_don_list)} mã...")
        
        results = []
        for ma_don in ma_don_list:
            # Tìm tất cả dòng trong df_orders mà Diễn giải chứa mã đơn
            mask = df_orders["Diễn giải"].astype(str).str.contains(ma_don, na=False, regex=False)
            matched_rows = df_orders[mask]
            
            if not matched_rows.empty:
                for _, match in matched_rows.iterrows():
                    results.append({
                        "MÃ ĐƠN": ma_don,
                        "SỐ CHỨNG TỪ": match["Số"],
                        "TRẠNG THÁI": match["Trạng thái"]
                    })
            else:
                results.append({
                    "MÃ ĐƠN": ma_don,
                    "SỐ CHỨNG TỪ": "",
                    "TRẠNG THÁI": ""
                })
        
        df_result = pd.DataFrame(results)
        
        # Hiển thị kết quả
        st.subheader("📋 Kết quả tra cứu (tất cả các dòng tìm thấy)")
        st.dataframe(df_result, use_container_width=True)
        
        # Thống kê
        total = len(df_result)
        found = df_result["SỐ CHỨNG TỪ"].astype(bool).sum()
        col1, col2, col3 = st.columns(3)
        col1.metric("Tổng số dòng kết quả", total)
        col2.metric("Tìm thấy SỐ CHỨNG TỪ", found)
        col3.metric("Tỷ lệ thành công", f"{found/total*100:.1f}%" if total > 0 else "0%")
        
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

else:
    st.info("⬅️ Hãy tải lên file Excel chứa sheet 'ĐƠN HÀNG BÁN ONLINE' để bắt đầu.")