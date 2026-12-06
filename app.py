import streamlit as st
import pandas as pd
import numpy as np
import random
import io

# Cấu hình trang
st.set_page_config(page_title="Công cụ Tách Hóa Đơn", layout="wide")

st.title("🧾 Ứng dụng Tách Hóa Đơn Tự Động")
st.markdown("Chuyển đổi từ VBA Macro sang Web App với bộ điều kiện tùy chỉnh.")

# --- SIDEBAR: BẢNG ĐIỀU KIỆN ---
st.sidebar.header("⚙️ Bảng Điều Kiện Tách")

num_invoices = st.sidebar.number_input(
    "Số lượng hóa đơn cần tách (tối đa):", 
    min_value=1, max_value=500, value=31, step=1
)

max_per_hd = st.sidebar.number_input(
    "Số tiền tối đa mỗi hóa đơn (VNĐ):", 
    min_value=1000, value=6000000, step=500000, format="%d"
)

max_per_item = st.sidebar.number_input(
    "Số lượng tối đa 1 mặt hàng / 1 hóa đơn:", 
    min_value=1, max_value=1000, value=3, step=1
)

max_qty_per_hd = st.sidebar.number_input(
    "Tổng số lượng hàng tối đa / 1 hóa đơn (0 = không giới hạn):", 
    min_value=0, value=0, step=5,
    help="Điều kiện bổ sung nếu bạn muốn khống chế tổng số lượng sản phẩm trên mỗi tờ hóa đơn."
)

seed_option = st.sidebar.checkbox("Cố định kết quả ngẫu nhiên (Seed)", value=False)
if seed_option:
    random.seed(42)

# --- HÀM XỬ LÝ LOGIC TÁCH HÓA ĐƠN ---
def split_invoices(df, num_hd, max_money, max_item_qty, max_total_qty):
    # Chuẩn hóa tên cột để dễ xử lý (lấy 5 cột đầu giống A:E trong Excel)
    df_clean = df.iloc[:, :5].copy()
    df_clean.columns = ['MaSP', 'TenSP', 'DV', 'SL', 'DG']
    
    # Lọc bỏ dòng trống hoặc số lượng/đơn giá <= 0
    df_clean['SL'] = pd.to_numeric(df_clean['SL'], errors='coerce').fillna(0).astype(int)
    df_clean['DG'] = pd.to_numeric(df_clean['DG'], errors='coerce').fillna(0).astype(float)
    df_clean = df_clean[(df_clean['SL'] > 0) & (df_clean['DG'] > 0)].reset_index(drop=True)

    n_items = len(df_clean)
    
    # Các mảng theo dõi (Index từ 0 đến num_hd - 1)
    hd_total = np.zeros(num_hd, dtype=float)
    hd_qty = np.zeros(num_hd, dtype=int)
    hd_item_assigned = np.zeros((num_hd, n_items), dtype=int)
    
    output_rows = []
    
    for i, row in df_clean.iterrows():
        ma = str(row['MaSP']) if pd.notna(row['MaSP']) else ""
        ten = str(row['TenSP']) if pd.notna(row['TenSP']) else ""
        dv = str(row['DV']) if pd.notna(row['DV']) else ""
        sl_con_lai = int(row['SL'])
        dg = float(row['DG'])
        
        while sl_con_lai > 0:
            assigned_success = False
            
            # Thử tối đa 200 lần ngẫu nhiên giống VBA
            for _ in range(200):
                rnd_idx = random.randint(0, num_hd - 1)
                
                # 1. Kiểm tra giới hạn số lượng của riêng mặt hàng này trên HĐ
                space_for_item = max_item_qty - hd_item_assigned[rnd_idx, i]
                if space_for_item <= 0:
                    continue
                
                # 2. Kiểm tra giới hạn tiền trên HĐ
                max_by_money = int((max_money - hd_total[rnd_idx]) // dg)
                if max_by_money <= 0:
                    continue
                
                # 3. Kiểm tra tổng số lượng hàng trên HĐ (nếu có bật điều kiện)
                if max_total_qty > 0:
                    space_total_qty = max_total_qty - hd_qty[rnd_idx]
                    if space_total_qty <= 0:
                        continue
                    assign_qty = min(sl_con_lai, space_for_item, max_by_money, space_total_qty)
                else:
                    assign_qty = min(sl_con_lai, space_for_item, max_by_money)
                
                if assign_qty > 0:
                    give_chunk = 1 if assign_qty == 1 else random.randint(1, assign_qty)
                    
                    output_rows.append({
                        'SoHD': rnd_idx + 1,
                        'MaSP': ma,
                        'TenSP': ten,
                        'DV': dv,
                        'SL': give_chunk,
                        'DG': dg,
                        'Thanh tien': give_chunk * dg,
                        'Ghi chu': ''
                    })
                    
                    hd_total[rnd_idx] += give_chunk * dg
                    hd_qty[rnd_idx] += give_chunk
                    hd_item_assigned[rnd_idx, i] += give_chunk
                    sl_con_lai -= give_chunk
                    assigned_success = True
                    break
            
            # FallbackFind: Nếu thử 200 lần không được -> tìm HĐ có tổng tiền nhỏ nhất
            if not assigned_success:
                min_idx = int(np.argmin(hd_total))
                
                space_for_item2 = max_item_qty - hd_item_assigned[min_idx, i]
                max_by_money2 = int((max_money - hd_total[min_idx]) // dg)
                
                # Cho phép vượt rào nếu bất khả kháng (giống logic VBA)
                if space_for_item2 <= 0: space_for_item2 = 1
                if max_by_money2 < 1: max_by_money2 = 1
                
                assign_qty = min(sl_con_lai, space_for_item2, max_by_money2)
                if assign_qty <= 0: assign_qty = 1
                
                ghi_chu = "Vượt định mức (Fallback)" if (hd_total[min_idx] + assign_qty * dg > max_money) else ""
                
                output_rows.append({
                    'SoHD': min_idx + 1,
                    'MaSP': ma,
                    'TenSP': ten,
                    'DV': dv,
                    'SL': assign_qty,
                    'DG': dg,
                    'Thanh tien': assign_qty * dg,
                    'Ghi chu': ghi_chu
                })
                
                hd_total[min_idx] += assign_qty * dg
                hd_qty[min_idx] += assign_qty
                hd_item_assigned[min_idx, i] += assign_qty
                sl_con_lai -= assign_qty

    df_detail = pd.DataFrame(output_rows)
    if not df_detail.empty:
        # Sắp xếp lại theo Số Hóa Đơn cho dễ nhìn
        df_detail = df_detail.sort_values(by=['SoHD', 'MaSP']).reset_index(drop=True)
        
    # Tạo bảng tổng kết theo từng hóa đơn
    df_summary = pd.DataFrame({
        'SoHD': range(1, num_hd + 1),
        'TongSoLuong': hd_qty,
        'TongTien': hd_total
    })
    
    total_src = (df_clean['SL'] * df_clean['DG']).sum()
    total_out = df_detail['Thanh tien'].sum() if not df_detail.empty else 0
    
    return df_detail, df_summary, total_src, total_out

# --- GIAO DIỆN CHÍNH ---
uploaded_file = st.file_uploader("📂 Tải lên file Excel dữ liệu nguồn (.xlsx, .xls)", type=["xlsx", "xls"])

if uploaded_file is not None:
    try:
        # Đọc danh sách các sheet để người dùng chọn (mặc định Sheet1)
        excel_file = pd.ExcelFile(uploaded_file)
        sheet_name = st.selectbox("Chọn Sheet dữ liệu:", excel_file.sheet_names, index=0)
        df_input = pd.read_excel(uploaded_file, sheet_name=sheet_name)
        
        with st.expander("👀 Xem dữ liệu đầu vào (5 cột đầu: Mã, Tên, ĐV, SL, ĐG)"):
            st.dataframe(df_input.iloc[:, :5], use_container_width=True)
            
        if st.button("🚀 Thực hiện Tách Hóa Đơn", type="primary"):
            with st.spinner("Đang tính toán và phân bổ..."):
                df_detail, df_summary, total_src, total_out = split_invoices(
                    df_input, num_invoices, max_per_hd, max_per_item, max_qty_per_hd
                )
            
            # Kiểm tra đối chiếu tổng tiền
            col1, col2, col3 = st.columns(3)
            col1.metric("Tổng tiền nguồn", f"{total_src:,.0f} đ")
            col2.metric("Tổng tiền sau tách", f"{total_out:,.0f} đ")
            
            if abs(total_src - total_out) <= 0.01:
                col3.success("✅ Đối chiếu khớp 100%")
            else:
                col3.error(f"⚠️ Lệch: {total_src - total_out:,.0f} đ")
                
            # Hiển thị kết quả dạng Tab
            tab1, tab2 = st.tabs(["📋 Bảng Kê Hóa Đơn Chi Tiết", "📊 Bảng Tổng Hợp Theo HĐ"])
            
            with tab1:
                st.dataframe(
                    df_detail.style.format({'DG': '{:,.0f}', 'Thanh tien': '{:,.0f}'}),
                    use_container_width=True, height=450
                )
                
            with tab2:
                # Lọc những HĐ có phát sinh tiền hoặc hiện tất cả
                show_empty = st.checkbox("Hiển thị cả hóa đơn trống (0 đồng)", value=True)
                df_sum_view = df_summary if show_empty else df_summary[df_summary['TongTien'] > 0]
                st.dataframe(
                    df_sum_view.style.format({'TongTien': '{:,.0f}'}),
                    use_container_width=True, height=450
                )
                
            # Xuất file Excel gồm 2 sheet
            output_buffer = io.BytesIO()
            with pd.ExcelWriter(output_buffer, engine='openpyxl') as writer:
                df_detail.to_excel(writer, sheet_name='HoaDonChiTiet', index=False)
                df_summary.to_excel(writer, sheet_name='TongKetHoaDon', index=False)
                
            st.download_button(
                label="📥 Tải xuống File Excel Kết Quả",
                data=output_buffer.getvalue(),
                file_name="KetQua_TachHoaDon.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            
    except Exception as e:
        st.error(f"Có lỗi xảy ra khi đọc file: {e}")
else:
    st.info("Vui lòng tải lên file Excel có cấu trúc 5 cột đầu tiên theo thứ tự: **Mã SP | Tên SP | Đơn vị | Số lượng | Đơn giá**.")