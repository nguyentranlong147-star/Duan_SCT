import openpyxl
import sys
import io
import os
from itertools import combinations

if sys.platform == "win32":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')

def safe_float(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(',', '').strip()
    try:
        return float(s)
    except Exception:
        return None

def find_combinations_matching_sum(target_sum, items_with_indices):
    """
    Tìm tổ hợp các số sao cho tổng bằng target_sum.
    items_with_indices: list of tuples (index, value)
    """
    for r in range(1, len(items_with_indices) + 1):
        for combo in combinations(items_with_indices, r):
            if abs(sum(item[1] for item in combo) - target_sum) < 0.01:
                return [item[0] for item in combo]
    return None

def clean_val(v):
    if v is None:
        return ""
    s = str(v).strip()
    if s.endswith('.0'):
        return s[:-2]
    return s

def match_data():
    print("Bắt đầu quá trình đối chiếu dữ liệu...")
    
    try:
        tcb_wb = openpyxl.load_workbook("TCB.xlsx", data_only=True)
        hh_wb = openpyxl.load_workbook("HH.xlsx", data_only=True)
        sct_wb = openpyxl.load_workbook("SCT.xlsx") # Load không data_only để ghi vào
        
        tcb_ws = tcb_wb.active
        hh_ws = hh_wb.active
        sct_ws = sct_wb.active
    except Exception as e:
        print(f"Lỗi khi mở file: {e}")
        return

    # 1. Đọc HH để tạo map Link (Cột I) -> Anchor (Cột D & B)
    hh_map = {}
    for row in range(1, hh_ws.max_row + 1):
        # Nối Cột D (4) và Cột B (2) để tạo mã duy nhất
        d_val = clean_val(hh_ws.cell(row=row, column=4).value)
        b_val = clean_val(hh_ws.cell(row=row, column=2).value)
        h_val = d_val + b_val
        
        i_val = hh_ws.cell(row=row, column=9).value # Cột I liên kết với TCB
        if i_val and h_val:
            hh_map[str(i_val)] = h_val

    # 2. Đọc TCB để lấy dữ liệu
    # Cột C (3): Giá trị gán, Cột X (24): Mã liên kết HH
    tcb_records = []
    for row in range(1, tcb_ws.max_row + 1):
        c_val = tcb_ws.cell(row=row, column=3).value
        x_val = tcb_ws.cell(row=row, column=24).value
        if x_val:
            tcb_records.append({"c_val": c_val, "x_val": str(x_val)})

    # 3. Duyệt SCT để tìm "Khu vực xử lý" và điền dữ liệu
    # Logic: Với mỗi TCB record -> Tìm HH(H) -> Tìm SCT(S) -> Xác định Area SCT(C) -> Match
    
    # Để tối ưu, ta scan SCT một lần để lưu vị trí các mã Anchor và các vùng Cột C
    sct_anchor_rows = {} # {anchor_val: row_index}
    sct_area_ranges = {} # {area_val: [row_indices]}
    
    current_c_val = None
    for row in range(1, sct_ws.max_row + 1):
        raw_c = sct_ws.cell(row=row, column=3).value
        if raw_c is not None and str(raw_c).strip() != "":
            current_c_val = raw_c
            
        # Tự động lấy giá trị Cột C của dòng trên nếu ô hiện tại bị None do merge cell
        c_val = current_c_val 
        
        # Tạo mã neo từ Cột C (3) và Cột I (9)
        c_val_str = clean_val(c_val)
        i_val_str = clean_val(sct_ws.cell(row=row, column=9).value)
        s_val = c_val_str + i_val_str
        
        if s_val:
            sct_anchor_rows[s_val] = row
        if c_val:
            s_val_str = str(c_val)
            if s_val_str not in sct_area_ranges:
                sct_area_ranges[s_val_str] = []
            sct_area_ranges[s_val_str].append(row)

    matches_found = 0
    errors = []

    for rec in tcb_records:
        x_val = rec["x_val"]
        if x_val not in hh_map:
            continue
            
        anchor_h = str(hh_map[x_val])
        if anchor_h not in sct_anchor_rows:
            errors.append(f"Không tìm thấy Anchor {anchor_h} trên file SCT (Cột S)")
            continue
            
        anchor_row = sct_anchor_rows[anchor_h]
        area_val = str(sct_ws.cell(row=anchor_row, column=3).value) # Giá trị Cột C để định nghĩa Area
        
        if area_val not in sct_area_ranges:
            continue
            
        area_rows = sct_area_ranges[area_val]
        payment_amount = safe_float(sct_ws.cell(row=anchor_row, column=15).value) # Cột O (Số tiền thanh toán)
        
        if payment_amount is None:
            errors.append(f"Dòng neo {anchor_row} trong SCT không có số tiền thanh toán (Cột O)")
            continue

        # Xác định phạm vi +/- 5 dòng nhưng phải nằm trong Processing Area
        # Thêm điều kiện: Cột L (12) phải chứa "XS"
        search_window = []
        for r in area_rows:
            if anchor_row - 5 <= r <= anchor_row + 5:
                l_val = sct_ws.cell(row=r, column=12).value
                if l_val is not None and "XS" in str(l_val).upper():
                    search_window.append(r)
        
        # 3.1. So khớp 1-1
        matched_row = None
        for r in search_window:
            m_val = safe_float(sct_ws.cell(row=r, column=13).value) # Cột M (Giá trị hàng bán)
            if m_val is not None and abs(m_val - payment_amount) < 0.01:
                matched_row = r
                break
        
        if matched_row:
            sct_ws.cell(row=matched_row, column=20).value = rec["c_val"] # Điền vào Cột T
            print(f"Khớp 1-1: Dòng {matched_row} SCT với TCB {rec['c_val']}")
            matches_found += 1
        else:
            # 3.2. So khớp tổng
            # Lấy list (index, value) của các dòng chưa được điền Cột T
            candidates = []
            for r in search_window:
                if not sct_ws.cell(row=r, column=20).value:
                    m_val = safe_float(sct_ws.cell(row=r, column=13).value)
                    if m_val is not None:
                        candidates.append((r, m_val))
            
            combo_rows = find_combinations_matching_sum(payment_amount, candidates)
            if combo_rows:
                for r in combo_rows:
                    sct_ws.cell(row=r, column=20).value = rec["c_val"]
                print(f"Khớp tổng: Các dòng {combo_rows} SCT với TCB {rec['c_val']}")
                matches_found += combo_rows.__len__()
            else:
                print(f"Không tìm thấy khớp cho TCB {rec['c_val']} tại Area {area_val}")
                # Ghi N/A vào dòng neo nếu dòng neo chưa có kết quả nào
                if not sct_ws.cell(row=anchor_row, column=20).value:
                    sct_ws.cell(row=anchor_row, column=20).value = "N/A"

    try:
        sct_wb.save("SCT_result.xlsx")
        print(f"\nHoàn tất! Đã thực hiện {matches_found} lượt gán dữ liệu.")
    except PermissionError:
        print("\nLỖI: Không thể lưu file 'SCT_result.xlsx' vì file đang được mở trong Excel.")
        print("Vui lòng đóng file Excel và chạy lại script!")
        
    if errors:
        print("\nCác cảnh báo/lỗi:")
        for err in errors:
            print(f"- {err}")

if __name__ == "__main__":
    match_data()
