import openpyxl
import sys
import io

if sys.platform == "win32":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

def create_mock_files():
    # 1. Tạo file TCB.xlsx
    wb_tcb = openpyxl.Workbook()
    ws_tcb = wb_tcb.active
    ws_tcb.title = "TCB_Data"
    # Cột C: Dữ liệu cần điền, Cột I: Số tiền (O cũ), Cột X: Mã liên kết HH
    ws_tcb.append(["", "", "Giá trị TCB 1", "", "", "", "", "", "Số tiền 1", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "LINK_01"])
    ws_tcb.append(["", "", "Giá trị TCB 2", "", "", "", "", "", "Số tiền 2", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "LINK_02"])
    # Cột I là cột số 9, Cột X là cột số 24. Người dùng nói Cột O là số tiền thanh toán trong SCT, nhưng TCB cũng cần số tiền để so khớp.
    # Theo logic mới nhất: SCT[O] là số tiền thanh toán. So với SCT[M] (Hàng bán). TCB[C] là giá trị gán.
    # Vậy TCB chỉ cần Cột X để link sang HH.
    wb_tcb.save("TCB.xlsx")
    print("Đã tạo TCB.xlsx")

    # 2. Tạo file HH.xlsx
    wb_hh = openpyxl.Workbook()
    ws_hh = wb_hh.active
    ws_hh.title = "HH_Data"
    # Cột H: Mã tìm SCT, Cột I: Mã liên kết TCB
    ws_hh.append(["", "", "", "", "", "", "", "ANCHOR_SCT_01", "LINK_01"])
    ws_hh.append(["", "", "", "", "", "", "", "ANCHOR_SCT_02", "LINK_02"])
    wb_hh.save("HH.xlsx")
    print("Đã tạo HH.xlsx")

    # 3. Tạo file SCT.xlsx
    wb_sct = openpyxl.Workbook()
    ws_sct = wb_sct.active
    ws_sct.title = "SCT_Data"
    # Cột C: Mã định danh (Processing Area), Cột M: Giá trị hàng bán, Cột O: Số tiền thanh toán, Cột S: Mã Anchor, Cột T: Kết quả
    # Cột C=3, M=13, O=15, S=19, T=20
    header = [""] * 21
    header[2] = "Cột C"
    header[12] = "Cột M"
    header[14] = "Cột O"
    header[18] = "Cột S"
    header[19] = "Cột T"
    ws_sct.append(header)
    
    # Khu vực xử lý 1 (Mã C = AREA_01)
    # Dòng neo là dòng có Cột S = ANCHOR_SCT_01
    # Giả sử dòng neo là dòng 5. SCT[O] tại dòng 5 là 1000.
    for i in range(2, 15):
        row = [""] * 21
        row[2] = "AREA_01"
        if i == 5:
            row[18] = "ANCHOR_SCT_01"
            row[14] = 1000 # Số tiền thanh toán (O)
        
        # Tạo tình huống khớp 1-1 tại dòng 7 (nằm trong phạm vi +/- 5 của dòng 5)
        if i == 7:
            row[12] = 1000 # Giá trị hàng bán (M)
        
        # Tạo tình huống khớp tổng cho AREA_02
        row[2] = "AREA_01" if i < 10 else "AREA_02"
        ws_sct.append(row)

    # Thêm dữ liệu cho AREA_02 (Khớp tổng)
    # Dòng neo là dòng 12. SCT[O] = 500.
    # Khớp tổng: Dòng 13 (M=200) + Dòng 15 (M=300) = 500.
    ws_sct.cell(row=12+1, column=19).value = "ANCHOR_SCT_02"
    ws_sct.cell(row=12+1, column=15).value = 500
    ws_sct.cell(row=13+1, column=13).value = 200
    ws_sct.cell(row=15+1, column=13).value = 300
    
    wb_sct.save("SCT.xlsx")
    print("Đã tạo SCT.xlsx")

if __name__ == "__main__":
    create_mock_files()
