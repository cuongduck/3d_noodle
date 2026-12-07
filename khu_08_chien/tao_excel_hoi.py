# Tao file Excel co so tinh luu luong hoi ly thuyet - chao chien mi (khu 8)
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment

F = 'Arial'
fTieuDe = Font(name=F, bold=True, size=14, color='FFFFFF')
fNhom = Font(name=F, bold=True, size=11, color='FFFFFF')
fDam = Font(name=F, bold=True)
fThuong = Font(name=F)
fNhap = Font(name=F, color='0000FF', bold=True)
fLink = Font(name=F, color='008000')
fGhi = Font(name=F, italic=True, color='666666', size=9)
nenNavy = PatternFill('solid', fgColor='1A3A63')
nenDenim = PatternFill('solid', fgColor='4A6D95')
nenVang = PatternFill('solid', fgColor='FFFF00')
nenCam = PatternFill('solid', fgColor='FCE4D6')
nenXam = PatternFill('solid', fgColor='F2F2F2')
vien = Border(*(Side(style='thin', color='BFBFBF'),) * 4)
giua = Alignment(horizontal='center', vertical='center', wrap_text=True)
trai = Alignment(vertical='center', wrap_text=True)

wb = Workbook()

# ===================== 1. HUONG DAN =====================
hd = wb.active; hd.title = 'HuongDan'
hd.column_dimensions['A'].width = 3; hd.column_dimensions['B'].width = 110
dong = [
    ('CƠ SỞ TÍNH LƯU LƯỢNG HƠI LÝ THUYẾT · CHẢO CHIÊN MÌ (KHU 8)', 'td'),
    ('Mục đích: từ số liệu sản phẩm + vận hành, tính nhiệt mì thật sự cần → lượng hơi tối thiểu theo lý thuyết → so với lưu lượng hơi đo được → hiệu suất và phần thất thoát.', ''),
    ('', ''),
    ('CÁCH DÙNG', 'nh'),
    ('1. Chỉ sửa ô CHỮ XANH NỀN VÀNG ở sheet "NhapLieu". Mọi sheet khác là công thức tự tính, không gõ đè.', ''),
    ('2. Giá trị đang điền sẵn là VÍ DỤ theo số Lucas cấp ngày 06/12/2026 (cột "Nguồn" = THAT) và giả định của Claude (cột "Nguồn" = GIA DINH). Ô GIA DINH nên thay bằng số đo thật.', ''),
    ('3. Xem kết quả tổng hợp ở sheet "TomTat"; chi tiết từng bước + công thức viết bằng chữ ở sheet "TinhToan".', ''),
    ('4. Sheet "BangHoi": bảng hơi bão hòa theo áp suất tuyệt đối, nội suy tuyến tính. Áp nhập ở NhapLieu là áp ĐỒNG HỒ (barg) → tự cộng áp khí quyển.', ''),
    ('', ''),
    ('MÀU Ô', 'nh'),
    ('Chữ xanh dương, nền vàng = số nhập · Chữ đen = công thức · Chữ xanh lá = lấy từ sheet khác · Nền cam nhạt = kết quả chính.', ''),
    ('', ''),
    ('NGUYÊN LÝ TÍNH (tóm tắt)', 'nh'),
    ('(1) Cân bằng vật chất 1 vắt: bột khô không đổi qua chảo → KL vắt vào = bột khô / (1 − ẩm vào); nước bay hơi = nước vào − nước ra.', ''),
    ('(2) Nhiệt sản phẩm Q_sp = nâng nước bay hơi lên T sôi + hóa hơi + quá nhiệt hơi + nâng bột khô và nước còn lại lên T mì ra + hâm dầu bổ sung (bù lượng dầu mì mang đi).', ''),
    ('(3) Mỗi kg hơi ngưng tụ ở áp vào bồn cho q = h_fg(p) (+ phần quá lạnh nước ngưng nếu có). Hơi lý thuyết tối thiểu = Q_sp / q.', ''),
    ('(4) Hiệu suất = Q_sp / Q_hơi đo. Phần chênh = thất thoát: thép xích + chén + nắp nóng lên rồi nguội ở nhánh hồi, tỏa nhiệt bề mặt, mặt dầu thoáng, không khí bị hút qua chụp/ống khói, hơi xì qua bẫy/bypass, sai số đồng hồ.', ''),
    ('(5) Phía dầu: Q_hơi = m_dầu × cp × (T dầu ra bồn − T dầu vào bồn) → suy ra lưu lượng dầu tuần hoàn thật (bơm chưa có đồng hồ lưu lượng).', ''),
    ('(5b) Hơi qua van control bị tiết lưu (enthalpy không đổi) nên hơi vào bồn hơi quá nhiệt: mỗi kg hơi nhả q = h_g(áp tổng) − h_f(áp bồn). Áp tổng ảnh hưởng chính ở khả năng cấp: Kv cần, độ mở van, áp tổng tối thiểu (mục I + sheet VanHoi, công thức Spirax Sarco).', ''),
    ('(6) Bồn xoắn: kiểm tra hình học (dài tấm, Ø bó tấm), vận tốc / trở lực kênh dầu, LMTD và hệ số truyền nhiệt U cần có, chênh nhiệt đầu ra (T bão hòa − T dầu ra).', ''),
    ('', ''),
    ('GIỚI HẠN', 'nh'),
    ('• Các khoản thất thoát ở mục E (TinhToan) là ƯỚC LƯỢNG theo số nhập; mặc định đang là giả định → chỉ để định cỡ, phải đo để kết luận.', ''),
    ('• Bảng hơi nội suy tuyến tính, sai số < 0,1 % trong khoảng 6–12 bar abs. cp dầu, ρ dầu, cp bột khô là giá trị tham khảo, chưa đo cho dầu/mì tại nhà máy.', ''),
    ('• Không tính nhiệt hâm dầu mới khi châm từ bồn chứa riêng nếu nhiệt độ khác với ô "T dầu bổ sung".', ''),
]
for i, (t, k) in enumerate(dong, start=1):
    c = hd.cell(row=i, column=2, value=t); c.alignment = trai
    if k == 'td': c.font = fTieuDe; c.fill = nenNavy; hd.row_dimensions[i].height = 26
    elif k == 'nh': c.font = fNhom; c.fill = nenDenim
    else: c.font = fThuong
    if len(t) > 110: hd.row_dimensions[i].height = 30

# ===================== 2. BANG HOI =====================
bh = wb.create_sheet('BangHoi')
bh['A1'] = 'BẢNG HƠI BÃO HÒA THEO ÁP SUẤT TUYỆT ĐỐI'; bh['A1'].font = fTieuDe; bh['A1'].fill = nenNavy
bh.merge_cells('A1:D1')
for j, t in enumerate(['p tuyệt đối (bar abs)', 'T bão hòa (°C)', 'h_f nước bão hòa (kJ/kg)', 'h_g hơi bão hòa (kJ/kg)', 'h_fg = h_g − h_f (kJ/kg)', 'Ghi chú'], start=1):
    c = bh.cell(row=2, column=j, value=t); c.font = fNhom; c.fill = nenDenim; c.alignment = giua; c.border = vien
# Tinh bang thu vien iapws (IAPWS-IF97), 07/12/2026
BANG = [(1, 99.61, 417.4, 2674.9), (2, 120.21, 504.7, 2706.2), (3, 133.53, 561.5, 2724.9), (4, 143.61, 604.7, 2738.1), (5, 151.84, 640.2, 2748.1),
        (6, 158.83, 670.5, 2756.1), (7, 164.95, 697.1, 2762.7), (8, 170.41, 721.0, 2768.3), (9, 175.36, 742.7, 2773.0), (10, 179.89, 762.7, 2777.1),
        (11, 184.07, 781.2, 2780.7), (12, 187.96, 798.5, 2783.8), (13, 191.61, 814.8, 2786.5), (14, 195.05, 830.1, 2788.9), (15, 198.30, 844.7, 2791.0),
        (16, 201.38, 858.6, 2792.9), (17, 204.31, 871.9, 2794.5), (18, 207.12, 884.6, 2796.0)]
for i, row in enumerate(BANG, start=3):
    for j, v in enumerate(row, start=1):
        c = bh.cell(row=i, column=j, value=v); c.font = fThuong; c.border = vien; c.alignment = giua
        c.number_format = '0.00' if j < 3 else '0.0'
    c = bh.cell(row=i, column=5, value=f'=D{i}-C{i}'); c.font = fThuong; c.border = vien; c.alignment = giua; c.number_format = '0.0'
BH0, BH1 = 3, 2 + len(BANG)
bh.cell(row=3, column=6, value='Nguồn: tính bằng thư viện iapws (chuẩn IAPWS-IF97), khớp bảng hơi trong giáo trình nhiệt động.').font = fGhi
bh.cell(row=4, column=6, value='Nội suy tuyến tính giữa 2 dòng; ngoài khoảng 1–18 bar abs thì lấy dòng biên.').font = fGhi
for col, w in zip('ABCDEF', (18, 14, 20, 20, 20, 70)): bh.column_dimensions[col].width = w
P_COL, T_COL = f'BangHoi!$A${BH0}:$A${BH1}', f'BangHoi!$B${BH0}:$B${BH1}'
HF_COL, HG_COL = f'BangHoi!$C${BH0}:$C${BH1}', f'BangHoi!$D${BH0}:$D${BH1}'

def noiSuy(pRef, cot):
    # noi suy tuyen tinh theo p (bar abs); khoa bien
    i = f'MATCH(MIN(MAX({pRef},{BANG[0][0]}),{BANG[-2][0]}+0.0001),{P_COL},1)'
    return (f'=INDEX({cot},{i})+(INDEX({cot},{i}+1)-INDEX({cot},{i}))*(MIN(MAX({pRef},{BANG[0][0]}),{BANG[-1][0]})-INDEX({P_COL},{i}))'
            f'/(INDEX({P_COL},{i}+1)-INDEX({P_COL},{i}))')

# ===================== 3. NHAP LIEU =====================
nl = wb.create_sheet('NhapLieu')
nl['A1'] = 'SỐ LIỆU NHẬP · chỉ sửa ô chữ xanh nền vàng'; nl['A1'].font = fTieuDe; nl['A1'].fill = nenNavy; nl.merge_cells('A1:F1')
for j, t in enumerate(['Mã', 'Thông số', 'Giá trị', 'Đơn vị', 'Nguồn', 'Ghi chú / khoảng thực tế'], start=1):
    c = nl.cell(row=2, column=j, value=t); c.font = fNhom; c.fill = nenDenim; c.alignment = giua; c.border = vien
NHAP = [
    ('A. SẢN PHẨM & NĂNG SUẤT',),
    ('soChen', 'Số chén / hàng', 8, 'chén', 'THAT', ''),
    ('hangPhut', 'Số hàng / phút (= số nhát cắt / phút)', 60, 'hàng/phút', 'THAT', ''),
    ('mRa', 'Khối lượng vắt sau chiên', 60, 'g', 'THAT', '59–61 g'),
    ('amRa', 'Ẩm sau chiên', 0.013, '%', 'THAT', ''),
    ('dauRa', 'Hàm lượng dầu (lipit) sau chiên', 0.17, '%', 'THAT', '16–18 %'),
    ('amVao', 'Ẩm trước chiên', 0.45, '%', 'THAT', 'Ẩm trong sợi (sau hấp ~36 % + tưới lèo)'),
    ('dauVao', 'Lipit trong vắt TRƯỚC chiên', 0, '%', 'CHUA CO', 'Nếu bột có dầu / shortening; 0 = không có'),
    ('tVao', 'Nhiệt độ mì vào chảo', 55, '°C', 'THAT', '50–60 °C'),
    ('chenhMiRa', 'Mì ra khỏi chảo thấp hơn nhiệt dầu ra bồn', 2, '°C', 'THAT', 'Lucas 06/12: bằng hoặc thấp hơn 1–2 °C → T mì ra tự tính ở TinhToan'),
    ('tSoi', 'Nhiệt độ sôi của nước trong mì', 100, '°C', 'GIA DINH', 'Áp khí quyển'),
    ('tHoiRoi', 'Nhiệt độ hơi nước rời mặt dầu (quá nhiệt)', 150, '°C', 'GIA DINH', 'Hơi thoát qua dầu nóng ~ nhiệt độ dầu'),
    ('cpKho', 'Nhiệt dung riêng bột khô', 1.5, 'kJ/kg·K', 'GIA DINH', 'Tinh bột / bột mì khô ~1,2–1,6'),
    ('cpNuoc', 'Nhiệt dung riêng nước lỏng', 4.19, 'kJ/kg·K', 'THAM KHAO', ''),
    ('cpHoi', 'Nhiệt dung riêng hơi nước', 2.0, 'kJ/kg·K', 'THAM KHAO', ''),
    ('hfg100', 'Nhiệt hóa hơi của nước ở T sôi', 2257, 'kJ/kg', 'THAM KHAO', 'Ở 100 °C'),
    ('B. DẦU CHIÊN',),
    ('cpDau', 'Nhiệt dung riêng dầu cọ', 2.2, 'kJ/kg·K', 'GIA DINH', 'Dầu cọ ở 150–170 °C ~2,1–2,3'),
    ('rhoDau', 'Khối lượng riêng dầu cọ ở nhiệt độ làm việc', 810, 'kg/m³', 'GIA DINH', ''),
    ('muDau', 'Độ nhớt động lực dầu ở ~160 °C', 0.0036, 'Pa·s', 'GIA DINH', 'Dùng tính trở lực kênh dầu'),
    ('tDauBoSung', 'Nhiệt độ dầu mới châm vào', 50, '°C', 'GIA DINH', ''),
    ('tDauChao', 'Nhiệt độ dầu trung bình trong chảo', 160, '°C', 'GIA DINH', 'Theo PV các lam 128–167 °C'),
    ('tDauVaoBon', 'Nhiệt độ dầu VÀO bồn trao đổi nhiệt', 150, '°C', 'THAT', '145–154 °C'),
    ('tDauRaBon', 'Nhiệt độ dầu RA bồn (vào chảo)', 170, '°C', 'THAT', '168–171 °C tùy sản phẩm'),
    ('qDauDo', 'Lưu lượng dầu tuần hoàn ĐO được (nếu có, để 0 nếu không có)', 0, 'm³/h', 'CHUA CO', 'Nhãn bơm 136–360 m³/h'),
    ('mDauHT', 'Tổng dầu trong hệ thống (chảo + ống + bồn)', 3800, 'kg', 'THAT', '3,8 t'),
    ('tDauNguoi', 'Nhiệt độ dầu lúc bắt đầu gia nhiệt (dầu nguội)', 35, '°C', 'GIA DINH', 'Sau ca dừng dài'),
    ('C. HƠI',),
    ('mHoi', 'Lưu lượng hơi ĐO (đang xét)', 2175, 'kg/h', 'THAT', '2.000–2.350 kg/h'),
    ('mHoiMin', 'Lưu lượng hơi thấp nhất ghi nhận', 2000, 'kg/h', 'THAT', ''),
    ('mHoiMax', 'Lưu lượng hơi cao nhất ghi nhận', 2350, 'kg/h', 'THAT', ''),
    ('mHoiKT', 'Lưu lượng hơi khi chạy KHÔNG TẢI (xích + chén chạy, không có mì)', 375, 'kg/h', 'THAT', '350–400 kg/h · = tổn thất nền đo được'),
    ('pHoi', 'Áp hơi vào bồn (sau van điều khiển, đồng hồ)', 7.5, 'barg', 'THAT', '7–8 barg'),
    ('pHoiTong', 'Áp hơi tổng (trước van điều khiển)', 12, 'barg', 'THAT', ''),
    ('cpQuaNhiet', 'Nhiệt dung riêng hơi quá nhiệt gần bão hòa', 2.6, 'kJ/kg·K', 'THAM KHAO', 'Ước từ IAPWS ở 8–13 bar; chỉ dùng tính T hơi sau van'),
    ('kvs', 'Kvs van control hơi (nhãn / catalogue)', 0, 'm³/h', 'CHUA CO', '0 = chưa có → chưa tính % mở van'),
    ('dnVan', 'Cỡ van control hơi', 0, 'DN', 'CHUA CO', 'Chỉ để ghi'),
    ('dacTinh', 'Đặc tính van: 1 = tỷ lệ phần trăm (equal %), 0 = tuyến tính', 1, '', 'GIA DINH', 'Van cầu điều khiển hơi thường là equal %'),
    ('rDai', 'Dải điều chỉnh R của van (equal %)', 50, '', 'GIA DINH', 'Thường 30–50'),
    ('pKq', 'Áp khí quyển', 1.01325, 'bar', 'THAM KHAO', ''),
    ('quaLanh', 'Độ quá lạnh nước ngưng ra bẫy hơi', 0, '°C', 'GIA DINH', '0 = nước ngưng ra ở T bão hòa (bẫy phao)'),
    ('D. BỒN TRAO ĐỔI NHIỆT XOẮN ỐC',),
    ('aTDN', 'Diện tích trao đổi nhiệt', 168, 'm²', 'THAT', ''),
    ('hBon', 'Chiều cao bồn', 1.52, 'm', 'THAT', ''),
    ('dBon', 'Đường kính / bề rộng bồn', 1.688, 'm', 'THAT', ''),
    ('hTam', 'Bề rộng tấm xoắn (= chiều cao kênh)', 1.40, 'm', 'GIA DINH', 'Cao bồn 1.520 trừ 2 nắp ~60 mm; cùng giả định với mô hình 3D'),
    ('kheHoi', 'Khe kênh hơi', 0.010, 'm', 'THAT', '10 mm'),
    ('kheDau', 'Khe kênh dầu', 0.018, 'm', 'THAT', '18 mm'),
    ('dayTam', 'Độ dày tấm', 0.0025, 'm', 'GIA DINH', ''),
    ('rLoi', 'Bán kính lõi xoắn', 0.15, 'm', 'GIA DINH', ''),
    ('E. THẤT THOÁT (ƯỚC LƯỢNG – thay bằng số đo)',),
    ('mThepHang', 'Khối lượng thép 1 hàng chén (8 chén + thanh + 2 đoạn xích)', 1.0, 'kg/hàng', 'GIA DINH', 'Cân 1 hàng để có số thật'),
    ('dtThepHang', 'Thép hàng chén nguội đi ở nhánh hồi', 80, '°C', 'GIA DINH', 'Đo chén trước khi vào dầu và lúc ra'),
    ('mThepNap', 'Khối lượng 1 tấm nắp + đoạn xích nắp', 0.6, 'kg/tấm', 'GIA DINH', ''),
    ('dtThepNap', 'Tấm nắp nguội đi ở nhánh trên', 40, '°C', 'GIA DINH', ''),
    ('cpThep', 'Nhiệt dung riêng inox', 0.5, 'kJ/kg·K', 'THAM KHAO', ''),
    ('aBeMat', 'Diện tích bề mặt nóng không bảo ôn (thành, đáy chảo, ống, bồn)', 40, 'm²', 'GIA DINH', 'Đo / ước theo bản vẽ'),
    ('tBeMat', 'Nhiệt độ bề mặt trung bình', 140, '°C', 'GIA DINH', 'Đo bằng súng bắn nhiệt'),
    ('tMoiTruong', 'Nhiệt độ môi trường xưởng', 35, '°C', 'GIA DINH', ''),
    ('hBeMat', 'Hệ số tỏa nhiệt bề mặt (đối lưu tự nhiên + bức xạ)', 10, 'W/m²·K', 'GIA DINH', 'Inox bóng ~8–12; sơn/bẩn cao hơn'),
    ('aMatDau', 'Diện tích mặt dầu thoáng', 24.65, 'm²', 'TINH', '17 m × 1,45 m'),
    ('hMatDau', 'Hệ số tỏa nhiệt mặt dầu (vào không khí dưới chụp)', 12, 'W/m²·K', 'GIA DINH', ''),
    ('nOngKhoi', 'Số ống khói', 2, 'ống', 'THAT', ''),
    ('dOngKhoi', 'Đường kính ống khói', 0.6, 'm', 'THAT', ''),
    ('vKhoi', 'Vận tốc khí trong ống khói', 3.0, 'm/s', 'GIA DINH', 'Đo bằng máy đo gió dây nóng tại cửa thăm'),
    ('tKhoi', 'Nhiệt độ khí trong ống khói', 100, '°C', 'GIA DINH', ''),
    ('F. NGƯỠNG ĐÁNH GIÁ (tham khảo, Claude đặt – chỉnh theo kinh nghiệm)',),
    ('hsCao', 'Hiệu suất trên mức này → nghi đồng hồ hơi đo thiếu', 0.90, '%', 'GIA DINH', ''),
    ('hsThap', 'Hiệu suất dưới mức này → thất thoát cao, cần soi', 0.70, '%', 'GIA DINH', ''),
    ('moCao', 'Van control hơi mở trên mức này → sát giới hạn', 0.90, '%', 'GIA DINH', ''),
    ('moThap', 'Van control hơi mở dưới mức này → van có thể quá lớn', 0.20, '%', 'GIA DINH', ''),
]
O = {}
r = 3
for d in NHAP:
    if len(d) == 1:
        c = nl.cell(row=r, column=1, value=d[0]); c.font = fNhom; c.fill = nenDenim; nl.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        r += 1; continue
    ma, ten, gt, dv, ng, gc = d
    O[ma] = f'NhapLieu!$C${r}'
    vals = [ma, ten, gt, dv, ng, gc]
    for j, v in enumerate(vals, start=1):
        c = nl.cell(row=r, column=j, value=v); c.border = vien; c.font = fThuong; c.alignment = trai
    c = nl.cell(row=r, column=3); c.font = fNhap; c.fill = nenVang; c.alignment = giua
    c.number_format = '0.0%' if dv == '%' else ('0.0000' if isinstance(gt, float) and gt < 0.1 else ('#,##0.00' if isinstance(gt, float) else '#,##0'))
    nl.cell(row=r, column=1).font = fGhi
    nl.cell(row=r, column=5).alignment = giua
    r += 1
for col, w in zip('ABCDEF', (12, 58, 12, 11, 12, 46)): nl.column_dimensions[col].width = w
nl.freeze_panes = 'A3'

# ===================== 4. TINH TOAN =====================
tt = wb.create_sheet('TinhToan')
tt['A1'] = 'TÍNH TOÁN CHI TIẾT · công thức tự liên kết, không sửa'; tt['A1'].font = fTieuDe; tt['A1'].fill = nenNavy; tt.merge_cells('A1:E1')
for j, t in enumerate(['Mã', 'Đại lượng', 'Giá trị', 'Đơn vị', 'Công thức (diễn giải)'], start=1):
    c = tt.cell(row=2, column=j, value=t); c.font = fNhom; c.fill = nenDenim; c.alignment = giua; c.border = vien
K = {}   # ma -> o TinhToan
def n(ma): return O[ma]
def k(ma): return K[ma]
TINH = [
    ('A. NĂNG SUẤT',),
    ('vatH', 'Số vắt / giờ', lambda: f'={n("soChen")}*{n("hangPhut")}*60', 'vắt/h', 'Số chén × hàng/phút × 60', '#,##0'),
    ('tRa', 'Nhiệt độ mì ra khỏi chảo', lambda: f'={n("tDauRaBon")}-{n("chenhMiRa")}', '°C', 'T dầu ra bồn − chênh (Lucas: 1–2 °C)', '0.0'),
    ('B. CÂN BẰNG VẬT CHẤT 1 VẮT',),
    ('nuocRa', 'Nước còn lại trong vắt ra', lambda: f'={n("mRa")}*{n("amRa")}', 'g', 'KL ra × ẩm ra', '0.00'),
    ('dauVat', 'Dầu trong vắt ra', lambda: f'={n("mRa")}*{n("dauRa")}', 'g', 'KL ra × % dầu', '0.00'),
    ('kho', 'Bột khô không béo (không đổi qua chảo)', lambda: f'={n("mRa")}-{k("nuocRa")}-{k("dauVat")}', 'g', 'KL ra − nước − dầu', '0.00'),
    ('mVao', 'Khối lượng vắt vào chảo', lambda: f'={k("kho")}/(1-{n("amVao")}-{n("dauVao")})', 'g', 'Bột khô (không béo) / (1 − ẩm vào − lipit vào)', '0.00'),
    ('nuocVao', 'Nước trong vắt vào', lambda: f'={k("mVao")}*{n("amVao")}', 'g', 'KL vào × ẩm vào', '0.00'),
    ('dauVaoG', 'Lipit có sẵn trong vắt vào', lambda: f'={k("mVao")}*{n("dauVao")}', 'g', 'KL vào × lipit vào', '0.00'),
    ('dauHut', 'Dầu vắt hút thêm trong chảo', lambda: f'={k("dauVat")}-{k("dauVaoG")}', 'g', 'Dầu ra − lipit vào', '0.00'),
    ('bayHoiVat', 'Nước bay hơi / vắt', lambda: f'={k("nuocVao")}-{k("nuocRa")}', 'g', 'Nước vào − nước ra', '0.00'),
    ('bayHoi', 'Nước bay hơi', lambda: f'={k("bayHoiVat")}*{k("vatH")}/1000', 'kg/h', 'g/vắt × vắt/h / 1000', '#,##0'),
    ('khoH', 'Bột khô đi qua chảo', lambda: f'={k("kho")}*{k("vatH")}/1000', 'kg/h', '', '#,##0'),
    ('nuocRaH', 'Nước còn lại theo sản phẩm', lambda: f'={k("nuocRa")}*{k("vatH")}/1000', 'kg/h', '', '#,##0.0'),
    ('dauTheo', 'Dầu mì mang đi (phải châm bù)', lambda: f'={k("dauHut")}*{k("vatH")}/1000', 'kg/h', 'Chỉ phần dầu hút thêm', '#,##0'),
    ('C. NHIỆT CẦN CHO SẢN PHẨM',),
    ('q1', 'Q1 · nâng nước bay hơi từ T mì vào lên T sôi', lambda: f'={k("bayHoi")}/3600*{n("cpNuoc")}*({n("tSoi")}-{n("tVao")})', 'kW', 'm_bh × cp nước × (T sôi − T vào)', '#,##0.0'),
    ('q2', 'Q2 · hóa hơi', lambda: f'={k("bayHoi")}/3600*{n("hfg100")}', 'kW', 'm_bh × h_fg(100 °C)', '#,##0.0'),
    ('q3', 'Q3 · quá nhiệt hơi đến T rời mặt dầu', lambda: f'={k("bayHoi")}/3600*{n("cpHoi")}*({n("tHoiRoi")}-{n("tSoi")})', 'kW', 'm_bh × cp hơi × (T hơi rời − T sôi)', '#,##0.0'),
    ('q4', 'Q4 · nâng bột khô lên T mì ra', lambda: f'={k("khoH")}/3600*{n("cpKho")}*({k("tRa")}-{n("tVao")})', 'kW', 'm_khô × cp khô × (T ra − T vào)', '#,##0.0'),
    ('q5', 'Q5 · nâng nước còn lại lên T mì ra', lambda: f'={k("nuocRaH")}/3600*{n("cpNuoc")}*({k("tRa")}-{n("tVao")})', 'kW', 'm_nước ra × cp nước × (T ra − T vào)', '#,##0.0'),
    ('q6', 'Q6 · hâm dầu châm bù lên nhiệt độ chảo', lambda: f'={k("dauTheo")}/3600*{n("cpDau")}*({n("tDauChao")}-{n("tDauBoSung")})', 'kW', 'm_dầu theo × cp dầu × (T chảo − T châm)', '#,##0.0'),
    ('qSP', 'Q_sp · TỔNG NHIỆT SẢN PHẨM', lambda: f'=SUM({k("q1")}:{k("q6")})', 'kW', 'Q1 + … + Q6', '#,##0'),
    ('D. HƠI: LÝ THUYẾT vs ĐO',),
    ('pAbs', 'Áp hơi vào bồn (tuyệt đối)', lambda: f'={n("pHoi")}+{n("pKq")}', 'bar abs', 'barg + áp khí quyển', '0.00'),
    ('tSat', 'T bão hòa hơi vào bồn', lambda: noiSuy(k('pAbs'), T_COL), '°C', 'Nội suy BangHoi', '0.0'),
    ('pTongAbs', 'Áp hơi tổng trước van (tuyệt đối)', lambda: f'={n("pHoiTong")}+{n("pKq")}', 'bar abs', '', '0.00'),
    ('hgTong', 'h_g hơi bão hòa trước van', lambda: noiSuy(k('pTongAbs'), HG_COL), 'kJ/kg', 'Nội suy BangHoi', '#,##0.0'),
    ('hgBon', 'h_g hơi bão hòa ở áp bồn', lambda: noiSuy(k('pAbs'), HG_COL), 'kJ/kg', 'Nội suy BangHoi', '#,##0.0'),
    ('hfBon', 'h_f nước ngưng bão hòa ở áp bồn', lambda: noiSuy(k('pAbs'), HF_COL), 'kJ/kg', 'Nội suy BangHoi', '#,##0.0'),
    ('hfg', 'h_fg ở áp bồn (tham khảo)', lambda: f'={k("hgBon")}-{k("hfBon")}', 'kJ/kg', 'h_g − h_f ở áp bồn (cách tính cũ, bỏ qua quá nhiệt)', '#,##0.0'),
    ('tSauVan', 'Nhiệt độ hơi sau van (quá nhiệt do tiết lưu)', lambda: f'={k("tSat")}+MAX(0,{k("hgTong")}-{k("hgBon")})/{n("cpQuaNhiet")}', '°C', 'T bão hòa + (h_g tổng − h_g bồn) / cp hơi quá nhiệt', '0.0'),
    ('qKg', 'Nhiệt mỗi kg hơi nhả cho dầu', lambda: f'={k("hgTong")}-{k("hfBon")}+{n("cpNuoc")}*{n("quaLanh")}', 'kJ/kg', 'h_g(áp tổng) − h_f(áp bồn) + cp × quá lạnh · qua van tiết lưu enthalpy không đổi', '#,##0.0'),
    ('qKgCu', 'Chênh so với cách tính cũ (chỉ h_fg)', lambda: f'={k("qKg")}/{k("hfg")}-1', '%', 'Phần quá nhiệt sau van bị bỏ qua trước đây', '0.0%'),
    ('hoiLT', 'HƠI LÝ THUYẾT TỐI THIỂU (không thất thoát)', lambda: f'={k("qSP")}*3600/{k("qKg")}', 'kg/h', 'Q_sp × 3600 / q mỗi kg hơi', '#,##0'),
    ('qHoi', 'Nhiệt cấp từ hơi đo', lambda: f'={n("mHoi")}*{k("qKg")}/3600', 'kW', 'm_hơi đo × q / 3600', '#,##0'),
    ('hieuSuat', 'Hiệu suất nhiệt', lambda: f'={k("qSP")}/{k("qHoi")}', '%', 'Q_sp / Q_hơi', '0.0%'),
    ('qMat', 'Thất thoát tổng (theo hơi đo)', lambda: f'={k("qHoi")}-{k("qSP")}', 'kW', 'Q_hơi − Q_sp', '#,##0'),
    ('hoiMat', 'Hơi tương đương thất thoát', lambda: f'={n("mHoi")}-{k("hoiLT")}', 'kg/h', 'm_hơi đo − hơi lý thuyết', '#,##0'),
    ('suatHoi', 'Suất tiêu hao: kg hơi / kg nước bay hơi', lambda: f'={n("mHoi")}/{k("bayHoi")}', 'kg/kg', 'Lý thuyết tối thiểu ≈ hơi LT / nước bay hơi', '0.00'),
    ('suatHoiLT', 'Suất tiêu hao lý thuyết', lambda: f'={k("hoiLT")}/{k("bayHoi")}', 'kg/kg', '', '0.00'),
    ('hsMin', 'Hiệu suất ở hơi thấp nhất', lambda: f'={k("qSP")}*3600/{k("qKg")}/{n("mHoiMin")}', '%', 'hơi LT / hơi min', '0.0%'),
    ('hsMax', 'Hiệu suất ở hơi cao nhất', lambda: f'={k("qSP")}*3600/{k("qKg")}/{n("mHoiMax")}', '%', 'hơi LT / hơi max', '0.0%'),
    ('E. THẤT THOÁT ƯỚC LƯỢNG (theo số nhập mục E)',),
    ('tt1', 'Thép hàng chén (chén + thanh + xích) nóng lên rồi nguội', lambda: f'={n("mThepHang")}*{n("hangPhut")}*60/3600*{n("cpThep")}*{n("dtThepHang")}', 'kW', 'kg/hàng × hàng/h × cp × ΔT', '#,##0.0'),
    ('tt2', 'Tấm nắp + xích nắp', lambda: f'={n("mThepNap")}*{n("hangPhut")}*60/3600*{n("cpThep")}*{n("dtThepNap")}', 'kW', 'tấm nắp đi qua = số hàng (cùng bước)', '#,##0.0'),
    ('tt3', 'Tỏa nhiệt bề mặt không bảo ôn', lambda: f'={n("aBeMat")}*{n("hBeMat")}*({n("tBeMat")}-{n("tMoiTruong")})/1000', 'kW', 'A × h × (T bề mặt − T môi trường)', '#,##0.0'),
    ('tt4', 'Mặt dầu thoáng', lambda: f'={n("aMatDau")}*{n("hMatDau")}*({n("tDauChao")}-{n("tMoiTruong")})/1000', 'kW', 'A × h × (T dầu − T môi trường)', '#,##0.0'),
    ('vKhoiTong', 'Lưu lượng thể tích khí qua ống khói', lambda: f'={n("nOngKhoi")}*PI()/4*{n("dOngKhoi")}^2*{n("vKhoi")}', 'm³/s', 'n × π/4 × D² × v', '0.00'),
    ('vHoiNuoc', 'Trong đó hơi nước bay ra', lambda: f'={k("bayHoi")}/3600/(101325*0.018015/(8.314*({n("tKhoi")}+273.15)))', 'm³/s', 'm_bh / ρ hơi (khí lý tưởng ở T khói)', '0.00'),
    ('mKhi', 'Không khí bị hút theo', lambda: f'=MAX(0,{k("vKhoiTong")}-{k("vHoiNuoc")})*101325*0.02897/(8.314*({n("tKhoi")}+273.15))', 'kg/s', '(V tổng − V hơi) × ρ không khí', '0.00'),
    ('tt5', 'Nhiệt không khí hút qua ống khói', lambda: f'={k("mKhi")}*1.006*({n("tKhoi")}-{n("tMoiTruong")})', 'kW', 'm_khí × 1,006 × (T khói − T môi trường)', '#,##0.0'),
    ('qKT', 'Tổn thất nền ĐO được (hơi chạy không tải)', lambda: f'={n("mHoiKT")}*{k("qKg")}/3600', 'kW', 'm_hơi không tải × q / 3600 · so với tổng ước lượng ở dòng dưới', '#,##0'),
    ('ttTong', 'Tổng thất thoát ước lượng', lambda: f'={k("tt1")}+{k("tt2")}+{k("tt3")}+{k("tt4")}+{k("tt5")}', 'kW', '', '#,##0'),
    ('hoiLTtt', 'HƠI LÝ THUYẾT CÓ TÍNH THẤT THOÁT ƯỚC LƯỢNG', lambda: f'=({k("qSP")}+{k("ttTong")})*3600/{k("qKg")}', 'kg/h', '(Q_sp + thất thoát) × 3600 / q', '#,##0'),
    ('chuaGiaiThich', 'Phần chưa giải thích được (đo − lý thuyết có thất thoát)', lambda: f'={n("mHoi")}-{k("hoiLTtt")}', 'kg/h', 'Bẫy hơi xì, bypass, sai số đồng hồ, thất thoát chưa tính…', '#,##0'),
    ('chuaGiaiThichPct', 'Phần chưa giải thích được so với hơi đo', lambda: f'={k("chuaGiaiThich")}/{n("mHoi")}', '%', '', '0.0%'),
    ('ttSoKT', 'Ước lượng / đo không tải', lambda: f'={k("ttTong")}/{k("qKT")}', '%', 'Gần 100 % → các giả định mục E hợp lý', '0%'),
    ('hoiDuBao', 'HƠI DỰ BÁO KHI CÓ HÀNG = lý thuyết sản phẩm + không tải', lambda: f'={k("hoiLT")}+{n("mHoiKT")}', 'kg/h', 'Dùng tổn thất nền ĐO thay cho ước lượng', '#,##0'),
    ('chenhDuBao', 'Hơi đo − hơi dự báo', lambda: f'={n("mHoi")}-{k("hoiDuBao")}', 'kg/h', 'Dương lớn: tổn thất tăng khi có hàng (khí hút theo hơi, bẫy xì…) hoặc số liệu sản phẩm khác', '#,##0'),
    ('chenhDuBaoPct', 'Hơi đo − hơi dự báo (%)', lambda: f'={k("chenhDuBao")}/{n("mHoi")}', '%', '', '0.0%'),
    ('F. PHÍA DẦU · BỒN TRAO ĐỔI NHIỆT',),
    ('dtDau', 'ΔT dầu qua bồn', lambda: f'={n("tDauRaBon")}-{n("tDauVaoBon")}', '°C', 'T ra − T vào', '0.0'),
    ('qDauSuy', 'LƯU LƯỢNG DẦU TUẦN HOÀN SUY RA', lambda: f'=IF({k("dtDau")}>0,{k("qHoi")}/({n("cpDau")}*{k("dtDau")})/{n("rhoDau")}*3600,0)', 'm³/h', 'Q_hơi / (cp × ΔT) / ρ × 3600', '#,##0'),
    ('dtDuKien', 'ΔT dự kiến nếu dùng lưu lượng dầu đo', lambda: f'=IF({n("qDauDo")}>0,{k("qHoi")}/({n("qDauDo")}/3600*{n("rhoDau")}*{n("cpDau")}),0)', '°C', '0 = chưa nhập lưu lượng đo', '0.0'),
    ('d1', 'Chênh nhiệt đầu dầu vào (T bão hòa − T dầu vào)', lambda: f'={k("tSat")}-{n("tDauVaoBon")}', '°C', '', '0.0'),
    ('d2', 'Chênh nhiệt đầu dầu ra (T bão hòa − T dầu ra)', lambda: f'={k("tSat")}-{n("tDauRaBon")}', '°C', '≤ 0 là KHÔNG thể đạt nhiệt độ dầu ra', '0.0'),
    ('lmtd', 'LMTD', lambda: f'=IF(AND({k("d2")}>0,{k("d1")}>{k("d2")}),({k("d1")}-{k("d2")})/LN({k("d1")}/{k("d2")}),0)', '°C', '(Δ1 − Δ2) / ln(Δ1/Δ2) · 0 = không hợp lệ', '0.0'),
    ('uCan', 'Hệ số truyền nhiệt U cần có', lambda: f'=IF({k("lmtd")}>0,{k("qHoi")}*1000/({n("aTDN")}*{k("lmtd")}),0)', 'W/m²·K', 'Q / (A × LMTD)', '#,##0'),
    ('pMin', 'Áp hơi tối thiểu để dầu ra đạt T đặt (chênh 0 °C)', lambda: '', 'barg', 'Xem dòng dưới: T bão hòa phải > T dầu ra', ''),
    ('H. ĐỘ NHẠY: NHIỆT ĐỘ MÌ RA & LƯỢNG DẦU',),
    ('dqTra', 'Nhiệt sản phẩm tăng khi mì ra nóng thêm 1 °C', lambda: f'=({k("khoH")}*{n("cpKho")}+{k("nuocRaH")}*{n("cpNuoc")})/3600', 'kW/°C', '(m_khô × cp khô + m_nước ra × cp nước) / 3600', '0.00'),
    ('dhTra', 'Hơi tăng khi mì ra nóng thêm 1 °C', lambda: f'={k("dqTra")}*3600/{k("qKg")}', 'kg/h/°C', '', '0.0'),
    ('pctTra', 'Tỷ trọng Q4 + Q5 (gia nhiệt bột khô + nước còn lại) trong Q_sp', lambda: f'=({k("q4")}+{k("q5")})/{k("qSP")}', '%', 'Nhỏ → T mì ra ảnh hưởng ít tới lưu lượng hơi', '0.0%'),
    ('ghiDau', 'Lượng dầu KHÔNG làm đổi hơi khi chạy ổn định', lambda: '', '', 'Ổn định: nhiệt vào = nhiệt ra, dầu tồn chỉ là "bình tích nhiệt". Dầu ảnh hưởng ở: khởi động, độ ổn định nhiệt, turnover', ''),
    ('eKhoiDong', 'Nhiệt gia nhiệt toàn bộ dầu từ nguội lên dầu ra bồn', lambda: f'={n("mDauHT")}*{n("cpDau")}*({n("tDauRaBon")}-{n("tDauNguoi")})/3600', 'kWh', 'm_dầu × cp × (T làm việc − T nguội)', '#,##0'),
    ('hoiKhoiDong', 'Hơi tiêu thụ cho khởi động (chưa tính tổn thất)', lambda: f'={k("eKhoiDong")}*3600/{k("qKg")}', 'kg', '', '#,##0'),
    ('tgKhoiDong', 'Thời gian khởi động tối thiểu ở hơi cao nhất', lambda: f'={k("eKhoiDong")}/({n("mHoiMax")}*{k("qKg")}/3600)*60', 'phút', 'Lý thuyết, chưa trừ tỏa nhiệt → thực tế lâu hơn', '0'),
    ('tutNhiet', 'Tốc độ tụt nhiệt dầu nếu mất hơi khi đang chạy hàng', lambda: f'=({k("qSP")}+{k("ttTong")})/({n("mDauHT")}*{n("cpDau")})*60', '°C/phút', '(Q_sp + thất thoát) / (m_dầu × cp)', '0.0'),
    ('turnover', 'Thời gian thay mới hết 1 lượt dầu (turnover)', lambda: f'={n("mDauHT")}/{k("dauTheo")}', 'giờ', 'Dầu ít hơn → turnover nhanh → dầu tươi hơn', '0.0'),
    ('I. VAN CONTROL HƠI (công thức Spirax Sarco cho hơi bão hòa)',),
    ('chiP', 'Tỷ số giảm áp χ = (P1 − P2) / P1', lambda: f'=({k("pTongAbs")}-{k("pAbs")})/{k("pTongAbs")}', '', 'P1 = áp tổng, P2 = áp bồn (tuyệt đối) · χ ≥ 0,42 là dòng tới hạn', '0.000'),
    ('heSoKv', 'Hệ số √(1 − 5,67 × (0,42 − χ)²)', lambda: f'=SQRT(1-5.67*(0.42-MIN({k("chiP")},0.42))^2)', '', 'Bằng 1 khi dòng tới hạn', '0.000'),
    ('kvCan', 'Kv cần ở hơi đo', lambda: f'={n("mHoi")}/(12*{k("pTongAbs")}*{k("heSoKv")})', 'm³/h', 'ṁ = 12 × Kv × P1 × hệ số → Kv = ṁ / (12 × P1 × hệ số)', '0.00'),
    ('kvCanDuBao', 'Kv cần ở hơi dự báo (lý thuyết + không tải)', lambda: f'={k("hoiDuBao")}/(12*{k("pTongAbs")}*{k("heSoKv")})', 'm³/h', '', '0.00'),
    ('moVan', 'Độ mở van control hơi (hơi đo)', lambda: f'=IF({n("kvs")}>0,MAX(0,MIN(1.2,IF({n("dacTinh")}=1,1+LN({k("kvCan")}/{n("kvs")})/LN({n("rDai")}),{k("kvCan")}/{n("kvs")}))),"nhập Kvs")', '%', 'equal %: 1 + ln(Kv/Kvs)/ln R · tuyến tính: Kv/Kvs · > 100 % = van không đủ', '0.0%'),
    ('hoiMax', 'Hơi tối đa khi van mở 100 %', lambda: f'=IF({n("kvs")}>0,12*{n("kvs")}*{k("pTongAbs")}*{k("heSoKv")},"nhập Kvs")', 'kg/h', '12 × Kvs × P1 × hệ số', '#,##0'),
    ('pTongMin', 'Áp tổng tối thiểu để van mở 100 % vẫn đủ hơi đo', lambda: f'=IF({n("kvs")}>0,IF({n("mHoi")}<=VanHoi!$E$3,VanHoi!$A$3,IFERROR(INDEX(VanHoi!$A$3:$A$102,MATCH({n("mHoi")},VanHoi!$E$3:$E$102,1)+1),"> áp bồn + 10 bar")),"nhập Kvs")', 'barg', 'Tra bảng sheet VanHoi', '0.0'),
    ('G. HÌNH HỌC BỒN XOẮN',),
    ('buoc', 'Bước xoắn (khe hơi + khe dầu + 2 tấm)', lambda: f'={n("kheHoi")}+{n("kheDau")}+2*{n("dayTam")}', 'm', '', '0.0000'),
    ('daiTam', 'Chiều dài tấm', lambda: f'={n("aTDN")}/(2*{n("hTam")})', 'm', 'A / (2 × bề rộng tấm) · 2 mặt tấm cùng truyền nhiệt', '0.0'),
    ('rNgoai', 'Bán kính ngoài bó tấm', lambda: f'=SQRT({k("daiTam")}*{k("buoc")}/PI()+{n("rLoi")}^2)', 'm', '√(L × bước / π + r lõi²)', '0.000'),
    ('dBo', 'Đường kính bó tấm', lambda: f'=2*{k("rNgoai")}', 'm', '', '0.000'),
    ('kheVo', 'Khe còn lại tới vỏ mỗi bên', lambda: f'=({n("dBon")}-{k("dBo")})/2', 'm', '(Ø bồn − Ø bó tấm) / 2 · âm = tấm không vừa', '0.000'),
    ('soVong', 'Số vòng xoắn', lambda: f'=({k("rNgoai")}-{n("rLoi")})/{k("buoc")}', 'vòng', '', '0.0'),
    ('vDau', 'Vận tốc dầu trong kênh xoắn (lưu lượng suy ra)', lambda: f'=IF({n("qDauDo")}>0,{n("qDauDo")},{k("qDauSuy")})/3600/({n("hTam")}*{n("kheDau")})', 'm/s', 'Q / (bề rộng tấm × khe dầu) · dùng lưu lượng đo nếu có', '0.00'),
    ('re', 'Số Reynolds kênh dầu', lambda: f'={n("rhoDau")}*{k("vDau")}*2*{n("kheDau")}/{n("muDau")}', '', 'ρ v Dh / μ, Dh ≈ 2 × khe', '#,##0'),
    ('dpDau', 'Trở lực kênh dầu (ước lượng Blasius)', lambda: f'=IF({k("re")}>0,0.316*{k("re")}^-0.25*{k("daiTam")}/(2*{n("kheDau")})*{n("rhoDau")}*{k("vDau")}^2/2/100000,0)', 'bar', 'f = 0,316 Re^-0,25 · ΔP = f L/Dh ρv²/2', '0.00'),
]
r = 3
for d in TINH:
    if len(d) == 1:
        c = tt.cell(row=r, column=1, value=d[0]); c.font = fNhom; c.fill = nenDenim; tt.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        r += 1; continue
    K[d[0]] = f'TinhToan!$C${r}'
    r += 1
r = 3
CHINH = {'qSP', 'hoiLT', 'hoiDuBao', 'hieuSuat', 'hoiLTtt', 'chuaGiaiThich', 'qDauSuy', 'uCan', 'd2'}
for d in TINH:
    if len(d) == 1: r += 1; continue
    ma, ten, f, dv, ct, fmt = d
    if ma == 'ghiDau':
        ten, dv = 'Ghi chú: ' + ten, ''
    if ma == 'pMin':   # bo dong trong
        ten, dv, ct = 'Ghi chú', '', 'Hơi 7 barg → 170,5 °C; 8 barg → 175,4 °C: dầu ra 171 °C cần áp ≥ ~7,1 barg'
    vals = [ma, ten, f() if ma not in ('pMin', 'ghiDau') else '', dv, ct]
    for j, v in enumerate(vals, start=1):
        c = tt.cell(row=r, column=j, value=v); c.border = vien; c.font = fThuong; c.alignment = trai
    tt.cell(row=r, column=1).font = fGhi
    c = tt.cell(row=r, column=3); c.number_format = fmt or 'General'; c.alignment = giua
    if ma in CHINH:
        for j in range(2, 4): tt.cell(row=r, column=j).fill = nenCam
        tt.cell(row=r, column=2).font = fDam; c.font = fDam
    r += 1
for col, w in zip('ABCDE', (14, 52, 14, 10, 58)): tt.column_dimensions[col].width = w
tt.freeze_panes = 'A3'

# ===================== 5. TOM TAT =====================
ts = wb.create_sheet('TomTat', 1)
ts['A1'] = 'TÓM TẮT · LƯU LƯỢNG HƠI THỰC TẾ vs LÝ THUYẾT'; ts['A1'].font = fTieuDe; ts['A1'].fill = nenNavy; ts.merge_cells('A1:D1')
for j, t in enumerate(['Chỉ tiêu', 'Giá trị', 'Đơn vị', 'Ý nghĩa'], start=1):
    c = ts.cell(row=2, column=j, value=t); c.font = fNhom; c.fill = nenDenim; c.alignment = giua; c.border = vien
TOM = [
    ('Năng suất', 'vatH', 'vắt/h', '#,##0', ''),
    ('Nước phải bay hơi', 'bayHoi', 'kg/h', '#,##0', 'Lượng nước chảo phải đuổi ra khỏi mì'),
    ('Nhiệt sản phẩm cần (Q_sp)', 'qSP', 'kW', '#,##0', 'Nhiệt tối thiểu, chưa tính thất thoát'),
    ('Hơi đo', ('mHoi',), 'kg/h', '#,##0', 'Số nhập'),
    ('Hơi lý thuyết tối thiểu', 'hoiLT', 'kg/h', '#,##0', 'Nếu chảo không mất chút nhiệt nào'),
    ('Hiệu suất nhiệt (ở hơi đo)', 'hieuSuat', '%', '0.0%', 'Q_sp / Q_hơi'),
    ('Hiệu suất ở hơi min – max', 'hsMin', '%', '0.0%', 'Ứng với lưu lượng hơi thấp nhất'),
    ('', 'hsMax', '%', '0.0%', 'Ứng với lưu lượng hơi cao nhất'),
    ('Suất tiêu hao hơi đo / lý thuyết', 'suatHoi', 'kg hơi/kg nước', '0.00', ''),
    ('', 'suatHoiLT', 'kg hơi/kg nước', '0.00', 'Lý thuyết'),
    ('Tổn thất nền đo (hơi không tải)', 'qKT', 'kW', '#,##0', 'Từ hơi chạy không tải 350–400 kg/h'),
    ('HƠI DỰ BÁO = lý thuyết + không tải', 'hoiDuBao', 'kg/h', '#,##0', 'So với hơi đo ở 2 dòng dưới'),
    ('Hơi đo − dự báo', 'chenhDuBao', 'kg/h', '#,##0', ''),
    ('', 'chenhDuBaoPct', '%', '0.0%', ''),
    ('Thất thoát ước lượng (mục E)', 'ttTong', 'kW', '#,##0', 'Theo số nhập mục E – đang là giả định; so với tổn thất nền đo'),
    ('Hơi lý thuyết có tính thất thoát', 'hoiLTtt', 'kg/h', '#,##0', ''),
    ('Phần chưa giải thích được', 'chuaGiaiThich', 'kg/h', '#,##0', 'Dương: nghi bẫy xì / bypass / đồng hồ; âm: thất thoát nhập đang cao quá'),
    ('', 'chuaGiaiThichPct', '%', '0.0%', ''),
    ('Nhiệt mỗi kg hơi nhả cho dầu', 'qKg', 'kJ/kg', '#,##0.0', 'h_g(áp tổng) − h_f(áp bồn): có tính quá nhiệt sau van'),
    ('Hơi sau van control', 'tSauVan', '°C', '0.0', 'Quá nhiệt nhẹ do tiết lưu từ áp tổng'),
    ('Kv cần của van control hơi', 'kvCan', 'm³/h', '0.00', 'Ở lưu lượng hơi đo'),
    ('Độ mở van control hơi', 'moVan', '%', '0.0%', 'Cần nhập Kvs ở NhapLieu'),
    ('Áp tổng tối thiểu để đủ hơi', 'pTongMin', 'barg', '0.0', 'Áp lò hơi tụt dưới mức này → van mở hết vẫn thiếu hơi'),
    ('Nhiệt độ mì ra (tự tính)', 'tRa', '°C', '0.0', 'T dầu ra bồn − chênh 1–2 °C'),
    ('Hơi tăng khi mì ra nóng thêm 1 °C', 'dhTra', 'kg/h/°C', '0.0', 'Ảnh hưởng nhỏ'),
    ('Khởi động: nhiệt / hơi / thời gian tối thiểu', 'eKhoiDong', 'kWh', '#,##0', 'Lượng dầu chỉ ảnh hưởng ở đây + độ ổn định, không đổi hơi khi chạy ổn định'),
    ('', 'hoiKhoiDong', 'kg hơi', '#,##0', ''),
    ('', 'tgKhoiDong', 'phút', '0', 'Lý thuyết, thực tế lâu hơn'),
    ('Tụt nhiệt nếu mất hơi khi chạy hàng', 'tutNhiet', '°C/phút', '0.0', 'Dầu nhiều → tụt chậm hơn (ổn định hơn)'),
    ('Turnover dầu', 'turnover', 'giờ', '0.0', ''),
    ('Lưu lượng dầu tuần hoàn suy ra', 'qDauSuy', 'm³/h', '#,##0', 'Từ nhiệt hơi + ΔT dầu qua bồn'),
    ('Chênh nhiệt đầu ra bồn', 'd2', '°C', '0.0', 'T bão hòa − T dầu ra; nhỏ = bồn làm việc sát giới hạn'),
    ('Hệ số truyền nhiệt U cần có', 'uCan', 'W/m²·K', '#,##0', ''),
    ('Vận tốc dầu trong kênh xoắn', 'vDau', 'm/s', '0.00', ''),
    ('Trở lực kênh dầu', 'dpDau', 'bar', '0.00', ''),
    ('Khe tới vỏ bồn mỗi bên', 'kheVo', 'm', '0.000', 'Âm = kích thước tấm không vừa vỏ → xem lại số nhập'),
]
r = 3
for ten, ma, dv, fmt, yn in TOM:
    ref = n(ma[0]) if isinstance(ma, tuple) else k(ma)
    vals = [ten, f'={ref}', dv, yn]
    for j, v in enumerate(vals, start=1):
        c = ts.cell(row=r, column=j, value=v); c.border = vien; c.font = fThuong; c.alignment = trai
    c = ts.cell(row=r, column=2); c.font = fLink; c.number_format = fmt; c.alignment = giua
    if ma in ('hoiLT', 'hieuSuat', 'qDauSuy', 'hoiDuBao'): ts.cell(row=r, column=1).font = fDam; c.fill = nenCam
    r += 1
r += 1
ts.cell(row=r, column=1, value='ĐÁNH GIÁ TỰ ĐỘNG').font = fNhom; ts.cell(row=r, column=1).fill = nenDenim; ts.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
r += 1
hs, cao, thap = k('hieuSuat'), n('hsCao'), n('hsThap')
danhGia = [
    f'=IF({hs}>1,"Hơi đo NHỎ HƠN lý thuyết → sai số liệu (đồng hồ hơi, ẩm, năng suất) – kiểm tra lại",IF({hs}>{cao},"Hiệu suất rất cao → nghi đồng hồ hơi đo thiếu",IF({hs}<{thap},"Hiệu suất thấp → thất thoát lớn: soi bẫy hơi, van bypass, bảo ôn, lưu lượng khói","Hiệu suất trong khoảng tham khảo → lưu lượng hơi hợp lý so với lý thuyết")))',
    f'=IF({k("chenhDuBaoPct")}>0.1,"Hơi đo cao hơn dự báo (lý thuyết + không tải) trên 10 % → tổn thất tăng khi có hàng hoặc bẫy hơi / bypass xì",IF({k("chenhDuBaoPct")}<-0.1,"Hơi đo THẤP hơn dự báo trên 10 % → kiểm tra số liệu sản phẩm / đồng hồ hơi","Hơi đo khớp dự báo (lý thuyết + không tải) trong ±10 %"))',
    f'=IF({k("d2")}<=0,"KHÔNG đạt nhiệt độ dầu ra: T bão hòa hơi ≤ T dầu ra → phải tăng áp hơi vào bồn",IF({k("d2")}<3,"Bồn chạy SÁT giới hạn (chênh đầu ra < 3 °C): bám cặn là tụt nhiệt dầu ngay","Chênh nhiệt đầu ra đủ"))',
    f'=IF({n("kvs")}<=0,"Chưa nhập Kvs van control hơi → chưa đánh giá được độ mở van",IF({k("moVan")}>1,"Van control hơi KHÔNG ĐỦ: mở 100 % vẫn thiếu hơi → tăng áp tổng hoặc van lớn hơn",IF({k("moVan")}>{n("moCao")},"Van control hơi mở rất lớn → sát giới hạn, áp lò hơi tụt là thiếu nhiệt",IF({k("moVan")}<{n("moThap")},"Van control hơi mở rất nhỏ → van có thể quá lớn, điều khiển dễ dao động","Độ mở van control hơi trong vùng tốt"))))',
    f'=IF({k("kheVo")}<0,"Kích thước tấm không vừa vỏ bồn → kiểm tra bề rộng tấm / độ dày / r lõi","Hình học bồn xoắn khớp với diện tích 168 m²")',
]
for f in danhGia:
    c = ts.cell(row=r, column=1, value=f); c.font = Font(name=F, bold=True, color='C55A11'); c.alignment = trai
    ts.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4); ts.row_dimensions[r].height = 30; r += 1
r += 1
ts.cell(row=r, column=1, value='Ngưỡng hiệu suất ở NhapLieu mục F do Claude đặt để tham khảo, chưa phải tiêu chuẩn – chỉnh theo kinh nghiệm nhà máy.').font = fGhi
for col, w in zip('ABCD', (38, 14, 16, 62)): ts.column_dimensions[col].width = w

# ===================== 6. VAN HOI: hoi toi da theo ap tong (van mo 100 %) =====================
vh = wb.create_sheet('VanHoi')
vh['A1'] = 'HƠI TỐI ĐA QUA VAN CONTROL MỞ 100 % THEO ÁP TỔNG (để tìm áp tổng tối thiểu)'; vh['A1'].font = fTieuDe; vh['A1'].fill = nenNavy; vh.merge_cells('A1:F1')
for j, t in enumerate(['Áp tổng (barg)', 'P1 (bar abs)', 'χ', 'Hệ số', 'Hơi tối đa (kg/h)', 'Đủ hơi đo?'], start=1):
    c = vh.cell(row=2, column=j, value=t); c.font = fNhom; c.fill = nenDenim; c.alignment = giua; c.border = vien
for i in range(100):
    r = 3 + i
    vals = [f'={n("pHoi")}+0.1*{i + 1}', f'=A{r}+{n("pKq")}', f'=(B{r}-{k("pAbs")})/B{r}', f'=SQRT(1-5.67*(0.42-MIN(C{r},0.42))^2)',
            f'=IF({n("kvs")}>0,12*{n("kvs")}*B{r}*D{r},0)', f'=IF(E{r}>={n("mHoi")},"đủ","thiếu")']
    for j, v in enumerate(vals, start=1):
        c = vh.cell(row=r, column=j, value=v); c.font = fThuong; c.border = vien; c.alignment = giua
        c.number_format = ['0.0', '0.00', '0.000', '0.000', '#,##0', 'General'][j - 1]
vh['H3'] = 'Công thức Spirax Sarco cho hơi bão hòa: ṁ = 12 × Kv × P1 × √(1 − 5,67 × (0,42 − χ)²), χ = (P1 − P2)/P1, P tính bằng bar abs; khi χ ≥ 0,42 (tới hạn) ṁ = 12 × Kv × P1.'
vh['H4'] = 'Nguồn: Spirax Sarco – Control valve sizing for steam systems (https://www.spiraxsarco.com/learn-about-steam/control-hardware-electric-pneumatic-actuation/control-valve-sizing-for-steam-systems).'
vh['H5'] = 'Bỏ qua tổn thất áp trên đường ống từ van tới bồn (P2 lấy bằng áp bồn).'
for a in ('H3', 'H4', 'H5'): vh[a].font = fGhi
for col, w in zip('ABCDEF', (14, 12, 10, 10, 16, 12)): vh.column_dimensions[col].width = w

wb.calculation.fullCalcOnLoad = True
wb.save('Tinh_luu_luong_hoi_chao_chien.xlsx')
print('ok', len(K), 'o tinh')
