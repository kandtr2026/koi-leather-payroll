"""Xuất Excel bảng lương CÓ CÔNG THỨC (A Khoa 06/12/2026: "chỗ nào chèn công thức được thì chèn,
đừng để số thuần đọc không hiểu").

Sheet "Chi Tiết Theo Ngày": mỗi dòng 1 ngày — Phút làm (số đo từ máy chấm công), các cột tiền là công thức.
Sheet "Bảng Tổng Hợp": mỗi NV 1 dòng — số phút / công / OT lấy bằng SUMIFS từ sheet chi tiết, tiền là công thức.
Mở bằng Excel / Google Sheets là tự tính; bấm vào ô sẽ thấy công thức.
"""
import io
import calendar
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

THU = ['T2', 'T3', 'T4', 'T5', 'T6', 'T7', 'CN']
HEAD_FILL = PatternFill('solid', fgColor='5B3A29')
HEAD_FONT = Font(bold=True, color='FFFFFF')
SUN_FILL = PatternFill('solid', fgColor='FCE4D6')
OFF_FILL = PatternFill('solid', fgColor='E2EFDA')
THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '#,##0'
DEC = '#,##0.00'


def _head(ws, cols, row=1):
    for i, c in enumerate(cols, 1):
        x = ws.cell(row, i, c)
        x.font, x.fill, x.border = HEAD_FONT, HEAD_FILL, BORDER
        x.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[row].height = 34


def _rate_formula(stype_cell, base_cell, std_cell):
    # Đơn giá 1 phút: Tháng = CB / công chuẩn / 480 ; Ngày = CB / 480 ; Giờ = CB / 60
    return (f'=IF({stype_cell}="Tháng",{base_cell}/{std_cell}/480,'
            f'IF({stype_cell}="Ngày",{base_cell}/480,IF({stype_cell}="Giờ",{base_cell}/60,0)))')


def _detail_rows(det, name=None, full_month=False):
    d = det.copy()
    d['Name'] = d['Name'].astype(str).str.strip()
    if name is not None:
        d = d[d['Name'] == name]
    d['Date'] = pd.to_datetime(d['Date']).dt.normalize()
    d = d.sort_values(['Name', 'Date'])
    if full_month and name is not None and not d.empty:
        p = d['Date'].dt.to_period('M').mode().iloc[0]
        days = pd.date_range(p.start_time, p.start_time.replace(day=calendar.monthrange(p.year, p.month)[1]))
        d = pd.merge(pd.DataFrame({'Date': days}), d, on='Date', how='left')
        d['Name'] = name
    return d


def _write_detail(ws, d, rate_ref_for):
    """rate_ref_for(name) -> địa chỉ ô đơn giá/phút của NV ở sheet tổng hợp."""
    cols = ['Tên', 'Ngày', 'Thứ', 'Giờ vào', 'Giờ ra', 'Ghi chú', 'Phút làm\n(trong 9h–18h, trừ trưa)',
            'Đơn giá/phút', 'Lương ngày\n= Phút × Đơn giá', 'Chủ nhật?', 'Thưởng CN\n= Lương ngày nếu CN',
            'Giờ OT\n(sau 18:30)', 'Tiền OT\n= Giờ × 60 × Đơn giá × 1,2', 'Công']
    _head(ws, cols)
    r = 2
    for _, x in d.iterrows():
        dt = x['Date']
        is_sun = dt.weekday() == 6
        note = x.get('Note') if isinstance(x.get('Note'), str) and x.get('Note') else ''
        cin = x.get('Check-in'); cout = x.get('Check-out')
        cin = '' if pd.isna(cin) else str(cin)
        cout = '' if pd.isna(cout) else str(cout)
        if not note and not cin and not cout:
            note = 'Nghỉ'
        mins = 0 if pd.isna(x.get('Paid_Min')) else float(x.get('Paid_Min'))
        ot = 0 if pd.isna(x.get('OT_Hours')) else round(float(x.get('OT_Hours')), 4)
        vals = [x['Name'], dt.strftime('%d/%m/%Y'), THU[dt.weekday()], cin, cout, note, mins,
                f'={rate_ref_for(x["Name"])}', f'=G{r}*H{r}', 'X' if is_sun else '',
                f'=IF(J{r}="X",I{r},0)', ot, f'=L{r}*60*H{r}*1.2', f'=IF(G{r}>0,1,0)']
        for i, v in enumerate(vals, 1):
            c = ws.cell(r, i, v)
            c.border = BORDER
            if i in (8,):
                c.number_format = DEC
            elif i in (9, 11, 13):
                c.number_format = MONEY
            if is_sun:
                c.fill = SUN_FILL
            elif note == 'Nghỉ có lương':
                c.fill = OFF_FILL
        r += 1
    for i, w in enumerate([14, 11, 5, 8, 8, 14, 13, 10, 13, 8, 13, 9, 15, 6], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'C2'
    return r - 1  # dòng cuối


def _write_summary(ws, results, detail_sheet, last_detail_row, std_days, title=None, seller_of=lambda n: '', pct_of=lambda n: 0):
    start = 1
    if title:
        ws.cell(1, 1, title).font = Font(bold=True, size=13)
        ws.cell(2, 1, 'Cách tính: Lương = Phút làm × Đơn giá/phút (480 phút = 1 công). '
                      'Đơn giá/phút = Lương CB ÷ Ngày công chuẩn ÷ 480. OT sau 18:30 × 1,2. '
                      'Chủ nhật (thợ) được thưởng thêm = lương ngày CN. Hoa hồng = Doanh thu bán hàng (AppSheet) × %. Bấm vào ô để xem công thức.').font = Font(italic=True, color='666666')
        start = 4
    cols = ['Tên', 'Chức vụ', 'Loại lương', 'Lương CB', 'Ngày công chuẩn', 'Đơn giá/phút\n= CB ÷ Công chuẩn ÷ 480',
            'Ngày công\n(ngày có đi làm)', 'Phút làm', 'Quy ra công\n= Phút ÷ 480', 'Lương theo phút\n= Phút × Đơn giá',
            'Phút làm CN', 'Thưởng CN\n= Phút CN × Đơn giá', 'Giờ OT', 'Tiền OT\n= Giờ × 60 × Đơn giá × 1,2',
            'Doanh thu bán hàng\n(AppSheet V_DT_Seller)', '% hoa hồng', 'Hoa hồng\n= Doanh thu × %',
            'TỔNG THỰC LÃNH\n= Lương + Thưởng CN + OT + Hoa hồng']
    _head(ws, cols, start)
    ds = f"'{detail_sheet}'"
    rng = lambda col: f"{ds}!${col}$2:${col}${max(2, last_detail_row)}"
    r = start + 1
    first = r
    for _, x in results.iterrows():
        role = x.get('Chức vụ', '')
        vals = [
            x['Tên'], role, x.get('Loại lương', ''), x.get('Lương Cơ Bản', 0), std_days,
            _rate_formula(f'C{r}', f'D{r}', f'E{r}'),
            f'=SUMIFS({rng("N")},{rng("A")},A{r})',
            f'=SUMIFS({rng("G")},{rng("A")},A{r})',
            f'=H{r}/480',
            (f'=D{r}' if x.get('Loại lương') == 'Cứng' else f'=H{r}*F{r}'),
            f'=SUMIFS({rng("G")},{rng("A")},A{r},{rng("J")},"X")' if role in ('Thợ thủ công', 'Thợ thủ công tập sự') else 0,
            f'=K{r}*F{r}',
            f'=SUMIFS({rng("L")},{rng("A")},A{r})',
            f'=M{r}*60*F{r}*1.2',
            (f"=SUMIFS('Doanh thu seller'!$D:$D,'Doanh thu seller'!$C:$C,\"{seller_of(x['Tên'])}\")"
             if seller_of(x['Tên']) else 0),
            (pct_of(x['Tên']) or 0) / 100,
            f'=O{r}*P{r}',
            f'=J{r}+L{r}+N{r}+Q{r}',
        ]
        for i, v in enumerate(vals, 1):
            c = ws.cell(r, i, v)
            c.border = BORDER
            if i in (4, 10, 12, 14, 15, 17, 18):
                c.number_format = MONEY
            elif i == 16:
                c.number_format = '0%'
            elif i in (6, 9, 13):
                c.number_format = DEC
            elif i in (8, 11):
                c.number_format = '#,##0'
        ws.cell(r, 18).font = Font(bold=True)
        r += 1
    ws.cell(r, 1, 'TỔNG CỘNG').font = Font(bold=True)
    for col in (10, 12, 14, 15, 17, 18):
        L = get_column_letter(col)
        c = ws.cell(r, col, f'=SUM({L}{first}:{L}{r-1})')
        c.number_format = MONEY; c.font = Font(bold=True); c.border = BORDER
    for i, w in enumerate([14, 14, 9, 12, 9, 14, 10, 9, 10, 14, 9, 13, 8, 15, 15, 8, 13, 18], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = ws.cell(start + 1, 2)
    return {n: f"'{ws.title}'!$F${first + i}" for i, n in enumerate(results['Tên'])}


def _write_sales(wb, orders):
    ws = wb.create_sheet('Doanh thu seller')
    _head(ws, ['STT đơn', 'Ngày bắt đầu', 'Tên seller', 'Doanh thu', 'Tên sản phẩm'])
    for i, o in enumerate(orders or [], 2):
        for j, v in enumerate(o, 1):
            c = ws.cell(i, j, v); c.border = BORDER
            if j == 4: c.number_format = MONEY
    for i, w in enumerate([8, 12, 12, 14, 40], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'


def _staff_maps(staff):
    if staff is None or 'Seller' not in staff.columns:
        return (lambda n: ''), (lambda n: 0)
    st_ = staff.copy(); st_['Name'] = st_['Name'].astype(str).str.strip()
    sel = {r['Name']: ('' if pd.isna(r['Seller']) else str(r['Seller']).strip()) for _, r in st_.iterrows()}
    pct = {r['Name']: (0 if pd.isna(r.get('Commission %')) else float(r.get('Commission %'))) for _, r in st_.iterrows()}
    return (lambda n: sel.get(str(n).strip(), '')), (lambda n: pct.get(str(n).strip(), 0))


def build_total_workbook(results, details, std_days, title=None, staff=None, orders=None):
    """File tổng: 'Bảng Tổng Hợp' + 'Chi Tiết Theo Ngày' (công thức liên kết)."""
    wb = Workbook()
    ws_sum = wb.active; ws_sum.title = 'Bảng Tổng Hợp'
    ws_det = wb.create_sheet('Chi Tiết Theo Ngày')
    d = _detail_rows(details)
    d = d[d['Name'].isin(set(results['Tên']))]
    # ô đơn giá nằm ở sheet tổng hợp — biết trước vị trí dòng
    start = 5 if title else 2
    rate_ref = {n: f"'Bảng Tổng Hợp'!$F${start + i}" for i, n in enumerate(results['Tên'])}
    last = _write_detail(ws_det, d, lambda n: rate_ref.get(n, 0))
    so, po = _staff_maps(staff)
    _write_summary(ws_sum, results, 'Chi Tiết Theo Ngày', last, std_days, title, so, po)
    _write_sales(wb, orders)
    out = io.BytesIO(); wb.save(out)
    return out.getvalue()


def build_individual_workbook(name, results, details, std_days, staff=None, orders=None):
    """File từng NV: 'Tổng hợp lương' + 'Bảng chấm công chi tiết' (đủ ngày trong tháng)."""
    res = results[results['Tên'].astype(str).str.strip() == str(name).strip()]
    if res.empty:
        return None
    wb = Workbook()
    ws_sum = wb.active; ws_sum.title = 'Tổng hợp lương'
    ws_det = wb.create_sheet('Bảng chấm công chi tiết')
    d = _detail_rows(details, name=str(name).strip(), full_month=True)
    last = _write_detail(ws_det, d, lambda n: "'Tổng hợp lương'!$F$2")
    so, po = _staff_maps(staff)
    _write_summary(ws_sum, res.reset_index(drop=True), 'Bảng chấm công chi tiết', last, std_days, None, so, po)
    sel = so(name)
    _write_sales(wb, [o for o in (orders or []) if sel and o[2] == sel])
    out = io.BytesIO(); wb.save(out)
    return out.getvalue()
