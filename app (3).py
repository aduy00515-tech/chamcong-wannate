import streamlit as st
import pandas as pd
from datetime import date, datetime, time, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io
import calendar

st.set_page_config(page_title="Chấm công Wannate", page_icon="🕐", layout="wide")

# ================== CẤU HÌNH ==================
DEFAULT_EMPLOYEES = ["Hưng", "Đạt", "Ánh", "Thái", "Minh Anh"]
DEFAULT_OT_RATE = 50000  # VNĐ/giờ

def get_expected_start(vao: time) -> time:
    """Xác định giờ chuẩn dựa trên giờ vào"""
    if vao <= time(17, 0):
        return time(16, 0)  # Ca mở sớm
    return time(18, 0)      # Ca thường

def calc_hours(vao: time | None, ra: time | None) -> float:
    if vao is None or ra is None:
        return 0.0
    # Convert to datetime for subtraction (handle overnight)
    d1 = datetime.combine(date.today(), vao)
    d2 = datetime.combine(date.today(), ra)
    if ra < vao:  # qua đêm
        d2 += timedelta(days=1)
    delta = d2 - d1
    return round(delta.total_seconds() / 3600, 2)

def calc_ot(vao: time | None, ra: time | None) -> float:
    if vao is None or ra is None:
        return 0.0
    if vao <= time(17, 0):  # Ca mở sớm → OT từ 00:00
        threshold = time(0, 0)
    else:                    # Ca thường → OT từ 02:00
        threshold = time(2, 0)
    
    # Ra time as fraction of day after midnight if needed
    ra_dt = datetime.combine(date.today(), ra)
    if ra < vao:  # đã qua đêm
        pass  # ra is already next day conceptually
    else:
        # if same day and before threshold, no OT
        if ra <= threshold and threshold != time(0, 0):
            return 0.0
    
    # Calculate hours after threshold
    thresh_dt = datetime.combine(date.today(), threshold)
    if ra < threshold and threshold == time(0, 0):
        # ra after midnight, threshold 00:00 → OT = ra hours
        return round(ra.hour + ra.minute/60 + ra.second/3600, 2)
    if ra <= threshold:
        return 0.0
    # both after midnight or same day
    if threshold == time(0, 0):
        return round(ra.hour + ra.minute/60 + ra.second/3600, 2)
    else:
        delta = (ra.hour * 60 + ra.minute) - (threshold.hour * 60 + threshold.minute)
        return round(max(0, delta) / 60, 2)

def calc_late_minutes(vao: time | None) -> int:
    if vao is None:
        return 0
    expected = get_expected_start(vao)
    vao_min = vao.hour * 60 + vao.minute
    exp_min = expected.hour * 60 + expected.minute
    return max(0, vao_min - exp_min)

def make_note(vao: time | None, ra: time | None, ot: float, is_off: bool) -> str:
    if is_off:
        return "Nghỉ"
    if vao is None or ra is None:
        return ""
    late = calc_late_minutes(vao)
    parts = []
    if late > 0:
        parts.append(f"Đi muộn {late} phút")
    if ot > 0:
        parts.append(f"OT {ot:.2f} giờ")
    return " | ".join(parts)

def parse_time(s):
    if s is None or str(s).strip() == "" or str(s).upper() == "N":
        return None
    s = str(s).strip()
    for fmt in ("%H:%M", "%H:%M:%S", "%H%M"):
        try:
            return datetime.strptime(s, fmt).time()
        except:
            continue
    return None

# ================== SIDEBAR ==================
st.sidebar.title("⚙️ Cấu hình")
year = st.sidebar.number_input("Năm", min_value=2024, max_value=2030, value=2026)
month = st.sidebar.number_input("Tháng", min_value=1, max_value=12, value=8)
ot_rate = st.sidebar.number_input("Đơn giá OT (VNĐ/giờ)", min_value=0, value=DEFAULT_OT_RATE, step=1000)

st.sidebar.markdown("---")
st.sidebar.subheader("Danh sách nhân viên")
emp_text = st.sidebar.text_area("Mỗi dòng 1 tên", value="\n".join(DEFAULT_EMPLOYEES), height=150)
employees = [e.strip() for e in emp_text.split("\n") if e.strip()]

# ================== MAIN ==================
st.title(f"🕐 Chấm công Wannate – Tháng {month:02d}/{year}")
st.caption("Ca thường 18:00→02:00 (OT từ 02:00) | Ca mở sớm 16:00→00:00 (OT từ 00:00) | Ghi chú & OT tự động")

# Tạo lịch ngày trong tháng
num_days = calendar.monthrange(year, month)[1]
weekdays_vn = ["T2", "T3", "T4", "T5", "T6", "T7", "CN"]

# Session state để lưu dữ liệu
if "data" not in st.session_state:
    st.session_state.data = {}

# Tabs
tab1, tab2, tab3 = st.tabs(["📝 Nhập chấm công", "📊 Tổng hợp", "📥 Xuất Excel"])

with tab1:
    st.subheader("Nhập giờ vào / giờ ra")
    
    selected_emp = st.selectbox("Chọn nhân viên", employees)
    
    # Tạo bảng nhập liệu
    rows = []
    for day in range(1, num_days + 1):
        d = date(year, month, day)
        thu = weekdays_vn[d.weekday()]
        key = f"{selected_emp}_{d.isoformat()}"
        
        # Lấy giá trị đã lưu
        saved = st.session_state.data.get(key, {"vao": "", "ra": "", "off": False})
        
        col1, col2, col3, col4, col5, col6 = st.columns([1.2, 0.8, 1.5, 1.5, 1.2, 2.5])
        with col1:
            st.write(f"**{day:02d}/{month:02d}**")
        with col2:
            st.write(thu)
        with col3:
            off = st.checkbox("Nghỉ", value=saved.get("off", False), key=f"off_{key}")
        with col4:
            vao_str = st.text_input("Vào", value=saved.get("vao", ""), key=f"vao_{key}", placeholder="18:00", disabled=off)
        with col5:
            ra_str = st.text_input("Ra", value=saved.get("ra", ""), key=f"ra_{key}", placeholder="02:00", disabled=off)
        with col6:
            if off:
                note = "Nghỉ"
                gio = 0.0
                ot = 0.0
            else:
                vao = parse_time(vao_str)
                ra = parse_time(ra_str)
                gio = calc_hours(vao, ra)
                ot = calc_ot(vao, ra)
                note = make_note(vao, ra, ot, False)
            st.write(f"{gio:.2f}h | OT {ot:.2f} | {note}")
        
        # Lưu
        st.session_state.data[key] = {
            "vao": "" if off else vao_str,
            "ra": "" if off else ra_str,
            "off": off,
            "gio": gio if not off else 0.0,
            "ot": ot if not off else 0.0,
            "note": note,
            "date": d,
            "thu": thu,
            "emp": selected_emp
        }

with tab2:
    st.subheader("Tổng hợp theo nhân viên")
    
    summary = []
    for emp in employees:
        total_days = 0
        total_hours = 0.0
        total_ot = 0.0
        for day in range(1, num_days + 1):
            d = date(year, month, day)
            key = f"{emp}_{d.isoformat()}"
            rec = st.session_state.data.get(key)
            if rec and not rec.get("off") and rec.get("gio", 0) > 0:
                total_days += 1
                total_hours += rec.get("gio", 0)
                total_ot += rec.get("ot", 0)
        luong_ot = total_ot * ot_rate
        summary.append({
            "Họ và tên": emp,
            "Số ngày công": total_days,
            "Tổng giờ làm": round(total_hours, 2),
            "Tổng OT (giờ)": round(total_ot, 2),
            "Lương OT (VNĐ)": int(luong_ot)
        })
    
    df_sum = pd.DataFrame(summary)
    st.dataframe(df_sum, use_container_width=True)
    
    total_luong = df_sum["Lương OT (VNĐ)"].sum()
    st.metric("Tổng lương OT cả team", f"{total_luong:,.0f} VNĐ")
    st.caption(f"Đơn giá OT hiện tại: {ot_rate:,.0f} VNĐ/giờ (đổi ở sidebar)")

with tab3:
    st.subheader("Xuất file Excel giống mẫu Wannate")
    
    if st.button("🚀 Tạo file Excel", type="primary"):
        wb = Workbook()
        ws = wb.active
        ws.title = "Chấm công chi tiết"
        
        # Styles
        title_font = Font(name='Arial', size=14, bold=True, color='FFFFFF')
        header_font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
        normal_font = Font(name='Arial', size=10)
        small_font = Font(name='Arial', size=8)
        blue_fill = PatternFill('solid', fgColor='1F4E79')
        yellow_fill = PatternFill('solid', fgColor='FFF2CC')
        green_fill = PatternFill('solid', fgColor='C6EFCE')
        red_fill = PatternFill('solid', fgColor='FFC7CE')
        orange_fill = PatternFill('solid', fgColor='FCE4D6')
        light_green = PatternFill('solid', fgColor='E2EFDA')
        center = Alignment(horizontal='center', vertical='center', wrap_text=True)
        thin = Border(left=Side(style='thin'), right=Side(style='thin'),
                      top=Side(style='thin'), bottom=Side(style='thin'))
        
        # Title
        ws.merge_cells('A1:J1')
        ws['A1'] = f"BẢNG CHẤM CÔNG CHI TIẾT THÁNG {month:02d}/{year} - CÔNG TY WANNATE"
        ws['A1'].font = title_font
        ws['A1'].fill = blue_fill
        ws['A1'].alignment = center
        
        ws.merge_cells('A2:J2')
        ws['A2'] = "Ca thường: 18:00→02:00 (OT từ 02:00) | Ca mở sớm: 16:00→00:00 (OT từ 00:00) | Đi muộn tối đa 15 phút | OT & Ghi chú tự động"
        ws['A2'].font = Font(name='Arial', size=9, italic=True)
        ws['A2'].fill = yellow_fill
        
        headers = ["STT", "Họ và tên", "Ngày", "Thứ", "Giờ vào", "Giờ ra", "Số giờ làm", "OT (giờ)", "Trạng thái", "Ghi chú"]
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=h)
            cell.font = header_font
            cell.fill = blue_fill
            cell.alignment = center
            cell.border = thin
        
        widths = [5, 14, 12, 6, 12, 12, 11, 10, 12, 28]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        
        row = 4
        stt = 1
        for emp in employees:
            for day in range(1, num_days + 1):
                d = date(year, month, day)
                key = f"{emp}_{d.isoformat()}"
                rec = st.session_state.data.get(key, {})
                thu = weekdays_vn[d.weekday()]
                
                is_off = rec.get("off", False) or (not rec.get("vao") and not rec.get("ra"))
                vao = "N" if is_off else rec.get("vao", "")
                ra = "N" if is_off else rec.get("ra", "")
                gio = rec.get("gio", 0)
                ot = rec.get("ot", 0)
                note = rec.get("note", "Nghỉ" if is_off else "")
                status = "Nghỉ" if is_off else ("Đi làm" if gio > 0 else "")
                
                ws.cell(row=row, column=1, value=stt).border = thin
                ws.cell(row=row, column=2, value=emp).border = thin
                ws.cell(row=row, column=3, value=d.strftime("%d/%m/%Y")).border = thin
                ws.cell(row=row, column=4, value=thu).border = thin
                ws.cell(row=row, column=5, value=vao).border = thin
                ws.cell(row=row, column=6, value=ra).border = thin
                ws.cell(row=row, column=7, value=gio).border = thin
                ws.cell(row=row, column=7).number_format = '0.00'
                ws.cell(row=row, column=8, value=ot).border = thin
                ws.cell(row=row, column=8).number_format = '0.00'
                ws.cell(row=row, column=9, value=status).border = thin
                ws.cell(row=row, column=10, value=note).border = thin
                
                for c in range(1, 11):
                    ws.cell(row=row, column=c).font = normal_font
                    ws.cell(row=row, column=c).alignment = center
                
                if is_off:
                    for c in range(1, 11):
                        ws.cell(row=row, column=c).fill = red_fill
                elif ot > 0:
                    ws.cell(row=row, column=8).fill = orange_fill
                
                row += 1
                stt += 1
        
        # Summary bên phải
        ws['L1'] = "TỔNG HỢP + LƯƠNG OT"
        ws['L1'].font = title_font
        ws['L1'].fill = blue_fill
        ws.merge_cells('L1:P1')
        
        ws['L2'] = "Đơn giá OT (VNĐ/giờ):"
        ws['M2'] = ot_rate
        ws['M2'].font = Font(name='Arial', bold=True, color='C00000')
        ws['M2'].fill = yellow_fill
        ws['M2'].number_format = '#,##0'
        
        sum_headers = ["Họ và tên", "Số ngày công", "Tổng giờ làm", "Tổng OT", "Lương OT"]
        for col, h in enumerate(sum_headers, 12):
            cell = ws.cell(row=3, column=col, value=h)
            cell.font = header_font
            cell.fill = blue_fill
            cell.alignment = center
            cell.border = thin
        
        for i, emp in enumerate(employees):
            r = 4 + i
            total_days = total_hours = total_ot = 0
            for day in range(1, num_days + 1):
                d = date(year, month, day)
                key = f"{emp}_{d.isoformat()}"
                rec = st.session_state.data.get(key, {})
                if rec.get("gio", 0) > 0:
                    total_days += 1
                    total_hours += rec.get("gio", 0)
                    total_ot += rec.get("ot", 0)
            
            ws.cell(row=r, column=12, value=emp).border = thin
            ws.cell(row=r, column=13, value=total_days).border = thin
            ws.cell(row=r, column=14, value=round(total_hours, 2)).border = thin
            ws.cell(row=r, column=15, value=round(total_ot, 2)).border = thin
            ws.cell(row=r, column=16, value=int(total_ot * ot_rate)).border = thin
            ws.cell(row=r, column=16).number_format = '#,##0'
            for c in range(12, 17):
                ws.cell(row=r, column=c).fill = light_green
                ws.cell(row=r, column=c).alignment = center
        
        # Total
        tr = 4 + len(employees)
        ws.cell(row=tr, column=12, value="TỔNG CỘNG").font = Font(bold=True)
        ws.cell(row=tr, column=12).fill = yellow_fill
        ws.cell(row=tr, column=13, value=f"=SUM(M4:M{tr-1})").fill = yellow_fill
        ws.cell(row=tr, column=14, value=f"=SUM(N4:N{tr-1})").fill = yellow_fill
        ws.cell(row=tr, column=15, value=f"=SUM(O4:O{tr-1})").fill = yellow_fill
        ws.cell(row=tr, column=16, value=f"=SUM(P4:P{tr-1})").fill = yellow_fill
        for c in range(12, 17):
            ws.cell(row=tr, column=c).border = thin
            ws.cell(row=tr, column=c).alignment = center
        
        # Save to buffer
        buffer = io.BytesIO()
        wb.save(buffer)
        buffer.seek(0)
        
        st.download_button(
            label="📥 Tải file Excel",
            data=buffer,
            file_name=f"Cham_cong_thang_{month:02d}_{year}_Wannate.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        st.success("File Excel đã sẵn sàng! Bấm nút Tải về.")

st.sidebar.markdown("---")
st.sidebar.info("App chấm công Wannate\nLogic giống file Excel gốc.")
