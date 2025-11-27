from flask import Flask, render_template, request, send_file, jsonify
import pandas as pd
import openpyxl
import io
import os
import traceback
import json # Thêm thư viện json
from openpyxl.utils.dataframe import dataframe_to_rows
from copy import copy
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta
import re # Thêm thư viện để xử lý chuỗi

app = Flask(__name__)
DATA_FILE = 'data_bithu.json' 
# === CẬP NHẬT: XỬ LÝ LỖI ĐỌC FILE CONFIG TỐT HƠN ===
try:
    with open('config.json', 'r', encoding='utf-8') as f:
        APP_CONFIG = json.load(f)
    print("Đã tải file cấu hình config.json thành công.")
except FileNotFoundError:
    APP_CONFIG = {}
    print("LỖI: Không tìm thấy file config.json! Một số chức năng có thể không hoạt động.")
except json.JSONDecodeError:
    APP_CONFIG = {}
    print("LỖI: File config.json có nội dung không hợp lệ hoặc bị trống! Vui lòng kiểm tra lại.")
# === KẾT THÚC CẬP NHẬT ===

# === PHẦN MỚI: Route cho các trang danh sách ===
@app.route('/bao-cao')
def bao_cao_hub():
    return render_template('bao_cao_hub.html')

@app.route('/tien-ich')
def tien_ich_hub():
    return render_template('tien_ich_hub.html')
# === KẾT THÚC PHẦN MỚI ===


# --- CÁC ROUTE HIỂN THỊ GIAO DIỆN ---
@app.route('/')
def index():
    return render_template('index.html')

@app.route('/lai-tondong')
def bao_cao_lai_tondong():
    return render_template('baocao_lai_tondong.html')
@app.route('/dienluc')
def baocao_dienluc():
    return render_template('baocao_dienluc.html')

@app.route('/tonquy-atm')
def baocao_tonquy_atm():
    return render_template('baocao_tonquy_atm.html')

# === PHẦN MỚI: Route cho Báo cáo Phát hành thẻ ===
@app.route('/phathanh-the')
def bao_cao_phathanh_the():
    return render_template('baocao_phathanh_the.html')
# (Các route cho báo cáo khác có thể thêm ở đây)

# --- LOGIC XỬ LÝ CHO BÁO CÁO LÃI TỒN ĐỌNG ---
@app.route('/process-lai-tondong-v2', methods=['POST'])
def process_lai_tondong_report_v2():
    try:
        LTD_CONFIG = APP_CONFIG.get('lai_ton_dong_report', {})
        current_file = request.files.get('current_file')
        comparison_file = request.files.get('comparison_file')

        if not all([current_file, comparison_file]):
            return "Vui lòng tải lên đủ 2 file.", 400

        def process_raw_file(file):
            df = pd.read_excel(file)
            
            # Sử dụng giá trị từ file config
            allowed_acctcd = LTD_CONFIG.get('allowed_acctcd', [])
            if 'acctcd' in df.columns:
                df['acctcd'] = pd.to_numeric(df['acctcd'], errors='coerce')
                df = df[df['acctcd'].isin(allowed_acctcd)]
            
            if 'acrbamt' in df.columns:
                df['acrbamt'] = df['acrbamt'].abs()
            return df

        df_current = process_raw_file(current_file)
        df_comparison = process_raw_file(comparison_file)
        
        cols_to_keep = ['custseq', 'custnm', 'refno', 'acrbamt', 'bceqa']
        
        df_current_sel = df_current[cols_to_keep].rename(columns={'custseq':'Mã khách hàng', 'custnm':'Tên khách hàng', 'refno': 'LDS', 'acrbamt': 'Dư nợ gốc kỳ này', 'bceqa': 'Lãi kỳ này'})
        df_comparison_sel = df_comparison[cols_to_keep].rename(columns={'refno': 'LDS', 'acrbamt': 'Dư nợ gốc kỳ SS', 'bceqa': 'Lãi kỳ SS'})

        merged_df = pd.merge(df_current_sel, df_comparison_sel[['LDS', 'Dư nợ gốc kỳ SS', 'Lãi kỳ SS']], on='LDS', how='left')
        merged_df.fillna(0, inplace=True)

        merged_df['Lãi Tăng'] = (merged_df['Lãi kỳ này'] - merged_df['Lãi kỳ SS']).clip(lower=0)
        merged_df['Lãi Giảm'] = (merged_df['Lãi kỳ SS'] - merged_df['Lãi kỳ này']).clip(lower=0)

        final_df = merged_df[(merged_df['Dư nợ gốc kỳ này'] != 0) | (merged_df['Lãi kỳ này'] != 0) | (merged_df['Dư nợ gốc kỳ SS'] != 0) | (merged_df['Lãi kỳ SS'] != 0)].copy()

        output_cols = ['Mã khách hàng', 'Tên khách hàng', 'LDS', 'Dư nợ gốc kỳ này', 'Lãi kỳ này', 'Dư nợ gốc kỳ SS', 'Lãi kỳ SS', 'Lãi Tăng', 'Lãi Giảm']
        final_df = final_df[output_cols]

        # Sử dụng giá trị từ file config
        template_filename = LTD_CONFIG.get('template_file', 'mau_lai_tondong.xlsx')
        try:
            workbook = openpyxl.load_workbook(template_filename)
            sheet = workbook.active
        except FileNotFoundError:
            return f"Không tìm thấy file mẫu '{template_filename}'.", 500

        # Sử dụng giá trị từ file config
        template_row_index = LTD_CONFIG.get('template_row_index', 9)
        start_row = LTD_CONFIG.get('start_row', 10)

        merged_ranges = list(sheet.merged_cells.ranges)
        for merged_cell_range in merged_ranges:
            if merged_cell_range.min_row >= start_row:
                sheet.unmerge_cells(str(merged_cell_range))
        
        if sheet.max_row >= start_row:
            for row in sheet.iter_rows(min_row=start_row, max_row=sheet.max_row + 10):
                for cell in row:
                    cell.value = None

        template_cells = sheet[template_row_index]
        rows_to_write = dataframe_to_rows(final_df, index=False, header=False)

        for r_idx, row_data in enumerate(rows_to_write, start_row):
            for c_idx, value in enumerate(row_data, 1):
                new_cell = sheet.cell(row=r_idx, column=c_idx)
                if c_idx <= len(template_cells):
                    template_cell = template_cells[c_idx - 1]
                    if template_cell.has_style:
                        new_cell.font = copy(template_cell.font)
                        new_cell.border = copy(template_cell.border)
                        new_cell.fill = copy(template_cell.fill)
                        new_cell.number_format = template_cell.number_format
                        new_cell.protection = copy(template_cell.protection)
                        new_cell.alignment = copy(template_cell.alignment)
                new_cell.value = value

        total_row_index = start_row + len(final_df)
        sheet.cell(row=total_row_index, column=1, value='TỔNG CỘNG')
        numeric_cols_to_sum = ['Dư nợ gốc kỳ này', 'Lãi kỳ này', 'Dư nợ gốc kỳ SS', 'Lãi kỳ SS', 'Lãi Tăng', 'Lãi Giảm']
        col_index_map = {name: i+1 for i, name in enumerate(output_cols)}
        
        for col_name in numeric_cols_to_sum:
            col_sum = final_df[col_name].sum()
            if col_name in col_index_map:
                total_cell = sheet.cell(row=total_row_index, column=col_index_map[col_name])
                template_cell = template_cells[col_index_map[col_name] - 1]
                if template_cell.has_style:
                    total_cell.font = copy(template_cell.font)
                    total_cell.border = copy(template_cell.border)
                    total_cell.fill = copy(template_cell.fill)
                    total_cell.number_format = template_cell.number_format
                    total_cell.protection = copy(template_cell.protection)
                    total_cell.alignment = copy(template_cell.alignment)
                total_cell.value = col_sum

        output = io.BytesIO()
        workbook.save(output)
        output.seek(0)

        return send_file(
            output,
            download_name='BaoCao_SoSanh_LaiTonDong_KetQua.xlsx',
            as_attachment=True,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    except Exception as e:
        traceback.print_exc()
        return f"Đã xảy ra lỗi: {e}", 500

@app.route('/process-phathanh-the', methods=['POST'])
def process_phathanh_the_report():
    try:
        data_file = request.files.get('data_file')
        start_date_str = request.form.get('start_date')
        end_date_str = request.form.get('end_date')

        if not all([data_file, start_date_str, end_date_str]):
            return "Vui lòng cung cấp đủ file và khoảng thời gian.", 400

        df = pd.read_excel(data_file)
        
        if 'acctseq' in df.columns:
            df['acctseq'] = df['acctseq'].astype(str)

        df['dlvrydt_datetime'] = pd.to_datetime(df['dlvrydt'], format='%d/%m/%Y', errors='coerce').dt.normalize()
        
        start_date = pd.to_datetime(start_date_str)
        end_date = pd.to_datetime(end_date_str)

        mask = (df['dlvrydt_datetime'] >= start_date) & (df['dlvrydt_datetime'] <= end_date)
        filtered_df = df.loc[mask].copy()

        if filtered_df.empty:
            return "Không có dữ liệu phát hành thẻ trong khoảng thời gian đã chọn.", 404

        # === SỬA LỖI: Sử dụng biến APP_CONFIG thay vì config ===
        pht_config = APP_CONFIG.get('phat_hanh_the_report', {})
        pgd_user_map = pht_config.get('pgd_user_map', {})
        
        user_to_pgd_map = {user: pgd for pgd, users in pgd_user_map.items() for user in users}

        filtered_df['PGD'] = filtered_df['dlvryusrid'].map(user_to_pgd_map)
        
        final_df = filtered_df.dropna(subset=['PGD'])
        
        if final_df.empty:
            return "Không có dữ liệu nào khớp với các user trong file cấu hình.", 404

        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            for pgd_name in pgd_user_map.keys():
                pgd_df = final_df[final_df['PGD'] == pgd_name]
                
                if not pgd_df.empty:
                    pgd_df_to_output = pgd_df.copy()
                    pgd_df_to_output['dlvrydt_str'] = pgd_df_to_output['dlvrydt_datetime'].dt.strftime('%d/%m/%Y')
                    
                    output_cols = ['custnm', 'acctseq', 'cdtpcdnm', 'dlvryusrid', 'dlvrydt_str']
                    pgd_df_final = pgd_df_to_output[output_cols].rename(columns={
                        'custnm': 'Họ tên',
                        'acctseq': 'Số tài khoản',
                        'cdtpcdnm': 'Loại thẻ',
                        'dlvryusrid': 'User phát hành',
                        'dlvrydt_str': 'Ngày phát hành'
                    })
                    
                    pgd_df_final.to_excel(writer, sheet_name=pgd_name, index=False, startrow=3)

                    worksheet = writer.sheets[pgd_name]

                    title = f"DANH SÁCH THẺ PHÁT HÀNH CỦA {pgd_name.upper()}"
                    date_range_str = f"Từ ngày {pd.to_datetime(start_date_str).strftime('%d/%m/%Y')} đến ngày {pd.to_datetime(end_date_str).strftime('%d/%m/%Y')}"
                    
                    worksheet['A1'] = title
                    worksheet.merge_cells('A1:E1')
                    worksheet['A1'].font = Font(bold=True, size=14)
                    worksheet['A1'].alignment = Alignment(horizontal='center')
                    
                    worksheet['A2'] = date_range_str
                    worksheet.merge_cells('A2:E2')
                    worksheet['A2'].font = Font(italic=True, size=11)
                    worksheet['A2'].alignment = Alignment(horizontal='center')

                    thin_border = Border(left=Side(style='thin'), 
                                         right=Side(style='thin'), 
                                         top=Side(style='thin'), 
                                         bottom=Side(style='thin'))
                    
                    highlight_fill = PatternFill(start_color="FFFFE0",
                                               end_color="FFFFE0",
                                               fill_type="solid")

                    start_data_row = 5
                    end_data_row = start_data_row + len(pgd_df_final) - 1
                    
                    for row_idx in range(start_data_row, end_data_row + 1):
                        loai_the_cell = worksheet[f'C{row_idx}']
                        apply_highlight = False
                        if loai_the_cell.value != "(97040509)- The PLUS SUCCESS":
                            apply_highlight = True
                        
                        for col_idx in range(1, len(pgd_df_final.columns) + 1):
                            cell = worksheet.cell(row=row_idx, column=col_idx)
                            cell.border = thin_border
                            if apply_highlight:
                                cell.fill = highlight_fill

                    for cell in worksheet[4]:
                        cell.border = thin_border

                    for col_idx in range(1, len(pgd_df_final.columns) + 1):
                        column_letter = get_column_letter(col_idx)
                        max_length = 0
                        for cell in worksheet[column_letter]:
                            if cell.row < 4: continue
                            try:
                                if cell.value:
                                    cell_length = len(str(cell.value))
                                    if cell_length > max_length:
                                        max_length = cell_length
                            except: pass
                        adjusted_width = min((max_length + 2), 60) 
                        worksheet.column_dimensions[column_letter].width = adjusted_width

        if not writer.sheets:
             return "Không có dữ liệu nào khớp với các user trong file cấu hình.", 404

        output.seek(0)
        return send_file(
            output,
            download_name=f'BaoCao_PhatHanhThe_{start_date_str}_den_{end_date_str}.xlsx',
            as_attachment=True,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    except Exception as e:
        traceback.print_exc()
        return f"Đã xảy ra lỗi: {e}", 500

@app.template_filter('reverse_date')
def reverse_date_format(date_str):
    try:
        parts = date_str.split('-')
        return f"{parts[2]}/{parts[1]}/{parts[0]}"
    except:
        return date_str

@app.route('/gdv')
def bao_cao_gdv():
    try:
        # Sử dụng biến APP_CONFIG đã được đổi tên
        pht_config = APP_CONFIG.get('phat_hanh_the_report', {})
        pgd_user_map = pht_config.get('pgd_user_map', {})
        all_users = sorted([user for users in pgd_user_map.values() for user in users])
    except Exception:
        all_users = []
    return render_template('baocao_gdv.html', all_users=all_users)

@app.route('/nhan-bithu')
def nhan_bithu_form():
    try:
        pht_config = APP_CONFIG.get('phat_hanh_the_report', {})
        pgd_user_map = pht_config.get('pgd_user_map', {})
        all_users = sorted([user for users in pgd_user_map.values() for user in users])
    except Exception:
        all_users = []
    return render_template('nhan_bithu.html', all_users=all_users)

# Route để lưu dữ liệu (API endpoint)
@app.route('/save-bithu', methods=['POST'])
def save_bithu():
    try:
        data = request.get_json()
        
        # Đọc dữ liệu cũ (nếu có)
        records = []
        if os.path.exists(DATA_FILE):
            with open(DATA_FILE, 'r', encoding='utf-8') as f:
                records = json.load(f)
        
        # Thêm record mới
        records.append({
            'ma_bithu': data['ma_bithu'],
            'ngay_nhan': data['ngay_nhan'],
            'nguoi_nhan': data['nguoi_nhan']
        })
        
        # Ghi đè lại toàn bộ file
        with open(DATA_FILE, 'w', encoding='utf-8') as f:
            json.dump(records, f, ensure_ascii=False, indent=4)
            
        return jsonify({'status': 'success', 'message': 'Đã lưu thành công!'}), 200
    except Exception as e:
        return jsonify({'status': 'error', 'message': str(e)}), 500

# Route để hiển thị báo cáo
@app.route('/baocao-bithu')
def baocao_bithu():
    # 1. Đọc toàn bộ dữ liệu từ file JSON
    records = []
    if os.path.exists(DATA_FILE) and os.path.getsize(DATA_FILE) > 0:
        with open(DATA_FILE, 'r', encoding='utf-8') as f:
            records = json.load(f)
    
    # 2. Lấy các tham số tìm kiếm từ URL
    ma_bithu_search = request.args.get('ma_bithu', '').strip()
    start_date_str = request.args.get('start_date')
    end_date_str = request.args.get('end_date')
    
    final_records = []

    # 3. Ưu tiên tìm kiếm theo mã bì thư nếu có
    if ma_bithu_search:
        final_records = [
            r for r in records
            if ma_bithu_search.lower() in r['ma_bithu'].lower()
        ]
        start_date_str, end_date_str = '', '' # Xóa giá trị ngày để form không bị lẫn
    
    # Nếu không tìm theo mã, thì mới tìm theo ngày
    elif start_date_str and end_date_str:
        start_date = datetime.strptime(start_date_str, '%Y-%m-%d')
        end_date = datetime.strptime(end_date_str, '%Y-%m-%d')
        final_records = [
            r for r in records 
            if start_date <= datetime.strptime(r['ngay_nhan'], '%Y-%m-%d') <= end_date
        ]
    # Nếu không có tìm kiếm nào, mặc định không hiển thị gì
    else:
        final_records = []

    # 4. Sắp xếp kết quả và gửi về giao diện
    final_records.sort(key=lambda x: datetime.strptime(x['ngay_nhan'], '%Y-%m-%d'), reverse=True)
    
    return render_template(
        'baocao_bithu.html', 
        records=final_records,
        start_date=start_date_str,
        end_date=end_date_str,
        ma_bithu_search=ma_bithu_search
    )

@app.route('/process-luong', methods=['POST'])
def process_luong_file():
    try:
        salary_file = request.files.get('salary_file')
        payer_account = request.form.get('payer_account')

        if not salary_file or not payer_account:
            return "Vui lòng cung cấp đủ thông tin.", 400

        luong_config = APP_CONFIG.get('chuyen_doi_luong', {})
        don_vi_map = luong_config.get('don_vi_chi_tra', {})
        payer_name = don_vi_map.get(payer_account, "KHONG TIM THAY")

        if payer_name == "KHONG TIM THAY":
            return f"Số tài khoản {payer_account} không được tìm thấy trong file config.json.", 400

        # === CẢI TIẾN: ĐỌC VÀ TÌM DỮ LIỆU MỘT CÁCH THÔNG MINH HƠN ===
        
        # 1. Đọc toàn bộ file vào DataFrame mà không giả định về header
        df_full = pd.read_excel(salary_file, header=None)
        
        # 2. Tìm dòng đầu tiên có STT = 1 (ở cột đầu tiên)
        start_row_index = -1
        for index, row in df_full.iterrows():
            # Chuyển đổi giá trị ở cột đầu tiên sang số, bỏ qua lỗi nếu nó là text
            stt_value = pd.to_numeric(row.iloc[0], errors='coerce')
            if stt_value == 1:
                start_row_index = index
                break
        
        if start_row_index == -1:
            return "Lỗi: Không tìm thấy dòng bắt đầu của bảng dữ liệu (dòng có STT = 1). Vui lòng kiểm tra lại file.", 400
            
        # 3. Cắt DataFrame để chỉ lấy phần bảng dữ liệu thực sự
        df_data = df_full.iloc[start_row_index:].copy()
        
        # Đặt lại tên cột để dễ truy cập bằng chỉ số 0, 1, 2...
        df_data.columns = range(df_data.shape[1])
        df_data.dropna(how='all', inplace=True)

        # 4. Kiểm tra lại số lượng cột sau khi đã tìm đúng bảng
        if df_data.shape[1] < 5:
            return "Lỗi: Bảng dữ liệu tìm thấy không có đủ 5 cột (A, B, C, D, E). Vui lòng kiểm tra lại file.", 500
        # === KẾT THÚC CẢI TIẾN ===
        
        # 5. Tạo DataFrame mới theo định dạng file CSV lô
        output_df = pd.DataFrame()
        output_df['Payer_Account'] = payer_account
        output_df['Payee_Account'] = df_data[2] # Cột C - Số tài khoản
        output_df['Amount'] = df_data[4]        # Cột E - Số tiền
        output_df['Description'] = f"Chuyển lương {payer_name}"
        
        # 6. Chuyển đổi DataFrame thành chuỗi CSV không có tiêu đề
        csv_output = output_df.to_csv(index=False, header=False, encoding='utf-8-sig')
        
        mem_file = io.BytesIO()
        mem_file.write(csv_output.encode('utf-8-sig'))
        mem_file.seek(0)

        original_filename = salary_file.filename
        csv_filename = os.path.splitext(original_filename)[0] + '_for_batch.csv'

        return send_file(
            mem_file,
            as_attachment=True,
            download_name=csv_filename,
            mimetype='text/csv'
        )

    except Exception as e:
        traceback.print_exc()
        return f"Đã xảy ra lỗi: {e}", 500

if __name__ == "__main__":
    app.run(host='0.0.0.0', port=5001, debug=True) 