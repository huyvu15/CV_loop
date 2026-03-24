import csv
import os
import re

def clean_filename(filename):
    # Loại bỏ các ký tự không hợp lệ cho tên file trên Windows
    return re.sub(r'[\\/*?:"<>|\n\r]', "_", filename).strip()

def main():
    input_csv = r"d:\hocmai\hmo_cv\data_cv.csv"
    output_csv = r"d:\hocmai\hmo_cv\data_cv_new.csv"
    cv_folder = r"d:\hocmai\hmo_cv\CV_Files"
    
    if not os.path.exists(cv_folder):
        os.makedirs(cv_folder)

    # Đọc file CSV
    with open(input_csv, 'r', encoding='utf-8') as f_in, \
         open(output_csv, 'w', encoding='utf-8-sig', newline='') as f_out:
        
        reader = csv.reader(f_in)
        writer = csv.writer(f_out)
        
        try:
            headers = next(reader)
        except StopIteration:
            print("File CSV trống.")
            return

        # Lấy index của cột Tên và Ngày sinh
        try:
            name_idx = headers.index("Họ và tên (Theo Chứng minh thư/ Hộ chiếu)")
        except ValueError:
            name_idx = 2  # Mặc định theo dữ liệu mẫu nếu không tìm thấy
            
        try:
            dob_idx = headers.index("Ngày sinh")
        except ValueError:
            dob_idx = 3
            
        # Thêm cột 'link' vào header nếu chưa có
        headers.append("link")
        writer.writerow(headers)
        
        for row in reader:
            if not row:
                continue
            
            name = row[name_idx] if name_idx < len(row) else "Unknown"
            dob = row[dob_idx] if dob_idx < len(row) else "Unknown"
            
            if not name.strip():
                name = "Unknown"
            if not dob.strip():
                dob = "Unknown"
                
            safe_name = clean_filename(name)
            safe_dob = clean_filename(dob)
            
            # Ghép Tên và Ngày sinh thành tên file CV
            filename = f"{safe_name}_{safe_dob}.txt"
            filepath = os.path.join(cv_folder, filename)
            
            # Ghi dữ liệu ra file CV (Dạng txt cơ bản, chứa toàn bộ trường thông tin của ứng viên)
            with open(filepath, 'w', encoding='utf-8') as cv_file:
                cv_file.write(f"HỒ SƠ CV\n")
                cv_file.write("="*30 + "\n")
                for i, col_name in enumerate(headers[:-1]):
                    val = row[i] if i < len(row) else ""
                    cv_file.write(f"{col_name}: {val}\n")
            
            # Thêm đường dẫn file vào cuối mỗi row và ghi vào file csv mới
            row.append(filepath)
            writer.writerow(row)
            
    print(f"Đã hoàn thành!")
    print(f"Các file CV được lưu tại thư mục: {cv_folder}")
    print(f"File dữ liệu mới kèm cột 'link' được lưu tại: {output_csv}")

if __name__ == "__main__":
    main()
