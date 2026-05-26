# Phân nhóm sinh viên theo thế mạnh môn học

Link You tube : https://youtu.be/SWimWJ8dauo?si=uW4bQ8ZmCbDrVkaw

## Giới thiệu đề tài
Đề tài này xây dựng một chương trình Python để phân loại sinh viên theo thế mạnh học tập dựa trên điểm trung bình của các nhóm môn học. Chương trình đọc dữ liệu điểm từ Google Sheets hoặc file Excel, xử lý dữ liệu, tính điểm trung bình theo từng nhóm môn và xuất kết quả ra các file Excel riêng.

## Mục tiêu
- Phân loại sinh viên theo năng lực ở từng nhóm môn.
- Tự động tính điểm trung bình cho:
  - Nhóm môn chuyên ngành
  - Nhóm môn tự nhiên
  - Trung bình tất cả các môn, không tính môn thể chất
- Tách sinh viên thành 4 nhóm:
  - Học được các môn chuyên ngành
  - Học được các môn tự nhiên
  - Học đều các môn
  - Học yếu

## Quy tắc phân loại
Chương trình áp dụng ngưỡng cố định:
- TB môn chuyên ngành >= 3.2: vào nhóm Học được các môn chuyên ngành
- TB môn tự nhiên >= 3.2: vào nhóm Học được các môn tự nhiên
- TB tất cả môn >= 2.5: vào nhóm Học đều các môn
- TB tất cả môn < 2.5: vào nhóm Học yếu

Môn thể chất được loại trừ khi tính trung bình tất cả các môn.

## Chức năng chính
- Chuẩn hoá tên môn học để so khớp dữ liệu chính xác hơn.
- Chuyển dữ liệu điểm từ dạng chuỗi sang số.
- Tính điểm trung bình theo từng nhóm môn.
- Phân loại sinh viên theo ngưỡng đã định.
- Xuất kết quả ra các file Excel theo từng nhóm.

## File chính
- [phan_cum.py](phan_cum.py): file xử lý và phân loại chính.
- [README.md](README.md): file giới thiệu đề tài.

## Kết quả đầu ra
Sau khi chạy chương trình, hệ thống sẽ tạo các file Excel:
- `Cum_1_Hoc_duoc_cac_mon_chuyen_nganh.xlsx`
- `Cum_2_Hoc_duoc_cac_mon_tu_nhien.xlsx`
- `Cum_3_Hoc_deu_cac_mon.xlsx`
- `Cum_4_Hoc_yeu.xlsx`

## Cách chạy
1. Đảm bảo đã có môi trường Python và các thư viện cần thiết.
2. Mở file `phan_cum.py` và kiểm tra nguồn dữ liệu đầu vào.
3. Chạy chương trình:

```bash
python phan_cum.py
```

## Công nghệ sử dụng
- Python
- pandas
- openpyxl

## Ghi chú
Nếu file Excel đầu ra đang mở, chương trình sẽ tự tạo tên file mới có thêm thời gian để tránh lỗi ghi file.
