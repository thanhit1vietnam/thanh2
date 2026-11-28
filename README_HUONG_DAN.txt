HƯỚNG DẪN XUẤT FILE .EXE HOÀN CHỈNH (BTP TOOL PRO)
==================================================

CÁCH 1: Đóng gói trực tiếp trên máy tính Windows (Khuyên dùng - 1 click)
1. Giải nén toàn bộ file ZIP này vào một thư mục (ví dụ: D:\BTP_Tool_Pro).
2. Cài đặt Python 3.10 trở lên (tại https://www.python.org/downloads/) và nhớ tích chọn "Add Python to PATH".
3. Nháy đúp chuột vào file "build_exe.bat".
4. Chờ 1-2 phút, cửa sổ thư mục "dist" sẽ tự mở ra chứa file "BTP_Tool_Pro.exe" chạy độc lập.

CÁCH 2: Xuất file .EXE tự động trên mây (Không cần cài Python trên máy)
1. Tải toàn bộ thư mục này lên một kho chứa (Repository) trên GitHub.
2. Vào tab "Actions" -> chọn "Build Windows EXE" -> bấm "Run workflow".
3. Sau 2 phút, tải file "BTP_Tool_Pro.exe" ngay trong mục Artifacts.
