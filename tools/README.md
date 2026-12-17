# Công cụ cho slide Yên Tử (cần PowerPoint, chạy trên Windows PowerShell)

- `render.ps1 -Deck <file.pptx> -Out <thư mục>`: xuất mỗi slide thành ảnh PNG 1280x720 để kiểm tra bằng mắt.
- `embed.ps1 -Deck <file.pptx>`: nhúng font Montserrat vào file (lưu đè file gốc), để máy không có font vẫn hiển thị đúng.
- `pdf.ps1 -Deck <file.pptx> -Out <file.pdf>`: xuất PDF.

Ví dụ:

    powershell -NoProfile -ExecutionPolicy Bypass -File tools\render.ps1 -Deck "C:\duong\dan\Slide_YenTu_Nhom10.pptx" -Out "C:\duong\dan\anh"

Lưu ý: slide có chỉnh sửa tay, hãy sửa trực tiếp file .pptx, không dựng lại từ script.
Dùng đường dẫn đầy đủ khi truyền `-Deck` và `-Out`.
