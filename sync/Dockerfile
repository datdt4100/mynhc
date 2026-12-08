# Dockerfile riêng cho Cron Job "sync-nghiphep" trên Render.
# Dùng image chính thức của Playwright (đã có sẵn Chromium + mọi thư viện hệ
# thống cần thiết) để tránh phải tự cài apt trong môi trường build của Render.
#
# QUAN TRỌNG: tag image bên dưới và dòng `playwright==` trong requirements.txt
# phải CÙNG một phiên bản Playwright, nếu không trình điều khiển (driver) và
# trình duyệt sẽ lệch nhau và script sẽ lỗi ngay khi khởi động. Khi nâng cấp,
# đổi cả hai cùng lúc. Xem danh sách tag tại:
#   https://hub.docker.com/r/microsoft/playwright-python/tags
FROM mcr.microsoft.com/playwright/python:v1.65.3-jammy

WORKDIR /app

# Cài trước các thư viện Python (tận dụng cache của Docker khi requirements
# không đổi) — chỉ cần những gì sync/fetch_nghiphep.py dùng tới.
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Chép toàn bộ mã nguồn (để các bước sau, như ghi vào mynhc, có thể import
# trực tiếp app.py và dùng chung định nghĩa bảng dữ liệu).
COPY . .

CMD ["python3", "sync/run_sync.py"]
