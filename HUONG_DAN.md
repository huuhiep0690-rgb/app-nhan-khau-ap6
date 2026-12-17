# Hướng dẫn Biên dịch APK trên Google Colab (Đã sửa lỗi Ubuntu 24.04)

1. Nhấn biểu tượng **Thư mục (Files)** ở cột bên trái Colab -> bấm **Upload to session storage** -> chọn tệp `app_nhan_khau_ap6_v6_apk_ready.zip` (chờ thanh tải lên chạy xong 100% rồi mới chạy lệnh `unzip`).
2. Chạy các lệnh sau trong ô code:
```bash
%cd /content
!unzip -o app_nhan_khau_ap6_v6_apk_ready.zip
%cd /content/app_nhan_khau_ap6
!bash build_apk_colab.sh
```
3. Sau khi hoàn tất, mở thư mục `/content/app_nhan_khau_ap6/bin/` ở cột bên trái Colab để tải tệp `.apk` về điện thoại Android.
