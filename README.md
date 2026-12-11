# ActivTrak Dashboard (SSO)

Một trang `index.html` + đăng nhập Microsoft. Dept Head chỉ thấy team mình (theo chuỗi báo cáo trong `Danh sach nhan vien*.xlsx`), master thấy tất cả. GitHub Action chạy mỗi giờ, đọc file trong SharePoint rồi build lại.

## File nguồn (SharePoint: People Insights Hub > Documents > ActivTrak Dashboard)
- `Dashboard Access.xlsx` (Views = Dept Head + email; Master access)
- `Data\Activity Log *.csv` : mọi file export từ ActivTrak. Export chồng lên nhau cũng được (dòng trùng chỉ tính 1 lần).
- `Data\team list.xlsx` : cột A = email ActivTrak, cột B = tên team (không có dòng tiêu đề)
- `Danh sach nhan vien*.xlsx` : file danh sách nhân viên chung ở ngoài cùng của thư viện

## Biến GitHub (Settings > Secrets and variables > Actions > Variables)
| Tên | Giá trị |
|---|---|
| SITE_URL | `https://tcapc.sharepoint.com/sites/performance` |
| SHAREPOINT_ORIGIN | `https://tcapc.sharepoint.com` |
| FOLDER | `ActivTrak Dashboard` |
| FILES | `{"access":"Dashboard Access\\.xlsx","log[]":"Data::Activity Log (.+)\\.csv","team":"Data::team list\\.xlsx"}` |
| SHARED_FILES | `{"emp":"Danh sach nhan vien.*\\.xlsx"}` |
| DEPT_HEAD_DETAIL | `summary` hoặc `full` (xem dưới) |

Secrets: TENANT_ID, CLIENT_ID, CLIENT_SECRET, AZURE_STATIC_WEB_APPS_API_TOKEN (như các dashboard khác).

## Hai phiên bản
- `full`: Dept Head thấy cả timeline 24h, top app, top website của từng người.
- `summary`: Dept Head chỉ thấy số liệu theo ngày/tháng (giờ productive, % productive/unproductive/undefined, ngày hoạt động). Không có app/website/timeline.
- Master luôn có dữ liệu `full`, và có nút ở góc trên để xem thử bản `summary` giống Dept Head.
- Đổi bản: sửa biến `DEPT_HEAD_DETAIL` rồi chạy lại workflow (Run workflow, tick force).

## Quy tắc tính
- Giờ Việt Nam (UTC+7). Ưu tiên cột "Date/Time in user time zone", thiếu thì dùng account time zone.
- Bỏ dòng "Repetitive Activity Detected".
- Productive / Unproductive / Undefined theo cột Productivity. Active = trạng thái kết thúc bằng "Active".
- Work time = tracked time ÷ (số ngày Mon–Fri × 8h). Status Partial = có hoạt động dưới 70% số ngày làm việc. Goal 7.5h productive/ngày.
- Người trong log nhưng không có trong `team list.xlsx` hiện là "Unmapped". Người không tìm được Dept Head chỉ master thấy.
