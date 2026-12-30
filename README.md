# SVT_UN v1.2.6 — ArcGIS Pro Utility Network Suite (Standardized Zero-Collision Pipeline)

Bộ công cụ Add-in thương mại **1-click (`SVT_UN.esriAddinX`)** dành cho **ArcGIS Pro 3.8**, tích hợp:
1. **SQL Viewer & Export Excel (`ProWindow` native):** Hỗ trợ thêm nhiều file `.sql` xuyên thư mục (`+ Thêm` / đa chọn / `✕`), quét đệ quy + loại trừ file gộp `*_all_*.sql`, xem toàn màn hình (`DataGrid` ảo hóa + ghim cột + `Zoom →` trên bản đồ + debounce `180ms` + phím `Esc`), xuất `.xlsx` kiểm chứng 3 lớp.
2. **Excel Viewer (PMIS / Raw · `ProWindow` native):** Hỗ trợ thêm nhiều file `.xls`/`.xlsx` hoặc cả thư mục, tự bỏ dòng tiêu đề hành chính, nhận diện 17 cột lõi PMIS, phân loại chiến lược tọa độ (`X/Y`, `Auto-Join`, `Polyline Z`), xuất `.xlsx` sạch gộp nhiều file chống trùng tên sheet 31 ký tự.
3. **Schema Inspector:** Kiểm định nhanh chỉ-đọc `.sde` / `.geodatabase` (`da.Describe["fields"]` + `SearchCursor` count + `un_numeric_id` O(1) + fallback `ERROR 002144`), kiểm tra CRS, Z/M, `ServiceTerritory`, Subtypes, Domains, `ASSETTYPE ≤ 1023`, `SplitPolicy`, Tiers kèm chốt khóa **`ERR-SCHEMA-01`**.
4. **PMIS Profiler:** Quét kiểm định đa file (chặn tự nạp ngược file `Contract`/`Rejected_Rows`), khóa `PMIS_ID` (`ERR-KEY-04`), đảo `Lat/Lon` (`WARN-GEO-03`), biên `ServiceTerritory` (`ERR-GEO-01`), Multi-Hop `Auto-Join` 1–6 cấp kể cả >20k cột, xuất `Rejected_Rows.xlsx` 5 sheet.
5. **Mapping Studio:** Fuzzy match tiếng Việt, Checkbox 1-click, viền cam cảnh báo trực quan khi cột đích thiếu trên lớp UN, `↺ Bỏ duyệt`, giữ `_Domain_Mapping` khi ký lại, `PMIS_to_UN_Contract.xlsx` có **Dropdown động** và **SHA-256 Contract Hash**.
6. **UN Loader:** Cơ chế **Duyệt 3 Chốt** tự động reset khi đổi Workspace / Nguồn / Contract, chạy `DRY-RUN` (tái dùng `schema_audit_cache`, đồng bộ số liệu `UpdateAttributesOnly` & `DELETE_RETIRED` 1-1 với `COMMIT`) / `COMMIT` qua `arcpy.da.Editor` + `SHAPE@XYZ` + `Multi-Hop` + `Multi-Batch` cột sẵn có + `Anti-Stacking Radial Offset` + `Auto-Terminals` + gộp `NOTES` không ghi đè + `SVT_Preview.gdb` frame toàn mạng.
7. **Topology Verifier:** Hỗ trợ `EnableNetworkTopology` (`ONLY_ERRORS` hoặc `ENABLE_TOPO`), `ValidateNetworkTopology`, `Connected Trace`, chặn báo xanh giả khi Topology/Trace lỗi, hiển thị tách bạch dòng gốc & phần tử tách UN trên báo cáo HTML/Excel nghiệm thu.

## Mở & Phát triển (Visual Studio / VS Code)
- Mở trực tiếp [SVT_UN.sln](SVT_UN.sln) bằng Visual Studio 2022+ (`.NET 8`, `x64`, WPF).
- Mã nguồn lõi Python nhúng (Zero-Install, chỉ dùng `arcgispro-py3`): `python/svt_un/`.

## Kiểm thử & Đóng gói
```powershell
# Chạy toàn bộ test (Unit + Staging Mobile GDB Integration + E2E)
& "C:\Program Files\ArcGIS\Pro\bin\Python\envs\arcgispro-py3\python.exe" -m pytest tests -v

# Biên dịch Release + Đóng gói + Cài SVT_UN.esriAddinX
& "C:\Program Files\ArcGIS\Pro\bin\Python\envs\arcgispro-py3\python.exe" build_addin.py
```

## Cài đặt cho Team
1. Copy `dist\SVT_UN.esriAddinX` sang máy thành viên.
2. Double-click để ArcGIS Pro tự cài đặt (hoặc chép vào `%USERPROFILE%\Documents\ArcGIS\AddIns\ArcGISPro\`).
3. Khởi động lại ArcGIS Pro → vào tab **`Add-In`** → nhấn nút **`SVT_UN`** (tất cả 7 công cụ nằm gọn trong DockPane với thanh tab có hiệu ứng Active/Hover rõ ràng).

## Nguyên tắc An toàn Dữ liệu
- Không bao giờ dùng raw SQL `INSERT`/`UPDATE`/`DELETE` trên bảng SDE/UN.
- Không bao giờ dùng `multiprocessing` trong ArcGIS Pro Python hay `pip install` vào `arcgispro-py3`.
- Mọi thao tác ghi `COMMIT` bắt buộc vượt qua **3 chốt**: Schema sẵn sàng + Contract đã ký (`Hash` khớp) + `DRY-RUN` hợp lệ.
