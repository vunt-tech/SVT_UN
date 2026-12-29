# SVT_UN v1.2.0 — ArcGIS Pro Utility Network Suite (Deep UN & Commercial UX Edition)

Bộ công cụ Add-in thương mại **1-click (`SVT_UN.esriAddinX`)** dành cho **ArcGIS Pro 3.8**, tích hợp:
1. **SQL Viewer & Export Excel (`ProWindow` native):** Đọc `.sql` chỉ-đọc, xem toàn màn hình (`DataGrid` ảo hóa + ghim cột + `Zoom →` trên bản đồ), xuất `.xlsx` kiểm chứng 3 lớp.
2. **Excel Viewer (PMIS / Raw · `ProWindow` native):** Tự bỏ 5 dòng tiêu đề hành chính (`.xls`/`.xlsx`), nhận diện 17 cột lõi PMIS, phân loại chiến lược tọa độ (`X/Y`, `Auto-Join`, `Polyline Z`).
3. **Schema Inspector:** Kiểm định chỉ-đọc `.sde` / `.geodatabase` (CRS, Z/M, `ServiceTerritory`, Subtypes, Domains, `ASSETTYPE ≤ 1023`, `SplitPolicy`, Tiers) kèm chốt khóa **`ERR-SCHEMA-01`**.
4. **PMIS Profiler:** Quét kiểm định khóa `PMIS_ID` (`ERR-KEY-04`), đảo `Lat/Lon` (`WARN-GEO-03`), biên `ServiceTerritory` (`ERR-GEO-01`), độ phủ `Auto-Join` (`WARN-JOIN-01`), xuất `Rejected_Rows.xlsx`.
5. **Mapping Studio:** Fuzzy match tiếng Việt (bắt cả lỗi chính tả như `Mã đườn dây`), `PMIS_to_UN_Contract.xlsx` có **Dropdown động** và **SHA-256 Contract Hash** chống sửa lén.
6. **UN Loader:** Cơ chế **Duyệt 3 Chốt** bảo vệ `COMMIT`, chạy `DRY-RUN`/`COMMIT` qua `arcpy.da.Editor` + `SHAPE@XYZ` + `Auto-Join` + `Polyline Z` (`STTPMIS`) + `Snap/Split` + `UPSERT` giữ nguyên `GlobalID` + chế độ `Chỉ cập nhật thuộc tính` + `ImportAssociations` + tùy chọn `ImportSubnetworkControllers`.
7. **Topology Verifier:** Hỗ trợ `EnableNetworkTopology` (`ONLY_ERRORS` hoặc `ENABLE_TOPO`), `ValidateNetworkTopology`, `Connected Trace`, đối soát 1-1 và xuất báo cáo HTML/Excel nghiệm thu.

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
3. Khởi động lại ArcGIS Pro → mở Tab Ribbon **`SVT_UN`**.

## Nguyên tắc An toàn Dữ liệu
- Không bao giờ dùng raw SQL `INSERT`/`UPDATE`/`DELETE` trên bảng SDE/UN.
- Không bao giờ dùng `multiprocessing` trong ArcGIS Pro Python hay `pip install` vào `arcgispro-py3`.
- Mọi thao tác ghi `COMMIT` bắt buộc vượt qua **3 chốt**: Schema sẵn sàng + Contract đã ký (`Hash` khớp) + `DRY-RUN` hợp lệ.
