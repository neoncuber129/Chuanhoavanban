# Chuẩn hoá văn bản cho Word

Add-in cho Microsoft Word trên Windows, giúp kiểm tra và chuẩn hoá thể thức văn bản theo:

- **Hành chính:** Nghị định 30/2020/NĐ-CP (Phụ lục I, II, III).
- **Đảng:** Hướng dẫn 05-HD/VPTW ngày 27/5/2026 của Văn phòng Trung ương Đảng.

Mọi xử lý diễn ra trên máy, không gửi nội dung văn bản ra ngoài.

## Cài đặt

Yêu cầu: Windows 10 trở lên, Word 2013 trở lên (32-bit hoặc 64-bit), .NET Framework 4.8 (có sẵn từ Windows 10 bản 1903).

1. Đóng Word.
2. Chạy `ChuanHoaVanBan-Setup.exe`. Không cần quyền quản trị.
3. Mở Word, thẻ **Chuẩn hoá VB** nằm cạnh thẻ Home.

Bộ cài chưa được ký số nên Windows SmartScreen có thể cảnh báo. Gỡ cài trong Settings > Apps.

## Sử dụng

| Nút | Tác dụng |
|---|---|
| **Loại văn bản** | Chọn bộ quy định. "Tự nhận" dựa vào Quốc hiệu hoặc tiêu đề Đảng ở đầu văn bản. |
| **Kiểm tra** | Liệt kê chỗ sai ở khung bên phải kèm điều khoản căn cứ, không thay đổi văn bản. Bấm vào lỗi để nhảy tới, bấm đúp để sửa. |
| **Chuẩn hoá** | Tự sửa các lỗi thể thức. Một lần Ctrl+Z là hoàn tác tất cả. |
| **Sửa lỗi gõ** | Khoảng trắng thừa, dấu câu, Unicode tổ hợp, phông TCVN3 (`.Vn…`) và VNI. |
| **Tạo từ mẫu** | Tạo công văn, quyết định, tờ trình, báo cáo… Thông tin cơ quan được nhớ cho lần sau. |
| **Cài đặt** | Chọn cỡ chữ, thụt dòng, giãn dòng trong khoảng quy định cho phép. |

Nguyên tắc hoạt động:

- Giá trị đã nằm trong khoảng cho phép thì giữ nguyên.
- Đoạn nào không nhận diện chắc chắn thì chỉ sửa phông và màu chữ.
- Bảng số liệu, hình, công thức, trường tự động được giữ nguyên bố cục.
- Viết hoa theo Phụ lục II chỉ là gợi ý, người soạn tự quyết.

## Giới hạn

- Không áp dụng cho văn bản quy phạm pháp luật (luật, nghị định, thông tư).
- Không hỗ trợ bản sao, dấu mật, ký số.
- Phần đầu và phần chữ ký phải nằm trong bảng hai cột không viền. Văn bản căn bằng phím Tab hoặc khoảng trắng sẽ được báo nhưng không tự sửa.
- Chưa thử trên Word 32-bit.
- Máy tắt UAC: bộ cài đăng ký thêm ở mức máy (HKLM), vì .NET bỏ qua đăng ký theo người dùng khi Word chạy quyền cao. Nếu bật hoặc tắt UAC sau khi cài, hãy cài lại.

## Phát triển

Cần .NET SDK 8 trở lên và Word trên máy build (thư viện interop lấy từ GAC), thêm Inno Setup 6 để đóng gói.

```powershell
dotnet test tests\ChuanHoa.Core.Tests      # logic, không cần Word
dotnet test tests\ChuanHoa.WordTests       # mở vài tiến trình Word ẩn để thử thật
.\tools\build-installer.ps1                # tạo artifacts\installer\ChuanHoaVanBan-Setup.exe
```

Nếu thư mục repo có đường dẫn quá dài, đặt biến môi trường `ArtifactsPath` tới một thư mục ngắn hơn. Đặt `CHVB_OUT` tới một thư mục mới để giữ lại PDF kết quả của bài thử Word.

| Thư mục | Nội dung |
|---|---|
| `src/ChuanHoa.Core/Profiles` | Hai bộ quy định dạng JSON. Khi quy định thay đổi, thường chỉ cần sửa ở đây. |
| `src/ChuanHoa.Core/Classification` | Nhận diện thành phần thể thức của từng đoạn. |
| `src/ChuanHoa.Core/Checking` | Quy tắc kiểm tra, mỗi lỗi kèm cách sửa. |
| `src/ChuanHoa.Core/TextFix` | Lỗi gõ, chuyển bảng mã, gợi ý viết hoa. |
| `src/ChuanHoa.AddIn` | Đọc và sửa văn bản qua Word, Ribbon, khung bên, mẫu văn bản. |
| `installer` | Bộ cài Inno Setup. |

Khi có lỗi, add-in ghi chi tiết kỹ thuật vào `%LOCALAPPDATA%\ChuanHoaVanBan\loi.log` (không ghi nội dung văn bản).
