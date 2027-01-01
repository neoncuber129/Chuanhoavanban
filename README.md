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

### Chỗ nào cứng, chỗ nào linh động

| Luôn đưa về chuẩn | Tự thích ứng theo văn bản |
|---|---|
| Khổ giấy, lề, số trang | **Dàn trang:** khối chữ ký không bị ngắt đôi, không đứng một mình ở trang cuối. Khi cần, cách đoạn và giãn dòng được thu lại trong khoảng cho phép. Một dòng trống trước Phần, Chương, chữ ký được giữ. |
| Phông, màu chữ, cỡ chữ ngoài khoảng cho phép | **Đề mục** (phần, mục, I, II…): đậm, in hoa, canh lề, cỡ chữ giữ theo cách trình bày thống nhất của văn bản. |
| Quốc hiệu, Tiêu ngữ, tiêu đề Đảng, đường kẻ | **Gạch đầu dòng, khoản, điểm:** độ lùi tới 2,5 cm và kiểu dòng sau thụt vào được giữ nếu thống nhất. |
| Dạng `Số: …/…`, quyền hạn ký `KT.`, `TM.`, `T/M` | **Phần đầu, chữ ký:** tên cơ quan nhiều dòng, nhiều người ký, bảng ký tới bốn cột, chức vụ ghi kèm. |
| Đoạn văn thường: canh đều, lùi đầu dòng | **Câu chữ** (dấu `;` `.` cuối dòng, số 0, `Lưu:`, chữ hoa của họ tên): chỉ nhắc, bấm vào mới sửa. |

"Thống nhất" nghĩa là từ hai đoạn cùng loại trở lên và ít nhất 80% giống nhau; đoạn lệch được chỉnh theo số đông. Chỗ được giữ hiện thành gợi ý, bấm **Sửa lỗi này** để đưa cả nhóm về chuẩn. Văn bản chưa định dạng gì vẫn được đưa về chuẩn như thường. Thuộc tính nào linh động được khai báo ở `"flex"` trong tệp JSON của từng bộ quy định.

## Giới hạn

- Không áp dụng cho văn bản quy phạm pháp luật (luật, nghị định, thông tư).
- Không hỗ trợ bản sao, dấu mật, ký số.
- Phần đầu phải nằm trong bảng hai cột không viền, phần chữ ký cũng phải nằm trong bảng. Văn bản căn bằng phím Tab hoặc khoảng trắng sẽ được báo nhưng không tự sửa.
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
