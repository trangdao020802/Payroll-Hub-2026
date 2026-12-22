# Payroll Hub App

Đây là ứng dụng quản lý, đối soát và báo cáo (Payroll/Audit Hub) được xây dựng bằng React (Vite) và Tailwind CSS.

## Hướng dẫn đưa lên Vercel (Deploy)

Dự án này đã được cấu hình sẵn một file `vercel.json` phục vụ cho React Router (SPA) giúp các đường dẫn (routes) không bị lỗi 404 khi truy cập trực tiếp.

### Cách 1: Deploy qua GitHub (Khuyên dùng)
1. Push toàn bộ source code này lên một repository của bạn trên GitHub, GitLab, hoặc Bitbucket.
2. Đăng nhập vào trang chủ [Vercel](https://vercel.com).
3. Nhấp vào **"Add New..."** > **"Project"** và import repository vừa tạo.
4. Vercel sẽ tự động phát hiện project sử dụng **Vite**. (Nếu không, trong phần *Framework Preset*, hãy chọn **Vite**).
   - *Build Command*: `npm run build` hoặc `vite build`
   - *Output Directory*: `dist`
   - *Install Command*: `npm install`
5. Nhấp **Deploy** và chờ đợi một lát để dự án được public.

### Cách 2: Deploy trực tiếp bằng Vercel CLI
Nếu máy tính của bạn đã cài đặt Node.js và bạn muốn deploy qua Command Line:

1. Mở terminal và cài đặt Vercel CLI:
   ```bash
   npm i -g vercel
   ```
2. Đăng nhập vào Vercel từ terminal:
   ```bash
   vercel login
   ```
3. Đứng ở thư mục gốc của project này và chạy lệnh:
   ```bash
   vercel
   ```
4. Xác nhận các tùy chọn hiển thị trên terminal (nhấn Enter cho các giá trị mặc định). Vercel sẽ tải dự án hiển thị cho bạn đường link dự án. 
   - Để deploy bản chính thức (production), chạy tiếp lệnh:
   ```bash
   vercel --prod
   ```

## Development
- `npm install` để cài đặt thư viện.
- `npm run dev` để chạy môi trường code.
- `npm run build` để đóng gói sinh ra file chạy production.

## Đồng bộ dữ liệu giữa các máy

Dùng cùng tài khoản Payroll để mở số liệu và các tháng đã lưu trên máy khác. Xem [cách lưu, đồng bộ và xử lý lỗi](docs/cloud-workspace.md), bao gồm kiểm thử và giới hạn xác minh.

## Raw Data Timesheet · MKT Local North

Trong sheet Roster của nguồn có L07 **MKT LOCAL NORTH**, cột **Class**, **Charge to Center** hoặc **Center** đều dùng để đọc **Charge to Center MKT**. Ví dụ `Vu Tong Phan` được quy đổi thành `HN0018.VTP`; cột Class gốc vẫn được giữ để tra soát. Code/Type, ngày, giờ và các quy tắc tính hiện có tiếp tục được áp dụng.

Khi **Center/L07 = MKT LOCAL NORTH**, đây là nhóm nguồn; **Class**, **Charge to Center** và **Charge to Center MKT** là tên tương đương của trung tâm nhận chi phí. Nếu có cột Charge to Center riêng thì vẫn ưu tiên giá trị đó. Mẫu cũ dùng Center chứa trung tâm nhận chi phí cụ thể vẫn được đọc như trước. Giá trị phân bổ đã chỉnh tay, kể cả chủ động để trống, được giữ khi tính lại. Class của Roster trung tâm thông thường không được đổi thành cột phân bổ MKT.

## Setting Master · Chọn file để xử lý

Nút **Xử lý** ở Setting Master không còn chạy lại mọi file trong danh sách. Nếu danh sách đã có file xử lý thành công trước đó, app mở hộp thoại **Chọn file để xử lý**: file mới và file lỗi lần trước được chọn sẵn, file đã xử lý thì không. Bấm **Xử lý N file** để chỉ chạy các file đã chọn; dữ liệu (kể cả chỉnh sửa) của file không chọn được giữ nguyên. Muốn xử lý lại file cũ thì tích file đó (hoặc **Chọn tất cả**); hộp thoại sẽ cảnh báo rằng dữ liệu của file đó trong tháng tương ứng sẽ được thay bằng dữ liệu gốc. Khi chưa có file nào xử lý xong, nút Xử lý chạy tất cả như trước, không hỏi.

### Cột Tháng

Gõ thẳng tháng vào ô: `12.2025`, `1/2026`, `2025-12`, `122025`, `T12` hoặc chỉ `12` (app tự chọn năm gần tháng đang chọn nhất). Enter hoặc bấm ra ngoài để nhận, Esc để bỏ, phím ↑ ↓ để tăng giảm từng tháng. Biểu tượng lịch cho chọn tháng của năm bất kỳ. Nếu tên file ghi tháng khác với ô Tháng, app hiện nút **Tên file: MM.YYYY** để đổi nhanh. Đổi tháng của file đã xử lý thì file trở về **Sẵn sàng**; xử lý lại sẽ đọc file vào tháng mới, còn dữ liệu của tháng cũ vẫn được giữ.

### Cảnh báo sau khi xử lý

Thông báo kết quả liệt kê số dòng và số tiền không được đưa vào: Sheet 1 thiếu ID Number, BANK thiếu số tài khoản, và dòng trùng giữa các sheet hoặc file (chỉ tính một lần). Hai dòng giống hệt nhau trong cùng một sheet được coi là hai khoản riêng và đều được tính.

## Master · Cột Tỉnh

Mọi bảng Master (Gross Pay, Deductions, Bulk Payment, Pivot Master) có cột **Tỉnh** đặt ngay sau L07. Tỉnh được tra từ L07 theo danh sách trung tâm của Bulk Payment trong `src/app/lib/utils/province.ts` (ví dụ `HN0007.VQN` → HÀ NỘI, `VIN001.CTG` → NGHỆ AN, `Hai Phong` → HẢI PHÒNG; CAMBRIDGE, CONTEST và AA giữ nguyên tên). Mã viết tắt đã có trong danh mục trung tâm, như `HP1.LHP`, cũng được nhận.

Dòng Bulk Payment không có L07 nên lấy Tỉnh của cùng người theo Document ID, sau đó theo STK, lần lượt trong Gross Pay, Deductions và Bank sheet. Người có lương ở nhiều tỉnh được **tách thành nhiều dòng** trong bảng Bulk Payment, mỗi tỉnh một dòng, số tiền chia theo Gross Pay của người đó trong tháng. Ví dụ chuyển khoản 1.095.000 cho người có Gross Pay ở Ham Nghi 149.833 và Ngo Si Lien 945.167 hiện hai dòng: HÀ NỘI 149.833 và BẮC NINH 945.167. Nếu số chuyển khác tổng Gross Pay (đã trừ khấu trừ), số tiền được chia theo tỷ lệ và làm tròn đến đồng sao cho cộng lại đúng số chuyển. Các dòng tách dùng chung một giao dịch: sửa tên, STK... ở dòng nào cũng áp dụng cho giao dịch đó, xoá là xoá cả giao dịch, còn Payment Amount của từng tỉnh thì không sửa được. File gửi ngân hàng, đối chiếu và số giao dịch vẫn tính mỗi người một dòng; sheet Transaction trong file Excel Master cũng tách như bảng. L07 không có trong danh sách chỉ được suy ra khi BU chỉ thuộc một tỉnh (AHP, ATH, ATN, APT); còn lại để trống.

**Sửa Tỉnh:** nhấp đúp vào ô Tỉnh ở bảng nào cũng sửa được, có gợi ý tên tỉnh, gõ tắt hoặc không dấu cũng nhận (`BN`, `hai phong`). Tỉnh đã gõ thắng Tỉnh tự động và được lưu, đồng bộ cùng dòng đó. Xoá trống ô thì quay về Tỉnh tự động.

- **Gross Pay:** Tỉnh đã gõ được dùng khi tách dòng Bulk Payment và trong bảng đối chiếu theo tỉnh.
- **Bulk Payment:** mỗi dòng của giao dịch đã tách sửa riêng. Hai phần cùng một tỉnh thì gộp lại thành một dòng. Bấm **Lưu sửa** như các cột khác.
- **Pivot Master:** lưu theo tháng, BU và L07 (`PivotProvinceOverrides`), chỉ áp dụng cho Pivot và sheet Pivot trong file Excel Master.
- Tháng Deductions đã lưu Hold thì đang khoá, phải bấm Delete Saved Hold trước khi sửa.

Xử lý lại một file ở Setting Master thay các dòng của file đó, nên Tỉnh đã gõ trên các dòng ấy cũng mất. Thêm trung tâm mới bằng cách bổ sung một dòng vào `PROVINCE_BY_L07`.

### MKT Local North

Dòng có L07 là MKT Local North (kể cả `MKT LOCAL NORTH_HP/_TH/_TN/_PT`) được tách tỉnh như sau:

1. **Mã AE ghi sẵn tỉnh** (cột Mã AE của Sheet 1 file FINAL NORTH theo tháng): MKT HN → HÀ NỘI, MKT HY → HƯNG YÊN, MKT BN → BẮC NINH, MKT QN → QUẢNG NINH, MKT VP → VĨNH PHÚC, MKT VINH → NGHỆ AN, MKT HP → HẢI PHÒNG. BU chỉ thuộc một tỉnh (APT, ATH, ATN) cũng cho ra tỉnh.
2. **Mã AE = MKT LOCAL NORTH**: lấy cột **TÁCH TỈNH** trong sheet Roster/Q_Roster của file MKT Local North, theo cùng mã nhân viên và cùng tháng. Tên cột và giá trị không phân biệt hoa thường hay dấu (`Tách tỉnh`, `TACH_TINH`, `ha noi`, `Thanh Hoá` đều nhận). Cột Tỉnh luôn chỉ có **một tỉnh**: nếu một người có nhiều giá trị TÁCH TỈNH trong tháng thì lấy tỉnh có tổng tiền Roster lớn nhất. Chỉ khi không dòng Roster nào của người đó có TÁCH TỈNH mới lấy tỉnh của Charge To Center.

Nút **Đối chiếu MKT** ở Pivot Master có thêm bảng **Theo tỉnh**: Gross Pay, Roster và Roster − Gross Pay của từng tỉnh. Gross Pay của mỗi người được tính trọn vào đúng tỉnh hiện ở cột Tỉnh, còn Roster tính theo TÁCH TỈNH của từng dòng như trong file Roster. Vì vậy tổng các tỉnh luôn bằng tổng Gross Pay (FINAL NORTH) và tổng Roster (file MKT Local North); người có Roster ở nhiều tỉnh sẽ hiện chênh lệch ở các tỉnh phụ. Gross Pay chưa có Roster nằm ở dòng "Chưa rõ tỉnh". Bảng cũng báo số tiền Roster có TÁCH TỈNH khác tỉnh của Charge To Center.

File MKT Local North đã tải trước bản này cần được tải lên và xử lý lại ở Setting Master để app đọc được cột TÁCH TỈNH.

## Menu chuột phải trong bảng

Bấm chuột phải vào một ô để sao chép, thêm dòng, xoá giá trị, xoá dòng, định dạng cột và sắp xếp. Kéo chọn nhiều ô trước thì các lệnh áp dụng cho cả vùng chọn. Menu chỉ hiện những lệnh bảng đó làm được: bảng chỉ xem (Audit, Analytics, Tất cả tháng) và tháng Deductions đã khoá chỉ có sao chép, định dạng và sắp xếp.

- **Gross Pay, Bulk Payment:** dòng mới nằm ngay dưới dòng được bấm. Giao dịch mới chưa có tên, STK hay Document ID thì không vào file gửi ngân hàng.
- **Deductions:** dòng mới hiện ngay, nhưng chỉ được tính vào tổng, Reconciliation và Bulk Payment khi đã đủ ID Number, Full name, BU và L07.
- **Timesheet:** thêm dòng ở Raw Data tạo một ca mới cùng nhân viên, ngày và cơ sở, chưa có Type và giờ. Bảng Employee và Center là bảng tổng hợp nên ca mới được thêm ở Raw Data. Xoá một dòng tổng hợp là xoá các ca của đúng dòng đó trong kỳ đang xem.

## Timesheet · Cách tính tổng

Tổng lương của nhân viên và trung tâm là tổng tiền của từng dòng chi tiết, nên đơn giá sửa ở Type Rates có tác dụng ở cả hai nơi. Loại công việc không có trong bảng đơn giá được trả theo đơn giá Admin. Số giờ lấy theo From và To; nếu một trong hai ô không đọc được thì lấy cột số giờ (đọc được `1.5`, `1,5`, `1:30`, `1h30`).

Đơn giá mặc định theo bảng S Code của công ty (`DEFAULT_SALARY_SCALES`). Ô trống trong bảng (S-Corp chỉ có giờ dạy; S7 và SDN7 không có Summer, Outing, Summer Instructors) hiện dấu – và tính 0đ, không lấy đơn giá của thang khác. Nếu có người làm giờ thuộc ô trống, đầu trang Timesheet hiện cảnh báo tên, thang, loại và số giờ; nhập đơn giá ở bảng Unit Rate Type là được tính.

## Bulk Payment · Tất cả tháng

Nút **Tất cả tháng** trên thanh công cụ của bảng Bulk Payment hiện giao dịch của mọi tháng đã có Batch Payment trong một bảng, tháng mới nhất trước, với cột **Tháng thanh toán** ở đầu. Ô chọn bên cạnh lọc về một tháng và ghi số giao dịch và tổng tiền đang xem. Tháng đang chọn lấy đúng các dòng trên màn hình (kể cả chỉnh sửa chưa lưu); tháng khác lấy bản làm việc trên máy này, nếu không có thì lấy bản đã lưu trong kho Payroll. Tỉnh và cách tách nhiều tỉnh của mỗi tháng dùng Gross Pay và Roster MKT đã lưu của chính tháng đó; tháng chưa lưu Gross Pay thì tra Tỉnh theo dữ liệu tháng đang chọn và không tách.

Chế độ này chỉ để xem, lọc, tìm kiếm và xuất Excel bảng đang xem. Muốn sửa, xoá hay xuất file ngân hàng thì bấm **Tháng đang chọn** để quay về Batch Payment của tháng trên thanh tháng. Khi tháng đang chọn chưa có Batch Payment, màn hình trống có nút **Xem tất cả tháng**.

## Lưu ý Quan trọng khi Deploy lên Vercel và Đồng bộ Supabase

Khi deploy ứng dụng lên Vercel, nếu bạn gặp lỗi không thể lưu dữ liệu hay đồng bộ (sync) lên Supabase, nguyên nhân phổ biến nhất là **thiếu hoặc chưa cấu hình đúng các Biến Môi trường (Environment Variables)** trên bảng điều khiển (Dashboard) của Vercel.

### Các bước khắc phục lỗi kết nối Supabase trên Vercel:

1. **Đăng nhập vào Dashboard của Vercel**:
   - Truy cập [Vercel](https://vercel.com) và chọn dự án (project) của bạn.

2. **Truy cập phần cài đặt biến môi trường**:
   - Vào mục **Settings** -> **Environment Variables**.

3. **Thêm đầy đủ 2 biến môi trường Client-side của Supabase**:
   - **Tên biến**: `VITE_SUPABASE_URL`
     - **Giá trị**: URL dự án Supabase của bạn (ví dụ: `https://xxxx.supabase.co`).
   - **Tên biến**: `VITE_SUPABASE_ANON_KEY`
     - **Giá trị**: Khóa anon public key của dự án Supabase.
   - *Lưu ý*: Phải giữ nguyên tiền tố `VITE_` ở đầu tên biến thì ứng dụng React mới có thể đọc được ở phía client-side.

4. **Thêm các biến môi trường Server-side (nếu dùng tính năng đồng bộ Google Drive/Sheets)**:
   - Thêm `GOOGLE_CLIENT_EMAIL` và `GOOGLE_PRIVATE_KEY` vào cùng mục Settings của Vercel nếu bạn sử dụng các tính năng đồng bộ dữ liệu tự động từ tài khoản Google Drive dịch vụ.

5. **Redeploy lại dự án**:
   - Sau khi lưu các biến môi trường, hãy vào mục **Deployments** trên Vercel, chọn lượt deploy gần nhất và bấm **Redeploy** (hoặc tạo một commit mới và push lên GitHub) để Vercel build lại ứng dụng với các cấu hình biến môi trường mới nhất.

### Kiểm tra trạng thái trên giao diện ứng dụng:
- Sau khi redeploy thành công, mở trang web của bạn trên Vercel.
- Kiểm tra góc giao diện hoặc thông báo xem hệ thống có còn báo lỗi `"Supabase configuration is missing or invalid"` hay không. Nếu các biến được nhận đúng, bạn sẽ đồng bộ được dữ liệu lên Supabase bình thường!

