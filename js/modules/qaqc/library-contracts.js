/**
 * MAIO — Phân hệ Thư viện > Hợp đồng
 * Quản lý kho mẫu hợp đồng và soạn thảo / xuất hợp đồng với các đơn vị khác.
 */

import { db } from '../../core/db.js?v=5.4';
import { gdrive } from '../../core/gdrive.js?v=7.0';

const STORAGE_KEY = 'maio_lib_contracts_v1';
const DRIVE_FILE_NAME = 'library_contracts.json';

const PLACEHOLDER_VARS = [
  { key: '{{SO_HD}}', label: 'Số hợp đồng' },
  { key: '{{NGAY_KY}}', label: 'Ngày ký (DD/MM/YYYY)' },
  { key: '{{NGAY_KY_CHU}}', label: 'Ngày ... tháng ... năm ...' },
  { key: '{{TEN_DU_AN}}', label: 'Tên dự án / Công trình' },
  { key: '{{DIA_DIEM}}', label: 'Địa điểm thực hiện' },
  { key: '{{PHAM_VI}}', label: 'Phạm vi công việc' },
  { key: '{{GIA_TRI_HD}}', label: 'Giá trị HĐ (VNĐ)' },
  { key: '{{TIEN_DO}}', label: 'Tiến độ thực hiện' },
  { key: '{{BAO_HANH}}', label: 'Thời hạn bảo hành' },
  { key: '{{BEN_A}}', label: 'Tên Bên A' },
  { key: '{{DIA_CHI_A}}', label: 'Địa chỉ Bên A' },
  { key: '{{MST_A}}', label: 'MST Bên A' },
  { key: '{{DIEN_THOAI_A}}', label: 'Điện thoại Bên A' },
  { key: '{{DAI_DIEN_A}}', label: 'Đại diện Bên A' },
  { key: '{{CHUC_VU_A}}', label: 'Chức vụ Bên A' },
  { key: '{{STK_A}}', label: 'Số TK Bên A' },
  { key: '{{NGAN_HANG_A}}', label: 'Ngân hàng Bên A' },
  { key: '{{BEN_B}}', label: 'Tên Bên B' },
  { key: '{{DIA_CHI_B}}', label: 'Địa chỉ Bên B' },
  { key: '{{MST_B}}', label: 'MST Bên B' },
  { key: '{{DIEN_THOAI_B}}', label: 'Điện thoại Bên B' },
  { key: '{{DAI_DIEN_B}}', label: 'Đại diện Bên B' },
  { key: '{{CHUC_VU_B}}', label: 'Chức vụ Bên B' },
  { key: '{{STK_B}}', label: 'Số TK Bên B' },
  { key: '{{NGAN_HANG_B}}', label: 'Ngân hàng Bên B' },
];

function getDefaultTemplates() {
  return [
    {
      id: 'tpl-thi-cong',
      name: 'Hợp đồng Thi công xây dựng (Chuẩn)',
      category: 'Thi công',
      isDefault: true,
      updatedAt: new Date().toISOString(),
      body: `HỢP ĐỒNG THI CÔNG XÂY DỰNG
Số: {{SO_HD}}

- Căn cứ Bộ luật Dân sự số 91/2015/QH13 ngày 24/11/2015;
- Căn cứ Luật Xây dựng số 50/2014/QH13 và Luật sửa đổi, bổ sung một số điều của Luật Xây dựng số 62/2020/QH14;
- Căn cứ nhu cầu và năng lực của hai bên.

Hôm nay, {{NGAY_KY_CHU}}, chúng tôi gồm có:

BÊN GIAO THẦU (BÊN A): {{BEN_A}}
- Địa chỉ: {{DIA_CHI_A}}
- Mã số thuế: {{MST_A}}
- Tài khoản số: {{STK_A}} tại {{NGAN_HANG_A}}
- Đại diện: {{DAI_DIEN_A}} — Chức vụ: {{CHUC_VU_A}}

BÊN NHẬN THẦU (BÊN B): {{BEN_B}}
- Địa chỉ: {{DIA_CHI_B}}
- Mã số thuế: {{MST_B}}
- Tài khoản số: {{STK_B}} tại {{NGAN_HANG_B}}
- Đại diện: {{DAI_DIEN_B}} — Chức vụ: {{CHUC_VU_B}}

Hai bên thống nhất ký kết Hợp đồng thi công xây dựng với các điều khoản sau:

ĐIỀU 1. NỘI DUNG VÀ PHẠM VI CÔNG VIỆC
Bên A giao và Bên B nhận thực hiện gói thầu: "{{PHAM_VI}}" thuộc công trình: {{TEN_DU_AN}}, tại địa điểm: {{DIA_DIEM}}.

ĐIỀU 2. GIÁ TRỊ HỢP ĐỒNG VÀ PHƯƠNG THỨC THANH TOÁN
2.1. Tổng giá trị hợp đồng (đã bao gồm VAT): {{GIA_TRI_HD}}.
2.2. Hình thức thanh toán: Chuyển khoản theo đợt nghiệm thu khối lượng hoàn thành thực tế có xác nhận của Tư vấn giám sát và Bên A.

ĐIỀU 3. TIẾN ĐỘ VÀ THỜI HẠN BẢO HÀNH
3.1. Tiến độ thực hiện: {{TIEN_DO}}.
3.2. Thời hạn bảo hành công trình: {{BAO_HANH}} kể từ ngày ký biên bản nghiệm thu bàn giao đưa vào sử dụng.

ĐIỀU 4. QUYỀN VÀ NGHĨA VỤ CỦA CÁC BÊN
4.1. Bên A có trách nhiệm bàn giao mặt bằng, phối hợp nghiệm thu và thanh toán đúng hạn cho Bên B.
4.2. Bên B cam kết thi công đúng hồ sơ thiết kế, tiêu chuẩn kỹ thuật, đảm bảo an toàn lao động, vệ sinh môi trường và tiến độ đã cam kết.

ĐIỀU 5. ĐIỀU KHOẢN CHUNG
Hợp đồng này có hiệu lực kể từ ngày {{NGAY_KY}} và được lập thành 04 (bốn) bản có giá trị pháp lý như nhau, mỗi bên giữ 02 (hai) bản.`,
    },
    {
      id: 'tpl-cung-cap',
      name: 'Hợp đồng Mua bán / Cung cấp vật tư, thiết bị',
      category: 'Cung cấp vật tư',
      isDefault: true,
      updatedAt: new Date().toISOString(),
      body: `HỢP ĐỒNG MUA BÁN VẬT TƯ / THIẾT BỊ
Số: {{SO_HD}}

- Căn cứ Bộ luật Dân sự số 91/2015/QH13 và Luật Thương mại số 36/2005/QH11;
- Căn cứ nhu cầu cung cấp vật tư/thiết bị cho công trình {{TEN_DU_AN}}.

Hôm nay, {{NGAY_KY_CHU}}, chúng tôi gồm:

BÊN MUA (BÊN A): {{BEN_A}}
- Địa chỉ: {{DIA_CHI_A}} | MST: {{MST_A}}
- Tài khoản: {{STK_A}} tại {{NGAN_HANG_A}}
- Đại diện: {{DAI_DIEN_A}} — Chức vụ: {{CHUC_VU_A}}

BÊN BÁN (BÊN B): {{BEN_B}}
- Địa chỉ: {{DIA_CHI_B}} | MST: {{MST_B}}
- Tài khoản: {{STK_B}} tại {{NGAN_HANG_B}}
- Đại diện: {{DAI_DIEN_B}} — Chức vụ: {{CHUC_VU_B}}

Hai bên thỏa thuận ký kết Hợp đồng với các điều khoản sau:

ĐIỀU 1. HÀNG HÓA, SỐ LƯỢNG VÀ ĐỊA ĐIỂM GIAO NHẬN
1.1. Bên B cung cấp cho Bên A: {{PHAM_VI}} phục vụ dự án {{TEN_DU_AN}}.
1.2. Địa điểm giao hàng: {{DIA_DIEM}}.
1.3. Hàng hóa mới 100%, đúng quy cách, xuất xứ và đầy đủ chứng chỉ CO/CQ theo quy định.

ĐIỀU 2. GIÁ TRỊ HỢP ĐỒNG VÀ THANH TOÁN
2.1. Tổng giá trị hợp đồng: {{GIA_TRI_HD}}.
2.2. Thanh toán bằng chuyển khoản sau khi Bên B giao đủ hàng, xuất hóa đơn GTGT hợp lệ và hoàn tất biên bản nghiệm thu vật liệu đầu vào.

ĐIỀU 3. THỜI GIAN GIAO HÀNG VÀ BẢO HÀNH
3.1. Thời gian giao hàng: {{TIEN_DO}}.
3.2. Bảo hành hàng hóa: {{BAO_HANH}} kể từ ngày bàn giao nghiệm thu.

ĐIỀU 4. HIỆU LỰC HỢP ĐỒNG
Hợp đồng có hiệu lực từ ngày {{NGAY_KY}}, được lập thành 04 bản, mỗi bên giữ 02 bản có giá trị pháp lý như nhau.`,
    },
    {
      id: 'tpl-tu-van',
      name: 'Hợp đồng Tư vấn / Dịch vụ kỹ thuật',
      category: 'Tư vấn / Dịch vụ',
      isDefault: true,
      updatedAt: new Date().toISOString(),
      body: `HỢP ĐỒNG TƯ VẤN / DỊCH VỤ
Số: {{SO_HD}}

Hôm nay, {{NGAY_KY_CHU}}, tại {{DIA_DIEM}}, chúng tôi gồm:

BÊN SỬ DỤNG DỊCH VỤ (BÊN A): {{BEN_A}}
- Địa chỉ: {{DIA_CHI_A}} | MST: {{MST_A}}
- Tài khoản: {{STK_A}} tại {{NGAN_HANG_A}}
- Đại diện: {{DAI_DIEN_A}} — Chức vụ: {{CHUC_VU_A}}

BÊN CUNG CẤP DỊCH VỤ (BÊN B): {{BEN_B}}
- Địa chỉ: {{DIA_CHI_B}} | MST: {{MST_B}}
- Tài khoản: {{STK_B}} tại {{NGAN_HANG_B}}
- Đại diện: {{DAI_DIEN_B}} — Chức vụ: {{CHUC_VU_B}}

ĐIỀU 1. NỘI DUNG DỊCH VỤ
Bên B thực hiện công việc tư vấn / dịch vụ: "{{PHAM_VI}}" cho dự án {{TEN_DU_AN}}.

ĐIỀU 2. GIÁ TRỊ VÀ THANH TOÁN
Tổng giá trị dịch vụ: {{GIA_TRI_HD}}, thanh toán theo tiến độ bàn giao hồ sơ/sản phẩm được Bên A nghiệm thu.

ĐIỀU 3. TIẾN ĐỘ THỰC HIỆN
Thời gian thực hiện: {{TIEN_DO}}. Bảo hành sản phẩm tư vấn: {{BAO_HANH}}.

ĐIỀU 4. ĐIỀU KHOẢN THI HÀNH
Hợp đồng có hiệu lực từ ngày {{NGAY_KY}}, lập thành 04 bản có giá trị như nhau, mỗi bên giữ 02 bản.`,
    },
    {
      id: 'tpl-phu-luc',
      name: 'Phụ lục Hợp đồng (Điều chỉnh / Bổ sung)',
      category: 'Phụ lục',
      isDefault: true,
      updatedAt: new Date().toISOString(),
      body: `PHỤ LỤC HỢP ĐỒNG
Số: {{SO_HD}}

Hôm nay, {{NGAY_KY_CHU}}, chúng tôi gồm:

BÊN A: {{BEN_A}}
- Địa chỉ: {{DIA_CHI_A}} | MST: {{MST_A}}
- Đại diện: {{DAI_DIEN_A}} — Chức vụ: {{CHUC_VU_A}}

BÊN B: {{BEN_B}}
- Địa chỉ: {{DIA_CHI_B}} | MST: {{MST_B}}
- Đại diện: {{DAI_DIEN_B}} — Chức vụ: {{CHUC_VU_B}}

Hai bên thống nhất ký kết Phụ lục Hợp đồng thuộc dự án {{TEN_DU_AN}} (Địa điểm: {{DIA_DIEM}}) với các nội dung điều chỉnh / bổ sung sau:

ĐIỀU 1. NỘI DUNG ĐIỀU CHỈNH, BỔ SUNG
{{PHAM_VI}}

ĐIỀU 2. GIÁ TRỊ PHỤ LỤC
Giá trị điều chỉnh / bổ sung: {{GIA_TRI_HD}}.

ĐIỀU 3. TIẾN ĐỘ VÀ HIỆU LỰC
- Tiến độ thực hiện: {{TIEN_DO}}.
- Phụ lục này là bộ phận không tách rời của Hợp đồng gốc, có hiệu lực từ ngày {{NGAY_KY}} và được lập thành 04 bản có giá trị pháp lý như nhau.`,
    },
    {
      id: 'tpl-bao-ve',
      name: 'Hợp đồng Cung cấp Dịch vụ Bảo vệ (Có bảng chốt & đơn giá)',
      category: 'Dịch vụ bảo vệ',
      isDefault: true,
      updatedAt: new Date().toISOString(),
      body: `HỢP ĐỒNG CUNG CẤP DỊCH VỤ BẢO VỆ
Số: {{SO_HD}}

Căn cứ Bộ Luật Dân sự ngày 24 tháng 11 năm 2015;
Căn cứ Luật Doanh nghiệp ngày 17 tháng 06 năm 2020;
Căn cứ Luật Thương mại ngày 14 tháng 06 năm 2005;
Căn cứ Nghị định số 96/2016/NĐ-CP về điều kiện an ninh, trật tự đối với một số ngành nghề đầu tư kinh doanh có điều kiện;
Căn cứ nhu cầu và khả năng của hai bên.

Hôm nay, {{NGAY_KY_CHU}}, tại {{DIA_DIEM}}, sau khi thảo luận và xem xét, chúng tôi gồm:

BÊN A: {{BEN_A}}
- Địa chỉ: {{DIA_CHI_A}}
- Mã số thuế: {{MST_A}}
- Điện thoại: {{DIEN_THOAI_A}}
- Người đại diện: {{DAI_DIEN_A}} — Chức vụ: {{CHUC_VU_A}}

BÊN B: {{BEN_B}}
- Địa chỉ: {{DIA_CHI_B}}
- Mã số thuế: {{MST_B}}
- Điện thoại: {{DIEN_THOAI_B}}
- Người đại diện: {{DAI_DIEN_B}} — Chức vụ: {{CHUC_VU_B}}
- Tài khoản: {{STK_B}} Tại {{NGAN_HANG_B}}

Cùng đồng ý thoả thuận và ký kết hợp đồng bảo vệ với các điều khoản và điều kiện như sau:

ĐIỀU 1: NỘI DUNG HỢP ĐỒNG
1. Bên A đồng ý thuê và bên B đồng ý cung ứng dịch vụ bảo vệ tại Mục tiêu, địa chỉ: {{TEN_DU_AN}} tại {{DIA_DIEM}}.
2. Dịch vụ bảo vệ được cung cấp liên tục 24 giờ/ngày, 07 ngày/tuần (bao gồm ngày nghỉ, ngày lễ, Tết) theo phương án bố trí ca trực của Bên B.
Phương án bố trí các vị trí bảo vệ dự kiến như sau:

| STT | Bảo vệ | Hình thức trực | Nhiệm vụ chính |
|---|---|---|---|
| 1 | Trực chốt | 24 giờ/ngày | Kiểm soát người, phương tiện, vật tư, thiết bị ra vào công trường; ghi chép đầy đủ vào sổ theo dõi; giám sát an ninh, trật tự tại khu vực được phân công; phối hợp xử lý các tình huống phát sinh. |
| 2 | Ca trưởng (Tuần tra cơ động) | 24 giờ/ngày | Điều hành ca trực; tuần tra tại các vị trí có độ rủi ro cao 1 tiếng/1 lần; kiểm tra xe ra vào công trường (chụp ảnh biển số, trên/trong cabin, kiểm soát gầm xe, hàng hóa); kịp thời xử lý hoặc báo cáo Bên A và Bên B khi có vi phạm/sự cố. |

3. Tiêu chuẩn nhân viên bảo vệ: Có lý lịch rõ ràng, sức khỏe tốt, trung thực, được đào tạo nghiệp vụ bảo vệ và PCCC, trang bị đầy đủ đồng phục có phản quang, mũ bảo hộ, giày chống đinh và công cụ hỗ trợ theo quy định.
4. Trong quá trình thực hiện Hợp đồng, căn cứ nhu cầu thực tế của Dự án, Bên A có quyền đề nghị tăng hoặc giảm số lượng vị trí bảo vệ bằng văn bản hoặc Phụ lục Hợp đồng.

ĐIỀU 2: PHẠM VI DỊCH VỤ
1. Thực hiện các nhiệm vụ theo phương án bảo vệ Bên B lập và được Bên A chấp thuận.
2. Kiểm soát toàn bộ khu vực bảo vệ nhằm phòng ngừa sự cố cháy nổ, tổ chức bắt giữ trường hợp tẩu tán tài sản, xử lý kịp thời các tình huống khẩn cấp.
3. Kiểm tra, phát hiện các hành vi xâm phạm tài sản, sự lạm dụng hoặc phá hoại khu vực bảo vệ.

ĐIỀU 3: THỜI GIAN LÀM VIỆC VÀ BỐ TRÍ LỰC LƯỢNG BẢO VỆ
3.1. Bên B bố trí đầy đủ quân số theo từng ca trực, không bỏ vị trí; gửi trước danh sách nhân sự (họ tên, năm sinh, CCCD, ảnh, chức danh, SĐT) cho Bên A.
3.2. Khi Bên A yêu cầu thay đổi nhân viên không đạt yêu cầu, Bên B phải thay thế trong vòng 48 giờ (hoặc 04 giờ nếu bỏ trống vị trí/tình huống khẩn cấp).
3.3. Bên A đảm bảo các điều kiện làm việc tối thiểu (điện, nước, khu nghỉ ca, nhà vệ sinh, chiếu sáng).

ĐIỀU 4: QUYỀN LỢI CỦA CÁC BÊN
- Bên A có quyền không chấp nhận nhân viên vi phạm quy định, yêu cầu thay thế trong 48h và yêu cầu Bên B cung cấp hóa đơn, chứng từ hợp pháp.
- Bên B có quyền kiểm tra, lưu giữ người/phương tiện nghi vấn vi phạm theo quy định pháp luật và báo ngay cho lãnh đạo Bên A, Công an địa phương.

ĐIỀU 5: TRÁCH NHIỆM CỦA CÁC BÊN
- Bên A chỉ định Chỉ huy trưởng dự án tiếp nhận báo cáo; tạo điều kiện mặt bằng, ánh sáng, nội quy an toàn và thanh toán đúng hạn.
- Bên B duy trì an ninh trật tự 24/24; trang bị đầy đủ đồng phục, công cụ; kiểm soát 100% người và phương tiện ra vào công trường; chịu trách nhiệm bồi thường thiệt hại do lỗi trực tiếp của nhân viên Bên B.

ĐIỀU 6: TRÁCH NHIỆM CÓ ĐIỀU KIỆN CỦA BÊN B
Bên B chịu trách nhiệm bồi thường thiệt hại thực tế (có khấu trừ khấu hao) đối với tài sản đã được Bên A bàn giao bằng biên bản khi thiệt hại xảy ra trong phạm vi, thời gian trực và do lỗi trực tiếp của nhân viên Bên B; không chịu trách nhiệm trong trường hợp bất khả kháng hoặc khu vực Bên B không được tiếp cận.

ĐIỀU 7: THỜI HẠN HỢP ĐỒNG
1. Hợp đồng có hiệu lực {{TIEN_DO}} kể từ ngày ký.
2. Trường hợp một bên có nhu cầu chấm dứt hợp đồng phải thông báo bằng văn bản trước 15 ngày.

ĐIỀU 8: PHÍ DỊCH VỤ VÀ PHƯƠNG THỨC THANH TOÁN
1. Bên A đồng ý thanh toán cho Bên B phí dịch vụ trong một tháng dự kiến (2 chốt) như sau:

| STT | Vị trí | Kí hiệu | Số vị trí | Số giờ làm/ngày | Đơn giá (đ/tháng/vị trí) |
|---|---|---|---|---|---|
| 1 | Chốt 1 (2 bảo vệ) | A1 | 01-24h/24h | 24 | 23.000.000 |
| 2 | Chốt 2 (2 bảo vệ) | A2 | 01-24h/24h | 24 | 23.000.000 |
| Tổng thành tiền (Chưa VAT) | | | 02 vị trí 24h/24h | 48 | 46.000.000 |

Giá trên chưa bao gồm VAT. Tổng giá trị hợp đồng tạm tính: {{GIA_TRI_HD}}.
2. Thời gian thanh toán: Trong vòng 10 ngày làm việc kể từ ngày Bên A nhận đủ hồ sơ thanh toán hợp lệ (Đề nghị thanh toán, Biên bản xác nhận khối lượng, Hóa đơn GTGT hợp lệ).
3. Phương thức thanh toán: Chuyển khoản vào tài khoản {{STK_B}} tại {{NGAN_HANG_B}}, người thụ hưởng: {{BEN_B}}.

ĐIỀU 9: CHẤM DỨT HỢP ĐỒNG TRƯỚC THỜI HẠN
Bên A có quyền đơn phương chấm dứt nếu Bên B thiếu trách nhiệm gây thiệt hại lớn; Bên B có quyền đơn phương chấm dứt nếu Bên A chậm thanh toán quá 01 tháng phí dịch vụ. Trường hợp đơn phương chấm dứt không báo trước 15 ngày phải chịu phạt tương đương 01 tháng thực hiện hợp đồng.

ĐIỀU 10: ĐIỀU KHOẢN CHUNG
1. Hai bên tuân thủ quy định về bất khả kháng, bảo mật và không chiêu hồi nhân sự của nhau trong thời hạn hợp đồng và 06 tháng sau khi hết hiệu lực.
2. Mọi tranh chấp được giải quyết bằng thương lượng; nếu không thành sẽ đưa ra Tòa án có thẩm quyền tại Hà Nội giải quyết.
Hợp đồng này được lập thành 05 bản, Bên A giữ 04 bản, Bên B giữ 01 bản có giá trị pháp lý như nhau./.`,
    },
  ];
}

function escHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function formatVnd(val) {
  const num = Number(String(val ?? '').replace(/[^\d.-]/g, ''));
  if (!Number.isFinite(num) || num === 0) return '0 ₫';
  return `${num.toLocaleString('vi-VN')} ₫`;
}

function formatDateDdMmYyyy(isoOrStr) {
  if (!isoOrStr) {
    const d = new Date();
    return `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
  }
  const m = String(isoOrStr).match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return `${m[3]}/${m[2]}/${m[1]}`;
  return String(isoOrStr);
}

function formatDateVietnameseWords(isoOrStr) {
  const ddmmyyyy = formatDateDdMmYyyy(isoOrStr);
  const parts = ddmmyyyy.split('/');
  if (parts.length === 3) {
    return `ngày ${parts[0]} tháng ${parts[1]} năm ${parts[2]}`;
  }
  return ddmmyyyy;
}

function showToast(msg, type = 'info') {
  if (window.app && typeof window.app.showToast === 'function') {
    window.app.showToast(msg, type);
    return;
  }
  const colors = { success: '#059669', error: '#dc2626', warning: '#d97706', info: '#2563eb' };
  const el = document.createElement('div');
  el.style.cssText = `position:fixed; top:18px; right:18px; z-index:99999; padding:10px 16px; border-radius:8px; color:#fff; font-weight:600; font-size:0.85rem; background:${colors[type] || colors.info}; box-shadow:0 8px 24px rgba(0,0,0,0.2);`;
  el.textContent = msg;
  document.body.appendChild(el);
  setTimeout(() => el.remove(), 3200);
}

class LibraryContractsManager {
  constructor() {
    this.subTab = 'drafts'; // 'drafts' | 'templates'
    this.data = this.loadLocal();
    this.activeDraftId = this.data.drafts[0]?.id || null;
    this.activeTemplateId = this.data.templates[0]?.id || null;
    this.previewMode = 'preview'; // 'preview' | 'edit'
    this.searchTerm = '';
    this.cpmsPartnersCache = [];
  }

  loadLocal() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        return {
          templates: Array.isArray(parsed.templates) && parsed.templates.length > 0 ? parsed.templates : getDefaultTemplates(),
          drafts: Array.isArray(parsed.drafts) ? parsed.drafts : [],
        };
      }
    } catch (_) {}
    return { templates: getDefaultTemplates(), drafts: [] };
  }

  saveLocal() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(this.data));
    } catch (err) {
      console.warn('Lưu library_contracts thất bại:', err);
    }
  }

  async syncToDrive(silent = true) {
    if (!gdrive.isSignedIn()) {
      if (!silent) showToast('Vui lòng đăng nhập Google Drive trước khi đồng bộ.', 'warning');
      return false;
    }
    try {
      const folderId = await gdrive.ensureFolderPath(['04_ThuVien', 'HopDong']);
      await gdrive.saveJsonFile(DRIVE_FILE_NAME, {
        updatedAt: new Date().toISOString(),
        templates: this.data.templates,
        drafts: this.data.drafts,
      }, folderId);
      if (!silent) showToast('Đã đồng bộ kho Hợp đồng lên Google Drive!', 'success');
      return true;
    } catch (err) {
      if (!silent) showToast(`Lỗi đồng bộ Drive: ${err.message}`, 'error');
      return false;
    }
  }

  async pullFromDrive() {
    if (!gdrive.isSignedIn()) {
      showToast('Vui lòng đăng nhập Google Drive để tải dữ liệu.', 'warning');
      return;
    }
    try {
      const folderId = await gdrive.ensureFolderPath(['04_ThuVien', 'HopDong']);
      const files = await gdrive.listFolderContents(folderId);
      const target = (files || []).find((f) => f.name === DRIVE_FILE_NAME);
      if (!target) {
        showToast('Chưa có dữ liệu Hợp đồng thư viện trên Drive.', 'info');
        return;
      }
      const remote = await gdrive.readJsonFile(target.id);
      if (remote && (Array.isArray(remote.templates) || Array.isArray(remote.drafts))) {
        if (Array.isArray(remote.templates) && remote.templates.length > 0) this.data.templates = remote.templates;
        if (Array.isArray(remote.drafts)) this.data.drafts = remote.drafts;
        this.activeDraftId = this.data.drafts[0]?.id || null;
        this.activeTemplateId = this.data.templates[0]?.id || null;
        this.saveLocal();
        showToast('Đã tải dữ liệu Hợp đồng từ Google Drive!', 'success');
      }
    } catch (err) {
      showToast(`Lỗi tải từ Drive: ${err.message}`, 'error');
    }
  }

  async getProjectDefaults() {
    let projectName = '';
    let location = '';
    let companyA = 'Công ty Cổ phần Đầu tư Xây dựng và Kỹ thuật VNCN E&C';
    let addressA = '';
    let taxA = '';
    let repA = '';
    let roleA = 'Tổng Giám đốc';
    let bankAccountA = '';
    let bankNameA = '';

    try {
      const projects = await db.getAll('projects');
      const curPrj = projects.find((p) => p.id === db.activeProjectId) || projects[0];
      if (curPrj) {
        projectName = curPrj.name || curPrj.code || '';
        location = curPrj.location || '';
      }
      const contracts = await db.getAll('contracts');
      const prjContracts = curPrj ? contracts.filter((c) => c.project_id === curPrj.id) : contracts;
      const groupBRoot = prjContracts.find((c) => c.group === 'B' && !c.parent_id);
      const groupARoot = prjContracts.find((c) => c.group === 'A' && !c.parent_id);
      if (groupBRoot) {
        companyA = groupBRoot.company_a || companyA;
        taxA = groupBRoot.tax_code_a || '';
        repA = groupBRoot.rep_a || '';
      } else if (groupARoot) {
        companyA = groupARoot.company_b || companyA;
        taxA = groupARoot.tax_code || '';
        repA = groupARoot.rep_b || '';
        bankAccountA = groupARoot.bank_account || '';
        bankNameA = groupARoot.bank_name || '';
      }
    } catch (_) {}

    return { projectName, location, companyA, addressA, taxA, repA, roleA, bankAccountA, bankNameA };
  }

  async loadCpmsPartners() {
    try {
      const contracts = await db.getAll('contracts');
      const map = new Map();
      (contracts || []).forEach((c) => {
        const isGroupA = c.group === 'A';
        const name = String(isGroupA ? (c.company_a || '') : (c.company_b || '')).trim();
        if (!name) return;
        const tax = String(isGroupA ? (c.tax_code_a || '') : (c.tax_code || '')).trim();
        const key = `${name.toLowerCase()}|${tax}`;
        if (!map.has(key)) {
          map.set(key, {
            name,
            tax,
            rep: String(isGroupA ? (c.rep_a || '') : (c.rep_b || '')).trim(),
            bankAccount: String(isGroupA ? '' : (c.bank_account || '')).trim(),
            bankName: String(isGroupA ? '' : (c.bank_name || '')).trim(),
            code: String(isGroupA ? (c.code_a || '') : (c.code_b || c.company_code || '')).trim(),
            scope: String(c.scope_of_work || '').trim(),
          });
        }
      });
      this.cpmsPartnersCache = Array.from(map.values()).sort((a, b) => a.name.localeCompare(b.name, 'vi'));
    } catch (_) {
      this.cpmsPartnersCache = [];
    }
    return this.cpmsPartnersCache;
  }

  async createNewDraft(templateId = null) {
    const tpl = this.data.templates.find((t) => t.id === templateId) || this.data.templates[0];
    const def = await this.getProjectDefaults();
    const todayIso = new Date().toISOString().slice(0, 10);
    const seq = String(this.data.drafts.length + 1).padStart(2, '0');
    const draft = {
      id: `DRAFT-${Date.now()}`,
      templateId: tpl?.id || '',
      title: `Hợp đồng mới #${seq}`,
      contractNo: `${seq}/${new Date().getFullYear()}/HĐKT/EC`,
      signDate: todayIso,
      projectName: def.projectName,
      location: def.location,
      scope: '',
      contractValue: 0,
      duration: 'Theo tiến độ dự án',
      warranty: '12 tháng',
      companyA: def.companyA,
      addressA: def.addressA,
      taxA: def.taxA,
      phoneA: '',
      repA: def.repA,
      roleA: def.roleA,
      bankAccountA: def.bankAccountA,
      bankNameA: def.bankNameA,
      companyB: '',
      addressB: '',
      taxB: '',
      phoneB: '',
      repB: '',
      roleB: 'Giám đốc',
      bankAccountB: '',
      bankNameB: '',
      customBody: '',
      updatedAt: new Date().toISOString(),
    };
    this.data.drafts.unshift(draft);
    this.activeDraftId = draft.id;
    this.previewMode = 'preview';
    this.saveLocal();
    return draft;
  }

  mergeTemplate(draft) {
    if (!draft) return '';
    if (draft.customBody && draft.customBody.trim()) return draft.customBody;
    const tpl = this.data.templates.find((t) => t.id === draft.templateId) || this.data.templates[0];
    let text = String(tpl?.body || '');
    const map = {
      '{{SO_HD}}': draft.contractNo || '....../HĐKT',
      '{{NGAY_KY}}': formatDateDdMmYyyy(draft.signDate),
      '{{NGAY_KY_CHU}}': formatDateVietnameseWords(draft.signDate),
      '{{TEN_DU_AN}}': draft.projectName || '........................',
      '{{DIA_DIEM}}': draft.location || '........................',
      '{{PHAM_VI}}': draft.scope || '........................',
      '{{GIA_TRI_HD}}': formatVnd(draft.contractValue),
      '{{TIEN_DO}}': draft.duration || '........................',
      '{{BAO_HANH}}': draft.warranty || '12 tháng',
      '{{BEN_A}}': draft.companyA || '........................',
      '{{DIA_CHI_A}}': draft.addressA || '........................',
      '{{MST_A}}': draft.taxA || '........................',
      '{{DIEN_THOAI_A}}': draft.phoneA || '........................',
      '{{DAI_DIEN_A}}': draft.repA || '........................',
      '{{CHUC_VU_A}}': draft.roleA || '........................',
      '{{STK_A}}': draft.bankAccountA || '........................',
      '{{NGAN_HANG_A}}': draft.bankNameA || '........................',
      '{{BEN_B}}': draft.companyB || '........................',
      '{{DIA_CHI_B}}': draft.addressB || '........................',
      '{{MST_B}}': draft.taxB || '........................',
      '{{DIEN_THOAI_B}}': draft.phoneB || '........................',
      '{{DAI_DIEN_B}}': draft.repB || '........................',
      '{{CHUC_VU_B}}': draft.roleB || '........................',
      '{{STK_B}}': draft.bankAccountB || '........................',
      '{{NGAN_HANG_B}}': draft.bankNameB || '........................',
    };
    Object.entries(map).forEach(([k, v]) => {
      text = text.split(k).join(v);
    });
    return text;
  }

  renderMarkdownTable(tableLines) {
    const parseCells = (row) =>
      row
        .trim()
        .replace(/^\|/, '')
        .replace(/\|$/, '')
        .split('|')
        .map((c) => c.trim());

    const rows = tableLines.map(parseCells);
    if (rows.length < 2) return '';
    const isSep = rows[1].every((c) => /^:?-{2,}:?$/.test(c.replace(/\s+/g, '')));
    const headerRow = rows[0];
    const bodyRows = isSep ? rows.slice(2) : rows.slice(1);

    const thHtml = headerRow
      .map((c) => `<th style="border:1px solid #1e293b; padding:6px 8px; background:#f8fafc; font-weight:700; text-align:center; vertical-align:middle;">${escHtml(c)}</th>`)
      .join('');

    const trHtml = bodyRows
      .map((r) => {
        const isSumRow = r.some((c) => /^(tổng|cộng)/i.test(c));
        const tds = headerRow
          .map((_, idx) => {
            const val = r[idx] ?? '';
            const isShortCenter = val.length <= 16 && (/^\d+([.,]\d+)?$/.test(val) || /^A\d+$/i.test(val) || /^\d{2}-/.test(val));
            const align = isShortCenter ? 'center' : (isSumRow && idx === 0 ? 'center' : 'left');
            return `<td style="border:1px solid #1e293b; padding:6px 8px; text-align:${align}; vertical-align:top; ${isSumRow ? 'font-weight:700;' : ''}">${escHtml(val)}</td>`;
          })
          .join('');
        return `<tr>${tds}</tr>`;
      })
      .join('');

    return `<table data-bordered="1" style="width:100%; border-collapse:collapse; margin:10px 0; font-size:11pt;"><thead><tr>${thHtml}</tr></thead><tbody>${trHtml}</tbody></table>`;
  }

  isHtmlContent(str) {
    return /<(p|div|table|tr|td|th|ul|ol|li|b|strong|i|em|u|h[1-6]|br|span)\b/i.test(String(str || ''));
  }

  plainTextToHtmlBody(text) {
    const rawLines = String(text || '').split(/\r?\n/);
    const chunks = [];
    for (let i = 0; i < rawLines.length; i++) {
      const line = rawLines[i];
      if (line.trim().startsWith('|') && line.trim().includes('|', 1)) {
        const tblLines = [];
        while (i < rawLines.length && rawLines[i].trim().startsWith('|')) {
          tblLines.push(rawLines[i]);
          i++;
        }
        i--;
        chunks.push(this.renderMarkdownTable(tblLines));
        continue;
      }
      const t = line.trim();
      if (!t) {
        chunks.push('<div><br></div>');
      } else if (/^(CỘNG HÒA|CỘNG HOÀ|Độc lập)/i.test(t)) {
        chunks.push(`<div style="text-align:center; font-weight:bold;">${escHtml(t)}</div>`);
      } else if (i === 0 || /^(HỢP ĐỒNG|PHỤ LỤC HỢP ĐỒNG)/.test(t)) {
        chunks.push(`<div style="text-align:center; font-weight:bold; font-size:14pt; margin:8px 0 4px;">${escHtml(t)}</div>`);
      } else if (/^Số:/.test(t)) {
        chunks.push(`<div style="text-align:center; font-style:italic; font-weight:bold; margin-bottom:10px;">${escHtml(t)}</div>`);
      } else if (/^(ĐIỀU\s+\d+|BÊN\s+)/.test(t)) {
        chunks.push(`<div style="font-weight:bold; margin-top:10px; margin-bottom:4px;">${escHtml(t)}</div>`);
      } else if (/^Căn cứ\s+/i.test(t)) {
        chunks.push(`<div style="font-style:italic; text-align:justify; margin-bottom:3px;">${escHtml(t)}</div>`);
      } else {
        chunks.push(`<div style="text-align:justify; margin-bottom:4px;">${escHtml(t)}</div>`);
      }
    }
    return chunks.join('');
  }

  toEditorHtml(rawBody) {
    const s = String(rawBody || '');
    if (!s.trim()) return '<div><br></div>';
    return this.isHtmlContent(s) ? s : this.plainTextToHtmlBody(s);
  }

  renderRichToolbarHtml(scopeId) {
    const btnCls = 'button button-outline button-sm rtf-cmd-btn';
    const btnSty = 'padding:3px 7px; font-size:0.76rem; min-width:28px; height:28px;';
    return `
      <div class="rtf-toolbar" data-rtf-scope="${escHtml(scopeId)}" style="display:flex; flex-wrap:wrap; align-items:center; gap:4px; padding:6px 8px; background:var(--bg-card-subtle); border:1px solid var(--border); border-bottom:none; border-radius:8px 8px 0 0;">
        <select class="form-control rtf-font-size" data-rtf-scope="${escHtml(scopeId)}" title="Cỡ chữ" style="width:auto; height:28px; padding:2px 6px; font-size:0.76rem;">
          <option value="2">10pt</option>
          <option value="3" selected>12pt</option>
          <option value="4">14pt</option>
          <option value="5">18pt</option>
          <option value="6">24pt</option>
        </select>
        <span style="width:1px; height:18px; background:var(--border); margin:0 2px;"></span>
        <button type="button" class="${btnCls}" data-cmd="bold" title="In đậm (Ctrl+B)" style="${btnSty}"><b>B</b></button>
        <button type="button" class="${btnCls}" data-cmd="italic" title="In nghiêng (Ctrl+I)" style="${btnSty}"><i>I</i></button>
        <button type="button" class="${btnCls}" data-cmd="underline" title="Gạch chân (Ctrl+U)" style="${btnSty}"><u>U</u></button>
        <input type="color" class="rtf-fore-color" data-rtf-scope="${escHtml(scopeId)}" value="#0f172a" title="Màu chữ" style="width:28px; height:28px; padding:1px; border:1px solid var(--border); border-radius:5px; cursor:pointer; background:transparent;">
        <span style="width:1px; height:18px; background:var(--border); margin:0 2px;"></span>
        <button type="button" class="${btnCls}" data-cmd="justifyLeft" title="Căn trái" style="${btnSty}"><i class="fa-solid fa-align-left"></i></button>
        <button type="button" class="${btnCls}" data-cmd="justifyCenter" title="Căn giữa" style="${btnSty}"><i class="fa-solid fa-align-center"></i></button>
        <button type="button" class="${btnCls}" data-cmd="justifyRight" title="Căn phải" style="${btnSty}"><i class="fa-solid fa-align-right"></i></button>
        <button type="button" class="${btnCls}" data-cmd="justifyFull" title="Căn đều hai bên" style="${btnSty}"><i class="fa-solid fa-align-justify"></i></button>
        <span style="width:1px; height:18px; background:var(--border); margin:0 2px;"></span>
        <button type="button" class="${btnCls}" data-cmd="insertUnorderedList" title="Danh sách gạch đầu dòng" style="${btnSty}"><i class="fa-solid fa-list-ul"></i></button>
        <button type="button" class="${btnCls}" data-cmd="insertOrderedList" title="Danh sách đánh số" style="${btnSty}"><i class="fa-solid fa-list-ol"></i></button>
        <button type="button" class="${btnCls}" data-cmd="outdent" title="Giảm thụt lề" style="${btnSty}"><i class="fa-solid fa-outdent"></i></button>
        <button type="button" class="${btnCls}" data-cmd="indent" title="Tăng thụt lề" style="${btnSty}"><i class="fa-solid fa-indent"></i></button>
        <span style="width:1px; height:18px; background:var(--border); margin:0 2px;"></span>
        <button type="button" class="button button-outline button-sm rtf-insert-table" data-rtf-scope="${escHtml(scopeId)}" title="Chèn bảng mới (có kẻ viền)" style="padding:3px 8px; height:28px; font-size:0.75rem; color:#0284c7; border-color:#7dd3fc;"><i class="fa-solid fa-table"></i> + Bảng</button>
        <button type="button" class="button button-outline button-sm rtf-toggle-border" data-rtf-scope="${escHtml(scopeId)}" title="Bật / Tắt kẻ viền cho bảng đang chọn" style="padding:3px 8px; height:28px; font-size:0.74rem;"><i class="fa-solid fa-border-all"></i> Kẻ viền</button>
        <button type="button" class="button button-outline button-sm rtf-add-row" data-rtf-scope="${escHtml(scopeId)}" title="Thêm dòng vào bảng đang chọn" style="padding:3px 7px; height:28px; font-size:0.73rem;">+ Dòng</button>
        <button type="button" class="button button-outline button-sm rtf-add-col" data-rtf-scope="${escHtml(scopeId)}" title="Thêm cột vào bảng đang chọn" style="padding:3px 7px; height:28px; font-size:0.73rem;">+ Cột</button>
        <button type="button" class="button button-outline button-sm rtf-del-row" data-rtf-scope="${escHtml(scopeId)}" title="Xóa dòng đang chọn trong bảng" style="padding:3px 7px; height:28px; font-size:0.73rem; color:#dc2626;">- Dòng</button>
        <span style="width:1px; height:18px; background:var(--border); margin:0 2px;"></span>
        <button type="button" class="${btnCls}" data-cmd="undo" title="Hoàn tác" style="${btnSty}"><i class="fa-solid fa-rotate-left"></i></button>
        <button type="button" class="${btnCls}" data-cmd="redo" title="Làm lại" style="${btnSty}"><i class="fa-solid fa-rotate-right"></i></button>
        <button type="button" class="${btnCls}" data-cmd="removeFormat" title="Xóa định dạng chữ" style="${btnSty}"><i class="fa-solid fa-eraser"></i></button>
      </div>
    `;
  }

  sanitizeWordPasteHtml(rawHtml) {
    let html = String(rawHtml || '');
    const fragMatch = html.match(/<!--StartFragment-->([\s\S]*?)<!--EndFragment-->/i);
    if (fragMatch) html = fragMatch[1];

    const doc = new DOMParser().parseFromString(`<div>${html}</div>`, 'text/html');
    const root = doc.body.firstElementChild;
    if (!root) return '';

    root.querySelectorAll('style, script, meta, link, title, xml').forEach((el) => el.remove());

    // Loại bỏ các thẻ rác o:p của Office nhưng giữ nội dung
    root.querySelectorAll('*').forEach((el) => {
      const tag = el.tagName.toLowerCase();
      if (tag.includes(':')) {
        const parent = el.parentNode;
        while (el.firstChild) parent.insertBefore(el.firstChild, el);
        el.remove();
        return;
      }

      el.removeAttribute('class');

      if (tag === 'table') {
        const rawBorderAttr = el.getAttribute('border');
        const cells = Array.from(el.querySelectorAll('td, th'));
        const hasCellBorder = cells.some((c) => {
          const st = c.getAttribute('style') || '';
          const bMatch = st.match(/border(?:-(?:top|right|bottom|left))?\s*:\s*([^;]+)/i);
          if (!bMatch) return false;
          const val = bMatch[1].trim().toLowerCase();
          return val && !/^none\b|^0(?:px|pt)?\b/.test(val);
        });
        const isBordered = (rawBorderAttr && rawBorderAttr !== '0') || hasCellBorder;
        el.removeAttribute('border');
        el.removeAttribute('cellspacing');
        el.removeAttribute('cellpadding');
        el.removeAttribute('width');
        el.setAttribute('data-bordered', isBordered ? '1' : '0');
        el.setAttribute('style', 'width:100%; border-collapse:collapse; margin:8px 0;');
        return;
      }

      // Chỉ giữ các style định dạng cốt lõi, bỏ sạch mso-* và font-family/background rác
      const safeStyles = [];
      const rawStyle = el.getAttribute('style') || '';
      const getProp = (prop) => {
        const m = rawStyle.match(new RegExp(`(?:^|;)\\s*${prop}\\s*:\\s*([^;]+)`, 'i'));
        return m ? m[1].trim() : '';
      };

      const align = getProp('text-align') || el.getAttribute('align');
      if (align && /^(left|center|right|justify)$/i.test(align)) {
        safeStyles.push(`text-align:${align.toLowerCase()}`);
      } else if (/^(p|div|h[1-6])$/i.test(tag)) {
        safeStyles.push('text-align:left');
      }

      const fw = getProp('font-weight');
      if (fw) {
        safeStyles.push(`font-weight:${fw}`);
      } else if (/^(p|div)$/i.test(tag)) {
        safeStyles.push('font-weight:normal');
      }

      const fs = getProp('font-style');
      if (fs && /italic/i.test(fs)) safeStyles.push('font-style:italic');

      const td = getProp('text-decoration');
      if (td && /underline/i.test(td)) safeStyles.push('text-decoration:underline');

      const ml = getProp('margin-left');
      if (ml && !/^0(px|pt|cm|in)?$/i.test(ml)) safeStyles.push(`margin-left:${ml}`);

      const ti = getProp('text-indent');
      if (ti && !/^0(px|pt|cm|in)?$/i.test(ti)) safeStyles.push(`text-indent:${ti}`);

      if (tag === 'td' || tag === 'th') {
        const table = el.closest('table');
        const bordered = table?.getAttribute('data-bordered') === '1';
        safeStyles.push(bordered ? 'border:1px solid #1e293b; padding:6px 8px; vertical-align:top' : 'border:none; padding:4px 6px; vertical-align:top');
      }

      el.removeAttribute('align');
      if (safeStyles.length > 0) el.setAttribute('style', safeStyles.join('; ') + ';');
      else el.removeAttribute('style');
    });

    return root.innerHTML;
  }

  bindRichEditor(root, scopeId, editorEl, onHtmlChange) {
    if (!editorEl) return;
    let savedRange = null;
    const saveSelection = () => {
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0) {
        const rng = sel.getRangeAt(0);
        if (editorEl.contains(rng.commonAncestorContainer)) {
          savedRange = rng.cloneRange();
        }
      }
    };
    const restoreSelection = () => {
      editorEl.focus();
      if (savedRange) {
        const sel = window.getSelection();
        sel.removeAllRanges();
        sel.addRange(savedRange);
      }
    };
    const insertHtml = (html) => {
      restoreSelection();
      document.execCommand('insertHTML', false, html);
      saveSelection();
      onHtmlChange(editorEl.innerHTML);
    };

    editorEl.addEventListener('keyup', saveSelection);
    editorEl.addEventListener('mouseup', saveSelection);
    editorEl.addEventListener('blur', saveSelection);
    editorEl.addEventListener('input', () => {
      saveSelection();
      onHtmlChange(editorEl.innerHTML);
    });
    editorEl.addEventListener('paste', (e) => {
      const htmlData = e.clipboardData?.getData('text/html');
      if (!htmlData) return;
      e.preventDefault();
      const cleaned = this.sanitizeWordPasteHtml(htmlData);
      if (!cleaned) return;
      const sel = window.getSelection();
      const selectedText = sel ? sel.toString() : '';
      const allText = (editorEl.innerText || '').trim();
      const isReplacingAll = !allText || (selectedText && selectedText.trim().length >= allText.length - 2);
      if (isReplacingAll) {
        editorEl.innerHTML = cleaned;
      } else {
        document.execCommand('insertHTML', false, cleaned);
      }
      saveSelection();
      onHtmlChange(editorEl.innerHTML);
    });

    const toolbar = root.querySelector(`.rtf-toolbar[data-rtf-scope="${scopeId}"]`);
    if (!toolbar) return;

    toolbar.querySelectorAll('.rtf-cmd-btn').forEach((btn) => {
      btn.addEventListener('mousedown', (e) => e.preventDefault());
      btn.addEventListener('click', () => {
        restoreSelection();
        const cmd = btn.getAttribute('data-cmd');
        if (cmd) document.execCommand(cmd, false, null);
        saveSelection();
        onHtmlChange(editorEl.innerHTML);
      });
    });

    toolbar.querySelector('.rtf-font-size')?.addEventListener('change', (e) => {
      restoreSelection();
      document.execCommand('fontSize', false, e.target.value);
      saveSelection();
      onHtmlChange(editorEl.innerHTML);
    });

    toolbar.querySelector('.rtf-fore-color')?.addEventListener('input', (e) => {
      restoreSelection();
      document.execCommand('foreColor', false, e.target.value);
      saveSelection();
      onHtmlChange(editorEl.innerHTML);
    });

    toolbar.querySelector('.rtf-insert-table')?.addEventListener('mousedown', (e) => e.preventDefault());
    toolbar.querySelector('.rtf-insert-table')?.addEventListener('click', () => {
      const dim = prompt('Nhập kích thước bảng (Số dòng x Số cột), ví dụ: 4x5', '4x5');
      if (!dim) return;
      const m = dim.trim().match(/^(\d+)\s*[xX*×,]\s*(\d+)$/);
      const rows = Math.min(30, Math.max(1, m ? Number(m[1]) : 4));
      const cols = Math.min(12, Math.max(1, m ? Number(m[2]) : 5));
      let thead = '<tr>';
      for (let c = 1; c <= cols; c++) {
        thead += `<th style="border:1px solid #1e293b; padding:6px 8px; background:#f8fafc; font-weight:700; text-align:center;">Cột ${c}</th>`;
      }
      thead += '</tr>';
      let tbody = '';
      for (let r = 1; r < rows; r++) {
        tbody += '<tr>';
        for (let c = 1; c <= cols; c++) {
          tbody += `<td style="border:1px solid #1e293b; padding:6px 8px;">&nbsp;</td>`;
        }
        tbody += '</tr>';
      }
      insertHtml(`<table data-bordered="1" style="width:100%; border-collapse:collapse; margin:10px 0; font-size:11pt;"><thead>${thead}</thead><tbody>${tbody}</tbody></table><div><br></div>`);
    });

    const getCurrentTableCell = () => {
      const sel = window.getSelection();
      let node = sel?.anchorNode || savedRange?.startContainer;
      while (node && node !== editorEl) {
        if (node.nodeName === 'TD' || node.nodeName === 'TH') return node;
        node = node.parentNode;
      }
      return null;
    };

    toolbar.querySelector('.rtf-toggle-border')?.addEventListener('mousedown', (e) => e.preventDefault());
    toolbar.querySelector('.rtf-toggle-border')?.addEventListener('click', () => {
      const cell = getCurrentTableCell();
      const table = cell?.closest('table');
      if (!table) {
        showToast('Hãy đặt con trỏ vào trong bảng muốn bật/tắt kẻ viền.', 'warning');
        return;
      }
      const firstCell = table.querySelector('td, th');
      const curAttr = table.getAttribute('data-bordered');
      const hasInlineBorder = firstCell && firstCell.style.border && !/none|0px/i.test(firstCell.style.border);
      const isCurrentlyBordered = curAttr === '1' || (curAttr !== '0' && (hasInlineBorder || table.getAttribute('border') === '1'));
      const nextBordered = !isCurrentlyBordered;

      table.setAttribute('data-bordered', nextBordered ? '1' : '0');
      if (nextBordered) {
        table.style.borderCollapse = 'collapse';
        table.removeAttribute('border');
        table.querySelectorAll('td, th').forEach((c) => {
          c.style.border = '1px solid #1e293b';
          if (!c.style.padding) c.style.padding = '6px 8px';
        });
        showToast('Đã bật kẻ viền cho bảng.', 'success');
      } else {
        table.removeAttribute('border');
        table.style.border = 'none';
        table.querySelectorAll('td, th').forEach((c) => {
          c.style.border = 'none';
        });
        showToast('Đã tắt kẻ viền (ẩn viền khi xuất bản in).', 'info');
      }
      onHtmlChange(editorEl.innerHTML);
    });

    toolbar.querySelector('.rtf-add-row')?.addEventListener('mousedown', (e) => e.preventDefault());
    toolbar.querySelector('.rtf-add-row')?.addEventListener('click', () => {
      const cell = getCurrentTableCell();
      const tr = cell?.closest('tr');
      const table = tr?.closest('table');
      if (!tr || !table) {
        showToast('Hãy đặt con trỏ vào trong một ô của bảng trước.', 'warning');
        return;
      }
      const newTr = document.createElement('tr');
      for (let i = 0; i < tr.cells.length; i++) {
        const td = document.createElement('td');
        td.style.cssText = 'border:1px solid #1e293b; padding:6px 8px;';
        td.innerHTML = '&nbsp;';
        newTr.appendChild(td);
      }
      tr.parentNode.insertBefore(newTr, tr.nextSibling);
      onHtmlChange(editorEl.innerHTML);
    });

    toolbar.querySelector('.rtf-add-col')?.addEventListener('mousedown', (e) => e.preventDefault());
    toolbar.querySelector('.rtf-add-col')?.addEventListener('click', () => {
      const cell = getCurrentTableCell();
      const table = cell?.closest('table');
      if (!table) {
        showToast('Hãy đặt con trỏ vào trong một ô của bảng trước.', 'warning');
        return;
      }
      Array.from(table.rows).forEach((row, rIdx) => {
        const el = document.createElement(rIdx === 0 && row.cells[0]?.nodeName === 'TH' ? 'th' : 'td');
        el.style.cssText = rIdx === 0 && el.nodeName === 'TH'
          ? 'border:1px solid #1e293b; padding:6px 8px; background:#f8fafc; font-weight:700; text-align:center;'
          : 'border:1px solid #1e293b; padding:6px 8px;';
        el.innerHTML = el.nodeName === 'TH' ? 'Cột mới' : '&nbsp;';
        row.appendChild(el);
      });
      onHtmlChange(editorEl.innerHTML);
    });

    toolbar.querySelector('.rtf-del-row')?.addEventListener('mousedown', (e) => e.preventDefault());
    toolbar.querySelector('.rtf-del-row')?.addEventListener('click', () => {
      const cell = getCurrentTableCell();
      const tr = cell?.closest('tr');
      const table = tr?.closest('table');
      if (!tr || !table) {
        showToast('Hãy đặt con trỏ vào dòng cần xóa trong bảng.', 'warning');
        return;
      }
      if (table.rows.length <= 1) table.remove();
      else tr.remove();
      onHtmlChange(editorEl.innerHTML);
    });

    return { insertHtml };
  }

  buildPrintableHtml(draft) {
    const bodyText = this.mergeTemplate(draft);
    const hasCustomMotto = /CỘNG HÒA XÃ HỘI|CỘNG HOÀ XÃ HỘI/i.test(bodyText);
    const hasCustomSign = /ĐẠI DIỆN BÊN A/i.test(bodyText);
    const bodyHtml = this.isHtmlContent(bodyText) ? bodyText : this.plainTextToHtmlBody(bodyText);

    const mottoHtml = hasCustomMotto
      ? ''
      : `<div style="text-align:center; font-weight:700; font-size:12pt;">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</div>
         <div style="text-align:center; font-weight:700; font-size:12pt; text-decoration:underline; margin-bottom:14px;">Độc lập - Tự do - Hạnh phúc</div>`;

    const signHtml = hasCustomSign
      ? ''
      : `<table style="width:100%; border-collapse:collapse; margin-top:26px;">
          <tr>
            <td style="width:50%; text-align:center; vertical-align:top; border:none;">
              <div style="font-weight:700;">ĐẠI DIỆN BÊN A</div>
              <div style="font-style:italic; font-size:10.5pt; color:#475569;">(Ký, ghi rõ họ tên và đóng dấu)</div>
              <div style="height:64px;"></div>
              <div style="font-weight:700;">${escHtml(draft.repA || '')}</div>
            </td>
            <td style="width:50%; text-align:center; vertical-align:top; border:none;">
              <div style="font-weight:700;">ĐẠI DIỆN BÊN B</div>
              <div style="font-style:italic; font-size:10.5pt; color:#475569;">(Ký, ghi rõ họ tên và đóng dấu)</div>
              <div style="height:64px;"></div>
              <div style="font-weight:700;">${escHtml(draft.repB || '')}</div>
            </td>
          </tr>
        </table>`;

    return `
      <div style="font-family:'Times New Roman', serif; font-size:12pt; color:#0f172a; line-height:1.5;">
        <style>
          .lib-doc-body table { width: 100%; border-collapse: collapse; margin: 8px 0; }
          .lib-doc-body th, .lib-doc-body td { padding: 4px 6px; vertical-align: top; }
          .lib-doc-body table[data-bordered="1"] th,
          .lib-doc-body table[data-bordered="1"] td,
          .lib-doc-body table[border="1"] th,
          .lib-doc-body table[border="1"] td { border: 1px solid #1e293b; padding: 6px 8px; }
          .lib-doc-body table[data-bordered="1"] th { background: #f8fafc; font-weight: 700; text-align: center; }
          .lib-doc-body table[data-bordered="0"] th,
          .lib-doc-body table[data-bordered="0"] td { border: none !important; }
        </style>
        ${mottoHtml}
        <div class="lib-doc-body">${bodyHtml}</div>
        ${signHtml}
      </div>
    `;
  }

  exportDraftToWord(draft) {
    if (!draft) return;
    const html = `<!DOCTYPE html>
<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
<head><meta charset="utf-8"><title>${escHtml(draft.contractNo || 'HopDong')}</title>
<style>@page { size: A4; margin: 2cm 2cm 2cm 2.5cm; } body { font-family: "Times New Roman", serif; }</style>
</head><body>${this.buildPrintableHtml(draft)}</body></html>`;
    const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    const safeNo = String(draft.contractNo || draft.title || 'HopDong').replace(/[\\/:*?"<>|]/g, '_');
    a.href = url;
    a.download = `${safeNo}.doc`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast(`Đã xuất file Word: ${safeNo}.doc`, 'success');
  }

  printDraftToPdf(draft) {
    if (!draft) return;
    const win = window.open('', '_blank', 'width=900,height=750');
    if (!win) {
      showToast('Trình duyệt đang chặn cửa sổ bật lên (Popup). Vui lòng cho phép để in/xuất PDF.', 'warning');
      return;
    }
    win.document.write(`<!DOCTYPE html><html><head><meta charset="utf-8"><title>${escHtml(draft.contractNo || 'HopDong')}</title>
      <style>@page { size: A4; margin: 20mm 18mm 20mm 22mm; } body { margin:0; padding:12px; background:#fff; }</style>
      </head><body>${this.buildPrintableHtml(draft)}</body></html>`);
    win.document.close();
    win.focus();
    setTimeout(() => win.print(), 300);
  }

  async render(root) {
    if (!root) return;
    if (this.data.drafts.length === 0 && this.subTab === 'drafts') {
      await this.createNewDraft();
    }

    const activeDraft = this.data.drafts.find((d) => d.id === this.activeDraftId) || this.data.drafts[0] || null;
    const activeTpl = this.data.templates.find((t) => t.id === this.activeTemplateId) || this.data.templates[0] || null;

    root.innerHTML = `
      <div class="card" style="padding:14px 16px; margin-bottom:12px; display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:10px;">
        <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
          <button type="button" class="button button-sm ${this.subTab === 'drafts' ? 'button-primary' : 'button-outline'}" data-lib-contract-sub="drafts">
            <i class="fa-solid fa-file-signature"></i> Soạn &amp; Quản lý Hợp đồng (${this.data.drafts.length})
          </button>
          <button type="button" class="button button-sm ${this.subTab === 'templates' ? 'button-primary' : 'button-outline'}" data-lib-contract-sub="templates">
            <i class="fa-solid fa-layer-group"></i> Kho Mẫu Hợp đồng (${this.data.templates.length})
          </button>
        </div>
        <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
          <button type="button" id="btn-lib-ctr-pull-drive" class="button button-outline button-sm" title="Tải kho mẫu &amp; hợp đồng từ Google Drive">
            <i class="fa-solid fa-cloud-arrow-down" style="color:#0284c7;"></i> Tải từ Drive
          </button>
          <button type="button" id="btn-lib-ctr-push-drive" class="button button-outline button-sm" title="Lưu kho mẫu &amp; hợp đồng lên Google Drive">
            <i class="fa-solid fa-cloud-arrow-up" style="color:#059669;"></i> Đồng bộ Drive
          </button>
        </div>
      </div>

      ${this.subTab === 'drafts' ? this.renderDraftsView(activeDraft) : this.renderTemplatesView(activeTpl)}
    `;

    this.bindEvents(root, activeDraft, activeTpl);
  }

  renderDraftsView(activeDraft) {
    const q = this.searchTerm.trim().toLowerCase();
    const filteredDrafts = this.data.drafts.filter((d) => {
      if (!q) return true;
      return `${d.contractNo} ${d.title} ${d.companyB} ${d.scope}`.toLowerCase().includes(q);
    });

    return `
      <div style="display:grid; grid-template-columns: minmax(260px, 310px) 1fr; gap:14px; align-items:start;">
        <!-- Cột trái: Danh sách hợp đồng đã soạn -->
        <div class="card" style="padding:12px; display:flex; flex-direction:column; gap:10px;">
          <button type="button" id="btn-lib-ctr-new-draft" class="button button-primary button-sm" style="width:100%;">
            <i class="fa-solid fa-plus"></i> Tạo Hợp đồng mới
          </button>
          <input type="text" id="inp-lib-ctr-search" class="form-control" placeholder="Tìm số HĐ, đối tác, phạm vi..." value="${escHtml(this.searchTerm)}" style="font-size:0.82rem;">
          <div style="display:flex; flex-direction:column; gap:6px; max-height:68vh; overflow-y:auto;">
            ${filteredDrafts.length === 0
              ? `<div style="text-align:center; padding:24px 8px; color:var(--text-muted); font-size:0.82rem;">Chưa có hợp đồng nào phù hợp.</div>`
              : filteredDrafts.map((d) => {
                  const isAct = activeDraft && d.id === activeDraft.id;
                  return `
                    <div class="lib-ctr-draft-item" data-id="${escHtml(d.id)}" style="padding:9px 10px; border-radius:8px; cursor:pointer; border:1px solid ${isAct ? 'var(--primary)' : 'var(--border)'}; background:${isAct ? 'rgba(37,99,235,0.08)' : 'var(--bg-card)'};">
                      <div style="font-weight:700; font-size:0.83rem; color:${isAct ? 'var(--primary)' : 'var(--text-main)'}; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">
                        ${escHtml(d.contractNo || d.title || 'Chưa có số HĐ')}
                      </div>
                      <div style="font-size:0.76rem; color:var(--text-main); margin-top:2px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">
                        ${escHtml(d.companyB || 'Chưa chọn Bên B')}
                      </div>
                      <div style="display:flex; justify-content:space-between; font-size:0.72rem; color:var(--text-muted); margin-top:4px;">
                        <span>${escHtml(formatDateDdMmYyyy(d.signDate))}</span>
                        <span style="font-weight:700; color:#059669;">${escHtml(formatVnd(d.contractValue))}</span>
                      </div>
                    </div>
                  `;
                }).join('')}
          </div>
        </div>

        <!-- Cột phải: Thông tin & Xem trước -->
        ${activeDraft ? `
          <div style="display:flex; flex-direction:column; gap:12px; min-width:0;">
            <div class="card" style="padding:14px 16px;">
              <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px; margin-bottom:12px; padding-bottom:10px; border-bottom:1px solid var(--border);">
                <div style="font-weight:800; font-size:0.95rem; color:var(--primary);">
                  <i class="fa-solid fa-pen-ruler"></i> Thông tin Hợp đồng
                </div>
                <div style="display:flex; flex-wrap:wrap; gap:6px;">
                  <button type="button" id="btn-lib-ctr-save-draft" class="button button-primary button-sm"><i class="fa-solid fa-floppy-disk"></i> Lưu</button>
                  <button type="button" id="btn-lib-ctr-export-word" class="button button-outline button-sm"><i class="fa-solid fa-file-word" style="color:#2563eb;"></i> Xuất Word</button>
                  <button type="button" id="btn-lib-ctr-print-pdf" class="button button-outline button-sm"><i class="fa-solid fa-file-pdf" style="color:#dc2626;"></i> Xuất PDF / In</button>
                  <button type="button" id="btn-lib-ctr-delete-draft" class="button button-outline button-sm" style="color:#dc2626; border-color:#fca5a5;"><i class="fa-solid fa-trash-can"></i></button>
                </div>
              </div>

              <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap:10px;">
                <div>
                  <label class="form-label" style="font-size:0.76rem; font-weight:700;">Mẫu hợp đồng áp dụng</label>
                  <select id="sel-lib-ctr-template" class="form-control">
                    ${this.data.templates.map((t) => `<option value="${escHtml(t.id)}" ${t.id === activeDraft.templateId ? 'selected' : ''}>[${escHtml(t.category)}] ${escHtml(t.name)}</option>`).join('')}
                  </select>
                </div>
                <div>
                  <label class="form-label" style="font-size:0.76rem; font-weight:700;">Số hợp đồng</label>
                  <input type="text" class="form-control lib-ctr-field" data-field="contractNo" value="${escHtml(activeDraft.contractNo)}">
                </div>
                <div>
                  <label class="form-label" style="font-size:0.76rem; font-weight:700;">Ngày ký</label>
                  <input type="date" class="form-control lib-ctr-field" data-field="signDate" value="${escHtml(activeDraft.signDate)}">
                </div>
                <div>
                  <label class="form-label" style="font-size:0.76rem; font-weight:700;">Giá trị hợp đồng (VNĐ)</label>
                  <input type="number" class="form-control lib-ctr-field" data-field="contractValue" value="${Number(activeDraft.contractValue) || 0}">
                </div>
                <div>
                  <label class="form-label" style="font-size:0.76rem; font-weight:700;">Tên dự án / Công trình</label>
                  <input type="text" class="form-control lib-ctr-field" data-field="projectName" value="${escHtml(activeDraft.projectName)}">
                </div>
                <div>
                  <label class="form-label" style="font-size:0.76rem; font-weight:700;">Địa điểm</label>
                  <input type="text" class="form-control lib-ctr-field" data-field="location" value="${escHtml(activeDraft.location)}">
                </div>
                <div>
                  <label class="form-label" style="font-size:0.76rem; font-weight:700;">Tiến độ thực hiện</label>
                  <input type="text" class="form-control lib-ctr-field" data-field="duration" value="${escHtml(activeDraft.duration)}">
                </div>
                <div>
                  <label class="form-label" style="font-size:0.76rem; font-weight:700;">Thời hạn bảo hành</label>
                  <input type="text" class="form-control lib-ctr-field" data-field="warranty" value="${escHtml(activeDraft.warranty)}">
                </div>
              </div>

              <div style="margin-top:10px;">
                <label class="form-label" style="font-size:0.76rem; font-weight:700;">Phạm vi công việc / Nội dung gói thầu</label>
                <textarea class="form-control lib-ctr-field" data-field="scope" rows="2" placeholder="Nhập nội dung công việc, cung cấp vật tư hoặc điều chỉnh...">${escHtml(activeDraft.scope)}</textarea>
              </div>

              <!-- Thông tin 2 bên -->
              <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); gap:12px; margin-top:12px; padding-top:12px; border-top:1px dashed var(--border);">
                <div style="padding:10px; border-radius:8px; background:var(--bg-card-subtle); border:1px solid var(--border);">
                  <div style="font-weight:800; font-size:0.82rem; color:#1d4ed8; margin-bottom:8px;">BÊN A (Bên giao thầu / Bên mua)</div>
                  <div style="display:flex; flex-direction:column; gap:6px;">
                    <input type="text" class="form-control lib-ctr-field" data-field="companyA" placeholder="Tên đơn vị Bên A" value="${escHtml(activeDraft.companyA)}">
                    <input type="text" class="form-control lib-ctr-field" data-field="addressA" placeholder="Địa chỉ Bên A" value="${escHtml(activeDraft.addressA)}">
                    <div style="display:grid; grid-template-columns:1fr 1fr; gap:6px;">
                      <input type="text" class="form-control lib-ctr-field" data-field="taxA" placeholder="Mã số thuế" value="${escHtml(activeDraft.taxA)}">
                      <input type="text" class="form-control lib-ctr-field" data-field="daiDienA" data-alias="repA" placeholder="Người đại diện" value="${escHtml(activeDraft.repA)}">
                    </div>
                    <div style="display:grid; grid-template-columns:1fr 1fr; gap:6px;">
                      <input type="text" class="form-control lib-ctr-field" data-field="roleA" placeholder="Chức vụ" value="${escHtml(activeDraft.roleA)}">
                      <input type="text" class="form-control lib-ctr-field" data-field="bankAccountA" placeholder="Số tài khoản" value="${escHtml(activeDraft.bankAccountA)}">
                    </div>
                    <input type="text" class="form-control lib-ctr-field" data-field="bankNameA" placeholder="Ngân hàng" value="${escHtml(activeDraft.bankNameA)}">
                  </div>
                </div>

                <div style="padding:10px; border-radius:8px; background:var(--bg-card-subtle); border:1px solid var(--border);">
                  <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px; gap:6px;">
                    <span style="font-weight:800; font-size:0.82rem; color:#047857;">BÊN B (Đối tác / Đơn vị khác)</span>
                    <button type="button" id="btn-lib-ctr-pick-partner" class="button button-outline button-sm" style="padding:2px 8px; font-size:0.74rem;">
                      <i class="fa-solid fa-address-book"></i> Chọn ĐV từ CPMS
                    </button>
                  </div>
                  <div style="display:flex; flex-direction:column; gap:6px;">
                    <input type="text" class="form-control lib-ctr-field" data-field="companyB" placeholder="Tên đơn vị Bên B" value="${escHtml(activeDraft.companyB)}">
                    <input type="text" class="form-control lib-ctr-field" data-field="addressB" placeholder="Địa chỉ Bên B" value="${escHtml(activeDraft.addressB)}">
                    <div style="display:grid; grid-template-columns:1fr 1fr; gap:6px;">
                      <input type="text" class="form-control lib-ctr-field" data-field="taxB" placeholder="Mã số thuế" value="${escHtml(activeDraft.taxB)}">
                      <input type="text" class="form-control lib-ctr-field" data-field="repB" placeholder="Người đại diện" value="${escHtml(activeDraft.repB)}">
                    </div>
                    <div style="display:grid; grid-template-columns:1fr 1fr; gap:6px;">
                      <input type="text" class="form-control lib-ctr-field" data-field="roleB" placeholder="Chức vụ" value="${escHtml(activeDraft.roleB)}">
                      <input type="text" class="form-control lib-ctr-field" data-field="bankAccountB" placeholder="Số tài khoản" value="${escHtml(activeDraft.bankAccountB)}">
                    </div>
                    <input type="text" class="form-control lib-ctr-field" data-field="bankNameB" placeholder="Ngân hàng" value="${escHtml(activeDraft.bankNameB)}">
                  </div>
                </div>
              </div>
            </div>

            <!-- Xem trước / Chỉnh sửa nội dung -->
            <div class="card" style="padding:14px 16px;">
              <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px; margin-bottom:10px;">
                <div style="display:flex; gap:6px; align-items:center;">
                  <button type="button" class="button button-sm ${this.previewMode === 'preview' ? 'button-primary' : 'button-outline'}" data-lib-ctr-pmode="preview">
                    <i class="fa-solid fa-eye"></i> Xem trước bản in
                  </button>
                  <button type="button" class="button button-sm ${this.previewMode === 'edit' ? 'button-primary' : 'button-outline'}" data-lib-ctr-pmode="edit">
                    <i class="fa-solid fa-pen"></i> Sửa trực tiếp nội dung
                  </button>
                </div>
                ${activeDraft.customBody ? `<button type="button" id="btn-lib-ctr-reset-body" class="button button-outline button-sm" style="font-size:0.75rem;"><i class="fa-solid fa-rotate-left"></i> Nạp lại từ mẫu</button>` : ''}
              </div>

              ${this.previewMode === 'preview'
                ? `<div id="lib-ctr-preview-pane" style="padding:22px 28px; background:#fff; color:#0f172a; border:1px solid #cbd5e1; border-radius:8px; max-height:600px; overflow-y:auto;">${this.buildPrintableHtml(activeDraft)}</div>`
                : `${this.renderRichToolbarHtml('draft')}
                   <style>
                     .lib-editor-live table { width: 100%; border-collapse: collapse; margin: 8px 0; }
                     .lib-editor-live td, .lib-editor-live th { border: 1px dashed #cbd5e1; padding: 4px 6px; vertical-align: top; }
                     .lib-editor-live table[data-bordered="1"] td,
                     .lib-editor-live table[data-bordered="1"] th { border: 1px solid #1e293b; padding: 6px 8px; }
                   </style>
                   <div id="editor-lib-ctr-body" contenteditable="true" spellcheck="false" class="lib-doc-body lib-editor-live" style="min-height:420px; max-height:600px; overflow-y:auto; padding:18px 24px; background:#fff; color:#0f172a; border:1px solid var(--border); border-radius:0 0 8px 8px; font-family:'Times New Roman', serif; font-size:12pt; line-height:1.5; outline:none;">${this.toEditorHtml(this.mergeTemplate(activeDraft))}</div>`}
            </div>
          </div>
        ` : ''}
      </div>
    `;
  }

  renderTemplatesView(activeTpl) {
    return `
      <div style="display:grid; grid-template-columns: minmax(250px, 300px) 1fr; gap:14px; align-items:start;">
        <!-- Cột trái: Danh sách mẫu -->
        <div class="card" style="padding:12px; display:flex; flex-direction:column; gap:8px;">
          <button type="button" id="btn-lib-tpl-new" class="button button-primary button-sm" style="width:100%;">
            <i class="fa-solid fa-plus"></i> Thêm mẫu hợp đồng mới
          </button>
          <div style="display:flex; flex-direction:column; gap:6px; max-height:68vh; overflow-y:auto;">
            ${this.data.templates.map((t) => {
              const isAct = activeTpl && t.id === activeTpl.id;
              return `
                <div class="lib-ctr-tpl-item" data-id="${escHtml(t.id)}" style="padding:9px 10px; border-radius:8px; cursor:pointer; border:1px solid ${isAct ? 'var(--primary)' : 'var(--border)'}; background:${isAct ? 'rgba(37,99,235,0.08)' : 'var(--bg-card)'};">
                  <div style="font-weight:700; font-size:0.83rem; color:${isAct ? 'var(--primary)' : 'var(--text-main)'};">${escHtml(t.name)}</div>
                  <div style="font-size:0.73rem; color:var(--text-muted); margin-top:2px;">Phân loại: ${escHtml(t.category || 'Chung')}</div>
                </div>
              `;
            }).join('')}
          </div>
          <button type="button" id="btn-lib-tpl-restore-defaults" class="button button-outline button-sm" style="font-size:0.76rem; margin-top:4px;">
            <i class="fa-solid fa-rotate"></i> Khôi phục mẫu mặc định
          </button>
        </div>

        <!-- Cột phải: Chi tiết mẫu -->
        ${activeTpl ? `
          <div class="card" style="padding:14px 16px; display:flex; flex-direction:column; gap:10px;">
            <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px; padding-bottom:10px; border-bottom:1px solid var(--border);">
              <div style="font-weight:800; font-size:0.95rem; color:var(--primary);">
                <i class="fa-solid fa-file-contract"></i> Chỉnh sửa Mẫu Hợp đồng
              </div>
              <div style="display:flex; gap:6px; flex-wrap:wrap;">
                <button type="button" id="btn-lib-tpl-use" class="button button-sm" style="background:#059669; color:#fff;"><i class="fa-solid fa-file-circle-plus"></i> Tạo HĐ từ mẫu này</button>
                <button type="button" id="btn-lib-tpl-duplicate" class="button button-outline button-sm"><i class="fa-solid fa-copy"></i> Nhân bản</button>
                <button type="button" id="btn-lib-tpl-save" class="button button-primary button-sm"><i class="fa-solid fa-floppy-disk"></i> Lưu mẫu</button>
                <button type="button" id="btn-lib-tpl-delete" class="button button-outline button-sm" style="color:#dc2626; border-color:#fca5a5;"><i class="fa-solid fa-trash-can"></i></button>
              </div>
            </div>

            <div style="display:grid; grid-template-columns: 2fr 1fr; gap:10px;">
              <div>
                <label class="form-label" style="font-size:0.76rem; font-weight:700;">Tên mẫu hợp đồng</label>
                <input type="text" id="inp-lib-tpl-name" class="form-control" value="${escHtml(activeTpl.name)}">
              </div>
              <div>
                <label class="form-label" style="font-size:0.76rem; font-weight:700;">Phân loại</label>
                <input type="text" id="inp-lib-tpl-cat" class="form-control" value="${escHtml(activeTpl.category)}" placeholder="VD: Thi công, Vật tư, Phụ lục...">
              </div>
            </div>

            <div>
              <div style="font-size:0.76rem; font-weight:700; color:var(--text-muted); margin-bottom:5px;">
                Bấm để chèn biến tự động vào vị trí con trỏ (có thể dán trực tiếp từ Word để giữ nguyên bảng và định dạng):
              </div>
              <div style="display:flex; flex-wrap:wrap; gap:5px;">
                ${PLACEHOLDER_VARS.map((v) => `
                  <button type="button" class="button button-outline button-sm btn-lib-tpl-var" data-var="${escHtml(v.key)}" title="${escHtml(v.label)}" style="padding:2px 7px; font-size:0.72rem; font-family:monospace;">
                    ${escHtml(v.key)}
                  </button>
                `).join('')}
              </div>
            </div>

            <div>
              <label class="form-label" style="font-size:0.76rem; font-weight:700;">Nội dung mẫu</label>
              ${this.renderRichToolbarHtml('tpl')}
              <style>
                .lib-editor-live table { width: 100%; border-collapse: collapse; margin: 8px 0; }
                .lib-editor-live td, .lib-editor-live th { border: 1px dashed #cbd5e1; padding: 4px 6px; vertical-align: top; }
                .lib-editor-live table[data-bordered="1"] td,
                .lib-editor-live table[data-bordered="1"] th { border: 1px solid #1e293b; padding: 6px 8px; }
              </style>
              <div id="editor-lib-tpl-body" contenteditable="true" spellcheck="false" class="lib-doc-body lib-editor-live" style="min-height:440px; max-height:640px; overflow-y:auto; padding:18px 24px; background:#fff; color:#0f172a; border:1px solid var(--border); border-radius:0 0 8px 8px; font-family:'Times New Roman', serif; font-size:12pt; line-height:1.5; outline:none;">${this.toEditorHtml(activeTpl.body)}</div>
            </div>
          </div>
        ` : ''}
      </div>
    `;
  }

  openPartnerPickerModal(activeDraft, root) {
    document.getElementById('modal-lib-ctr-partners')?.remove();
    const partners = this.cpmsPartnersCache;
    const modal = document.createElement('div');
    modal.id = 'modal-lib-ctr-partners';
    modal.className = 'modal-overlay';
    modal.style.cssText = 'position:fixed; inset:0; background:rgba(15,23,42,0.55); z-index:9999; display:flex; align-items:center; justify-content:center; padding:16px;';

    modal.innerHTML = `
      <div class="card" style="width:min(760px, 100%); max-height:85vh; display:flex; flex-direction:column; padding:0; overflow:hidden;">
        <div style="padding:12px 16px; border-bottom:1px solid var(--border); display:flex; justify-content:space-between; align-items:center; background:var(--bg-card-subtle);">
          <div style="font-weight:800; font-size:0.95rem;"><i class="fa-solid fa-address-book" style="color:var(--primary);"></i> Chọn đơn vị từ danh sách Hợp đồng CPMS (${partners.length})</div>
          <button type="button" id="btn-close-lib-partner-modal" class="button button-outline button-sm"><i class="fa-solid fa-xmark"></i> Đóng</button>
        </div>
        <div style="padding:10px 16px; border-bottom:1px solid var(--border);">
          <input type="text" id="inp-lib-partner-filter" class="form-control" placeholder="Tìm tên công ty, MST, mã đơn vị...">
        </div>
        <div id="lib-partner-list-body" style="padding:10px 16px; overflow-y:auto; flex:1; display:flex; flex-direction:column; gap:8px;"></div>
      </div>
    `;
    document.body.appendChild(modal);

    const renderList = (kw = '') => {
      const box = modal.querySelector('#lib-partner-list-body');
      const q = kw.trim().toLowerCase();
      const filtered = partners.filter((p) => !q || `${p.name} ${p.tax} ${p.code} ${p.rep}`.toLowerCase().includes(q));
      if (filtered.length === 0) {
        box.innerHTML = `<div style="text-align:center; padding:24px; color:var(--text-muted);">Không tìm thấy đơn vị nào trong dữ liệu CPMS hiện tại.</div>`;
        return;
      }
      box.innerHTML = filtered.map((p, idx) => `
        <div class="lib-partner-pick-row" data-idx="${idx}" style="padding:10px 12px; border:1px solid var(--border); border-radius:8px; cursor:pointer; display:flex; justify-content:space-between; align-items:center; gap:10px;">
          <div style="min-width:0;">
            <div style="font-weight:700; font-size:0.86rem;">${p.code ? `<span class="badge badge-primary" style="margin-right:6px;">${escHtml(p.code)}</span>` : ''}${escHtml(p.name)}</div>
            <div style="font-size:0.76rem; color:var(--text-muted); margin-top:2px;">
              MST: ${escHtml(p.tax || '—')} • Đại diện: ${escHtml(p.rep || '—')} • TK: ${escHtml(p.bankAccount || '—')}
            </div>
          </div>
          <button type="button" class="button button-primary button-sm">Chọn</button>
        </div>
      `).join('');

      box.querySelectorAll('.lib-partner-pick-row').forEach((row) => {
        row.addEventListener('click', () => {
          const picked = filtered[Number(row.getAttribute('data-idx'))];
          if (picked && activeDraft) {
            activeDraft.companyB = picked.name;
            if (picked.tax) activeDraft.taxB = picked.tax;
            if (picked.rep) activeDraft.repB = picked.rep;
            if (picked.bankAccount) activeDraft.bankAccountB = picked.bankAccount;
            if (picked.bankName) activeDraft.bankNameB = picked.bankName;
            activeDraft.updatedAt = new Date().toISOString();
            this.saveLocal();
            modal.remove();
            showToast(`Đã điền thông tin đơn vị: ${picked.name}`, 'success');
            this.render(root);
          }
        });
      });
    };

    renderList();
    modal.querySelector('#inp-lib-partner-filter')?.addEventListener('input', (e) => renderList(e.target.value));
    modal.querySelector('#btn-close-lib-partner-modal')?.addEventListener('click', () => modal.remove());
    modal.addEventListener('click', (e) => { if (e.target === modal) modal.remove(); });
  }

  bindEvents(root, activeDraft, activeTpl) {
    root.querySelectorAll('[data-lib-contract-sub]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.subTab = btn.getAttribute('data-lib-contract-sub') || 'drafts';
        this.render(root);
      });
    });

    root.querySelector('#btn-lib-ctr-push-drive')?.addEventListener('click', () => this.syncToDrive(false));
    root.querySelector('#btn-lib-ctr-pull-drive')?.addEventListener('click', async () => {
      await this.pullFromDrive();
      this.render(root);
    });

    if (this.subTab === 'drafts') {
      root.querySelector('#btn-lib-ctr-new-draft')?.addEventListener('click', async () => {
        await this.createNewDraft();
        this.render(root);
      });

      root.querySelector('#inp-lib-ctr-search')?.addEventListener('input', (e) => {
        this.searchTerm = e.target.value || '';
        this.render(root);
        const inp = root.querySelector('#inp-lib-ctr-search');
        if (inp) {
          inp.focus();
          inp.setSelectionRange(inp.value.length, inp.value.length);
        }
      });

      root.querySelectorAll('.lib-ctr-draft-item').forEach((el) => {
        el.addEventListener('click', () => {
          this.activeDraftId = el.getAttribute('data-id');
          this.render(root);
        });
      });

      if (activeDraft) {
        root.querySelector('#sel-lib-ctr-template')?.addEventListener('change', (e) => {
          activeDraft.templateId = e.target.value;
          activeDraft.updatedAt = new Date().toISOString();
          this.saveLocal();
          this.render(root);
        });

        root.querySelectorAll('.lib-ctr-field').forEach((inp) => {
          inp.addEventListener('input', () => {
            const f = inp.getAttribute('data-alias') || inp.getAttribute('data-field');
            if (!f) return;
            activeDraft[f] = f === 'contractValue' ? (Number(inp.value) || 0) : inp.value;
            activeDraft.updatedAt = new Date().toISOString();
            this.saveLocal();
            const pv = root.querySelector('#lib-ctr-preview-pane');
            if (pv) pv.innerHTML = this.buildPrintableHtml(activeDraft);
          });
        });

        root.querySelectorAll('[data-lib-ctr-pmode]').forEach((btn) => {
          btn.addEventListener('click', () => {
            this.previewMode = btn.getAttribute('data-lib-ctr-pmode') || 'preview';
            this.render(root);
          });
        });

        if (this.previewMode === 'edit') {
          const draftEditor = root.querySelector('#editor-lib-ctr-body');
          this.bindRichEditor(root, 'draft', draftEditor, (html) => {
            activeDraft.customBody = html;
            activeDraft.updatedAt = new Date().toISOString();
            this.saveLocal();
          });
        }

        root.querySelector('#btn-lib-ctr-reset-body')?.addEventListener('click', () => {
          activeDraft.customBody = '';
          this.saveLocal();
          this.render(root);
          showToast('Đã nạp lại nội dung từ mẫu hợp đồng.', 'info');
        });

        root.querySelector('#btn-lib-ctr-pick-partner')?.addEventListener('click', async () => {
          await this.loadCpmsPartners();
          this.openPartnerPickerModal(activeDraft, root);
        });

        root.querySelector('#btn-lib-ctr-save-draft')?.addEventListener('click', async () => {
          activeDraft.updatedAt = new Date().toISOString();
          this.saveLocal();
          showToast('Đã lưu hợp đồng!', 'success');
          if (gdrive.isSignedIn()) await this.syncToDrive(true);
          this.render(root);
        });

        root.querySelector('#btn-lib-ctr-export-word')?.addEventListener('click', () => this.exportDraftToWord(activeDraft));
        root.querySelector('#btn-lib-ctr-print-pdf')?.addEventListener('click', () => this.printDraftToPdf(activeDraft));

        root.querySelector('#btn-lib-ctr-delete-draft')?.addEventListener('click', () => {
          if (!confirm(`Xóa hợp đồng "${activeDraft.contractNo || activeDraft.title}"?`)) return;
          this.data.drafts = this.data.drafts.filter((d) => d.id !== activeDraft.id);
          this.activeDraftId = this.data.drafts[0]?.id || null;
          this.saveLocal();
          showToast('Đã xóa hợp đồng.', 'info');
          this.render(root);
        });
      }
    } else {
      root.querySelectorAll('.lib-ctr-tpl-item').forEach((el) => {
        el.addEventListener('click', () => {
          this.activeTemplateId = el.getAttribute('data-id');
          this.render(root);
        });
      });

      root.querySelector('#btn-lib-tpl-new')?.addEventListener('click', () => {
        const newTpl = {
          id: `tpl-${Date.now()}`,
          name: `Mẫu hợp đồng mới #${this.data.templates.length + 1}`,
          category: 'Tùy chỉnh',
          updatedAt: new Date().toISOString(),
          body: `<div style="text-align:center; font-weight:bold; font-size:14pt;">HỢP ĐỒNG ...</div><div style="text-align:center; font-style:italic;">Số: {{SO_HD}}</div><div style="text-align:left; font-weight:normal;"><br></div><div style="text-align:left; font-weight:normal;">Hôm nay, {{NGAY_KY_CHU}}, chúng tôi gồm:</div><div style="text-align:left; font-weight:bold;">BÊN A: {{BEN_A}}</div><div style="text-align:left; font-weight:bold;">BÊN B: {{BEN_B}}</div><div style="text-align:left; font-weight:normal;"><br></div>`,
        };
        this.data.templates.unshift(newTpl);
        this.activeTemplateId = newTpl.id;
        this.saveLocal();
        this.render(root);
      });

      root.querySelector('#btn-lib-tpl-restore-defaults')?.addEventListener('click', () => {
        if (!confirm('Khôi phục lại 4 mẫu hợp đồng mặc định (không xóa các mẫu bạn tự tạo)?')) return;
        const defaults = getDefaultTemplates();
        defaults.forEach((def) => {
          if (!this.data.templates.some((t) => t.id === def.id)) {
            this.data.templates.push(def);
          }
        });
        this.saveLocal();
        showToast('Đã khôi phục mẫu mặc định!', 'success');
        this.render(root);
      });

      if (activeTpl) {
        const tplEditor = root.querySelector('#editor-lib-tpl-body');
        const rtfApi = this.bindRichEditor(root, 'tpl', tplEditor, (html) => {
          activeTpl.body = html;
          this.saveLocal();
        });

        root.querySelectorAll('.btn-lib-tpl-var').forEach((btn) => {
          btn.addEventListener('mousedown', (e) => e.preventDefault());
          btn.addEventListener('click', () => {
            const v = btn.getAttribute('data-var') || '';
            if (rtfApi && v) rtfApi.insertHtml(escHtml(v));
          });
        });

        root.querySelector('#btn-lib-tpl-save')?.addEventListener('click', async () => {
          activeTpl.name = root.querySelector('#inp-lib-tpl-name')?.value.trim() || activeTpl.name;
          activeTpl.category = root.querySelector('#inp-lib-tpl-cat')?.value.trim() || 'Chung';
          activeTpl.body = tplEditor ? tplEditor.innerHTML : activeTpl.body;
          activeTpl.updatedAt = new Date().toISOString();
          this.saveLocal();
          showToast('Đã lưu mẫu hợp đồng!', 'success');
          if (gdrive.isSignedIn()) await this.syncToDrive(true);
          this.render(root);
        });

        root.querySelector('#btn-lib-tpl-duplicate')?.addEventListener('click', () => {
          const clone = {
            ...activeTpl,
            id: `tpl-${Date.now()}`,
            name: `${activeTpl.name} (Bản sao)`,
            isDefault: false,
            updatedAt: new Date().toISOString(),
          };
          this.data.templates.unshift(clone);
          this.activeTemplateId = clone.id;
          this.saveLocal();
          showToast('Đã nhân bản mẫu hợp đồng!', 'success');
          this.render(root);
        });

        root.querySelector('#btn-lib-tpl-use')?.addEventListener('click', async () => {
          await this.createNewDraft(activeTpl.id);
          this.subTab = 'drafts';
          this.render(root);
        });

        root.querySelector('#btn-lib-tpl-delete')?.addEventListener('click', () => {
          if (this.data.templates.length <= 1) {
            showToast('Cần giữ lại ít nhất 1 mẫu hợp đồng.', 'warning');
            return;
          }
          if (!confirm(`Xóa mẫu "${activeTpl.name}"?`)) return;
          this.data.templates = this.data.templates.filter((t) => t.id !== activeTpl.id);
          this.activeTemplateId = this.data.templates[0]?.id || null;
          this.saveLocal();
          showToast('Đã xóa mẫu hợp đồng.', 'info');
          this.render(root);
        });
      }
    }
  }
}

export const libraryContractsManager = new LibraryContractsManager();
