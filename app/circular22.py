import io
import json
import re
import unicodedata
from typing import Any, Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from app.config import GOVERNING_BODY, ORGANIZATION_NAME

CIRCULAR22_INFO: dict[str, Any] = {
    "so_hieu": "22/2026/TT-BYT",
    "ngay_ban_hanh": "29/06/2026",
    "ngay_hieu_luc": "01/07/2026",
    "co_quan_ban_hanh": "Bộ Y tế",
    "trich_yeu": "Hướng dẫn danh mục máy móc, thiết bị cơ bản phục vụ hoạt động chuyên môn của Trạm Y tế xã, phường, đặc khu",
    "thay_the": "Thông tư số 28/2020/TT-BYT (hết hiệu lực từ ngày 01/07/2026)",
    "ghi_chu_phu_luc": (
        "Tên máy móc, thiết bị quy định tại phụ lục ban hành kèm theo Thông tư này là tên chung "
        "theo chức năng, mục đích sử dụng. Khi xây dựng danh mục, các đơn vị căn cứ tình hình và "
        "nhu cầu thực tế để xác định tên cụ thể của máy móc, thiết bị tương ứng. Trường hợp một "
        "máy móc, thiết bị có khả năng thực hiện nhiều chức năng chuyên môn thì được thay thế cho "
        "các thiết bị riêng lẻ tương ứng."
    ),
    "dieu_khoan": [
        {
            "dieu": "Điều 1. Phạm vi điều chỉnh",
            "noi_dung": "Thông tư này hướng dẫn danh mục máy móc, thiết bị cơ bản phục vụ hoạt động chuyên môn của Trạm Y tế xã, phường, đặc khu (sau đây gọi chung là Trạm Y tế cấp xã).",
        },
        {
            "dieu": "Điều 2. Đối tượng áp dụng",
            "noi_dung": "Thông tư này áp dụng đối với cơ quan, tổ chức, cá nhân liên quan đến việc hướng dẫn danh mục máy móc, thiết bị cơ bản phục vụ cho hoạt động chuyên môn của Trạm Y tế cấp xã sử dụng nguồn kinh phí thực hiện Chương trình mục tiêu quốc gia về chăm sóc sức khỏe, dân số và phát triển giai đoạn 2026 - 2035 và các nguồn kinh phí hợp pháp khác.",
        },
        {
            "dieu": "Điều 3. Hướng dẫn danh mục máy móc, thiết bị cơ bản phục vụ hoạt động chuyên môn của Trạm Y tế cấp xã",
            "noi_dung": (
                "1. Danh mục máy móc, thiết bị cơ bản phục vụ hoạt động chuyên môn của Trạm Y tế cấp xã được hướng dẫn tại Phụ lục ban hành kèm theo Thông tư này.\n"
                "2. Nguyên tắc áp dụng:\n"
                "a) Căn cứ vào danh mục máy móc, thiết bị cơ bản quy định tại khoản 1 Điều này, cơ quan có thẩm quyền quyết định danh mục máy móc, thiết bị cụ thể cho từng Trạm Y tế cấp xã đảm bảo phù hợp với chức năng, nhiệm vụ, hoạt động chuyên môn, điều kiện cơ sở vật chất, nhân lực và tình hình thực tế;\n"
                "b) Đối với máy móc, thiết bị chưa có trong danh mục máy móc, thiết bị cơ bản quy định tại khoản 1 Điều này, cơ quan có thẩm quyền xem xét quyết định bổ sung cho từng Trạm Y tế cấp xã đảm bảo phù hợp với chức năng, nhiệm vụ, hoạt động chuyên môn, điều kiện cơ sở vật chất, nhân lực và tình hình thực tế;\n"
                "c) Tiêu chuẩn, định mức sử dụng máy móc, thiết bị phục vụ cho hoạt động chuyên môn của Trạm Y tế cấp xã được thực hiện theo Quyết định số 15/2025/QĐ-TTg (sửa đổi, bổ sung bởi Quyết định số 10/2026/QĐ-TTg) và Thông tư số 10/2026/TT-BYT;\n"
                "d) Việc xác định danh mục máy móc, thiết bị phục vụ cho hoạt động chuyên môn của Trạm Y tế cấp xã phải đảm bảo tiết kiệm, hiệu quả, tránh lãng phí."
            ),
        },
        {
            "dieu": "Điều 4. Hiệu lực thi hành",
            "noi_dung": "1. Thông tư này có hiệu lực thi hành từ ngày 01 tháng 7 năm 2026.\n2. Thông tư số 28/2020/TT-BYT quy định danh mục trang thiết bị tối thiểu của Trạm Y tế tuyến xã hết hiệu lực kể từ ngày Thông tư này có hiệu lực thi hành.",
        },
        {
            "dieu": "Điều 5. Điều khoản tham chiếu",
            "noi_dung": "Trường hợp các văn bản quy phạm pháp luật trích dẫn tại Thông tư này được sửa đổi, bổ sung hoặc thay thế bằng văn bản quy phạm pháp luật khác thì thực hiện theo quy định tại văn bản sửa đổi, bổ sung hoặc thay thế đó.",
        },
        {
            "dieu": "Điều 6. Tổ chức thực hiện",
            "noi_dung": "Chánh Văn phòng Bộ, Cục trưởng Cục Hạ tầng và Thiết bị y tế, Thủ trưởng các đơn vị liên quan và UBND các cấp chịu trách nhiệm thi hành, chỉ đạo triển khai thực hiện Thông tư này tại địa phương.",
        },
    ],
}

CIRCULAR22_GROUPS: list[dict[str, str]] = [
    {"nhom_stt": "I", "nhom_ten": "Nhóm thiết bị lĩnh vực y, dược cổ truyền"},
    {"nhom_stt": "II", "nhom_ten": "Nhóm thiết bị lĩnh vực khám, nội khoa tổng quát"},
    {"nhom_stt": "III", "nhom_ten": "Nhóm thiết bị lĩnh vực sản khoa"},
    {"nhom_stt": "IV", "nhom_ten": "Nhóm thiết bị lĩnh vực nhi"},
    {"nhom_stt": "V", "nhom_ten": "Nhóm thiết bị cấp cứu, tiểu phẫu"},
    {"nhom_stt": "VI", "nhom_ten": "Nhóm thiết bị xét nghiệm, phân tích, chẩn đoán"},
    {"nhom_stt": "VII", "nhom_ten": "Nhóm thiết bị phục hồi chức năng"},
    {"nhom_stt": "VIII", "nhom_ten": "Nhóm thiết bị kiểm soát nhiễm khuẩn"},
    {"nhom_stt": "IX", "nhom_ten": "Nhóm máy móc, thiết bị khác"},
    {"nhom_stt": "X", "nhom_ten": "Thiết bị công nghệ thông tin phục vụ hoạt động chuyên môn và chuyển đổi số"},
]

_GROUP_MAP = {g["nhom_stt"]: g["nhom_ten"] for g in CIRCULAR22_GROUPS}

# (stt, nhom_stt, ten_thiet_bi, don_vi_tinh, extra_keywords)
_RAW_ITEMS: list[tuple[int, str, str, str, list[str]]] = [
    # I. Nhóm thiết bị lĩnh vực y, dược cổ truyền (1-17)
    (1, "I", "Ấm sắc thuốc", "Cái", []),
    (2, "I", "Bàn chia vị thuốc cổ truyền", "Cái", []),
    (3, "I", "Bộ giác hơi", "Bộ", ["giac hoi"]),
    (4, "I", "Cân chia thuốc", "Cái", []),
    (5, "I", "Chậu ngâm thuốc cổ truyền", "Cái", []),
    (6, "I", "Giường châm cứu, xoa bóp, bấm huyệt", "Cái", ["giuong cham cuu"]),
    (7, "I", "Hệ thống sắc thuốc, đóng túi tự động", "Hệ thống", []),
    (8, "I", "Laser châm", "Cái", ["may laser cham"]),
    (9, "I", "Máy điện châm", "Máy", ["dien cham"]),
    (10, "I", "Máy điện châm không kim", "Máy", []),
    (11, "I", "Máy ngâm thuốc cổ truyền", "Máy", []),
    (12, "I", "Máy sắc thuốc", "Máy", []),
    (13, "I", "Máy xông hơi thuốc cổ truyền bộ phận", "Máy", []),
    (14, "I", "Ống chụp mặt xông hơi thuốc", "Cái", []),
    (15, "I", "Tủ, giá, kệ đựng vị thuốc cổ truyền", "Cái", ["tu thuoc dong y", "ke thuoc dong y"]),
    (16, "I", "Túi đựng thuốc xông", "Cái", []),
    (17, "I", "Xe đẩy vận chuyển vị thuốc cổ truyền", "Cái", []),

    # II. Nhóm thiết bị lĩnh vực khám, nội khoa tổng quát (18-43)
    (18, "II", "Bảng đo thị lực điện tử", "Cái", ["bang thi luc", "bang do thi luc"]),
    (19, "II", "Bộ đo nhãn áp", "Bộ", ["nhan ap"]),
    (20, "II", "Bộ dụng cụ khám bệnh", "Bộ", ["bo kham benh", "dung cu kham benh"]),
    (21, "II", "Bộ dụng cụ lấy dị vật mắt", "Bộ", ["di vat mat"]),
    (22, "II", "Bộ dụng cụ lấy dị vật Tai - Mũi - Họng", "Bộ", ["di vat tai mui hong"]),
    (23, "II", "Bộ dụng cụ mổ quặm", "Bộ", ["mo quam"]),
    (24, "II", "Bộ dụng cụ nhổ răng các loại", "Bộ", ["nho rang"]),
    (25, "II", "Bộ khám nam khoa", "Bộ", ["nam khoa"]),
    (26, "II", "Bộ khám ngũ quan", "Bộ", ["kham ngu quan", "bo kham tai mui hong"]),
    (27, "II", "Bộ kính thử thị lực kèm gọng", "Bộ", ["kinh thu thi luc"]),
    (28, "II", "Cân sức khỏe điện tử có thước đo chiều cao", "Cái", ["can suc khoe", "can thuoc do chieu cao"]),
    (29, "II", "Đèn khám bệnh", "Cái", []),
    (30, "II", "Đèn khám đặt sàn (đèn gù)", "Cái", ["den gu", "den kham dat san"]),
    (31, "II", "Đèn soi đáy mắt", "Cái", ["soi day mat"]),
    (32, "II", "Hệ thống nội soi tai mũi họng", "Hệ thống", ["noi soi tai mui hong"]),
    (33, "II", "Huyết áp kế", "Cái", ["may do huyet ap co", "do huyet ap thuy ngan"]),
    (34, "II", "Kẹp lấy dị vật cho người lớn/ trẻ em", "Bộ", ["kep lay di vat"]),
    (35, "II", "Khoan răng điện", "Cái", []),
    (36, "II", "Máy đo đường huyết cá nhân", "Máy", ["may do duong huyet"]),
    (37, "II", "Máy đo huyết áp tự động", "Máy", ["huyet ap tu dong", "huyet ap dien tu"]),
    (38, "II", "Máy đo khúc xạ tự động", "Máy", ["khuc xa tu dong"]),
    (39, "II", "Máy đo thính lực người lớn có ghi kết quả", "Máy", ["thinh luc nguoi lon"]),
    (40, "II", "Máy khí dung", "Máy", ["khi dung", "xong khi dung"]),
    (41, "II", "Máy và ghế nha khoa", "Bộ", ["ghe nha khoa"]),
    (42, "II", "Ống nghe", "Cái", ["ong nghe y te"]),
    (43, "II", "Sinh hiển vi khám mắt", "Cái", ["sinh hien vi"]),

    # III. Nhóm thiết bị lĩnh vực sản khoa (44-56)
    (44, "III", "Bàn đẻ", "Cái", ["ban sinh"]),
    (45, "III", "Bàn khám sản khoa", "Cái", ["ban kham phu khoa", "ban kham san"]),
    (46, "III", "Bộ dụng cụ cắt khâu tầng sinh môn", "Bộ", ["tang sinh mon"]),
    (47, "III", "Bộ dụng cụ cấy/ tháo que cấy tránh thai", "Bộ", ["que cay tranh thai"]),
    (48, "III", "Bộ dụng cụ đặt/ tháo vòng tránh thai", "Bộ", ["vong tranh thai", "dat vong"]),
    (49, "III", "Bộ dụng cụ đỡ đẻ", "Bộ", ["do de"]),
    (50, "III", "Bộ dụng cụ khám phụ khoa", "Bộ", ["kham phu khoa", "kham san phu khoa"]),
    (51, "III", "Bộ dụng cụ khám thai", "Bộ", ["kham thai"]),
    (52, "III", "Bộ dụng cụ kiểm tra cổ tử cung", "Bộ", ["kiem tra co tu cung"]),
    (53, "III", "Bộ hút thai chân không bằng tay", "Bộ", ["hut thai"]),
    (54, "III", "Máy Doppler tim thai", "Máy", ["doppler tim thai", "nghe tim thai"]),
    (55, "III", "Máy soi cổ tử cung", "Máy", ["soi co tu cung"]),
    (56, "III", "Máy theo dõi sản khoa 02 chức năng", "Máy", ["monitoring san khoa", "theo doi san khoa"]),

    # IV. Nhóm thiết bị lĩnh vực nhi (57-66)
    (57, "IV", "Bàn chăm sóc sơ sinh", "Cái", ["cham soc so sinh"]),
    (58, "IV", "Bộ dụng cụ lấy mẫu máu gót chân cho trẻ sơ sinh để sàng lọc các bệnh bẩm sinh", "Bộ", ["mau got chan"]),
    (59, "IV", "Bộ hồi sức trẻ sơ sinh", "Bộ", ["hoi suc so sinh", "hoi suc tre so sinh"]),
    (60, "IV", "Bóng bóp cấp cứu trẻ em dùng nhiều lần", "Cái", ["bong bop tre em", "bong ambu tre em"]),
    (61, "IV", "Cân trẻ sơ sinh", "Cái", ["can so sinh", "can tre em"]),
    (62, "IV", "Đèn điều trị vàng da", "Cái", ["chieu den vang da", "dieu tri vang da"]),
    (63, "IV", "Giường sưởi ấm trẻ sơ sinh", "Cái", ["suoi am so sinh"]),
    (64, "IV", "Máy đo âm ốc tai để sàng lọc khiếm thính", "Máy", ["am oc tai"]),
    (65, "IV", "Máy đo thính lực trẻ em có ghi kết quả", "Máy", ["thinh luc tre em"]),
    (66, "IV", "Máy hút dịch cho trẻ sơ sinh", "Máy", ["hut dich so sinh"]),

    # V. Nhóm thiết bị cấp cứu, tiểu phẫu (67-87)
    (67, "V", "Bàn bột bó xương", "Cái", ["bo bot"]),
    (68, "V", "Bàn phẫu thuật (tiểu phẫu)", "Cái", ["ban tieu phau", "ban phau thuat"]),
    (69, "V", "Bình ôxy + Bộ làm ẩm có đồng hồ + Mask thở ôxy", "Bộ", ["binh oxy", "binh o xy", "binh tho oxy"]),
    (70, "V", "Bộ đặt nội khí quản", "Bộ", ["noi khi quan"]),
    (71, "V", "Bộ mở khí quản (người lớn/ trẻ em)", "Bộ", ["mo khi quan"]),
    (72, "V", "Bộ nẹp chân", "Bộ", ["nep chan"]),
    (73, "V", "Bộ nẹp cổ", "Bộ", ["nep co"]),
    (74, "V", "Bộ nẹp tay", "Bộ", ["nep tay"]),
    (75, "V", "Bộ tiểu phẫu", "Bộ", ["tieu phau"]),
    (76, "V", "Bơm tiêm điện", "Cái", ["bom tiem dien"]),
    (77, "V", "Bóng bóp cấp cứu người lớn dùng nhiều lần", "Cái", ["bong bop nguoi lon", "bong ambu nguoi lon"]),
    (78, "V", "Cáng tay", "Cái", ["cang cuu thuong", "bang ca"]),
    (79, "V", "Đèn phẫu thuật (tiểu phẫu)", "Bộ", ["den tieu phau", "den phau thuat", "den mo"]),
    (80, "V", "Giường cấp cứu", "Cái", ["giuong cap cuu"]),
    (81, "V", "Máy cắt đốt cao tần", "Máy", ["cat dot cao tan", "dao mo dien"]),
    (82, "V", "Máy hút dịch", "Máy", ["may hut dom", "may hut dien", "may hut dich"]),
    (83, "V", "Máy hút liên tục áp lực thấp", "Máy", ["ap luc thap"]),
    (84, "V", "Máy tạo ôxy", "Máy", ["may tao oxy", "may tao o xy"]),
    (85, "V", "Máy theo dõi bệnh nhân ≥ 05 thông số", "Máy", ["monitor benh nhan", "theo doi benh nhan"]),
    (86, "V", "Máy truyền dịch", "Máy", ["may truyen dich"]),
    (87, "V", "Vali cấp cứu", "Cái", ["tui cap cuu", "hop cap cuu"]),

    # VI. Nhóm thiết bị xét nghiệm, phân tích, chẩn đoán (88-101)
    (88, "VI", "Kính hiển vi", "Cái", ["kinh hien vi", "kinh hiem vi"]),
    (89, "VI", "Máy điện tim", "Máy", ["dien tim", "ecg"]),
    (90, "VI", "Máy đo độ loãng xương", "Máy", ["loang xuong"]),
    (91, "VI", "Máy đo SPO2", "Máy", ["spo2"]),
    (92, "VI", "Máy ly tâm", "Máy", ["ly tam"]),
    (93, "VI", "Máy phân tích nước tiểu tự động", "Máy", ["nuoc tieu"]),
    (94, "VI", "Máy siêu âm tổng quát", "Máy", ["sieu am"]),
    (95, "VI", "Máy X quang kỹ thuật số chụp tổng quát", "Máy", ["x quang", "x-quang"]),
    (96, "VI", "Máy xét nghiệm huyết học", "Máy", ["huyet hoc"]),
    (97, "VI", "Máy xét nghiệm miễn dịch", "Máy", ["mien dich"]),
    (98, "VI", "Máy xét nghiệm sinh hóa", "Máy", ["sinh hoa"]),
    (99, "VI", "Pipette / Micropipet các loại + giá đỡ", "Bộ", ["pipet", "micropipet"]),
    (100, "VI", "Thiết bị lấy mẫu bệnh phẩm", "Cái", ["lay mau benh pham"]),
    (101, "VI", "Tủ ấm vi sinh", "Cái", ["tu am"]),

    # VII. Nhóm thiết bị phục hồi chức năng (102-111)
    (102, "VII", "Đèn hồng ngoại điều trị", "Cái", ["den hong ngoai"]),
    (103, "VII", "Gậy, nạng", "Cái", ["nang tap di"]),
    (104, "VII", "Ghế tập ngồi cho trẻ bại não", "Cái", ["bai nao"]),
    (105, "VII", "Giường phục hồi chức năng", "Cái", ["giuong phuc hoi chuc nang"]),
    (106, "VII", "Khung tập đi", "Cái", ["khung tap di"]),
    (107, "VII", "Máy điện xung", "Máy", ["dien xung"]),
    (108, "VII", "Máy điều trị điện từ trường", "Máy", ["dien tu truong"]),
    (109, "VII", "Máy điều trị sóng ngắn", "Máy", ["song ngan"]),
    (110, "VII", "Máy kéo dãn cột sống", "Máy", ["keo dan cot song", "keo gian cot song"]),
    (111, "VII", "Ròng rọc tập khớp vai", "Bộ", ["rong roc"]),

    # VIII. Nhóm thiết bị kiểm soát nhiễm khuẩn (112-118)
    (112, "VIII", "Đèn cực tím", "Cái", ["den cuc tim", "den uv"]),
    (113, "VIII", "Máy đóng gói dụng cụ tiệt trùng", "Máy", ["dong goi dung cu"]),
    (114, "VIII", "Máy giặt đồ vải", "Máy", ["may giat"]),
    (115, "VIII", "Máy khử khuẩn không khí", "Máy", ["khu khuan khong khi"]),
    (116, "VIII", "Máy sấy đồ vải", "Máy", ["may say do vai", "may say quan ao"]),
    (117, "VIII", "Nồi hấp tiệt trùng", "Cái", ["noi hap", "hap tiet trung"]),
    (118, "VIII", "Tủ sấy", "Cái", ["tu say dung cu", "tu say tiet trung"]),

    # IX. Nhóm máy móc, thiết bị khác (119-149)
    (119, "IX", "Ẩm kế", "Cái", ["am ke"]),
    (120, "IX", "Bộ bơm định liều Methadone", "Bộ", ["methadone"]),
    (121, "IX", "Bộ dụng cụ lấy mẫu thực phẩm", "Bộ", ["lay mau thuc pham"]),
    (122, "IX", "Giá treo dịch truyền", "Cái", ["cay treo dich truyen", "gia truyen dich"]),
    (123, "IX", "Giường bệnh nhân", "Cái", ["giuong benh", "giuong y te"]),
    (124, "IX", "Hệ thống lọc nước RO cơ bản", "Hệ thống", ["loc nuoc ro", "may loc nuoc"]),
    (125, "IX", "Hòm lạnh bảo quản vắc xin", "Cái", ["hom lanh"]),
    (126, "IX", "Hộp vận chuyển bệnh phẩm", "Cái", ["van chuyen benh pham"]),
    (127, "IX", "Máy đo cường độ ánh sáng", "Máy", ["cuong do anh sang"]),
    (128, "IX", "Máy đo độ ẩm", "Máy", ["do do am"]),
    (129, "IX", "Máy đo độ ồn", "Máy", ["do do on"]),
    (130, "IX", "Máy đo nhiệt độ môi trường", "Máy", ["nhiet do moi truong"]),
    (131, "IX", "Máy đo nhiệt độ thực phẩm", "Máy", ["nhiet do thuc pham"]),
    (132, "IX", "Máy hút ẩm", "Máy", ["hut am"]),
    (133, "IX", "Máy phun hóa chất", "Máy", ["phun hoa chat"]),
    (134, "IX", "Máy phun tồn lưu", "Máy", ["phun ton luu"]),
    (135, "IX", "Máy phun ULV", "Máy", ["phun ulv"]),
    (136, "IX", "Nhiệt kế đo nhiệt độ nước", "Cái", ["nhiet do nuoc"]),
    (137, "IX", "Nhiệt kế hồng ngoại", "Cái", ["nhiet ke hong ngoai", "do nhiet do tran"]),
    (138, "IX", "Phích lạnh bảo quản vắc xin", "Cái", ["phich lanh", "phich vac xin"]),
    (139, "IX", "Thiết bị bảo quản mẫu lạnh", "Cái", ["bao quan mau lanh"]),
    (140, "IX", "Thiết bị theo dõi độ ẩm bảo quản thuốc, vắc xin", "Cái", ["theo doi do am"]),
    (141, "IX", "Thiết bị theo dõi nhiệt độ bảo quản thuốc, vắc xin", "Cái", ["theo doi nhiet do", "nhiet ke tu lanh"]),
    (142, "IX", "Tủ bảo quản vắc xin", "Cái", ["tu lanh bao quan vac xin", "tu bao quan vac xin", "tu vac xin"]),
    (143, "IX", "Tủ đầu giường", "Cái", ["tu dau giuong"]),
    (144, "IX", "Tủ đựng thuốc và dụng cụ", "Cái", ["tu thuoc", "tu dung thuoc", "tu dung cu"]),
    (145, "IX", "Tủ lạnh âm sâu", "Cái", ["tu lanh am sau"]),
    (146, "IX", "Tủ lạnh bảo quản thuốc, sinh phẩm có điều kiện bảo quản đặc biệt", "Cái", ["tu lanh bao quan thuoc"]),
    (147, "IX", "Tủ lạnh lưu mẫu", "Cái", ["tu lanh luu mau"]),
    (148, "IX", "Xe đẩy bệnh nhân", "Cái", ["xe day benh nhan", "xe lan"]),
    (149, "IX", "Xe tiêm", "Cái", ["xe day tiem", "xe tiem"]),

    # X. Thiết bị công nghệ thông tin phục vụ hoạt động chuyên môn và chuyển đổi số (150-155)
    (
        150,
        "X",
        "Hạ tầng mạng và kết nối công nghệ thông tin (bao gồm: Router cân bằng tải/ Firewall; Switch mạng; Bộ phát WiFi; Tủ rack; Bộ lưu điện UPS; Hệ thống camera giám sát IP; Thiết bị VPN…)",
        "Bộ",
        ["router", "switch", "wifi", "tu rack", "luu dien ups", "camera giam sat", "vpn", "bo phat wifi"],
    ),
    (
        151,
        "X",
        "Thiết bị máy chủ và lưu trữ (bao gồm: NAS lưu trữ; Ổ cứng backup ngoài…)",
        "Hệ thống",
        ["may chu", "server", "nas luu tru", "o cung backup"],
    ),
    (
        152,
        "X",
        "Thiết bị đầu cuối phục vụ chuyên môn (bao gồm: Máy tính để bàn; Máy tính xách tay; Máy tính bảng…)",
        "Bộ",
        ["may vi tinh", "may tinh de ban", "may tinh xach tay", "laptop", "may tinh bang", "bo may tinh"],
    ),
    (
        153,
        "X",
        "Thiết bị bảo mật và an toàn thông tin (bao gồm: Firewall; Phần mềm antivirus; Thiết bị backup tự động; Thiết bị xác thực…)",
        "Bộ",
        ["firewall", "antivirus", "bao mat", "xac thuc"],
    ),
    (
        154,
        "X",
        "Thiết bị Telehealth/ Telemedicine (bao gồm: Camera hội nghị; Micro hội nghị đa hướng; Loa hội nghị; Màn hình hội nghị; Bộ codec hội nghị trực tuyến; Máy tính telehealth chuyên dụng …)",
        "Bộ",
        ["telehealth", "telemedicine", "hoi nghi truc tuyen", "camera hoi nghi", "micro hoi nghi"],
    ),
    (
        155,
        "X",
        "Thiết bị khác (bao gồm: Máy in laser; Máy in mã vạch/QR; Máy quét mã QR CCCD/BHYT; Đầu đọc thẻ CCCD gắn chip; Máy scan tài liệu tốc độ cao; Chữ ký số USB Token; Webcam; Smart TV...)",
        "Bộ",
        ["may in", "may scan", "quet ma qr", "dau doc the cccd", "chu ky so", "usb token", "webcam", "smart tv", "tivi"],
    ),
]

CIRCULAR22_ITEMS: list[dict[str, Any]] = [
    {
        "stt": stt,
        "nhom_stt": nhom_stt,
        "nhom_ten": _GROUP_MAP[nhom_stt],
        "ten_thiet_bi": ten,
        "don_vi_tinh": dvt,
        "keywords": kws,
    }
    for stt, nhom_stt, ten, dvt, kws in _RAW_ITEMS
]

_ITEM_BY_STT: dict[int, dict[str, Any]] = {item["stt"]: item for item in CIRCULAR22_ITEMS}

_NON_MEDICAL_EXCLUSIONS = (
    "dat diem tram",
    "dat tram",
    "nha tram",
    "xu ly nuoc thai",
    "hang rao",
    "cong chao",
)


def normalize_vi(text: str) -> str:
    if not text:
        return ""
    s = str(text).lower().strip()
    s = s.replace("đ", "d")
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    # Common spelling variants in Vietnamese medical inventory
    s = s.replace("o xy", "oxy")
    s = s.replace("phau", "phau").replace("tieu phau", "tieu phau")
    s = s.replace("vac xin", "vacxin").replace("vac-xin", "vacxin").replace("vaccine", "vacxin")
    s = re.sub(r"[^a-z0-9\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _strip_parenthetical(name: str) -> str:
    return re.sub(r"\([^)]*\)", "", name).strip()


def _auto_match_equipment_for_item(item: dict[str, Any], equipment_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Smart match equipment rows against a single Thông tư 22/2026/TT-BYT item."""
    base_name = _strip_parenthetical(item["ten_thiet_bi"])
    norm_base = normalize_vi(base_name)
    norm_keywords = [normalize_vi(k) for k in item.get("keywords", []) if k]
    stt = item["stt"]

    matched: list[dict[str, Any]] = []
    for eq in equipment_rows:
        eq_name_raw = eq.get("ten_thiet_bi") or ""
        eq_norm = normalize_vi(eq_name_raw)
        if not eq_norm:
            continue
        if any(excl in eq_norm for excl in _NON_MEDICAL_EXCLUSIONS):
            continue

        is_hit = False

        # 1. Exact or substring match on base name (skip generic "thiet bi khac")
        if stt not in (150, 151, 152, 153, 154, 155) and len(norm_base) >= 5:
            if norm_base in eq_norm:
                is_hit = True
            elif len(eq_norm) >= 6 and eq_norm in norm_base and len(eq_norm.split()) >= 2:
                is_hit = True

        # 2. Keyword/alias match
        if not is_hit and norm_keywords:
            for kw in norm_keywords:
                if kw and kw in eq_norm:
                    # Guard specific overlaps
                    if stt == 33 and ("tu dong" in eq_norm or "dien tu" in eq_norm):
                        continue
                    if stt == 82 and ("so sinh" in eq_norm or "ap luc thap" in eq_norm):
                        continue
                    is_hit = True
                    break

        if is_hit:
            matched.append(eq)

    return matched


def build_circular22_summary(
    conn: Any,
    diem_tram_id: Optional[int] = None,
    nhom_stt: str = "",
    trang_thai: str = "",
    search: str = "",
) -> dict[str, Any]:
    # Load active equipment (exclude 'Đã thanh lý')
    eq_sql = """
        SELECT tb.id, tb.ma_tai_san, tb.ten_thiet_bi, tb.nhom_thiet_bi,
               tb.diem_tram_id, dt.ten_diem_tram, tb.so_luong, tb.don_vi_tinh, tb.tinh_trang
        FROM thiet_bi tb
        JOIN diem_tram dt ON dt.id = tb.diem_tram_id
        WHERE tb.tinh_trang != 'Đã thanh lý'
    """
    params: list[Any] = []
    if diem_tram_id:
        eq_sql += " AND tb.diem_tram_id = ?"
        params.append(diem_tram_id)
    eq_sql += " ORDER BY tb.ten_thiet_bi ASC"

    equipment_rows = [dict(r) for r in conn.execute(eq_sql, params).fetchall()]
    eq_by_id = {eq["id"]: eq for eq in equipment_rows}

    # Load saved overrides/mappings
    saved_rows = {
        r["tt_stt"]: dict(r)
        for r in conn.execute("SELECT * FROM thong_tu_22_doi_chieu").fetchall()
    }

    all_evaluated: list[dict[str, Any]] = []
    group_stats: dict[str, dict[str, Any]] = {
        g["nhom_stt"]: {
            "nhom_stt": g["nhom_stt"],
            "nhom_ten": g["nhom_ten"],
            "total_types": 0,
            "matched_types": 0,
            "missing_types": 0,
            "percent": 0.0,
        }
        for g in CIRCULAR22_GROUPS
    }

    total_matched_types = 0
    matched_equipment_ids: set[int] = set()

    for item in CIRCULAR22_ITEMS:
        stt = item["stt"]
        saved = saved_rows.get(stt)
        mode = (saved or {}).get("trang_thai_danh_gia", "auto")
        so_luong_ngoai = float((saved or {}).get("so_luong_ngoai") or 0)
        ghi_chu = (saved or {}).get("ghi_chu") or ""

        if mode == "chua_co":
            matched_eq = []
            has_equipment = False
        elif mode == "da_co":
            try:
                saved_ids = json.loads((saved or {}).get("thiet_bi_ids_json") or "[]")
            except Exception:
                saved_ids = []
            matched_eq = [eq_by_id[eid] for eid in saved_ids if eid in eq_by_id]
            # If user marked 'da_co' with manual qty or linked equipment
            has_equipment = len(matched_eq) > 0 or so_luong_ngoai > 0 or (len(saved_ids) == 0 and diem_tram_id is None)
        else:
            # 'auto'
            matched_eq = _auto_match_equipment_for_item(item, equipment_rows)
            has_equipment = len(matched_eq) > 0 or so_luong_ngoai > 0

        for eq in matched_eq:
            matched_equipment_ids.add(eq["id"])

        total_qty = sum(float(eq.get("so_luong") or 0) for eq in matched_eq) + so_luong_ngoai
        status_label = "Đã có" if has_equipment else "Chưa có"

        grp = group_stats[item["nhom_stt"]]
        grp["total_types"] += 1
        if has_equipment:
            grp["matched_types"] += 1
            total_matched_types += 1
        else:
            grp["missing_types"] += 1

        all_evaluated.append(
            {
                "stt": stt,
                "nhom_stt": item["nhom_stt"],
                "nhom_ten": item["nhom_ten"],
                "ten_thiet_bi": item["ten_thiet_bi"],
                "don_vi_tinh": item["don_vi_tinh"],
                "trang_thai_danh_gia": mode,
                "trang_thai_ket_qua": status_label,
                "da_co": has_equipment,
                "matched_equipment": matched_eq,
                "total_qty": total_qty,
                "so_luong_ngoai": so_luong_ngoai,
                "ghi_chu": ghi_chu,
            }
        )

    for g in group_stats.values():
        g["percent"] = round((g["matched_types"] / g["total_types"]) * 100, 1) if g["total_types"] else 0.0

    # Apply filters for display list
    filtered = all_evaluated
    if nhom_stt:
        filtered = [x for x in filtered if x["nhom_stt"] == nhom_stt]
    if trang_thai == "Đã có":
        filtered = [x for x in filtered if x["da_co"]]
    elif trang_thai == "Chưa có":
        filtered = [x for x in filtered if not x["da_co"]]
    if search:
        q = normalize_vi(search)
        filtered = [
            x
            for x in filtered
            if q in normalize_vi(x["ten_thiet_bi"])
            or q == str(x["stt"])
            or any(q in normalize_vi(eq["ten_thiet_bi"]) or q in normalize_vi(eq["ma_tai_san"]) for eq in x["matched_equipment"])
        ]

    total_types = len(CIRCULAR22_ITEMS)
    missing_types = total_types - total_matched_types

    return {
        "info": CIRCULAR22_INFO,
        "kpi": {
            "total_types": total_types,
            "matched_types": total_matched_types,
            "missing_types": missing_types,
            "percent": round((total_matched_types / total_types) * 100, 1) if total_types else 0.0,
            "total_matched_equipment": len(matched_equipment_ids),
            "total_station_equipment": len(equipment_rows),
        },
        "groups": [group_stats[g["nhom_stt"]] for g in CIRCULAR22_GROUPS],
        "items": filtered,
        "all_equipment": [
            {
                "id": eq["id"],
                "ma_tai_san": eq["ma_tai_san"],
                "ten_thiet_bi": eq["ten_thiet_bi"],
                "ten_diem_tram": eq["ten_diem_tram"],
                "so_luong": eq["so_luong"],
                "tinh_trang": eq["tinh_trang"],
            }
            for eq in equipment_rows
        ],
    }


def export_circular22_excel(summary: dict[str, Any], station_name: str = "Tất cả 3 điểm trạm") -> bytes:
    wb = openpyxl.Workbook()
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="0F4C81")
    group_fill = PatternFill("solid", fgColor="E0F2FE")
    ok_fill = PatternFill("solid", fgColor="DCFCE7")
    miss_fill = PatternFill("solid", fgColor="FEE2E2")
    header_font = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
    bold_font = Font(name="Times New Roman", size=11, bold=True)
    reg_font = Font(name="Times New Roman", size=11)

    # Sheet 1: Tổng hợp theo nhóm
    ws1 = wb.active
    ws1.title = "Tong_hop_theo_nhom"
    ws1.merge_cells("A1:F1")
    ws1["A1"] = f"{GOVERNING_BODY} - {ORGANIZATION_NAME}"
    ws1["A1"].font = Font(name="Times New Roman", size=12, bold=True)
    ws1["A1"].alignment = Alignment(horizontal="center")

    ws1.merge_cells("A2:F2")
    ws1["A2"] = "BẢNG TỔNG HỢP ĐỐI CHIẾU TRANG THIẾT BỊ THEO THÔNG TƯ 22/2026/TT-BYT"
    ws1["A2"].font = Font(name="Times New Roman", size=13, bold=True, color="0F4C81")
    ws1["A2"].alignment = Alignment(horizontal="center")

    ws1.merge_cells("A3:F3")
    ws1["A3"] = f"Phạm vi: {station_name} | Đạt: {summary['kpi']['matched_types']}/{summary['kpi']['total_types']} loại ({summary['kpi']['percent']}%)"
    ws1["A3"].font = Font(name="Times New Roman", size=11, italic=True)
    ws1["A3"].alignment = Alignment(horizontal="center")

    headers1 = ["Nhóm", "Tên nhóm thiết bị theo TT 22/2026/TT-BYT", "Số loại quy định", "Số loại đã có", "Số loại chưa có", "Tỷ lệ đạt (%)"]
    ws1.append([])
    ws1.append(headers1)
    for col_idx in range(1, 7):
        c = ws1.cell(row=5, column=col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border

    for grp in summary["groups"]:
        ws1.append([
            grp["nhom_stt"],
            grp["nhom_ten"],
            grp["total_types"],
            grp["matched_types"],
            grp["missing_types"],
            grp["percent"],
        ])
        r = ws1.max_row
        for col_idx in range(1, 7):
            c = ws1.cell(row=r, column=col_idx)
            c.font = reg_font
            c.border = border
            c.alignment = Alignment(horizontal="center" if col_idx != 2 else "left", vertical="center")

    kpi = summary["kpi"]
    ws1.append(["TỔNG", "Tổng cộng 10 nhóm (Thông tư 22/2026/TT-BYT)", kpi["total_types"], kpi["matched_types"], kpi["missing_types"], kpi["percent"]])
    r_tot = ws1.max_row
    for col_idx in range(1, 7):
        c = ws1.cell(row=r_tot, column=col_idx)
        c.font = bold_font
        c.fill = group_fill
        c.border = border
        c.alignment = Alignment(horizontal="center" if col_idx != 2 else "left", vertical="center")

    ws1.column_dimensions["A"].width = 10
    ws1.column_dimensions["B"].width = 52
    ws1.column_dimensions["C"].width = 18
    ws1.column_dimensions["D"].width = 16
    ws1.column_dimensions["E"].width = 16
    ws1.column_dimensions["F"].width = 16

    # Sheet 2: Chi tiết 155 loại
    ws2 = wb.create_sheet("Chi_tiet_155_loai")
    ws2.merge_cells("A1:H1")
    ws2["A1"] = f"CHI TIẾT ĐỐI CHIẾU 155 LOẠI MÁY MÓC, THIẾT BỊ THEO THÔNG TƯ 22/2026/TT-BYT ({station_name})"
    ws2["A1"].font = Font(name="Times New Roman", size=12, bold=True, color="0F4C81")
    ws2["A1"].alignment = Alignment(horizontal="center")

    headers2 = ["STT", "Nhóm", "Tên máy móc, thiết bị theo TT 22/2026/TT-BYT", "ĐVT", "Trạng thái", "Thiết bị hiện có tại trạm", "Tổng SL", "Ghi chú"]
    ws2.append([])
    ws2.append(headers2)
    for col_idx in range(1, 9):
        c = ws2.cell(row=3, column=col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border

    for item in summary["items"]:
        eq_desc = "; ".join(
            f"{eq['ten_thiet_bi']} [{eq['ma_tai_san']} - {eq['ten_diem_tram']}, SL: {eq['so_luong']:g}]"
            for eq in item["matched_equipment"]
        )
        ws2.append([
            item["stt"],
            item["nhom_stt"],
            item["ten_thiet_bi"],
            item["don_vi_tinh"],
            item["trang_thai_ket_qua"],
            eq_desc,
            item["total_qty"] if item["total_qty"] else 0,
            item["ghi_chu"],
        ])
        r = ws2.max_row
        for col_idx in range(1, 9):
            c = ws2.cell(row=r, column=col_idx)
            c.font = reg_font
            c.border = border
            c.alignment = Alignment(
                horizontal="center" if col_idx in (1, 2, 4, 5, 7) else "left",
                vertical="center",
                wrap_text=True,
            )
            if col_idx == 5:
                c.fill = ok_fill if item["da_co"] else miss_fill
                c.font = bold_font

    ws2.column_dimensions["A"].width = 7
    ws2.column_dimensions["B"].width = 8
    ws2.column_dimensions["C"].width = 48
    ws2.column_dimensions["D"].width = 12
    ws2.column_dimensions["E"].width = 14
    ws2.column_dimensions["F"].width = 45
    ws2.column_dimensions["G"].width = 10
    ws2.column_dimensions["H"].width = 24

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
