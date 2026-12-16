/* Dữ liệu mẫu chuẩn cấu trúc TKB dự kiến HUST / EsHUST cho Khánh Hoàng Timetable */
window.KH_SAMPLE_HEADERS = [
  'Kỳ',
  'Trường_Viện_Khoa',
  'Mã_lớp',
  'Mã_lớp_kèm',
  'Mã_HP',
  'Tên_HP',
  'Tên_HP_Tiếng_Anh',
  'Khối_lượng',
  'Ghi_chú',
  'Buổi_số',
  'Thứ',
  'Thời_gian',
  'BĐ',
  'KT',
  'Kíp',
  'Tuần',
  'Phòng',
  'Cần_TN',
  'SLĐK',
  'SL_Max',
  'Trạng_thái',
  'Loại_lớp',
  'Đợt_mở',
  'Mã_QL'
];

window.KH_SAMPLE_ROWS = [
  // SSH1111 - Triết học Mác - Lênin (LT + BT kèm nhau)
  ['20261', 'Khoa Lý luận chính trị', '164365', '164365', 'SSH1111', 'Triết học Mác - Lênin', 'Marxist-Leninist Philosophy', '3(2-1-0-6)', 'Giảng viên: TS. Nguyễn Minh Đức', '1', '2', '0645-0815', '1', '2', 'Sáng', '2-18', 'D9-201', '', '112', '120', 'Đang xếp TKB', 'LT', 'AB', 'CT CHUẨN'],
  ['20261', 'Khoa Lý luận chính trị', '164366', '164365', 'SSH1111', 'Triết học Mác - Lênin', 'Marxist-Leninist Philosophy', '3(2-1-0-6)', 'Lớp bài tập tuần lẻ', '1', '3', '1230-1400', '7', '8', 'Chiều', '3,5,7,9,12,14,16,18', 'D7-105', '', '42', '45', 'Đang xếp TKB', 'BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Khoa Lý luận chính trị', '164367', '164365', 'SSH1111', 'Triết học Mác - Lênin', 'Marxist-Leninist Philosophy', '3(2-1-0-6)', 'Lớp bài tập tuần chẵn', '1', '3', '1230-1400', '7', '8', 'Chiều', '2,4,6,8,11,13,15,17', 'D7-105', '', '38', '45', 'Đang xếp TKB', 'BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Khoa Lý luận chính trị', '164370', '164370', 'SSH1111', 'Triết học Mác - Lênin', 'Marxist-Leninist Philosophy', '3(2-1-0-6)', 'Kíp sáng muộn', '1', '4', '0920-1145', '4', '6', 'Sáng', '2-18', 'D9-302', '', '95', '120', 'Đang xếp TKB', 'LT', 'AB', 'CT CHUẨN'],
  ['20261', 'Khoa Lý luận chính trị', '164371', '164370', 'SSH1111', 'Triết học Mác - Lênin', 'Marxist-Leninist Philosophy', '3(2-1-0-6)', 'Lớp bài tập chiều thứ 5', '1', '5', '1410-1550', '9', '10', 'Chiều', '2,4,6,8,11,13,15,17', 'D7-204', '', '30', '45', 'Đang xếp TKB', 'BT', 'AB', 'CT CHUẨN'],

  // IT3011 - Cấu trúc dữ liệu và thuật toán (LT+BT)
  ['20261', 'Trường CNTT&TT', '150101', '150101', 'IT3011', 'Cấu trúc dữ liệu và thuật toán', 'Data Structures and Algorithms', '2(2-1-0-4)', 'PGS.TS. Đỗ Phan Thuận', '1', '4', '0825-1005', '3', '4', 'Sáng', '2-17', 'TC-302', '', '88', '95', 'Đang xếp TKB', 'LT+BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Trường CNTT&TT', '150102', '150102', 'IT3011', 'Cấu trúc dữ liệu và thuật toán', 'Data Structures and Algorithms', '2(2-1-0-4)', 'TS. Phạm Quang Dũng', '1', '2', '1015-1145', '5', '6', 'Sáng', '2-17', 'B1-202', '', '74', '90', 'Đang xếp TKB', 'LT+BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Trường CNTT&TT', '150103', '150103', 'IT3011', 'Cấu trúc dữ liệu và thuật toán', 'Data Structures and Algorithms', '2(2-1-0-4)', 'Lớp Elitech giảng tiếng Anh', '1', '3', '0825-1005', '3', '4', 'Sáng', '2-17', 'B1-405', '', '52', '60', 'Đang xếp TKB', 'LT+BT', 'AB', 'Elitech'],

  // MI1111 - Giải tích I (LT + BT)
  ['20261', 'Khoa Toán - Tin', '150202', '150202', 'MI1111', 'Giải tích I', 'Calculus I', '4(3-2-0-8)', 'TS. Nguyễn Cảnh Nam', '1', '5', '1410-1550', '9', '10', 'Chiều', '2-18', 'D3-201', '', '104', '110', 'Đang xếp TKB', 'LT', 'AB', 'CT CHUẨN'],
  ['20261', 'Khoa Toán - Tin', '150203', '150202', 'MI1111', 'Giải tích I', 'Calculus I', '4(3-2-0-8)', 'Bài tập nhóm 1', '1', '2', '1410-1550', '9', '10', 'Chiều', '2-18', 'D3-304', '', '48', '55', 'Đang xếp TKB', 'BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Khoa Toán - Tin', '150204', '150202', 'MI1111', 'Giải tích I', 'Calculus I', '4(3-2-0-8)', 'Bài tập nhóm 2', '1', '6', '0825-1005', '3', '4', 'Sáng', '2-18', 'D3-305', '', '41', '55', 'Đang xếp TKB', 'BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Khoa Toán - Tin', '150210', '150210', 'MI1111', 'Giải tích I', 'Calculus I', '4(3-2-0-8)', 'Lớp sáng thứ 3', '1', '3', '0920-1145', '4', '6', 'Sáng', '2-18', 'D3-101', '', '96', '110', 'Đang xếp TKB', 'LT', 'AB', 'CT CHUẨN'],
  ['20261', 'Khoa Toán - Tin', '150211', '150210', 'MI1111', 'Giải tích I', 'Calculus I', '4(3-2-0-8)', 'Bài tập sáng thứ 5', '1', '5', '0825-1005', '3', '4', 'Sáng', '2-18', 'D3-102', '', '45', '55', 'Đang xếp TKB', 'BT', 'AB', 'CT CHUẨN'],

  // IT3080 - Mạng máy tính (LT+BT)
  ['20261', 'Trường CNTT&TT', '150303', '150303', 'IT3080', 'Mạng máy tính', 'Computer Networks', '3(2-1-1-6)', 'TS. Ngô Lam Trung', '1', '6', '1015-1145', '5', '6', 'Sáng', '2-18', 'B1-304', 'TN', '79', '85', 'Đang xếp TKB', 'LT+BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Trường CNTT&TT', '150304', '150304', 'IT3080', 'Mạng máy tính', 'Computer Networks', '3(2-1-1-6)', 'TS. Nguyễn Khánh Phương', '1', '3', '1410-1550', '9', '10', 'Chiều', '2-18', 'B1-204', 'TN', '65', '85', 'Đang xếp TKB', 'LT+BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Trường CNTT&TT', '150305', '150305', 'IT3080', 'Mạng máy tính', 'Computer Networks', '3(2-1-1-6)', 'Chương trình Việt-Nhật / Elitech', '1', '5', '1230-1400', '7', '8', 'Chiều', '2-18', 'B1-403', 'TN', '48', '60', 'Đang xếp TKB', 'LT+BT', 'AB', 'Elitech'],

  // PH1110 - Vật lý đại cương I (Cố tình tạo nhiều lớp trùng khung giờ để test Modal chọn lớp!)
  ['20261', 'Khoa Vật lý Kỹ thuật', '150401', '150401', 'PH1110', 'Vật lý đại cương I', 'General Physics I', '3(2-1-1-6)', 'Lớp Kíp 1 - Tòa D6', '1', '2', '0825-1005', '3', '4', 'Sáng', '2-18', 'D6-204', 'TN', '105', '120', 'Đang xếp TKB', 'LT', 'AB', 'CT CHUẨN'],
  ['20261', 'Khoa Vật lý Kỹ thuật', '150402', '150402', 'PH1110', 'Vật lý đại cương I', 'General Physics I', '3(2-1-1-6)', 'Lớp Kíp 2 - Tòa D8 (cùng giờ)', '1', '2', '0825-1005', '3', '4', 'Sáng', '2-18', 'D8-301', 'TN', '89', '120', 'Đang xếp TKB', 'LT', 'AB', 'CT CHUẨN'],
  ['20261', 'Khoa Vật lý Kỹ thuật', '150403', '150401', 'PH1110', 'Vật lý đại cương I', 'General Physics I', '3(2-1-1-6)', 'Bài tập tuần lẻ', '1', '4', '1230-1400', '7', '8', 'Chiều', '3,5,7,9,11,13,15,17', 'D6-102', '', '44', '50', 'Đang xếp TKB', 'BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Khoa Vật lý Kỹ thuật', '150404', '150402', 'PH1110', 'Vật lý đại cương I', 'General Physics I', '3(2-1-1-6)', 'Bài tập tuần chẵn', '1', '4', '1230-1400', '7', '8', 'Chiều', '2,4,6,8,10,12,14,16', 'D8-105', '', '37', '50', 'Đang xếp TKB', 'BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Khoa Vật lý Kỹ thuật', '150405', '150401', 'PH1110', 'Vật lý đại cương I', 'General Physics I', '3(2-1-1-6)', 'Thí nghiệm Vật lý (5 buổi)', '1', '6', '1410-1645', '9', '11', 'Chiều', '8-12', 'D3-TN2', '', '28', '35', 'Đang xếp TKB', 'TN', 'AB', 'CT CHUẨN'],

  // IT3090 - Cơ sở dữ liệu (Nhiều buổi trong tuần cùng 1 Mã lớp)
  ['20261', 'Trường CNTT&TT', '150501', '150501', 'IT3090', 'Cơ sở dữ liệu', 'Database Systems', '3(2-1-1-6)', 'Buổi 1: Lý thuyết', '1', '3', '0645-0815', '1', '2', 'Sáng', '2-17', 'TC-205', 'TN', '72', '85', 'Đang xếp TKB', 'LT+BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Trường CNTT&TT', '150501', '150501', 'IT3090', 'Cơ sở dữ liệu', 'Database Systems', '3(2-1-1-6)', 'Buổi 2: Bài tập thực hành', '2', '5', '1015-1145', '5', '6', 'Sáng', '2-17', 'B1-301', 'TN', '72', '85', 'Đang xếp TKB', 'LT+BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Trường CNTT&TT', '150502', '150502', 'IT3090', 'Cơ sở dữ liệu', 'Database Systems', '3(2-1-1-6)', 'Lớp chiều Thứ 4', '1', '4', '1410-1645', '9', '11', 'Chiều', '2-17', 'B1-205', 'TN', '60', '85', 'Đang xếp TKB', 'LT+BT', 'AB', 'CT CHUẨN'],

  // EM1180 - Văn hóa kinh doanh và tinh thần khởi nghiệp
  ['20261', 'Trường Kinh tế', '150601', '150601', 'EM1180', 'Văn hóa kinh doanh và tinh thần khởi nghiệp', 'Business Culture and Entrepreneurship', '2(2-0-0-4)', 'Môn bổ trợ tự chọn', '1', '5', '0645-0815', '1', '2', 'Sáng', '2-16', 'C7-205', '', '98', '100', 'Đang xếp TKB', 'LT+BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Trường Kinh tế', '150602', '150602', 'EM1180', 'Văn hóa kinh doanh và tinh thần khởi nghiệp', 'Business Culture and Entrepreneurship', '2(2-0-0-4)', 'Lớp Thứ 7 sáng', '1', '7', '0825-1005', '3', '4', 'Sáng', '2-16', 'C7-302', '', '54', '100', 'Đang xếp TKB', 'LT+BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Trường Kinh tế', '150603', '150603', 'EM1180', 'Văn hóa kinh doanh và tinh thần khởi nghiệp', 'Business Culture and Entrepreneurship', '2(2-0-0-4)', 'Chương trình SIE', '1', '6', '1230-1400', '7', '8', 'Chiều', '2-16', 'D4-202', '', '40', '60', 'Đang xếp TKB', 'LT+BT', 'AB', 'SIE'],

  // PE1014 - Giáo dục thể chất (Cầu lông)
  ['20261', 'Khoa GDTC', '150701', '150701', 'PE1014', 'Giáo dục thể chất - Cầu lông', 'Physical Education - Badminton', '0(0-0-2-0)', 'Nhà thi đấu Bách Khoa', '1', '6', '0645-0815', '1', '2', 'Sáng', '2-16', 'NTĐ-Sân 2', '', '34', '40', 'Đang xếp TKB', 'BT', 'AB', 'CT CHUẨN'],
  ['20261', 'Khoa GDTC', '150702', '150702', 'PE1014', 'Giáo dục thể chất - Cầu lông', 'Physical Education - Badminton', '0(0-0-2-0)', 'Nhà thi đấu Bách Khoa', '1', '7', '1015-1145', '5', '6', 'Sáng', '2-16', 'NTĐ-Sân 3', '', '29', '40', 'Đang xếp TKB', 'BT', 'AB', 'CT CHUẨN']
];
