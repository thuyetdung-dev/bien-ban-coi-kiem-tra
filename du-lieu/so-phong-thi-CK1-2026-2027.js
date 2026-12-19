/*
 * Số phòng thi và số học sinh từng phòng – Kiểm tra cuối học kỳ I, năm học 2026–2027
 * Nguồn: "DANH SÁCH SỐ LƯỢNG HỌC SINH TỪNG PHÒNG KIỂM TRA CUỐI HỌC KỲ I - NH 2026-2027"
 *        (bản PDF để cùng thư mục: SL_HS_phong_thi_CK1_2026-2027.pdf)
 *
 * Cách ghi phòng: { '1-12': 24, '13': 23 } nghĩa là phòng 1 đến 12 mỗi phòng 24 học sinh, phòng 13 có 23 học sinh.
 * Kỳ sau chỉ cần sửa các con số trong tệp này, không phải sửa mã của trang.
 *
 * - khoi: phòng thi chung của cả khối (dùng cho các môn cả khối cùng làm: Toán, Ngữ văn, …)
 * - mon:  môn lựa chọn có phòng riêng (khối 12)
 * - ca:   các ca/lượt môn lựa chọn trong lịch thi (khóa: ngày-buổi-khối), gồm những môn nào ở bảng "mon"
 * - phongHN: phòng được tô màu trong danh sách = phòng có học sinh hòa nhập (làm đề riêng), kèm số em.
 *            Danh sách tô màu nhưng không ghi số em thì để null (biên bản ghi "có HSHN").
 */
window.SO_PHONG_THI = {
  ky: 'Kiểm tra cuối học kỳ I, năm học 2026–2027',
  nguon: 'Danh sách số lượng học sinh từng phòng kiểm tra cuối học kỳ I, năm học 2026–2027',

  khoi: {
    10: {
      phong: { '1-12': 24, '13-15': 23, '16-23': 24, '24-33': 23 },
      toHop: { XH: '1-15', TN: '16-33' },
      hoaNhap: { XH: 14, TN: 3 },
      phongHN: { 15: 14, 33: 3 },
    },
    11: {
      phong: { '1-5': 25, '6-14': 24, '15-19': 25, '20-25': 24 },
      toHop: { XH: '1-14', TN: '15-25' },
      hoaNhap: { XH: 6, TN: 3 },
      phongHN: { 14: 6, 25: 3 },
    },
    12: {
      phong: { '1-12': 24, '13-27': 23 },
      phongHN: { 27: null },
    },
  },

  mon: {
    // Khối 10, 11: Toán, Văn, Anh… thi đủ các phòng của khối; Hóa học chỉ thi các phòng tổ hợp TN
    10: {
      'Hóa học': { phong: { '16-23': 24, '24-33': 23 }, hoaNhap: 3, phongHN: { 33: 3 } },
    },
    11: {
      'Hóa học': { phong: { '15-19': 25, '20-25': 24 }, hoaNhap: 3, phongHN: { 25: 3 } },
    },
    12: {
      'Vật lý': { phong: { '1-10': 23, '11-12': 22 } },
      'Địa lý': { phong: { '13-14': 21, '15-16': 20 }, hoaNhap: 7, phongHN: { 16: 7 } },
      'Lịch sử': { phong: { '1-6': 24, '7-9': 23 }, hoaNhap: 11, phongHN: { 9: 11 } },
      'Tin học': { phong: { '10': 23, '11': 7 }, hoaNhap: 2, phongHN: { 11: 2 } },
      'Sinh học': { phong: { '11': 16, '12': 23 }, phongHN: { 11: null } },
      'Tiếng Anh': { phong: { '1-2': 24, '3-18': 23 }, hoaNhap: 5, phongHN: { 18: 5 } },
      'Hóa học': { phong: { '1': 24, '2-7': 23 }, hoaNhap: 1, phongHN: { 7: 1 } },
      'GDKT&PL': { phong: { '8': 24, '9': 23 }, hoaNhap: 8, phongHN: { 9: 8 } },
      'Môn trùng tổ hợp': {
        phong: { '6': 1, '7': 2 },
        ghiChu: [
          'Môn Địa: 1 học sinh lớp 12A03 trùng tổ hợp, kiểm tra cùng lượt Hóa học/GDKT&PL tại phòng 06.',
          'Môn Sinh: 2 học sinh lớp 12A05, 12A06 trùng tổ hợp, kiểm tra cùng lượt Hóa học/GDKT&PL tại phòng 07.',
        ],
      },
    },
  },

  ca: {
    // Hóa học khối 11, 10: bốc thăm giám thị cho các phòng tổ hợp TN
    '19/12/2026-Sáng-11': { hoa: { mon: ['Hóa học'] } },
    '19/12/2026-Chiều-10': { hoa: { mon: ['Hóa học'] } },
    '21/12/2026-Sáng-12': {
      1: {
        mon: ['Vật lý', 'Địa lý'],
        ghiChu: ['Theo danh sách, ca này chỉ có Vật lý (P.1–P.12) và Địa lý (P.13–P.16). GDKT&PL kiểm tra ở lượt môn ghép sáng 22/12 (P.8–P.9).'],
      },
      2: {
        mon: ['Lịch sử', 'Tin học', 'Sinh học'],
        ghiChu: ['Phòng 11 có 2 môn trong phòng: Tin học (7 học sinh) và Sinh học (16 học sinh).'],
      },
    },
    '22/12/2026-Sáng-12': {
      ghep: { mon: ['Hóa học', 'GDKT&PL', 'Môn trùng tổ hợp'] },
    },
  },
};
