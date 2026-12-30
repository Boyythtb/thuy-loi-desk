import type { AppDatabase, DocumentItem } from '../types/app';
import { todayISO } from '../lib/utils';
import { LOCAL_DEFAULT_KEYS } from './localKeys';

export interface DocTemplate {
  id: string;
  name: string;
  docType: string;
  description: string;
  content: (siteName: string, dateVN: string) => string;
}

export const DOCUMENT_TEMPLATES: DocTemplate[] = [
  {
    id: 'tpl-field-report',
    name: 'Báo cáo tiến độ ngày',
    docType: 'Báo cáo ngày',
    description: 'Ghi nhanh nhân lực, thời tiết, khối lượng thực hiện trong ngày',
    content: (site, dateVN) =>
      `CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc\n---\n\nBÁO CÁO TIẾN ĐỘ CÔNG VIỆC NGÀY ${dateVN}\nCông trình / Hạng mục: ${site}\n\n1. Thời tiết & hiện trường:\n- Buổi sáng: Nắng ráo, mặt bằng thi công thuận lợi.\n- Buổi chiều: ...\n\n2. Nhân lực & máy móc:\n- Nhân công trực tiếp: ... người\n- Máy móc thiết bị: ...\n\n3. Nội dung công việc đã thực hiện:\n- ...\n- ...\n\n4. Khó khăn, vướng mắc & đề xuất:\n- ...\n\n5. Kế hoạch ngày tiếp theo:\n- ...\n\nNgười lập báo cáo\n(Ký và ghi rõ họ tên)`,
  },
  {
    id: 'tpl-site-minute',
    name: 'Biên bản kiểm tra hiện trường',
    docType: 'Biên bản',
    description: 'Mẫu biên bản ghi nhận thực tế, có chỗ ký các bên liên quan',
    content: (site, dateVN) =>
      `CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc\n---\n\nBIÊN BẢN KIỂM TRA HIỆN TRƯỜNG\nSố: ...../BB-HT\n\nHôm nay, ngày ${dateVN}, tại công trình: ${site}\n\nI. Thành phần tham gia:\n1. Đại diện chủ đầu tư / đơn vị quản lý: Ông/Bà ...\n2. Đại diện đơn vị tư vấn / giám sát: Ông/Bà ...\n3. Đại diện đơn vị thi công: Ông/Bà ...\n\nII. Nội dung kiểm tra:\n- Hiện trạng thực tế: ...\n- Đánh giá chất lượng / kích thước: ...\n\nIII. Kết luận & thống nhất:\n- ...\n\nBiên bản được lập thành 02 bản có giá trị như nhau.\n\nĐẠI DIỆN CÁC BÊN KÝ TÊN\nBên kiểm tra                    Bên thi công`,
  },
  {
    id: 'tpl-material-request',
    name: 'Phiếu đề nghị cấp vật tư',
    docType: 'Đề nghị vật tư',
    description: 'Đề nghị xuất xi măng, cát, đá, thép hoặc vật tư phụ',
    content: (site, dateVN) =>
      `PHIẾU ĐỀ NGHỊ CẤP VẬT TƯ\nNgày lập: ${dateVN}\nCông trình: ${site}\n\nKính gửi: Ban quản lý / Bộ phận vật tư\n\nĐề nghị cấp các loại vật tư phục vụ thi công như sau:\n1. Xi măng PCB30: ... bao\n2. Cát vàng xây dựng: ... m³\n3. Đá 1x2: ... m³\n4. Sắt thép các loại: ...\n5. Vật tư khác: ...\n\nThời gian cần vật tư: ngày .../.../...\nĐịa điểm giao nhận: ...\n\nNgười đề nghị                    Người duyệt`,
  },
  {
    id: 'tpl-meeting-note',
    name: 'Ghi chép cuộc họp',
    docType: 'Ghi chép họp',
    description: 'Lưu lại nội dung chính, kết luận và phân công sau buổi họp',
    content: (site, dateVN) =>
      `GHI CHÉP CUỘC HỌP\nNgày: ${dateVN}\nLiên quan công trình: ${site}\n\n- Chủ trì: ...\n- Thành phần tham dự: ...\n\n1. Các nội dung đã trao đổi:\n- ...\n- ...\n\n2. Kết luận chính:\n- ...\n\n3. Việc cần làm tiếp theo:\n- [Ai làm] - [Nội dung] - [Hạn hoàn thành]`,
  },
];

export function createInitialDatabase(): AppDatabase {
  const today = todayISO();
  const [y, m] = today.split('-');
  const d1 = `${y}-${m}-02`;
  const d2 = `${y}-${m}-03`;
  const d3 = `${y}-${m}-04`;

  const welcomeDoc: DocumentItem = {
    id: 'doc_sample_1',
    title: 'Mẫu báo cáo tiến độ công trường',
    docType: 'Báo cáo ngày',
    siteName: 'Tuyến kênh nội đồng (Mẫu)',
    date: today,
    content: DOCUMENT_TEMPLATES[0].content('Tuyến kênh nội đồng (Mẫu)', `${today.split('-')[2]}/${m}/${y}`),
    pinned: true,
    updatedAt: new Date().toISOString(),
  };

  return {
    version: 1,
    settings: {
      ownerName: '',
      officeTitle: '',
      fontScale: 'normal',
      defaultSite: '',
      ai: {
        geminiKey: LOCAL_DEFAULT_KEYS.geminiKey,
        groqKey: LOCAL_DEFAULT_KEYS.groqKey,
        deepseekKey: LOCAL_DEFAULT_KEYS.deepseekKey,
        preferredProvider: 'auto',
      },
    },
    tasks: [
      {
        id: 'task_sample_1',
        title: 'Kiểm tra sổ chấm công và ghi chú thời tiết tuần này',
        note: 'Ví dụ mẫu — có thể bấm sửa hoặc xóa bất kỳ lúc nào.',
        category: 'Công trường',
        priority: 'Cao',
        dueDate: today,
        done: false,
        createdAt: new Date().toISOString(),
      },
      {
        id: 'task_sample_2',
        title: 'Soạn thảo biên bản kiểm tra hiện trường',
        note: 'Dùng kho mẫu sẵn có trong mục Văn bản rồi in A4 hoặc tải Word.',
        category: 'Hồ sơ giấy tờ',
        priority: 'Trung bình',
        dueDate: today,
        done: false,
        createdAt: new Date().toISOString(),
      },
      {
        id: 'task_sample_3',
        title: 'Tổng hợp bảng theo dõi vật tư xi măng, cát, đá',
        note: 'Nhập/xuất file Excel ngay trong mục Bảng tính.',
        category: 'Họp & Báo cáo',
        priority: 'Thấp',
        dueDate: today,
        done: true,
        createdAt: new Date().toISOString(),
      },
    ],
    documents: [welcomeDoc],
    sheets: [
      {
        id: 'sheet_sample_1',
        name: 'Theo dõi vật tư mẫu',
        headers: ['STT', 'Tên vật tư', 'Đơn vị', 'Số lượng', 'Đơn giá (đ)', 'Ghi chú'],
        rows: [
          ['1', 'Xi măng PCB30', 'Bao', '120', '92000', 'Đợt 1'],
          ['2', 'Cát vàng', 'm³', '18.5', '340000', 'Đổ bê tông'],
          ['3', 'Đá 1x2', 'm³', '24', '390000', 'Kênh đoạn A'],
          ['4', 'Thép phi 10', 'Cây', '45', '125000', 'Gia cố thành'],
        ],
        updatedAt: new Date().toISOString(),
      },
    ],
    attendance: {
      [d1]: {
        date: d1,
        status: 'full',
        weather: 'Nắng',
        site: 'Công trình kênh mương chính',
        note: 'Khởi công dọn mặt bằng',
      },
      [d2]: {
        date: d2,
        status: 'full',
        weather: 'Âm u',
        site: 'Công trình kênh mương chính',
        note: 'Đo đạc cao độ',
      },
      [d3]: {
        date: d3,
        status: 'overtime',
        weather: 'Nắng',
        site: 'Công trình kênh mương chính',
        note: 'Đổ bê tông đáy kênh',
      },
    },
    contacts: [
      {
        id: 'ct_sample_1',
        name: 'Cửa hàng Vật tư Minh Phát (Mẫu)',
        role: 'Cung cấp xi măng, sắt thép',
        phone: '0900 123 456',
        group: 'Vật tư',
        note: 'Giao hàng buổi sáng, gọi trước 1 ngày',
      },
      {
        id: 'ct_sample_2',
        name: 'Đội thi công số 1 (Mẫu)',
        role: 'Nhân công đào đắp & bê tông',
        phone: '0911 222 333',
        group: 'Nhà thầu & Đội',
        note: 'Phụ trách đoạn tuyến đầu kênh',
      },
    ],
    links: [
      {
        id: 'lnk_sample_1',
        title: 'Google Drive lưu hồ sơ công trình (mẫu)',
        url: 'https://drive.google.com',
        category: 'Kho hồ sơ',
        note: 'Thay bằng đường dẫn thư mục thật của gia đình',
      },
    ],
  };
}
