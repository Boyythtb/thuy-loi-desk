import type { ModuleId } from '../types/app';

export interface ModuleConfig {
  id: ModuleId;
  label: string;
  shortLabel: string;
  description: string;
  iconName:
    | 'LayoutDashboard'
    | 'Sparkles'
    | 'ClipboardList'
    | 'RefreshCw'
    | 'GitCompareArrows'
    | 'Languages'
    | 'Wifi'
    | 'DraftingCompass'
    | 'HardDrive'
    | 'CheckSquare'
    | 'Table2'
    | 'CalendarCheck2'
    | 'Calculator'
    | 'BookUser'
    | 'Settings';
  group: 'Chính' | 'Văn phòng & Tin học' | 'Tiện ích';
}

export interface FutureModuleSlot {
  id: string;
  title: string;
  subtitle: string;
  tag: string;
}

/**
 * Danh sách mô-đun chính đang hoạt động.
 * Sau này khi bổ sung tính năng chuyên môn sâu (thủy lực, đào đắp, dự toán...),
 * chỉ cần khai báo thêm ở đây và gắn component vào App.tsx.
 */
export const APP_MODULES: ModuleConfig[] = [
  {
    id: 'dashboard',
    label: 'Bàn làm việc',
    shortLabel: 'Tổng quan',
    description: 'Xem nhanh việc hôm nay, lối tắt và tình hình tháng',
    iconName: 'LayoutDashboard',
    group: 'Chính',
  },
  {
    id: 'ai_assistant',
    label: 'Trợ lý AI Công việc',
    shortLabel: 'Trợ lý AI',
    description: 'Hỏi đáp công việc, đọc file & xuất thẳng Word (.docx) / Excel (.xlsx)',
    iconName: 'Sparkles',
    group: 'Chính',
  },
  {
    id: 'bien_ban_designer',
    label: 'Thiết kế biên bản',
    shortLabel: 'Biên bản',
    description: 'Từ file Dự toán & Bản vẽ → xuất Danh mục Biên bản, Nhật ký & mở rộng nhiều loại biên bản',
    iconName: 'ClipboardList',
    group: 'Chính',
  },
  {
    id: 'tasks',
    label: 'Sổ việc & Lịch nhắc',
    shortLabel: 'Sổ việc',
    description: 'Ghi việc cần làm, lọc theo hạn và mức độ ưu tiên',
    iconName: 'CheckSquare',
    group: 'Chính',
  },
  {
    id: 'file_converter',
    label: 'Chuyển đổi file & PDF',
    shortLabel: 'Đổi file',
    description: 'PDF ↔ Word/Excel/Ảnh, Quét phẳng CamScanner, công cụ PDF offline',
    iconName: 'RefreshCw',
    group: 'Văn phòng & Tin học',
  },
  {
    id: 'doc_compare',
    label: 'So sánh Word / PDF',
    shortLabel: 'So sánh',
    description: 'Tô màu đỏ/xanh chỗ thêm, xóa, sửa giữa bản cũ & bản mới',
    iconName: 'GitCompareArrows',
    group: 'Văn phòng & Tin học',
  },
  {
    id: 'doc_translator',
    label: 'Dịch tài liệu AI',
    shortLabel: 'Dịch file',
    description: 'Dịch Word, Excel, PDF giữ nguyên bảng biểu & bố cục (hỗ trợ song ngữ)',
    iconName: 'Languages',
    group: 'Văn phòng & Tin học',
  },
  {
    id: 'wifi_share',
    label: 'Gửi file qua Wi-Fi (QR)',
    shortLabel: 'Wi-Fi QR',
    description: 'Quét mã QR bằng điện thoại để bắn ảnh/file hai chiều siêu nhanh',
    iconName: 'Wifi',
    group: 'Văn phòng & Tin học',
  },
  {
    id: 'cad_viewer',
    label: 'Xem & đổi bản vẽ CAD',
    shortLabel: 'CAD',
    description: 'Xem nhanh bản vẽ DXF / DWG và xuất sang PDF / PNG sắc nét',
    iconName: 'DraftingCompass',
    group: 'Văn phòng & Tin học',
  },
  {
    id: 'spreadsheet',
    label: 'Bảng tính & Excel',
    shortLabel: 'Bảng tính',
    description: 'Mở/xuất file Excel (.xlsx), tự động cộng tổng, trung bình',
    iconName: 'Table2',
    group: 'Văn phòng & Tin học',
  },
  {
    id: 'attendance',
    label: 'Chấm công hiện trường',
    shortLabel: 'Chấm công',
    description: 'Theo dõi ngày công, thời tiết, xuất bảng công Excel',
    iconName: 'CalendarCheck2',
    group: 'Văn phòng & Tin học',
  },
  {
    id: 'disk_cleaner',
    label: 'Dọn rác & Ổ đĩa',
    shortLabel: 'Ổ đĩa',
    description: 'Kiểm tra dung lượng tất cả các ổ, dọn file tạm an toàn & tìm file nặng',
    iconName: 'HardDrive',
    group: 'Tiện ích',
  },
  {
    id: 'converter',
    label: 'Máy tính & Đổi đơn vị',
    shortLabel: 'Tính toán',
    description: 'Đổi sào/ha, l/s ↔ m³/h, tính diện tích & thể tích kênh hố',
    iconName: 'Calculator',
    group: 'Tiện ích',
  },
  {
    id: 'contacts',
    label: 'Danh bạ & Tài liệu',
    shortLabel: 'Danh bạ',
    description: 'Lưu số điện thoại đối tác, vật tư và liên kết hồ sơ',
    iconName: 'BookUser',
    group: 'Tiện ích',
  },
  {
    id: 'settings',
    label: 'Cỡ chữ & Sao lưu',
    shortLabel: 'Cài đặt',
    description: 'Chỉnh cỡ chữ to dễ đọc, sao lưu và khôi phục dữ liệu',
    iconName: 'Settings',
    group: 'Tiện ích',
  },
];

/**
 * Các khe cắm mô-đun chuyên môn sâu (sẵn sàng mở rộng trong các phiên bản sau).
 */
export const FUTURE_EXPERT_MODULES: FutureModuleSlot[] = [
  {
    id: 'hydraulics',
    title: 'Tính toán thủy lực kênh mương',
    subtitle: 'Công thức Manning, lưu lượng Q, vận tốc V, độ sâu nước tới hạn',
    tag: 'Sắp bổ sung',
  },
  {
    id: 'earthwork',
    title: 'Khối lượng đào đắp & mặt cắt',
    subtitle: 'Nhập trắc ngang, tự động cộng khối lượng đào đất / đắp bờ / bê tông',
    tag: 'Sắp bổ sung',
  },
  {
    id: 'boq-estimate',
    title: 'Dự toán & tổng hợp vật tư',
    subtitle: 'Bóc tách xi măng, cát, đá, thép theo định mức và xuất bảng Excel',
    tag: 'Sắp bổ sung',
  },
  {
    id: 'acceptance-docs',
    title: 'Hồ sơ nghiệm thu tự động',
    subtitle: 'Quản lý nhật ký thi công, biên bản nghiệm thu giai đoạn chuẩn mẫu',
    tag: 'Sắp bổ sung',
  },
];
