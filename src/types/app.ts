export type ModuleId =
  | 'dashboard'
  | 'ai_assistant'
  | 'bien_ban_designer'
  | 'file_converter'
  | 'doc_compare'
  | 'doc_translator'
  | 'wifi_share'
  | 'cad_viewer'
  | 'disk_cleaner'
  | 'tasks'
  | 'spreadsheet'
  | 'attendance'
  | 'converter'
  | 'contacts'
  | 'settings';

export type FontScale = 'normal' | 'large' | 'xlarge';

export type TaskCategory = 'Công trường' | 'Hồ sơ giấy tờ' | 'Họp & Báo cáo' | 'Khác';
export type TaskPriority = 'Cao' | 'Trung bình' | 'Thấp';

export interface TaskItem {
  id: string;
  title: string;
  note: string;
  category: TaskCategory;
  priority: TaskPriority;
  dueDate: string; // YYYY-MM-DD
  dueTime?: string; // HH:mm
  remind?: boolean;
  notified?: boolean;
  done: boolean;
  createdAt: string;
}

export interface DocumentItem {
  id: string;
  title: string;
  docType: string;
  siteName: string;
  date: string;
  content: string;
  pinned: boolean;
  updatedAt: string;
}

export interface SpreadsheetData {
  id: string;
  name: string;
  headers: string[];
  rows: string[][];
  updatedAt: string;
}

export type AttendanceStatus = 'full' | 'half' | 'overtime' | 'off';
export type WeatherType = 'Nắng' | 'Âm u' | 'Mưa';

export interface AttendanceRecord {
  date: string; // YYYY-MM-DD
  status: AttendanceStatus;
  weather: WeatherType;
  site: string;
  note: string;
}

export interface ContactItem {
  id: string;
  name: string;
  role: string;
  phone: string;
  group: 'Chủ đầu tư' | 'Nhà thầu & Đội' | 'Vật tư' | 'Cơ quan' | 'Khác';
  note: string;
}

export interface ReferenceLink {
  id: string;
  title: string;
  url: string;
  category: string;
  note: string;
}

export interface AiSettings {
  geminiKey: string;
  groqKey: string;
  deepseekKey: string;
  preferredProvider: 'auto' | 'groq' | 'deepseek' | 'gemini';
}

export interface AppSettings {
  ownerName: string;
  officeTitle: string;
  fontScale: FontScale;
  defaultSite: string;
  ai: AiSettings;
}

export interface AppDatabase {
  version: number;
  settings: AppSettings;
  tasks: TaskItem[];
  documents: DocumentItem[];
  sheets: SpreadsheetData[];
  attendance: Record<string, AttendanceRecord>;
  contacts: ContactItem[];
  links: ReferenceLink[];
}
