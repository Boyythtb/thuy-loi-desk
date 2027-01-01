export interface NativeFileEntry {
  path: string;
  name: string;
  size: number;
}

export interface NativeConvertPayload {
  action: string;
  files: string[];
  outDir?: string | null;
  options?: Record<string, unknown>;
}

export interface DiffRow {
  type: 'equal' | 'insert' | 'delete' | 'replace';
  old: string;
  new: string;
}

export interface NativeConvertResult {
  ok: boolean;
  output?: string;
  outputs?: string[];
  preview?: string;
  count?: number;
  pages?: number;
  layers?: string[];
  entityCount?: number;
  translatedCount?: number;
  totalCount?: number;
  diffRows?: DiffRow[];
  totalRows?: number;
  addedCount?: number;
  removedCount?: number;
  changedCount?: number;
  sameCount?: number;
  similarityPct?: number;
  oldName?: string;
  newName?: string;
  engine?: string;
  error?: string;
  detail?: string;
}

export interface NativeProbeResult {
  ok: boolean;
  python?: string;
  engines?: Record<string, boolean>;
  libreoffice?: boolean;
}

export interface WifiShareFile {
  name: string;
  size: number;
  path: string;
  direction: 'from_phone' | 'from_pc';
  time: string;
}

export interface WifiShareStatus {
  running: boolean;
  url?: string;
  ip?: string;
  port?: number;
  saveDir?: string;
  qrDataUrl?: string;
  files: WifiShareFile[];
}

export interface DriveInfo {
  letter: string;
  label: string;
  totalBytes: number;
  freeBytes: number;
  usedBytes: number;
  usedPct: number;
}

export interface CleanItem {
  id: string;
  label: string;
  description: string;
  bytes: number;
  count: number;
  path?: string;
}

export interface LargeFileItem {
  name: string;
  path: string;
  bytes: number;
  ext: string;
}

export interface SystemSettingsState {
  autoStart: boolean;
  minimizeToTray: boolean;
}

export interface UpdateState {
  status: 'idle' | 'checking' | 'available' | 'not-available' | 'downloading' | 'downloaded' | 'error';
  currentVersion: string;
  latestVersion?: string;
  percent?: number;
  bytesPerSecond?: number;
  transferred?: number;
  total?: number;
  message?: string;
}

export interface EngineSetupState {
  status: 'idle' | 'downloading' | 'extracting' | 'ready' | 'error';
  engineVersion?: string;
  percent?: number;
  bytesPerSecond?: number;
  transferred?: number;
  total?: number;
  message?: string;
}

export interface ThuyLoiDesktopAPI {
  isDesktop: boolean;
  platform: string;
  pickFiles: (filters?: { name: string; extensions: string[] }[]) => Promise<NativeFileEntry[]>;
  pickFolder: () => Promise<string | null>;
  convert: (payload: NativeConvertPayload) => Promise<NativeConvertResult>;
  extractCadInfo?: (payload: { fileName: string; base64Data: string }) => Promise<{ ok: boolean; texts?: string[]; error?: string }>;
  probeEngines: () => Promise<NativeProbeResult>;
  showInFolder: (targetPath: string) => Promise<boolean>;
  wifiStart: (saveDir?: string) => Promise<WifiShareStatus>;
  wifiStop: () => Promise<WifiShareStatus>;
  wifiStatus: () => Promise<WifiShareStatus>;
  wifiSharePcFiles: (paths: string[]) => Promise<WifiShareStatus>;
  showNotification: (title: string, body: string, targetModule?: string) => Promise<boolean>;
  onNavigateModule?: (cb: (moduleId: string) => void) => () => void;
  getSystemSettings: () => Promise<SystemSettingsState>;
  setAutoStart: (enabled: boolean) => Promise<SystemSettingsState>;
  diskGetDrives: () => Promise<DriveInfo[]>;
  diskScanJunk: () => Promise<CleanItem[]>;
  diskCleanJunk: (ids: string[]) => Promise<{ ok: boolean; freedBytes: number; errors: string[] }>;
  diskScanLargeFiles: (driveLetter: string, minMB?: number) => Promise<LargeFileItem[]>;
  getAppVersion: () => Promise<string>;
  checkForUpdates: () => Promise<{ ok: boolean; error?: string }>;
  downloadUpdate: () => Promise<{ ok: boolean; error?: string }>;
  installUpdateNow: () => Promise<void>;
  onUpdateState: (cb: (state: UpdateState) => void) => () => void;
  retryEngineSetup?: () => Promise<boolean>;
  onEngineSetupState?: (cb: (state: EngineSetupState) => void) => () => void;
}

declare global {
  interface Window {
    thuyLoiDesktop?: ThuyLoiDesktopAPI;
  }
}
