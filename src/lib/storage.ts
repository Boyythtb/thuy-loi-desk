import type { AppDatabase } from '../types/app';
import { createInitialDatabase } from '../data/sampleData';

const STORAGE_KEY = 'thuyloi_desk_db_v1';

export function loadDatabase(): AppDatabase {
  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    if (!raw) {
      const init = createInitialDatabase();
      saveDatabase(init);
      return init;
    }
    const parsed = JSON.parse(raw) as Partial<AppDatabase>;
    const fallback = createInitialDatabase();
    return {
      version: 1,
      settings: {
        ...fallback.settings,
        ...(parsed.settings ?? {}),
        ai: {
          ...fallback.settings.ai,
          ...(parsed.settings?.ai ?? {}),
        },
      },
      tasks: Array.isArray(parsed.tasks) ? parsed.tasks : fallback.tasks,
      documents: Array.isArray(parsed.documents) ? parsed.documents : fallback.documents,
      sheets: Array.isArray(parsed.sheets) && parsed.sheets.length > 0 ? parsed.sheets : fallback.sheets,
      attendance: parsed.attendance && typeof parsed.attendance === 'object' ? parsed.attendance : fallback.attendance,
      contacts: Array.isArray(parsed.contacts) ? parsed.contacts : fallback.contacts,
      links: Array.isArray(parsed.links) ? parsed.links : fallback.links,
    };
  } catch {
    return createInitialDatabase();
  }
}

export function saveDatabase(db: AppDatabase): void {
  try {
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(db));
  } catch (err) {
    console.error('Không thể lưu dữ liệu vào localStorage:', err);
  }
}

export function downloadJSONBackup(db: AppDatabase): void {
  const blob = new Blob([JSON.stringify(db, null, 2)], { type: 'application/json;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const dateTag = new Date().toISOString().slice(0, 10);
  a.href = url;
  a.download = `ThuyLoiDesk-SaoLuu-${dateTag}.json`;
  a.click();
  URL.revokeObjectURL(url);
}
