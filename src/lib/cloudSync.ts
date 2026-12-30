import { doc, getDoc, onSnapshot, setDoc, type Unsubscribe } from 'firebase/firestore';
import { firestore } from './firebase';
import type { AppDatabase } from '../types/app';

export const CHAT_STORAGE_KEY = 'thuyloi_desk_ai_chat_v1';

export interface CloudSyncPayload {
  dbJson: string;
  aiChatJson: string;
  email: string;
  updatedAt: string;
  deviceLabel: string;
}

function getSafeDbForCloud(db: AppDatabase): AppDatabase {
  // Không đẩy API key cá nhân lên Firestore để bảo mật key cục bộ
  return {
    ...db,
    settings: {
      ...db.settings,
      ai: {
        geminiKey: '',
        groqKey: '',
        deepseekKey: '',
        preferredProvider: db.settings.ai.preferredProvider,
      },
    },
  };
}

export async function pushCloudData(
  uid: string,
  email: string,
  db: AppDatabase,
  aiChatJson: string
): Promise<string> {
  const updatedAt = new Date().toISOString();
  const payload: CloudSyncPayload = {
    dbJson: JSON.stringify(getSafeDbForCloud(db)).slice(0, 890000),
    aiChatJson: (aiChatJson || '[]').slice(0, 390000),
    email: email.slice(0, 200),
    updatedAt,
    deviceLabel: navigator.userAgent.includes('Windows') ? 'Windows Desktop' : 'Thiết bị khác',
  };
  await setDoc(doc(firestore, 'thuyloi_users', uid), payload);
  return updatedAt;
}

export async function pullCloudData(uid: string): Promise<CloudSyncPayload | null> {
  const snap = await getDoc(doc(firestore, 'thuyloi_users', uid));
  if (!snap.exists()) return null;
  return snap.data() as CloudSyncPayload;
}

export function subscribeCloudData(
  uid: string,
  onData: (data: CloudSyncPayload) => void
): Unsubscribe {
  return onSnapshot(doc(firestore, 'thuyloi_users', uid), (snap) => {
    if (snap.exists()) {
      onData(snap.data() as CloudSyncPayload);
    }
  });
}

export function mergeCloudIntoLocalDb(localDb: AppDatabase, remoteDb: AppDatabase): AppDatabase {
  return {
    ...remoteDb,
    settings: {
      ...remoteDb.settings,
      ai: {
        ...localDb.settings.ai,
        preferredProvider: remoteDb.settings?.ai?.preferredProvider ?? localDb.settings.ai.preferredProvider,
      },
    },
  };
}
