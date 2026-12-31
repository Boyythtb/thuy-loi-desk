import { initializeApp, getApps } from 'firebase/app';
import { getAuth } from 'firebase/auth';
import { getFirestore } from 'firebase/firestore';

export const firebaseConfig = {
  apiKey: 'AIzaSyCEg5udjCoLOPhertSgcYG27PA2JwWA8HI',
  authDomain: 'thuyloi-desk-2000.firebaseapp.com',
  projectId: 'thuyloi-desk-2000',
  storageBucket: 'thuyloi-desk-2000.firebasestorage.app',
  messagingSenderId: '493024407608',
  appId: '1:493024407608:web:214105cf112f81c02cb6cd',
};

const app = getApps().length > 0 ? getApps()[0] : initializeApp(firebaseConfig);

export const auth = getAuth(app);
export const firestore = getFirestore(app);
