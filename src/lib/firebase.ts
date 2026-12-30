import { initializeApp, getApps } from 'firebase/app';
import { getAuth } from 'firebase/auth';
import { getFirestore } from 'firebase/firestore';

export const firebaseConfig = {
  apiKey: 'AIzaSyAVyfE6UokZhfdCLi84d50F-b7B3APZeew',
  authDomain: 'tboy-product-1a536.firebaseapp.com',
  projectId: 'tboy-product-1a536',
  storageBucket: 'tboy-product-1a536.firebasestorage.app',
  messagingSenderId: '257793543334',
  appId: '1:257793543334:web:8872c59950b2cbc07eb867',
};

const app = getApps().length > 0 ? getApps()[0] : initializeApp(firebaseConfig);

export const auth = getAuth(app);
export const firestore = getFirestore(app);
