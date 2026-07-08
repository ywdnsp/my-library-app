import { initializeApp } from 'firebase/app';
import { getAuth, GoogleAuthProvider, signInWithPopup, signOut, onAuthStateChanged } from 'firebase/auth';
import { getFirestore, collection, doc, setDoc, getDoc, getDocs, query, where, onSnapshot, addDoc, updateDoc, deleteDoc, getDocFromServer, writeBatch } from 'firebase/firestore';
import defaultFirebaseConfig from '../firebase-applet-config.json';

// Use environment variables if set (VITE_ prefixed for client side in Vite),
// otherwise fall back to the project's static firebase-applet-config.json.
// This allows users to easily plug in their own custom Firebase console configuration.
const metaEnv = (import.meta as any).env || {};
const firebaseConfig = {
  apiKey: defaultFirebaseConfig.apiKey || metaEnv.VITE_FIREBASE_API_KEY,
  authDomain: defaultFirebaseConfig.authDomain || metaEnv.VITE_FIREBASE_AUTH_DOMAIN,
  projectId: defaultFirebaseConfig.projectId || metaEnv.VITE_FIREBASE_PROJECT_ID,
  storageBucket: defaultFirebaseConfig.storageBucket || metaEnv.VITE_FIREBASE_STORAGE_BUCKET,
  messagingSenderId: defaultFirebaseConfig.messagingSenderId || metaEnv.VITE_FIREBASE_MESSAGING_SENDER_ID,
  appId: defaultFirebaseConfig.appId || metaEnv.VITE_FIREBASE_APP_ID,
};

const app = initializeApp(firebaseConfig);
export const auth = getAuth(app);

// For custom database IDs (like the AI Studio sandbox database), pass it.
// If connecting to a user's standard Firebase project, it usually uses the standard (default) database.
const databaseId = (defaultFirebaseConfig as any).firestoreDatabaseId || metaEnv.VITE_FIREBASE_DATABASE_ID;

export const db = databaseId ? getFirestore(app, databaseId) : getFirestore(app);
export const googleProvider = new GoogleAuthProvider();
export const googleSheetsProvider = new GoogleAuthProvider();
googleSheetsProvider.addScope('https://www.googleapis.com/auth/spreadsheets.readonly');

export enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

export interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId: string | undefined;
    email: string | null | undefined;
    emailVerified: boolean | undefined;
    isAnonymous: boolean | undefined;
    tenantId: string | null | undefined;
    providerInfo: {
      providerId: string;
      displayName: string | null;
      email: string | null;
      photoUrl: string | null;
    }[];
  }
}

export function handleFirestoreError(error: unknown, operationType: OperationType, path: string | null) {
  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: auth.currentUser?.uid,
      email: auth.currentUser?.email,
      emailVerified: auth.currentUser?.emailVerified,
      isAnonymous: auth.currentUser?.isAnonymous,
      tenantId: auth.currentUser?.tenantId,
      providerInfo: auth.currentUser?.providerData.map(provider => ({
        providerId: provider.providerId,
        displayName: provider.displayName,
        email: provider.email,
        photoUrl: provider.photoURL
      })) || []
    },
    operationType,
    path
  }
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

export { GoogleAuthProvider, signInWithPopup, signOut, onAuthStateChanged, collection, doc, setDoc, getDoc, getDocs, query, where, onSnapshot, addDoc, updateDoc, deleteDoc, getDocFromServer, writeBatch };
