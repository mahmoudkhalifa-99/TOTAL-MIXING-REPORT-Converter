import { initializeApp } from 'firebase/app';
import { getFirestore } from 'firebase/firestore';

// Web app configuration of the "khalifa-991" Firebase project.
// (This config is not a secret; access is controlled by the Firestore security rules.)
const firebaseConfig = {
  apiKey: 'AIzaSyB7gcs3eut1V-oCB_QcMplxr_cRDxM6G98',
  authDomain: 'khalifa-991.firebaseapp.com',
  projectId: 'khalifa-991',
  storageBucket: 'khalifa-991.firebasestorage.app',
  messagingSenderId: '526145852894',
  appId: '1:526145852894:web:db38079a3330707892f94f',
};

export const firebaseApp = initializeApp(firebaseConfig);
export const db = getFirestore(firebaseApp);
