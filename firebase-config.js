import { initializeApp } from "firebase/app";
import { getAuth, GoogleAuthProvider } from "firebase/auth";
import { getFirestore } from "firebase/firestore";

const firebaseConfig = {
  apiKey: "AIzaSyCH6oJ44iR2gLLxczmWNNTesTGn4jLx0mI",
  authDomain: "indailab.firebaseapp.com",
  projectId: "indailab",
  storageBucket: "indailab.firebasestorage.app",
  messagingSenderId: "620705255339",
  appId: "1:620705255339:web:eac5aeac1c92f6be0d0cee"
};

const app = initializeApp(firebaseConfig);
export const auth = getAuth(app);
export const db = getFirestore(app);
export const googleProvider = new GoogleAuthProvider();
