import { initializeApp } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js";
import { initializeFirestore } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";
import { getAuth } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js";

export const USE_FIREBASE = true;

export const firebaseConfig = {
  apiKey: "AIzaSyCnQcsv8TekFkOyOPnb3UWZytPq7zBxLfI",
  authDomain: "my-apps-a87a3.firebaseapp.com",
  projectId: "my-apps-a87a3",
  storageBucket: "my-apps-a87a3.firebasestorage.app",
  messagingSenderId: "880270085984",
  appId: "1:880270085984:web:d65a0c381172def3af1805"
};

let app = null, firestore = null, auth = null;

if (USE_FIREBASE) {
  app = initializeApp(firebaseConfig);
  // Restrictive ISP/VPN များတွင် WebChannel Timeout မဖြစ်စေရန် Long Polling ဖွင့်ထားသည်
  firestore = initializeFirestore(app, {
    experimentalForceLongPolling: true,
    useFetchStreams: false
  });
  auth = getAuth(app);
}

export { app, firestore, auth };
