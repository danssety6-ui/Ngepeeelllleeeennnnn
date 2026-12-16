

// FIX: Switched to Firebase v8 compat imports to resolve "module has no exported member" errors.
import firebase from "firebase/compat/app";
import "firebase/compat/auth";
import "firebase/compat/firestore";

const firebaseConfig = {
    apiKey: "AIzaSyALYjbZnHcmyDNms4o1pCYYZ2QSWqAzfzU",
    authDomain: "tagihanlistrik-5dda8.firebaseapp.com",
    projectId: "tagihanlistrik-5dda8",
    storageBucket: "tagihanlistrik-5dda8.appspot.com",
    messagingSenderId: "565421097281",
    appId: "1:565421097281:web:72a931a5fc779ebd9aa1c0",
    measurementId: "G-8BRLXRQW3F"
};

// FIX: Switched to Firebase v8 compat initialization with duplicate-init guard.
const app = firebase.apps.length ? firebase.app() : firebase.initializeApp(firebaseConfig);
export const auth = firebase.auth(app);
export const db = firebase.firestore(app);