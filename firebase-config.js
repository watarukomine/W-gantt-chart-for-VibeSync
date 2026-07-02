// VibeSync - Firebase Project Configuration
//
// Fill this in with the values from your own Firebase project:
// Firebase Console > Project settings > General > "Your apps" > SDK setup and configuration.
//
// This file is safe to publish/commit. Firebase web config values are not
// secret - they only identify which project to talk to. Access control is
// enforced separately by Firestore Security Rules (see firestore.rules) and
// by Firebase Authentication, not by hiding this file.
//
// Until you replace the placeholder values below, VibeSync automatically
// falls back to local "デモモード" (offline, single-device, no login) so the
// app still works out of the box.
const firebaseConfig = {
    apiKey: "YOUR_API_KEY",
    authDomain: "YOUR_PROJECT_ID.firebaseapp.com",
    projectId: "YOUR_PROJECT_ID",
    storageBucket: "YOUR_PROJECT_ID.appspot.com",
    messagingSenderId: "YOUR_SENDER_ID",
    appId: "YOUR_APP_ID"
};
