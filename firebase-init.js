// firebase-init.js
import { initializeApp } from "https://www.gstatic.com/firebasejs/12.13.0/firebase-app.js";
import { getAnalytics } from "https://www.gstatic.com/firebasejs/12.13.0/firebase-analytics.js";

const firebaseConfig = {
  apiKey: "AIzaSyBRIowJsZFI_HEfccmtqhMGrUIEto5SMoE",
  authDomain: "zefta-5849f.firebaseapp.com",
  projectId: "zefta-5849f",
  storageBucket: "zefta-5849f.firebasestorage.app",
  messagingSenderId: "41369020651",
  appId: "1:41369020651:web:0eed6da281feaf8e7ff6ae",
  measurementId: "G-P294MZDKV8"
};

// تهيئة Firebase
const app = initializeApp(firebaseConfig);
const analytics = getAnalytics(app);

// تصدير المتغير 'app' لكي تتمكن من استخدامه في ملفات أخرى إذا احتجت مستقبلاً لقاعدة البيانات أو المصادقة
export { app, analytics };