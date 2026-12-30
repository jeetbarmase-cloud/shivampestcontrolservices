# Shivam Pest Control — Android App

Is folder mein **Shivam Pest Control** ka ready-to-build **Android Studio (Kotlin)** project hai jo seedha aapki live website (`https://shivampestcontrolservices.vercel.app`) ko native Android app mein chalata hai.

## Features
- Branded **forest-green splash screen** + **SPC launcher icon** (all densities `mdpi` → `xxxhdpi`)
- Full JavaScript & localStorage support (Web3Forms email + Firebase Admin Dashboard sab kaam karte hain)
- **Swipe-to-refresh** (pull down to reload)
- Native **Call (`tel:`)**, **WhatsApp (`wa.me`)**, **Email (`mailto:`)**, **Instagram**, aur **Google Maps** links support
- **Offline fallback screen** with *Retry* & *Call 9685591545* buttons
- **File upload support** (Admin dashboard mein `.xlsx` upload ke liye)
- Hardware/gesture **Back button** navigation

---

## Option 1: APK Kaise Banayein (Android Studio)
*(Is PC par abhi Java / Android SDK installed nahi hai — Android Studio install karne ke baad sirf 3 click hain)*

1. [Android Studio](https://developer.android.com/studio) install karein.
2. Android Studio kholkar **Open** → **`d:\project\android-app`** select karein.
3. Gradle sync hone dein (pehle baar ~2–3 min lagenge).
4. Menu mein: **Build → Build Bundle(s) / APK(s) → Build APK(s)** click karein.
5. Ready APK yahan milegi:
   `android-app\app\build\outputs\apk\debug\app-debug.apk`
   *(Play Store ke liye: **Build → Generate Signed Bundle / APK → Android App Bundle (`.aab`)**)*

---

## Option 2: Bina APK ke Aaj hi Phone mein App Install Karein (PWA — 5 Second!)
Website mein **`manifest.json`** aur **`sw.js`** already add kar diye gaye hain!

1. Push to GitHub → Vercel deploy hone dein.
2. Android phone ke **Chrome** mein `https://shivampestcontrolservices.vercel.app` kholo.
3. Chrome menu **`⋮`** → **`Install app`** / **`Add to Home screen`** dabao.
4. Home screen par **Shivam Pest Control** ka full-screen app icon aa jayega!
