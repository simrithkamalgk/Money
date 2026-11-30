# Money — SK's money discipline app

Static web app (PWA) for GitHub Pages. All data lives in the "Money Discipline Tracker" Google Sheet; this app talks to its Apps Script.

Files: index.html (the app), sw.js (offline), manifest.webmanifest, icons. `Code.gs` is the Apps Script backend, kept here for reference: paste it into the sheet's Apps Script editor.

Nothing secret is stored in these files. The web app URL and app key are typed into the app on the phone and saved only there.

## Speaking an entry
Hold the 🎙 next to + and talk ("Swiggy 320", "salary 45000"), then let go: the Add form opens filled in, ready to save.
Slide left to cancel. Slide up to lock it hands-free; it finishes by itself after a pause, or tap ✓.
A quick tap, letting go before you say anything, a call or leaving the app throws the recording away and sends nothing.
The microphone is switched off the moment you let go or cancel. With GEMINI_KEY in the sheet's Script Properties the audio is understood by Gemini; without it the phone's own speech service is used.
