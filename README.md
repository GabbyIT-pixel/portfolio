# Gabriel Mugisha, portfolio

Personal portfolio of Gabriel Mugisha, software engineering student (AI and machine learning) at African Leadership University, Kigali, Rwanda. Live at https://gabrielmugisha.tech

## Files
- `index.html` is the whole site (one file, no build step).
- `assets/gabriel-mugisha.webp` is the portrait (cached for a year).
- `sw.js` is a small service worker: after the first visit the site opens on slow or lost connections.
- `vercel.json` holds the Vercel caching and security headers.
- `backend/booking-backend.gs` is the Google Apps Script for shared call bookings. After deploying it as a web app, paste its URL into `BOOKINGS_API` near the top of the main script in `index.html`.
- `logo-badge-*.svg|png` are the logo files.

## Deploy
Vercel redeploys automatically on every push to `main`. Framework preset: Other, no build command, output directory: the repository root.
