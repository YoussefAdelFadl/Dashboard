# Habit tracker

## 1. Google Sheet (your database)
1. Create a blank Google Sheet.
2. Open **Extensions > Apps Script**, replace the contents with `Code.gs`.
3. Change `SECRET` to a long random phrase, then save.
4. **Deploy > New deployment > Web app**. Execute as: **Me**. Who has access: **Anyone**.
5. Authorize it and copy the URL ending in `/exec`.

## 2. GitHub Pages
1. Create a repository, for example `habits`.
2. Upload every file here **except Code.gs** (so your secret never gets published).
3. **Settings > Pages > Deploy from a branch > main / (root) > Save**.
4. After a minute, open `https://YOUR-USERNAME.github.io/habits/`.

## 3. Connect each device
Open the page, expand **Sync settings**, enter the `/exec` URL and your secret, then **Save and sync**.
On a phone, use **Add to Home Screen** to install it.

## Notes
- The app syncs on open, on return to it, and after each change.
- If you edit `Code.gs` later: **Deploy > Manage deployments > Edit > New version**. This keeps the same URL.
- Anyone with both the URL and secret can change your data, so keep them private.
