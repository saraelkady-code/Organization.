# Organization

Organization is a personal calendar app. After each person installs it, it works offline on that iPhone. Each phone has its own calendar; calendars do not sync.

## Put it on the internet once

You only need to do this once. GitHub hosts the app so each iPhone can download it. The app’s code will be public, but your calendar data stays on your phone.

### A. Send the app files to GitHub

1. Open this project folder in VS Code.
2. Click the **Source Control** icon on the left. It looks like a branch.
3. Click **Initialize Repository**.
4. You will now see a **Commit** button and a list of changed files. That is expected: first save the files in Git, then publish them.
5. Beside **Changes**, click the **+** button to stage all files. If you see a prompt asking to stage all changes, click **Yes**.
6. Type `First version of Organization` in the message box above the Commit button.
7. Click **Commit**. If VS Code asks whether to stage all changes, choose **Yes**.
8. After the commit finishes, look for **Publish Branch** (often shown as a cloud/up-arrow button near the bottom-left status bar) and click it. If you see **Publish to GitHub**, click that instead.
9. Sign in if asked. Choose **Publish to GitHub public repository**.
10. Wait for VS Code to finish publishing.

If you do not see a **+** beside **Changes**, hover over the word **Changes** to reveal it. If no publish button appears after committing, open the Command Palette with **Ctrl+Shift+P**, type **GitHub: Publish to GitHub**, and select that command.

### B. Turn on the website

1. VS Code should open your new project on GitHub. If not, go to [github.com](https://github.com) and open the repository you just created.
2. On GitHub, click **Settings** near the top of the repository.
3. In the left menu, click **Pages**.
4. Under **Build and deployment**, set **Source** to **Deploy from a branch**.
5. Set the branch to **main**, leave the folder as **/(root)**, and click **Save**.
6. Stay on the Pages screen until GitHub shows your website link. It can take a few minutes. The link looks like `https://your-name.github.io/organization/`.

## Install it on each iPhone

Do these steps separately on each iPhone:

1. Connect the iPhone to the internet.
2. Open **Safari** and visit the GitHub Pages link from the previous section.
3. Wait until Organization has finished loading.
4. Tap Safari’s **Share** button (the square with an arrow).
5. Scroll and tap **Add to Home Screen**, then tap **Add**.
6. Open Organization from its new Home Screen icon once while still online.

After that, the app can be opened without internet and your laptop can be off. Internet is only needed again if you want to download an app update.

## Important: your data

- Each iPhone keeps its own calendar and tasks. Changes on one phone do not show on another.
- Your calendar data is stored in that iPhone’s browser/app storage, not on GitHub.
- Use **Settings → Your data → Export backup** to save a copy. Use **Import backup** to restore or move it.
- If Safari website data or the installed app is deleted, its local data may be lost. Keep a backup.
- Google Calendar sync is not included in this offline edition. iPhone reminders may not appear while the app is closed.

## Run on your computer

For testing only, open this folder in PowerShell and run:

```powershell
python app.py
```

Then visit [http://localhost:8000](http://localhost:8000). This computer address is not the link to share with your family.
