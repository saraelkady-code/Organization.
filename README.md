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

In **Settings → Branding & season**, choose from seven accent colors and five built-in calendar logo designs. On iPhone, the selected color and logo style are used for the Home Screen icon the next time you add the app. To update an icon already installed, remove Organization from the Home Screen and add it again from Safari. Christmas mood is enabled by default from December 1 through 26 and adds snowfall while active. It keeps your chosen light or dark appearance; in light mode, snowflakes have a thin black outline. This preference is stored on this device and included in exported backups.

## Optional: Outlook invitations

Outlook invitations are sent directly from the signed-in Microsoft account. There is no shared app database or paid hosting service: Organization keeps its own events locally, and Microsoft Graph creates the Outlook event and sends the invite when you add email addresses. The invitee needs internet to receive/respond. Sending an invite shares that event’s title, time, notes, and attendee addresses with Microsoft and the recipients. All-day and one-time events are supported; recurring Outlook invitations are not.

An adult configures the Microsoft app once for the published website. The **Application (client) ID** is a public identifier that goes in `MICROSOFT_CLIENT_ID` near the top of `app.js`; ordinary users will not need to find or enter it. All users then sign in with their own Microsoft account, and invitations are created in the signed-in person’s Outlook calendar.

1. Sign in to the [Microsoft Entra admin center](https://entra.microsoft.com) with an account allowed to register apps. If sign-in says the personal account is not part of a tenant, stop and ask an adult to use an existing tenant/account; do not buy a subscription just for this app.
2. Open **Identity → Applications → App registrations → New registration**.
3. Give it a name such as `Organization`. Choose **Accounts in any organizational directory and personal Microsoft accounts**, then register it.
4. Copy the **Application (client) ID** into `MICROSOFT_CLIENT_ID` in `app.js`. Open **Authentication → Add a platform → Single-page application (SPA)** and add this exact redirect URI: `https://saraelkady-code.github.io/Organization./`. Do not add a client secret.
5. Open **API permissions → Add a permission → Microsoft Graph → Delegated permissions** and add `Calendars.ReadWrite`.
6. Publish the updated app. On each device, open **Settings → Outlook invitations**, press **Connect Outlook**, and sign in with that person’s own Microsoft account. While creating an event, enter invitee addresses separated by commas or semicolons.

App registration and normal Microsoft Graph calendar requests do not need a database or paid server. Microsoft may still apply account, tenant, or verification requirements when registering the app; that is separate from the app itself. The client ID is public and visible in the website code; never put a client secret, password, or access token there.

## Run on your computer

For testing only, open this folder in PowerShell and run:

```powershell
python app.py
```

Then visit [http://localhost:8000](http://localhost:8000). This computer address is not the link to share with your family.
