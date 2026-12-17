# Copy Email: Outlook add-in

Copies the selected email's header (From, Sent, To, Cc, Subject) and its latest message, without the older thread, to the clipboard as rich text.

## 1. Host the files (one-time, about 10 minutes)

The add-in's page has to be served over HTTPS. GitHub Pages is free:

1. Create a GitHub account if you don't have one, then create a **public** repository named `outlook-copy-email`.
2. Upload `taskpane.html` and the `assets` folder (keep the folder name).
3. In the repo go to **Settings → Pages**, set Source to **Deploy from a branch**, branch `main`, folder `/ (root)`, and save.
4. After a minute, check that `https://<your-username>.github.io/outlook-copy-email/taskpane.html` opens.

Nothing private is stored there. The page only runs inside your Outlook and reads the email you have open.

## 2. Point the manifest at your site

Open `manifest.xml` in Notepad and use Find & Replace:
`YOUR-GITHUB-USERNAME` → your GitHub username (all occurrences). Save.

## 3. Install it in new Outlook

1. In a browser, go to **https://aka.ms/olksideload**. Outlook on the web opens the Add-ins dialog.
2. Choose **My add-ins → Custom Addins → Add a custom add-in → Add from file…** and pick `manifest.xml`.
3. It syncs to new Outlook for Windows automatically. Restart Outlook if it doesn't show up.

If the "Add a custom add-in" option is missing, your organization blocks custom add-ins. Ask IT to allow it, or to deploy the manifest for you.

## 4. Use it

1. Open or select an email and click **Copy Email** in the message toolbar (or under the **Apps** / "…" menu).
2. Click the **pin** icon at the top of the pane. From then on the pane stays open and follows whichever email you select.
3. For each email after that, it's **one click** on **Copy Header & Body**, then paste.

To put the button where you want it, use **Settings → Mail → Customize actions** and add Copy Email to the message toolbar.

## Updating

Edit `taskpane.html` in the GitHub repo. Outlook picks up the change the next time the pane loads, with no reinstall. Reinstall only if you change `manifest.xml`.
