# Restore GLP-1s Webinar: Advocate Worksheet

A web form for webinar participants. It's hosted on GitHub Pages, and each submission is added as one row in a Google Sheet.

- `index.html`: the form participants fill out
- `apps-script/Code.gs`: the script that adds submissions to your Google Sheet and emails each person their filled-in Advocate Profile (PDF)

## Setup (about 10 minutes)

### 1. Connect the Google Sheet

1. Create a new Google Sheet, for example "Advocate Worksheet Responses".
2. In the Sheet, go to **Extensions → Apps Script**.
3. Delete the starter code, paste in everything from `apps-script/Code.gs`, and click **Save**.
4. Click **Deploy → New deployment**. Click the gear icon and choose **Web app**.
   - **Execute as:** Me
   - **Who has access:** Anyone
5. Click **Deploy**, then approve the permissions. Google will warn that the app isn't verified. Click **Advanced → Go to (project name)**, since this is your own script.
6. Copy the **Web app URL**. It ends in `/exec`.

"Anyone" means anyone can *send* answers to the script. Only people you share the Sheet with can *read* them.

### 2. Add the URL to the form

In `index.html`, find this line near the bottom:

```js
const SCRIPT_URL = "PASTE_YOUR_WEB_APP_URL_HERE";
```

Replace `PASTE_YOUR_WEB_APP_URL_HERE` with your Web app URL, then commit the change.

### 3. Turn on GitHub Pages

In the repo, go to **Settings → Pages**. Under **Build and deployment**, choose **Deploy from a branch**, then **main** and **/(root)**, and click **Save**. After a minute or two, the form will be live at:

`https://<your-github-username>.github.io/restore-glp1s-worksheet/`

### 4. Test it

Submit the form once with test answers. A **Responses** tab with column headers and your test row should appear in the Sheet. Delete the test row before you share the link.

## Notes

- Participants' answers are saved in their browser as they type, so a closed tab doesn't lose their work. The saved copy clears once they submit.
- If you edit `Code.gs` later, redeploy it: **Deploy → Manage deployments → Edit → Version: New version**. This keeps the same URL.
- The repo is public, but it contains only the form, not anyone's answers.
