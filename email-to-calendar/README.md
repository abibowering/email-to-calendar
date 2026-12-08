# Email to Calendar: Outlook add-in

Adds an **"Add to calendar?"** button to every email you open in Outlook. Here's how it works:

1. Click **Add to calendar?** on an email. A side pane shows the title, dates, times and location it found, and asks **Yes / No**.
2. Click **Yes** to see an editable form. Fix anything that's wrong, untick dates you don't want, or add a date.
3. Click **Open in calendar** for each date. Outlook opens its normal new-event window with everything filled in.
4. Check it once more and click **Save** in that window. **Nothing goes on your calendar until you click Save.**

The pane reads only the email you have open. It runs entirely in Outlook and sends the email to no other service.

---

## One-time setup (about 10 minutes)

An Outlook add-in has to be loaded from a web address that starts with `https://`. GitHub Pages hosts these files for free.

### 1. Put the files on GitHub Pages
1. Sign in at github.com, or create a free account.
2. Click **+** at the top right, then **New repository**. Name it `email-to-calendar`, make it **Public**, and click **Create repository**.
3. Click **uploading an existing file**. Drag in everything in this folder (`taskpane.html`, `taskpane.js`, `parser.js`, `manifest.xml`, `README.md` and the `assets` folder), then click **Commit changes**.
4. Go to **Settings → Pages**. Under *Branch*, pick `main` and `/ (root)`, then click **Save**.
5. After a minute or two, check that `https://abibowering.github.io/email-to-calendar/taskpane.html` opens. It shows a "paste an email" page.

### 2. Point the manifest at your address
Already done: `manifest.xml` points to `https://abibowering.github.io/email-to-calendar/`. If you name the repository something other than `email-to-calendar`, use **Replace All** in Notepad to change that name in `manifest.xml`.

### 3. Install it in Outlook
1. Go to https://aka.ms/olksideload. It opens Outlook on the web and shows the **Add-ins for Outlook** dialog.
2. Choose **My add-ins**. Under **Custom Addins**, click **Add a custom add-in → Add from File…**, then pick your edited `manifest.xml`.
3. Open any email. The **Add to calendar?** button appears in the toolbar or in the **Apps** / **…** menu. It works in Outlook on the web, in new Outlook for Windows, and in classic Outlook for Windows with Microsoft 365. It can take a few minutes to appear in the desktop apps.

> **If "Add a custom add-in" is missing or blocked:** your organization (MIT IS&T) may have turned off custom add-ins. You can ask them to allow it, or use the fallback below.

---

## Fallback with no install: paste and download
Open `taskpane.html` (on your GitHub Pages address, or just double-click the file). Paste the email text and click **Find the event**. Review the details the same way, then click **Download .ics**. Open the downloaded file and Outlook shows the event with **Save & Close**.

---

## Good to know
- **Time zones:** If the email says EST, ET, PT and so on, the pane uses that time zone. Otherwise it uses your computer's. You can change it in the **Times are in** box.
- **Year missing** ("Jan 19"): it picks the next Jan 19 after the email was sent.
- **RSVP or registration dates** are listed but unticked, because they're usually deadlines, not the event.
- **No time found:** the date gets 9–10 AM and a yellow note asking you to set the time.
- **What it reads:** it finds dates written in common formats ("Tuesday, January 19, 2027", "Jan 19–20", "1/19/2027", "19 January"), time ranges ("12:30–4:00 PM", "11–1pm", "9am - noon"), and locations after a *Location / Where / Venue* label, a room number, or a Zoom/Teams link. Unusually worded emails may need more fixing in the review step, which is why that step exists.
- **To update the add-in:** upload changed files to the same GitHub repository. Outlook picks them up the next time the pane opens.
