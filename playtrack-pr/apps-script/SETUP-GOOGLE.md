# Setting up PlayTrack Progress Reports on Google Sheets

This takes about 10 minutes. You only need **2 files**: `Code.gs` and `Index.html`.
Index.html loads the website's design and program from the PlayTrack files on GitHub (a fixed version), so there are no long files to copy.

(`Styles.html`, `Logo.html` and `App.html` are only needed for an offline-style setup without GitHub. You can skip them.)

## 1. Create the Google Sheet
1. Go to sheets.google.com and create a **blank spreadsheet**.
2. Name it **PlayTrack Progress Reports**.
   Use the Google account that should "own" the data, ideally the centre's account rather than a personal one.

## 2. Add the code
1. In the Sheet, click **Extensions → Apps Script**. A new tab opens.
2. Rename the project (top left, "Untitled project") to **PlayTrack Progress Reports**.
3. **Code.gs:** delete everything in the editor, then paste the whole contents of `Code.gs`. Click 💾 Save.
4. Click **＋** next to "Files", choose **HTML**, and type the name **Index** (without ".html").
   Delete the starter code and paste the whole contents of `Index.html`.
5. Click 💾 **Save**.
   If you added Styles, Logo, or App files earlier, you can delete them (⋮ next to the file → Delete).

## 3. Create the tabs (one time)
1. At the top of the editor, choose the function **setup** and click **▶ Run**.
2. Google asks for permission. Click **Review permissions**, choose your account, then:
   - If you see **"Google hasn't verified this app"**, click **Advanced → Go to PlayTrack Progress Reports (unsafe)**. This is normal for your own script.
   - Click **Allow**.
3. Go back to the Sheet. You should see the tabs **Children, Months, Themes, Sessions, Observations, Reports, Config**.

## 4. Publish the website
1. In the Apps Script editor, click **Deploy → New deployment**.
2. Click ⚙ next to "Select type" and choose **Web app**.
3. Set:
   - **Description:** PlayTrack v1
   - **Execute as:** **User accessing the web app**
   - **Who has access:**
     - **Anyone within [your school domain]** if teachers use school Google Workspace emails, or
     - **Anyone with Google account** if teachers use Gmail
4. Click **Deploy** and copy the **Web app URL** (it ends in `/exec`). This is your website link. Bookmark it.

## 5. Give teachers access
1. In the Google Sheet, click **Share** and add each teacher's email as an **Editor**.
   Only people you share the Sheet with can open the data, even if someone else gets the link.
2. Send the teachers the **Web app URL**.
3. The first time each teacher opens it, Google asks for permission (same "Advanced → Go to…" steps as above). After that it opens directly.
4. On phones, open the link in Chrome and choose **Add to Home screen** so it works like an app.

## 6. First use
- Open the website and go to **Design** to check the logo, colors, and signatures.
- Add **Children**, then in **Themes** add the report month and its weekly themes.
- To try everything first, use **Data & Settings → Load sample data**, then **Delete all data** before entering real children.

## Updating the code later
When you receive new versions of the files:
1. Paste the new contents over the old files in the Apps Script editor and Save.
2. Click **Deploy → Manage deployments → ✏ Edit**, set **Version: New version**, and click **Deploy**.
   The website link stays the same.

## Good to know
- **Where the data is:** in the Sheet's tabs, one row per record. The readable columns are for viewing. Please make changes through the website, because the hidden "Data" column is what the website reads.
- **Backups:** the Sheet keeps its own history (**File → Version history**). You can also make a copy of the Sheet (File → Make a copy) at the end of each term.
- **Saving:** the top bar shows **✓ Saved** or **Saving…**. Wait for ✓ Saved before closing the page.
- **Seeing other teachers' changes:** click **↻ Refresh** in the top bar. It also refreshes automatically when you return to the tab after 2 minutes.
- **Photos:** photos are shrunk automatically to fit in the Sheet.
- **Printing:** Reports → Print / Save PDF. In the print window, choose "Save as PDF", paper **A4**, margins **None**, and tick **Background graphics**.
