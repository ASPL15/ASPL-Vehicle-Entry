# ASPL Vehicle Entry: no-backend setup (SharePoint)

There is **no server**. The guard's phone talks straight to Microsoft:

```
Guard's phone (this web page) ──► Microsoft sign-in ──► Microsoft Graph ──► SharePoint site "Gate Entry"
                                                                              ├─ Gate Entry/ASPL_Vehicle_Entries.xlsx   (one row per entry)
                                                                              └─ Gate Entry/2026/12/21/<entry id>/      (challan, 5 photos, video, entry.json)
```

The page itself is only static files, so it needs a free static host (GitHub Pages below). SharePoint cannot host the page: it refuses to run HTML files.

Everything is done with the guard's **own** Microsoft account, so a guard can only reach what SharePoint already lets that person reach. Nothing secret is stored in the page.

## 1. SharePoint site (5 minutes, SharePoint admin or site owner)

1. SharePoint → **Create site** → Team site, name `Gate Entry`, **Private**. The address will look like `https://<company>.sharepoint.com/sites/GateEntry`.
2. Site → **Settings (gear) → Site permissions → Add members**: add the guards, or a "Gate guards" group, as **Members** (Edit). Add the people who read the data as Members or Visitors.
3. Library settings → **Versioning settings**: turn on versioning. It protects against overwritten or deleted files (the recycle bin keeps deleted files for 93 days).

Do **not** create folders or the Excel file by hand. The first saved entry creates `Gate Entry/` and `ASPL_Vehicle_Entries.xlsx` itself.

## 2. App registration (Microsoft 365 administrator, 5 minutes)

**entra.microsoft.com → Identity → Applications → App registrations → New registration**

1. Name `ASPL Vehicle Entry`, **Single tenant**.
2. Redirect URI: platform **Single-page application (SPA)**, value = the exact address of the page **with the trailing slash**, e.g. `https://<your-org>.github.io/<repository>/`. (Add `http://localhost:8080/` as well if you test on a computer.)
3. Copy **Application (client) ID** and **Directory (tenant) ID** from the Overview page.
4. **API permissions → Add a permission → Microsoft Graph → Delegated permissions**: `User.Read` and `Sites.ReadWrite.All`. Then press **Grant admin consent for <company>**. (Without this, each guard sees a consent screen, and some tenants block it.)
5. Recommended: **Enterprise applications → ASPL Vehicle Entry → Properties → Assignment required = Yes**, then **Users and groups** → add the guards. Anyone not added cannot sign in at all.

No client secret is needed and none should be created.

## 3. Fill in config.js and publish the page

1. Open `config.js` and set `CLIENT_ID`, `TENANT_ID`, `SHAREPOINT_HOST` (e.g. `aspl.sharepoint.com`) and `SITE_PATH` (e.g. `/sites/GateEntry`). These values are not secrets.
2. Create a GitHub repository and upload **every file in this folder** to its root, including the `vendor` folder and the hidden `.nojekyll` and `.github` items.
3. Repository **Settings → Pages → Source: GitHub Actions**. (Free GitHub accounts need a public repository for Pages. That is fine: the files contain no secrets. Azure Static Web Apps or Cloudflare Pages also work and can be private.)
4. The page opens at `https://<your-org>.github.io/<repository>/`. That must match the redirect URI from part 2.
5. On each guard's phone: open the link, sign in, then **Add to Home screen**.

## 4. First test (do this before real use)

1. Sign in on a phone. Top right shows the guard's photo or initials and first name; the header chip shows **SharePoint** with a green dot. Tap the name to see the account, the connected site, **Switch account** and **Sign out**.
2. Fill one test entry including a short video, tap **Save entry**, wait for the green **Data saved successfully**.
3. In SharePoint, open `Gate Entry/<year>/<month>/<day>/<entry id>/`: you should see the photos, the challan, the video and `entry.json`. `ASPL_Vehicle_Entries.xlsx` has one row with **Submitted by**.
4. Then delete the test folder and the test row.

If the chip says **Not connected**, the message under the Save button says why (usually: the guard is not a member of the site, or `SITE_PATH` is wrong).

## How users and access work

| Want to | Do this |
|---|---|
| Add a guard | Add the person to the Entra app (Users and groups) **and** to the SharePoint site's Members |
| Remove a guard | Remove from the same two places. The old phone cannot save any more |
| See who submitted an entry | Excel columns *Submitted by* and *Submitted by (email)*, `entry.json`, and SharePoint's own *Created by* on each file (stamped by Microsoft, cannot be faked from the page) |

## Limits you should know

- **No server means no server-side rules.** The page does the checking (file type from the file contents, size limits, required photos), but a person with SharePoint Edit rights can also open the site and change or delete files. That is why versioning is turned on in part 1.
- **Receiving time** is taken from SharePoint's clock when the entry starts, not from the phone, so a wrong phone clock cannot change it.
- **Excel log** rows are added with Excel's table API, so two guards saving at the same moment do not overwrite each other. If a row ever fails to add, the entry is still saved: the photos and `entry.json` are in the folder and the guard sees a yellow note.
- **Storage**: videos are large (limit 300 MB each, `MAX_VIDEO_MB`). Watch the site's storage quota and agree how long to keep old videos.
- **Search by date** is now done in SharePoint or Excel (filter the table), not through an API.
- If you later need server-side validation, reports, or hundreds of entries a day, add a small backend or move the log to a database. The old backend in `aspl-vehicle-entry.zip` can still be used for that.
- Saving to `itsupport@aspl.global`'s *personal* OneDrive is not possible without a backend. A SharePoint site library is the shared place that all guards can write to; you can sync it to a PC with the **Sync** button in the library.
