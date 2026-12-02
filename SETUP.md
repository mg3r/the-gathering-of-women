# the gathering of women · setup

The website reads its gatherings from a Google Sheet that Ovi owns, and every sign-up lands in that sheet. Setup takes about 10 minutes and happens once.

---

## Part 1 · Ovi creates the sheet (signed in as ovitappe@gmail.com)

1. Go to **[sheets.new](https://sheets.new)** and name the sheet **the gathering of women**.
2. In the menu, open **Extensions → Apps Script**.
3. Delete everything in the editor, paste in the full contents of `apps-script/Code.gs`, and click **Save** (the disk icon). You can name the project "gathering sign-ups".
4. In the function dropdown at the top, choose **`setup`** and click **Run**.
   - Google will ask for permission. Click **Review permissions** and choose ovitappe@gmail.com.
   - You'll see *"Google hasn't verified this app"*. That's expected: it's your own script. Click **Advanced → Go to gathering sign-ups (unsafe) → Allow**.
   - Back in the sheet you'll see two new tabs, **gatherings** (with Dec 6 and Dec 13 filled in) and **signups**.
5. Choose **`sendTestEmail`** in the dropdown and click **Run**. A sample confirmation will arrive in your inbox, so you can see what women receive. (Approve the extra Gmail permission if asked.)
6. Click **Deploy → New deployment**. Click the gear next to "Select type" and choose **Web app**:
   - Description: `website`
   - Execute as: **Me (ovitappe@gmail.com)**
   - Who has access: **Anyone**
   - Click **Deploy** and copy the **Web app URL** (it ends in `/exec`).
7. Send that URL to Max.

## Part 2 · connect the website

In `index.html`, find this line near the bottom and paste the URL between the quotes:

```js
const API_URL = "https://script.google.com/macros/s/……/exec";
```

The "preview mode" badge disappears, and the dates and open seats now come from the sheet.

## Part 3 · put it online (free)

1. Go to **[app.netlify.com/drop](https://app.netlify.com/drop)** and create a free account.
2. Drag the whole `ovi-site` folder onto the page. In a few seconds the site is live.
3. Under **Site configuration → Change site name**, pick a name, e.g. `thegatheringofwomen` → **thegatheringofwomen.netlify.app**.
4. To update the site later, open the site in Netlify → **Deploys** → drag the folder in again.
   (A custom domain can be added later under **Domain management**.)

---

## Day to day · for Ovi

Everything happens in the sheet. The website updates within a minute.

| to… | do this |
|---|---|
| **add a gathering** | add a row to **gatherings**: date, time, type, title, description, capacity (blank = 7). `id` can stay blank. |
| **add another kind of event** | same as above, with a different **type**, e.g. `seasonal gathering`, `workshop`. You can set a different capacity too. |
| **hide a gathering** | tick **hide from site**. Past dates disappear automatically. |
| **see who's coming** | open **signups**. Filter the **gathering date** column to see one evening. |
| **someone cancels** | change their **status** to `cancelled`. The seat reopens on the site. |
| **move someone off the waitlist** | change **status** from `waitlist` to `confirmed`, then text her. |
| **send the address** | each sign-up includes her phone number for this. |

**Good to know**
- Confirmation emails come from ovitappe@gmail.com, and replies go straight to her inbox. Gmail allows about 100 automatic emails a day, far more than needed.
- Don't rename the tabs (`gatherings`, `signups`) or reorder their columns. Adding columns to the far right of **signups** is fine.
- If you ever change the code in Apps Script, publish it with **Deploy → Manage deployments → ✏️ edit → Version: New version → Deploy**. The URL stays the same.
- To change the email wording, Venmo link or default capacity, edit the `SETTINGS` block at the top of `Code.gs` (then publish a new version as above).
