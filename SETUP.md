# the gathering of women · how it's set up

Everything is live:

- **Website:** https://mg3r.github.io/the-gathering-of-women/ (GitHub Pages, from the `mg3r/the-gathering-of-women` repo)
- **Sheet:** "the gathering of women" in ovitappe@gmail.com's Google Drive, with the tabs **gatherings** and **signups**
- **Script:** Apps Script project "gathering sign-ups" in the same account (script.google.com). It's linked to the sheet by its ID and deployed as a web app (execute as Ovi, access: anyone). The website's `API_URL` in `index.html` points to that web app.
- **Emails:** confirmations are sent from ovitappe@gmail.com when someone signs up.

- **Admin panel:** `/admin.html` on the site. Ovi signs in with the admin password and can change any text on the page. The password is stored in the script's Project Settings → Script properties (`ADMIN_PASSWORD`); change it there anytime. Saved text is kept in the same script properties (keys starting with `c:`).

To update the website, edit the files and push to the repo's `main` branch. GitHub Pages republishes within a minute.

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
- If you ever change the code in Apps Script, publish it with **Deploy → Manage deployments → ✏️ edit → Version: New version → Deploy**. The URL stays the same. Keep `apps-script/Code.gs` in the repo in sync with it.
- To change the email wording, Venmo link or default capacity, edit the `SETTINGS` block at the top of `Code.gs` (then publish a new version as above).
