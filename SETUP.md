# soma home (ovi's site) · how it's set up

Everything is live:

- **Website:** https://mg3r.github.io/the-gathering-of-women/ (GitHub Pages, from the `mg3r/the-gathering-of-women` repo). Pages: home (`index.html`: about, all gatherings, 1-1 support + request form, testimonials, FAQ), `/thegatheringofwomen/` (women's circles), `/grief/` (grief gatherings), `/blog/` (posts, or one post with `?p=<id>`) and `unsubscribe.html`. Circles page shows events whose type doesn't contain "grief"; grief page shows only those that do; home shows all.
- **Sheet:** "the gathering of women" in ovitappe@gmail.com's Google Drive, with the tabs **gatherings** and **signups**
- **Script:** Apps Script project "gathering sign-ups" in the same account (script.google.com). It's linked to the sheet by its ID and deployed as a web app (execute as Ovi, access: anyone). The website's `API_URL` in `index.html` points to that web app.
- **Emails:** confirmations are sent from ovitappe@gmail.com when someone signs up.

- **Back office:** `/admin.html` on the site, signed in with the admin password. Tabs: **events** (add, edit, duplicate, complete, archive, delete), **sign-ups** (filter, sort, change status and notes, export CSV, copy phones/emails), **calendar** (month view, add to Google Calendar, download all as .ics) and **website** (all page text and the five photos). The password is in the script's Project Settings → Script properties (`ADMIN_PASSWORD`); page text is stored there too (keys starting with `c:`). Uploaded photos are stored in the sheet's hidden **website photos** tab.
- **More back office tabs:** **1-1 requests** (from the home page form; each one also emails Ovi, sheet tab **1-1 requests**), **newsletter** (sent from Ovi's Gmail to every unique sign-up email minus **unsubscribed**; batches of up to 90 a day, keeping 15 for sign-up confirmations; "send the rest" continues; tabs **newsletters** and **newsletter sends**), **blog** (posts live in the **blog** tab; photos go in **website photos**).
- **Grief gatherings:** any event with "grief" in its type or title. Its emails use the grief WhatsApp group and, if set in the back office, separate grief wording (`email.grief-*`).
- **Per-event tabs:** every event has its own tab in the sheet, filled automatically from **signups**. Events typed straight into **gatherings** get their tab automatically too (checked at most every 5 minutes when the site loads). Edit sign-ups in the main **signups** tab (or the back office), not in the per-event tabs.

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
