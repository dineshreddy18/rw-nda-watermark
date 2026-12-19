# NDA watermark add-in for PowerPoint

Requested by Vanessa Parr (helpdesk ticket ##3918##, 17 Dec 2026). When a user opens a presentation made from a company template, a panel opens on the right side of PowerPoint and asks:

> **Shared under NDA?** Will this presentation be shared with a customer or partner under an NDA?
> [Yes, add the watermark] [No, no watermark]

- **Yes**: a light-grey, diagonal **SHARED UNDER NDA** watermark appears behind the content of every slide, including slides added later.
- **No**: nothing is added. The watermark is optional.
- The panel won't reopen by itself in that presentation once the user has answered. Users can add or remove the watermark at any time from **Home > NDA watermark**.

## What's in this folder

| File | What it is |
|---|---|
| `manifest.xml` | The add-in definition you upload to Microsoft 365 |
| `src/taskpane.html`, `taskpane.js`, `taskpane.css` | The panel and the watermark logic |
| `assets/icon-*.png` | Ribbon icons |

The code uses only Microsoft's Office JavaScript API (loaded from Microsoft's own CDN). It sends no data anywhere, stores nothing outside the presentation, and needs only "read/write document" permission.

## 1. Host the files (HTTPS)

Office add-ins are web pages, so `src/` and `assets/` must be served over HTTPS from an address you control. For example:

- **Azure Static Web Apps** (free tier is enough), or
- any internal web server with a valid HTTPS certificate.

SharePoint document libraries won't work as a host because they don't serve web pages that run scripts.

Then open `manifest.xml` and replace every `https://localhost:3000` with your address, for example `https://nda-watermark.rollingwireless.com`. Use find-and-replace-all, because the address appears 8 times, plus once in the comment at the top. Keep the folder structure the same, so `…/src/taskpane.html` and `…/assets/icon-32.png` resolve.

## 2. Try it on yourself first

1. Open PowerPoint on the web, then any presentation.
2. Go to **Home > Add-ins > More add-ins > My add-ins > Upload my add-in** and choose `manifest.xml`.
3. **Home > NDA watermark** opens the panel. Click **Yes, add the watermark** and check the slides, then **Remove the watermark**.

## 3. Deploy to everyone

1. Go to **admin.microsoft.com > Settings > Integrated apps > Upload custom apps**.
2. Choose app type **Office Add-in** and upload `manifest.xml`.
3. Assign it to **Just me** first, then to **Entire organization** once you've tested it.

Microsoft can take up to about a day to make it appear in everyone's PowerPoint.

## 4. Set up the company templates (one time)

The pop-up opens automatically only in files that have been set up for it. Do this once per company template:

1. Open the template (`.potx`) itself in PowerPoint desktop. Use **File > Open**, not "New from template".
2. Go to **Home > NDA watermark**. At the bottom of the panel, open **Template set-up (IT only)** and click **Show this pop-up automatically for this file**. The line under the buttons should say "Automatic pop-up for this file: on".
3. **Don't** click Yes or No in the top part of the panel.
4. Save the template and put it back where the company templates live, for example the SharePoint organization assets library.

To undo this, do the same thing and click **Stop showing it automatically**.

## 5. Test checklist (before telling users)

- [ ] Create a new presentation from a set-up template. The panel opens by itself.
- [ ] Click **Yes**. Every slide shows the watermark, and so does a slide you add afterwards.
- [ ] Save, close and reopen the file. The panel does **not** reopen, and the watermark is still there.
- [ ] Start another presentation from the template and click **No**. No watermark appears, and the panel doesn't reopen.
- [ ] Repeat the checks in PowerPoint for Windows, Mac and the web.

The logic was checked against a simulated PowerPoint, not in a real one. Step 5 is the real test. Check the first item especially, because Microsoft's documentation doesn't say whether a presentation made from a template keeps the template's automatic pop-up setting.

## Limitations

- **The pop-up only appears for people who have the add-in.** That's why step 3 deploys it to everyone.
- **It works in PowerPoint for Windows, Mac and the web.** It doesn't work in the mobile apps.
- **Older PowerPoint versions show the watermark horizontally**, not diagonally, and put it on each existing slide rather than the slide layouts. New slides then won't get it automatically.
- **Slides set to "Hide background graphics"** won't show the watermark.
- **It's a visible marking, not protection.** Anyone can delete the text box. For protection that stays with the file, use the RWS sensitivity labels, which encrypt content.
