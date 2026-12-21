---
name: line-defect-map
description: Run, update and deploy the private Line Defect Map web app (GI and PK-CR steel lines) from the Excel files in Google Drive, on GitHub + Cloudflare. Use for "อัปเดต Line Defect Map", "รัน Defect Map", a new defect Excel, a trial version, finalizing a version, or first-time setup on a new Claude account.
---

# Line Defect Map (GI / PK-CR): handover skill

A private static web app. Each steel line (GI = CGL galvanizing, PK-CR = pickling + cold rolling) has a line diagram
with clickable machine sections. Each section shows defects (ข้อบกพร่อง), causes (สาเหตุ), countermeasures (มาตรการแก้ไข),
owners (ผู้รับผิดชอบ) and photos, in Thai and Chinese (ไทย / 中文 toggle), imported from Excel workbooks in Google Drive.

Hosting: private GitHub repo -> Cloudflare Worker (static assets) redeploys on every push to `main` -> Cloudflare Access
(email one-time code) keeps it private.

**Talk to the user in Thai.** Keep replies short and give links.

## Finalized version this skill hands over (as of 2026-12-21)

- The whole finalized site (code, data, images, scripts, docs) is bundled in `assets/site-template.zip`.
  Bundled data: GI from `Asiametal_GI_Line_Defect_18122026.xlsx`; PK-CR from `Asiametal_PK_CRL_GD_Defect_21122026.xlsx`
  (15 PK-CR defects, root causes filled). Source ids in it point to the original owner's Drive; they are replaced on the first run (step 0a). It is a ready repo:
  `wrangler.jsonc`, `data/`, `scripts/`, `public/`, `docs/UPDATING.md`, `CLAUDE.md`.
- **The new account runs its OWN copy**: its own private GitHub repo and its own Cloudflare Worker, made from that zip
  (no access to the original owner's repo or Cloudflare is needed). This gives the new account its own site link,
  `https://line-defect-map.<their-cloudflare-subdomain>.workers.dev/`. Use that link from then on.
- `/v2/` and `/v3/` are old test links. They only redirect to `/` (keeping `#hash`). Keep them.
- GI data: Excel `Asiametal_GI_Line_Defect_<date>.xlsx` in Drive `AMC/Defect_Improvement/GI`, imported with `scripts/excel_import.py`.
- PK-CR data: Excel `Asiametal_PK_CRL_GD_Defect_<date>.xlsx` in Drive `AMC/Defect_Improvement/PK-CR`, imported with `scripts/pkcr_excel_import.py`.
- The repo's `docs/UPDATING.md` is the detailed technical guide (data model, importers, section maps). Read it after cloning. If it and this skill disagree on a rule, this skill's rules below win; on technical detail, the repo (newer) wins.

## Standing rules (from the owner, Pik). Never break these.

1. **The interface and interactivity are FINAL.** Never change layout, look, wording of the UI or behaviour unless the user explicitly asks. Data runs touch data only.
2. **Re-run data only when the user asks**, and only from files that are in the Drive folders now. **Never use a file from the Drive trash** (search with `trashed = false`; check `trashed` in get_file_metadata before using any id). If a saved source id is trashed, use the current file in the folder.
3. **The plain link opens on GI (CGL) in Thai.** Only `#gi-<id>` / `#pkcr-<id>` and `?lang=zh` change that. No remembered line or language.
4. **In 中文 mode, a Thai owner name shows its English reading in brackets**, e.g. `คุณณพล (K.NAPHON)` (owner field `n_zh`; table `NAME_ZH` in `scripts/pkcr_excel_import.py`, `PEOPLE` in `scripts/excel_import.py`). If you meet a new Thai name, ask the user for the English spelling rather than guess.
5. **The data is confidential.** Never make the repo public, never publish to GitHub Pages, Vercel, a public claude.ai artifact or any host without login. The site must sit behind Cloudflare Access.
6. **Deliver the site link only.** No Google Slides, HTML files, PowerPoint or Drive copies.
7. **Transcribe only what the documents say.** No cause / no countermeasure in the sheet = `c: []` / `f: []` (the page shows "เอกสารไม่ระบุ" / "ยังไม่มีมาตรการ"). Never invent causes, fixes or owners. A worksheet or zone that does not match a diagram section: ask the user.
8. **Keep the finalized version live until the user confirms a new one** (see "Versions" below). A new run is a trial on its own link first.

## Step 0: every time the skill runs, check access first

Do these checks before any data work, and report them to the user in one short Thai message as a list with ✅ / ❌.
For every ❌, give the fix steps below in Thai and wait for the user. Re-check after they say done.

### 0a. Google Drive (ask for permission and the user's own folder)

The new account keeps its own Drive folder. Do not assume any folder or file id from the bundled data: the ids in
`data/defects.json` (`source.id`) and `data/excel-sources.json` (`folder`) belong to the original owner and are replaced on setup.

1. Check that a Google Drive connector is available in this session (tools such as `search_files`, `download_file_content`).
   - If not: ask the user to connect it: claude.ai -> Settings -> Connectors -> Google Drive -> Connect (sign in with the
     Google account that owns the folder). Then send a new message so the session picks it up.
2. **Ask permission and the folder**, in Thai, for example:
   "Claude ขออนุญาตเข้าถึง Google Drive เพื่ออ่านไฟล์ Excel ข้อมูล Defect ครับ กรุณาส่งลิงก์หรือที่อยู่ของโฟลเดอร์หลัก
   (เช่น `https://drive.google.com/drive/folders/...` หรือ `AMC/Defect_Improvement`) ที่ให้ Claude อ่านและรันข้อมูล"
   Do not read Drive before the user says yes. Accept a folder link, a folder id, or a path; resolve a path by searching folder
   names level by level (`mimeType = 'application/vnd.google-apps.folder' and trashed = false`).
3. **Check the expected structure** (files not in the trash only, `trashed = false`):
   ```
   <main folder>/
     GI/      Asiametal_GI_Line_Defect_<DDMMYYYY>.xlsx      one worksheet per section (Entry, Welder, Cleaning section,
                                                            Annealing, Zinc pot, Cooling tower, Tension, Passivation, Coiler),
                                                            Thai + Chinese in each cell, photos in column H
     PK-CR/   Asiametal_PK_CRL_GD_Defect_<DDMMYYYY>.xlsx    sheets "Pickling (PK)", "Cold Rolling (CRL)", "Grinding (GD)"
   ```
   Show the user what was found (file name + modified date) as ✅ / ❌. If a subfolder or workbook is missing, or the names do
   not match, explain this layout and the file-name pattern in Thai and wait. If a folder holds several workbooks, use the newest
   by the date in the name (then by modified time) and say which one.
4. Write the confirmed ids into `data/excel-sources.json` (`gi.folder`, `pkcr.folder`, `folderName`) and into `data/defects.json`
   (`gi.folder`, `pkcr.folder`, `folderName`) and save them in memory. Commit this together with the first data run (a trial, see "Versions").
   Until that first run, the site shows the bundled finalized data.

### 0b. GitHub (the user's own private repo)

1. Check: is GitHub connected and does the user already have the repo? `gh api repos/<their-login>/line-defect-map --jq '.private,.permissions.push'`
   (or `git ls-remote`). ✅ = repo found, `private` true, push allowed, and `main` holds the site.
2. If GitHub is not connected, tell the user in Thai:
   - Sign up / sign in at https://github.com (free).
   - Connect GitHub to Claude: https://claude.ai/connect-github
   - Install the Claude GitHub App (on all repos, or on `line-defect-map` once it exists): https://github.com/apps/claude/installations/select_target
   - Work in Claude Code (claude.ai/code or a Claude project with code) so Claude can run git; add the repo to the session/project environment.
3. If the repo does not exist yet (first setup):
   a. Create it **Private**, EMPTY (no README): either Claude runs `gh api user/repos -f name=line-defect-map -F private=true`
      (if allowed), or the user creates it at https://github.com/new (name `line-defect-map`, Private, no README/licence).
   b. Push the bundled finalized site: unzip `assets/site-template.zip` into an empty folder, then
      `git init -b main && git add -A && git commit -m "Finalized Line Defect Map" && git remote add origin https://github.com/<their-login>/line-defect-map.git && git push -u origin main`
      and tag it: `git tag final-<YYYYMMDD>-1 && git push origin --tags`.
   c. Edit nothing in the interface. Only `data/excel-sources.json` / `folder` fields may change if the Drive folder ids differ (step 0a).
4. If `private` is false: stop and tell the user to make it private (repo Settings -> General -> Danger zone -> Change visibility) before anything else.

### 0c. Cloudflare (the user's own Worker)

Claude usually has no Cloudflare login. Check it through GitHub and the live site, and guide the user for the rest.
1. Deploy link: `gh api repos/<owner>/line-defect-map/commits/main/check-runs --jq '.check_runs[]|[.name,.conclusion]|@tsv'`.
   ✅ = a run named `Workers Builds: line-defect-map` with `success`. No such run = Cloudflare is not linked to the repo.
2. Privacy: fetch the live URL as an outsider (WebFetch; the container proxy may block `workers.dev` for curl).
   ✅ = a Cloudflare Access sign-in page asking for an email. ❌ = you can read the app or defect data -> the site is PUBLIC.
3. Guide the user in Thai for each ❌:
   - Account: free at https://dash.cloudflare.com/sign-up (their own account).
   - Create the Worker from the repo: Workers & Pages -> Create -> Import a repository -> Connect GitHub (allow access to `line-defect-map`)
     -> pick the repo -> project name `line-defect-map` -> Deploy (defaults: no build command, deploy command `npx wrangler deploy`,
     production branch `main`). The first deploy gives `https://line-defect-map.<subdomain>.workers.dev`.
   - Turn on Access: open the Worker -> Settings -> Domains & Routes -> on the `workers.dev` row, enable **Cloudflare Access** (or Zero Trust -> Access -> Applications -> Add -> Self-hosted, domain = the workers.dev host) -> policy Allow, Include "Emails" (the allowed addresses) or "Emails ending in" the company domain -> Save. Also protect the preview URLs if listed.
   - Send Claude the `https://line-defect-map.<account>.workers.dev` link.
4. A new Worker starts PUBLIC. Do not tell anyone the link, and do not run data work, until the outsider check shows the Access sign-in page.
5. Only Cloudflare should deploy this repo. If `gh api repos/<their-login>/line-defect-map/commits/main/status` lists any other host
   (e.g. Vercel, Netlify), ask the user to remove that integration: its deploys are public.

Save the repo, live URL, folder ids and check results in memory.

## Versions: keep the finalized one until the user confirms

The site always has exactly one **finalized** version at `/` (the main link). Any new run (new Excel, new data, or a change the user asked for) is a **trial** on its own link `/vN/` (next unused number; `/v2/`, `/v3/` are taken). The main link, `data/defects.json`, `public/index.html`, `public/data.js`, `public/sheets/`, `public/photos/` stay byte-for-byte unchanged until the user confirms.

Keep only one trial at a time. If the user asks to run again while a trial exists, update that same `/vN/` (say so).

### Make a trial `/vN/`
1. `git pull`. Tag the current finalized state if not tagged yet: `git tag final-<YYYYMMDD>-<n> && git push origin --tags`.
2. Download the newest workbook(s) from the folder (current files only, never trash), keeping their real names.
3. Run the importer(s) on the main paths, e.g. `python3 scripts/excel_import.py gi <xlsx> <fileId>` and/or `python3 scripts/pkcr_excel_import.py <xlsx> <fileId>`, then `python3 scripts/build.py` (must print OK). Fix any WARNING by asking the user (unknown worksheet/zone, new owner name).
4. Copy the result into the trial folder, self-contained:
   `mkdir -p data/vN public/vN && cp data/defects.json data/vN/ && cp -r public/index.html public/data.js public/diagram-*.jpg public/sheets public/photos public/vN/`
   (do not copy `public/v2`, `public/v3` or other `public/v*` folders).
5. Restore the finalized files: `git checkout HEAD -- data/defects.json public/data.js public/sheets public/photos && git clean -fd public/sheets public/photos`.
6. Add `("data/vN/defects.json", "public/vN")` to `BUILDS` in `scripts/build.py`, run `python3 scripts/build.py`.
7. Prove the main site is untouched: `git status --short` must show only `data/vN/`, `public/vN/`, `scripts/build.py`. `git diff HEAD --stat -- public/index.html public/data.js public/sheets public/photos data/defects.json` must be empty.
8. Optional local check: `python3 -m http.server -d public 8000`, open `/` and `/vN/` in a headless browser: both lines, both languages, no console errors, `/` still shows the finalized data.
9. Commit ("Add /vN/ trial: ..."), push `main`, check the Workers Builds run succeeds.
10. Reply in Thai: what changed (sections, defect counts, anything "ไม่ระบุ"), the trial link `https://<site>/vN/`, and that the main link still shows the finalized version until they type a confirmation such as "ยืนยัน finalize vN".

### Finalize (only after the user clearly confirms, in their own words)
1. `cp data/vN/defects.json data/defects.json`; `rm -rf public/sheets public/photos && cp -r public/vN/sheets public/vN/photos public/`; copy `public/vN/data.js` is not needed (build regenerates it).
2. Replace `public/vN/` with a redirect stub only (same as `public/v3/index.html`: meta refresh + `location.replace('../' + location.search + location.hash)`), remove `data/vN/`, remove the vN entry from `BUILDS`.
3. `python3 scripts/build.py`, check, commit ("Finalize vN"), push `main`, tag `final-<YYYYMMDD>-<n>`.
4. Reply in Thai with the main link (opens GI, Thai) and say `/vN/` now opens the same site. Record in memory which version is final and its tag.

### Cancel / go back
- Cancel a trial: delete `public/vN/` and `data/vN/`, remove it from `BUILDS`, build, commit, push. Main is unchanged.
- Go back after finalizing: `git checkout final-<previous-tag> -- data public scripts`, build, commit, push. The previous versions are always in the git tags and history.

## Data refresh details

See `docs/UPDATING.md` in the repo ("Refresh from Excel" and "Version 3"). In short:
- GI: workbook has one worksheet per section, Thai + Chinese in each cell, photos in column H. Worksheet -> section map: `gi.sheets` in `data/excel-sources.json`. Tools needed: python3, openpyxl, pillow, LibreOffice (`soffice`), poppler (`pdftoppm`); install them if missing.
- PK-CR: sheets "Pickling (PK)", "Cold Rolling (CRL)", "Grinding (GD)"; zone -> section map `pkcr.zones`. "สรุปภาพรวม" and "บันทึกการเพิ่มข้อมูล" are not imported.
- Data lives only in `data/defects.json` (or `data/vN/defects.json` for a trial). `public/data.js` is generated by `scripts/build.py`; never edit it by hand.
- If nothing in the folder is newer than the sources recorded in `data/defects.json` (`source.id`), say so with the link and stop.

## Giving someone access
- View the site: add their email to the Cloudflare Access policy.
- Hand over to yet another Claude account: give them this skill zip; they set up their own Drive folder, repo and Worker with Step 0. To include the newest finalized data, rebuild `assets/site-template.zip` from `main` (`git archive --format=zip -o site-template.zip HEAD`).
