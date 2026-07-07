# Outlook — Employee Issue Checklist Add-in

An **Outlook add-in** that embeds a button in the Outlook ribbon for building a
checklist to triage and resolve employee issues, then inserting it directly into
an email.

![Add-in icon](assets/icon-80.png)

## What it does

Clicking **Employee Support → Issue Checklist** on the Outlook ribbon opens a
task pane where you can:

- Pick an **issue type** (IT, HR, Access, Onboarding, Offboarding, General) — a
  matching checklist template loads automatically.
- Record the **employee name** and a **priority** (Low / Medium / High / Urgent).
- **Tick, add, or remove** steps to fit the case.
- Click **Insert into email** to drop a nicely formatted checklist into the
  message body (in compose mode) or into a pre-filled reply (in read mode).

## Project structure

```
manifest.xml                 Add-in manifest — declares the ribbon button (compose + read)
src/taskpane/taskpane.html   Task pane UI
src/taskpane/taskpane.css    Task pane styling
src/taskpane/taskpane.js     Checklist logic + Office.js email insertion
assets/                      Icons (generated) + generate-icons.js
help.html                    In-app help page
package.json                 Dev-server + sideload scripts
```

The **button** is defined in `manifest.xml` via the `VersionOverrides` /
`ExtensionPoint` blocks (`MessageComposeCommandSurface` and
`MessageReadCommandSurface`), which place the `Issue Checklist` control in a
custom **Employee Support** ribbon group. The `ShowTaskpane` action opens
`src/taskpane/taskpane.html`.

## Running it locally

Requirements: Node.js 16+ and Outlook (desktop or on the web) with an account
that allows sideloading add-ins.

```bash
# 1. Install dev tooling
npm install

# 2. (Re)generate the icons if needed
node assets/generate-icons.js

# 3. Trust the local dev certificate (first run only)
npx office-addin-dev-certs install

# 4. Serve the files over HTTPS on https://localhost:3000
npm run dev-server

# 5. In a second terminal, sideload the add-in into Outlook
npm start
```

`npm start` uses `office-addin-debugging` to sideload `manifest.xml`. To load it
manually instead, use **Outlook → Get Add-ins → My add-ins → Add a custom
add-in → Add from file** and select `manifest.xml`.

Validate the manifest at any time with:

```bash
npm run validate
```

## Deploying

For production, host the `src/`, `assets/`, and `help.html` files on an HTTPS
server and replace every `https://localhost:3000` URL in `manifest.xml` with
your hosted origin. Then distribute `manifest.xml` through the Microsoft 365
admin center (Integrated Apps) or the add-in store.

## Customising the checklists

Edit the `TEMPLATES` object in `src/taskpane/taskpane.js` to change the steps
for each issue type or add new categories (also add a matching `<option>` in
`src/taskpane/taskpane.html` and a label in `CATEGORY_LABELS`).
