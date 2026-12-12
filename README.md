# Valley Connect

A bilingual (English and Spanish) web page that lists free community services in the Lehigh Valley, such as shelters, meals, food pantries, clothing, laundry and showers, with their days and hours. It runs as a Google Apps Script web app on a Google Sheet. The page reads the Sheet, and organizations can send an update or a new listing through a form on the page. Nothing a visitor sends goes live until the owner approves it in the Sheet.

## Files

| File | What it is |
| :--- | :--- |
| Page.html | The page: styles, layout, English and Spanish words, and the page script |
| WebApp.gs | The server: reads the Sheet, saves requests, applies approvals, backups and setup functions |
| appsscript.json | Apps Script settings: time zone, permissions and web app access |
| .claspignore | Only the three files above are sent to Apps Script |
| .github/workflows/deploy.yml | Copies the code into Apps Script on every push to main |

## Sheet tabs

| Tab | What it holds |
| :--- | :--- |
| Services | One row per service at one organization, with days and hours. This is what the page shows. |
| Settings | Setting name in column A, value in column B. The code reads Service order, Page link, Media folder, Last published and Check every (days). |
| Flyers | Flyer title, Spanish title, Google Drive link and Show? |
| Tracker | One row per organization and when its listing was last confirmed. Never sent to the page. |
| Update/New Organization Requests | Requests from the page form. Set Status to Approved to publish one. |

## First time setup

1. In Apps Script, Project Settings, add the script property REQUEST_EMAIL with the address that receives requests.
2. Run these once from the Apps Script editor, in this order: setupRequests, setupTracker, setupFlyersTab, setupMediaFolder, setupWhoItServes, setupProtection, setupBackup.
3. Deploy the web app (Deploy, New deployment, Web app).

setupBackup saves BACKUP_SPREADSHEET_ID in script properties on its own.

## How changes go live

1. A push to main runs the workflow, which copies Page.html, WebApp.gs and appsscript.json into the Apps Script project.
2. The workflow uses two repository secrets: CLASP (the clasp login file) and SCRIPT_ID (the Apps Script project ID).
3. Visitors see the new code once a new version is deployed in Apps Script (Deploy, Manage deployments, Edit, New version).

IDs, email addresses and logins stay in script properties or repository secrets, never in these files.
