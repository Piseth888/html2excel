# OneDrive Excel People Database

A static GitHub Pages CRUD app using JavaScript, Microsoft sign-in (MSAL), Microsoft Graph, and an Excel workbook in OneDrive.

## Workbook format

The app looks for `database.xlsx` in the signed-in user's OneDrive root. It uses a worksheet named `People` with these exact headers in row 1:

| id | name | gender | phone number |
|---|---|---|---|

A ready-to-use, empty `database.xlsx` workbook is included in this project. Upload `database.xlsx` to the root of the signed-in user's OneDrive, or let the app create the same empty workbook automatically on first sign-in if it is not present.

## Setup

1. Open the Microsoft Entra admin center: https://entra.microsoft.com/
2. Create an App registration.
3. Under Supported account types, choose the option that matches your needs. For personal and work/school accounts, choose the combined option if available.
4. Under Authentication, add a **Single-page application (SPA)** platform.
5. Add your exact GitHub Pages URL as a redirect URI, for example:
   `https://YOUR-USERNAME.github.io/YOUR-REPOSITORY/`
6. Under API permissions, add Microsoft Graph **Delegated** permissions:
   - `User.Read`
   - `Files.ReadWrite`
7. Copy the Application (client) ID into `config.js`, replacing `YOUR_MICROSOFT_ENTRA_CLIENT_ID`.
8. Upload `index.html`, `style.css`, `javascript.js`, and `config.js` to the repository.
9. Enable GitHub Pages and open the published URL.
10. Sign in with the Microsoft account that owns the OneDrive workbook.

## Important notes

- This version uses Microsoft Graph file-content APIs, not the Graph Excel workbook API. It downloads the `.xlsx`, edits it in the browser with SheetJS, then uploads the replacement file to OneDrive. This avoids relying on Excel workbook API availability for a particular OneDrive account type.
- The app requests delegated `Files.ReadWrite` permission. A user can only access files their account is allowed to access.
- Do not put a client secret in frontend code. A browser SPA uses a public client ID and OAuth authorization code flow with PKCE via MSAL.
- This is a small single-workbook demo. Two people saving at the same time can overwrite each other's changes. For concurrent multi-user use, add eTag/If-Match conflict handling or use a proper database/backend.
- The workbook is stored in the signed-in user's OneDrive root. For a shared workbook owned by a different account, this sample needs to be adapted to a shared-drive/item ID and permissions.
- Do not treat an Excel workbook as a high-concurrency production database.
