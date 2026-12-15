// Microsoft Entra app registration settings.
// Replace CLIENT_ID with the Application (client) ID from your app registration.
// Register the exact GitHub Pages URL as a Single-page application redirect URI.
window.APP_CONFIG = {
  clientId: "YOUR_MICROSOFT_ENTRA_CLIENT_ID",
  authority: "https://login.microsoftonline.com/common",
  redirectUri: window.location.origin + window.location.pathname,
  workbookName: "database.xlsx",
  worksheetName: "People",
  // Delegated permission: Files.ReadWrite
  scopes: ["User.Read", "Files.ReadWrite"]
};
