// Cloud sync settings. Client IDs and API keys are public identifiers, not secrets.
// Google: an OAuth client for com.officemate.app (Android with custom URI scheme, or iOS with bundle ID com.officemate.app),
//   plus an API key and the project number for the Google Picker (needed with the drive.file scope).
// Microsoft: an Azure app registration with the redirect URI com.officemate.app://auth (Mobile and desktop).
// Values can also be entered in the app (Files → Google Sheets / OneDrive → App ID).
export const CLOUD_IDS = { google: '', microsoft: '' };
export const GOOGLE = {
  // 'file' = drive.file: only files the user picks or OfficeMate creates. No paid security audit needed for Play.
  // 'full' = the whole Drive (restricted scope: Google requires a yearly security assessment before public release).
  scope: 'file',
  apiKey: '',      // Google Cloud → Credentials → API key (Picker API enabled)
  projectNumber: '', // Google Cloud → project settings → Project number
};
