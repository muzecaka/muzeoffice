// Google Drive integration settings.
//
// These values come from Google Cloud Console (see README → "Google Drive setup").
// They are designed to be public in web apps: the Client ID only works from the
// origins you authorise, and the API key should be restricted to your domain.
// Environment variables (VITE_GOOGLE_*) override the values below.

export const GOOGLE = {
  clientId: import.meta.env.VITE_GOOGLE_CLIENT_ID || '512757576185-3u496eea00lma8p939virhtildehrhe3.apps.googleusercontent.com',
  apiKey: import.meta.env.VITE_GOOGLE_API_KEY || 'AIzaSyCBnF8dRDTGPQ0CygBxnnYG-72BnNA2qEc',
  // Google Cloud *project number* (digits). Lets the file picker grant access to picked files.
  appId: import.meta.env.VITE_GOOGLE_APP_ID || '512757576185',
};

export const driveConfigured = () => !!(GOOGLE.clientId && GOOGLE.apiKey);
