// Fallback for Android shares that reach the server before the app's service worker
// was ready to handle them. The shared content is ignored (never read or stored);
// the user is sent back into the app and asked to share again.
export default function handler(req, res) {
  res.statusCode = 303;
  res.setHeader('Location', '/share-retry.html');
  res.setHeader('Cache-Control', 'no-store');
  res.end();
}
