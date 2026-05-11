// One-time Google OAuth setup — run once to get a refresh token for .env
// Usage: node scripts/auth-setup.js
require('dotenv').config({ path: require('path').join(__dirname, '..', '.env') });

const http    = require('http');
const url     = require('url');
const { google } = require('googleapis');

const CLIENT_ID     = process.env.GOOGLE_CLIENT_ID;
const CLIENT_SECRET = process.env.GOOGLE_CLIENT_SECRET;
const REDIRECT_URI  = 'http://localhost:3099/callback';
const SCOPES        = ['https://www.googleapis.com/auth/drive.readonly'];

if (!CLIENT_ID || !CLIENT_SECRET) {
  console.error('\n❌  Add GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET to your .env first.\n');
  console.error('Steps:');
  console.error('  1. Go to https://console.cloud.google.com/');
  console.error('  2. Create a project (or reuse one)');
  console.error('  3. Enable "Google Drive API"');
  console.error('  4. Create OAuth 2.0 credentials → Desktop app');
  console.error('  5. Copy Client ID and Client Secret into .env\n');
  process.exit(1);
}

const oauth2Client = new google.auth.OAuth2(CLIENT_ID, CLIENT_SECRET, REDIRECT_URI);

const authUrl = oauth2Client.generateAuthUrl({
  access_type: 'offline',
  prompt: 'consent',
  scope: SCOPES,
});

console.log('\n🔗  Open this URL in your browser:\n');
console.log(authUrl);
console.log('\nWaiting for Google to redirect back…\n');

const server = http.createServer(async (req, res) => {
  const { query } = url.parse(req.url, true);
  if (!query.code) { res.end('No code.'); return; }

  try {
    const { tokens } = await oauth2Client.getToken(query.code);
    res.end('<h2>✅ Autenticado! Podes fechar esta janela.</h2>');
    server.close();

    console.log('\n✅  Got refresh token. Add this to your .env:\n');
    console.log(`GOOGLE_REFRESH_TOKEN=${tokens.refresh_token}\n`);
  } catch (err) {
    res.end('Error: ' + err.message);
    server.close();
    console.error('Error getting token:', err.message);
  }
});

server.listen(3099);
