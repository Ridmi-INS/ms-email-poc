import express, { Request, Response } from 'express';
import axios from 'axios';
import * as dotenv from 'dotenv';
dotenv.config();

/**
 * Standalone OAuth server.
 * Run this once to get a refresh token, then store it in .env as MS_REFRESH_TOKEN.
 *
 * Steps:
 *  1. npm run oauth
 *  2. Open http://localhost:3001/login in your browser
 *  3. Log in with your Microsoft account and grant permissions
 *  4. Refresh token is printed in the terminal — copy it to .env
 */

const app = express();

const SCOPES = [
  'User.Read',
  'Mail.Read',
  'Mail.Send',
  'offline_access',
].join(' ');

// Step 1 — redirect user to Microsoft login
app.get('/login', (_req: Request, res: Response) => {
  const params = new URLSearchParams({
    client_id: process.env.MS_CLIENT_ID!,
    response_type: 'code',
    redirect_uri: process.env.MS_REDIRECT_URI!,
    response_mode: 'query',
    scope: SCOPES,
  });

  const authUrl = `https://login.microsoftonline.com/${process.env.MS_TENANT_ID}/oauth2/v2.0/authorize?${params.toString()}`;
  console.log('\nRedirecting to Microsoft login...');
  res.redirect(authUrl);
});

// Step 2 — Microsoft redirects back here with an auth code
app.get('/callback', async (req: Request, res: Response) => {
  const code = req.query.code as string;
  const error = req.query.error as string;

  if (error) {
    console.error('OAuth error:', req.query.error_description);
    res.status(400).send(`OAuth error: ${req.query.error_description}`);
    return;
  }

  if (!code) {
    res.status(400).send('No authorization code received');
    return;
  }

  try {
    // Exchange auth code for tokens
    const params = new URLSearchParams({
      client_id: process.env.MS_CLIENT_ID!,
      client_secret: process.env.MS_CLIENT_SECRET!,
      code,
      redirect_uri: process.env.MS_REDIRECT_URI!,
      grant_type: 'authorization_code',
      scope: SCOPES,
    });

    const response = await axios.post(
      `https://login.microsoftonline.com/${process.env.MS_TENANT_ID}/oauth2/v2.0/token`,
      params.toString(),
      { headers: { 'Content-Type': 'application/x-www-form-urlencoded' } },
    );

    const { access_token, refresh_token } = response.data;

    // Get user email to confirm who connected
    const userRes = await axios.get('https://graph.microsoft.com/v1.0/me', {
      headers: { Authorization: `Bearer ${access_token}` },
    });

    const email = userRes.data.mail ?? userRes.data.userPrincipalName;

    console.log('\n========================================');
    console.log('OAuth flow completed successfully!');
    console.log(`Connected account: ${email}`);
    console.log('\nCopy this to your .env as MS_REFRESH_TOKEN:');
    console.log(`\n${refresh_token}\n`);
    console.log('========================================');
    console.log('\nYou can now stop this server (Ctrl+C) and run: npm run dev');

    res.send(`
      <html>
        <body style="font-family: sans-serif; padding: 40px;">
          <h2>Connected successfully!</h2>
          <p>Account: <strong>${email}</strong></p>
          <p>Your refresh token has been printed in the terminal.</p>
          <p>Copy it to your <code>.env</code> as <code>MS_REFRESH_TOKEN</code>, then run <code>npm run dev</code>.</p>
          <p>You can close this tab.</p>
        </body>
      </html>
    `);
  } catch (err: any) {
    console.error('Token exchange failed:', err.response?.data ?? err.message);
    res.status(500).send(`Token exchange failed: ${JSON.stringify(err.response?.data ?? err.message)}`);
  }
});

const PORT = process.env.PORT ?? 3001;
app.listen(PORT, () => {
  console.log('\nOAuth server running.');
  console.log(`Open this URL in your browser to connect your Microsoft account:`);
  console.log(`\n  http://localhost:${PORT}/login\n`);
});
