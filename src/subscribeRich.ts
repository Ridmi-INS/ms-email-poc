import axios from 'axios';
import * as fs from 'fs';
import * as path from 'path';
import * as dotenv from 'dotenv';
import { getAccessToken } from './auth';
import { saveSubscription } from './subscriptionStore';
dotenv.config();

export interface Subscription {
  id: string;
  resource: string;
  expirationDateTime: string;
  notificationUrl: string;
}

/**
 * Creates a webhook subscription with rich notifications enabled.
 * Selected email fields (subject, from, body, etc.) are delivered encrypted
 * directly in the notification payload — no separate GET /me/messages/{id} needed.
 *
 * Prerequisites:
 *   1. Generate keys:  npm run gen-keys
 *   2. Set WEBHOOK_RICH_URL in .env to your publicly accessible webhook endpoint
 *
 * Subscriptions expire after ~3 days — run renew.ts before then.
 */
export async function createRichSubscription(accessToken: string, folder: string = 'inbox'): Promise<Subscription> {
  const certPath = path.resolve(process.cwd(), 'public_cert_base64.txt');
  if (!fs.existsSync(certPath)) {
    throw new Error('public_cert_base64.txt not found. Run: npm run gen-keys');
  }
  const encryptionCertificate = fs.readFileSync(certPath, 'utf8').trim();

  const expiry = new Date();
  expiry.setDate(expiry.getDate() + 3);

  const body = {
    changeType: 'created',
    notificationUrl: process.env.WEBHOOK_RICH_URL,
    resource: `/me/mailFolders/${folder}/messages?$filter=contains(subject,'[Matter:')&$select=subject,from,bodyPreview,receivedDateTime,conversationId`,
    expirationDateTime: expiry.toISOString(),
    clientState: 'ms-email-poc-rich-secret',
    includeResourceData: true,
    encryptionCertificate,
    encryptionCertificateId: 'ms-email-poc-cert',
  };

  const response = await axios.post('https://graph.microsoft.com/v1.0/subscriptions', body, {
    headers: {
      Authorization: `Bearer ${accessToken}`,
      'Content-Type': 'application/json',
    },
  });

  return response.data as Subscription;
}

// Run directly: npm run subscribe-rich
(async () => {
  try {
    console.log('Getting access token...');
    const { accessToken } = await getAccessToken(process.env.MS_REFRESH_TOKEN!);

    for (const folder of ['inbox', 'junkemail', 'sentitems']) {
      console.log(`\nCreating rich subscription for folder: ${folder}...`);
      const subscription = await createRichSubscription(accessToken, folder);
      saveSubscription('rich', { id: subscription.id, folder, expirationDateTime: subscription.expirationDateTime });
      console.log(`  ID:         ${subscription.id}`);
      console.log(`  Resource:   ${subscription.resource}`);
      console.log(`  Expires at: ${subscription.expirationDateTime}`);
      console.log(`  Notify URL: ${subscription.notificationUrl}`);
    }

    console.log('\nDone. Subscription IDs saved to subscriptions.json.');
  } catch (err: any) {
    console.error('Failed:', err.response?.data ?? err.message);
  }
})();
