import axios from 'axios';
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
 * Creates a webhook subscription on a mail folder.
 * Notifications will be POSTed to WEBHOOK_URL when a new email arrives.
 *
 * Subscriptions expire after ~3 days for mail resources — run renew.ts before then.
 */
export async function createSubscription(accessToken: string, folder: string = 'inbox'): Promise<Subscription> {
  const expiry = new Date();
  expiry.setDate(expiry.getDate() + 3);

  const body = {
    changeType: 'created',
    notificationUrl: process.env.WEBHOOK_URL,
    resource: `/me/mailFolders/${folder}/messages?$filter=contains(subject,'[Matter:')`,
    expirationDateTime: expiry.toISOString(),
    // clientState is a secret we send — MS Graph echoes it back in every
    // notification so we can verify the notification is genuinely from MS
    clientState: 'ms-email-poc-secret',
  };

  const response = await axios.post('https://graph.microsoft.com/v1.0/subscriptions', body, {
    headers: {
      Authorization: `Bearer ${accessToken}`,
      'Content-Type': 'application/json',
    },
  });

  return response.data as Subscription;
}

// Run directly: npm run subscribe
(async () => {
  try {
    console.log('Getting access token...');
    const { accessToken } = await getAccessToken(process.env.MS_REFRESH_TOKEN!);

    for (const folder of ['inbox', 'junkemail', 'sentitems']) {
      console.log(`\nCreating subscription for folder: ${folder}...`);
      const subscription = await createSubscription(accessToken, folder);
      saveSubscription('standard', { id: subscription.id, folder, expirationDateTime: subscription.expirationDateTime });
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
