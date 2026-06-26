import axios from 'axios';
import * as dotenv from 'dotenv';
import { getAccessToken } from './auth';
import { getSubscriptions, updateExpiry } from './subscriptionStore';
dotenv.config();

const RENEW_DAYS = 3;

export async function renewAllSubscriptions(): Promise<void> {
  const { accessToken } = await getAccessToken(process.env.MS_REFRESH_TOKEN!);

  const all = [
    ...getSubscriptions('standard'),
    ...getSubscriptions('rich'),
  ];

  if (all.length === 0) {
    console.log('No subscriptions found in subscriptions.json — nothing to renew.');
    return;
  }

  const expiry = new Date();
  expiry.setDate(expiry.getDate() + RENEW_DAYS);

  for (const sub of all) {
    try {
      const response = await axios.patch(
        `https://graph.microsoft.com/v1.0/subscriptions/${sub.id}`,
        { expirationDateTime: expiry.toISOString() },
        {
          headers: {
            Authorization: `Bearer ${accessToken}`,
            'Content-Type': 'application/json',
          },
        },
      );
      updateExpiry(sub.id, response.data.expirationDateTime);
      console.log(`  Renewed [${sub.folder}] ${sub.id} → expires ${response.data.expirationDateTime}`);
    } catch (err: any) {
      console.error(`  Failed to renew [${sub.folder}] ${sub.id}:`, err.response?.data ?? err.message);
    }
  }
}

// Run directly: npm run renew
(async () => {
  try {
    console.log('Renewing all subscriptions from subscriptions.json...\n');
    await renewAllSubscriptions();
    console.log('\nDone.');
  } catch (err: any) {
    console.error('Failed:', err.response?.data ?? err.message);
  }
})();
