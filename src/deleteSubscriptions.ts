import axios from 'axios';
import * as dotenv from 'dotenv';
import { getAccessToken } from './auth';
dotenv.config();

(async () => {
  try {
    console.log('Getting access token...');
    const { accessToken } = await getAccessToken(process.env.MS_REFRESH_TOKEN!);

    const response = await axios.get('https://graph.microsoft.com/v1.0/subscriptions', {
      headers: { Authorization: `Bearer ${accessToken}` },
    });

    const subscriptions = response.data.value ?? [];

    if (subscriptions.length === 0) {
      console.log('No existing subscriptions found.');
      return;
    }

    console.log(`Found ${subscriptions.length} subscription(s) — deleting...`);
    for (const sub of subscriptions) {
      await axios.delete(`https://graph.microsoft.com/v1.0/subscriptions/${sub.id}`, {
        headers: { Authorization: `Bearer ${accessToken}` },
      });
      console.log(`  Deleted: ${sub.id} (${sub.resource})`);
    }

    console.log('\nAll subscriptions deleted.');
  } catch (err: any) {
    console.error('Failed:', err.response?.data ?? err.message);
  }
})();
