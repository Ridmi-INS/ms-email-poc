import express, { Request, Response } from 'express';
import * as dotenv from 'dotenv';
import { getAccessToken } from './auth';
import { fetchEmail, extractMatterId, inferDirection } from './fetchEmail';
import { getMatterIdByConversation, saveCommunication } from './communications';
import { getFolderBySubscriptionId } from './subscriptionStore';
dotenv.config();

const app = express();
app.use(express.json());

/**
 * MS Graph sends a one-time validation request when you first create a subscription.
 * It passes a validationToken query param and expects it echoed back as plain text.
 */
app.post('/webhook', async (req: Request, res: Response) => {
  // Subscription validation handshake
  if (req.query.validationToken) {
    console.log('Subscription validation request received');
    res.setHeader('Content-Type', 'text/plain');
    res.status(200).send(req.query.validationToken);
    return;
  }

  // Acknowledge immediately — MS Graph requires a response within 30 seconds
  res.status(202).send();

  const notifications = req.body?.value ?? [];
  if (notifications.length === 0) return;

  for (const notification of notifications) {
    // Verify clientState to ensure notification is from MS Graph and not spoofed
    if (notification.clientState !== 'ms-email-poc-secret') {
      console.warn('Received notification with invalid clientState — ignoring');
      continue;
    }

    const messageId = notification.resourceData?.id;
    if (!messageId) continue;

    console.log(`\nNew email notification received. Message ID: ${messageId}`);

    try {
      // Get fresh access token using stored refresh token
      const { accessToken } = await getAccessToken(process.env.MS_REFRESH_TOKEN!);

      // Stage 1: fetch only headers first to check if matter-related
      // (avoids fetching full body for every email)
      const email = await fetchEmail(accessToken, messageId);

      // Resolve matter ID — from subject tag or existing thread
      let matterId = extractMatterId(email);
      if (!matterId) {
        matterId = await getMatterIdByConversation(email.conversationId);
      }

      if (!matterId) {
        console.log(`  Subject: "${email.subject}" — no matter link found, skipping`);
        continue;
      }

      const folder = getFolderBySubscriptionId(notification.subscriptionId) ?? 'inbox';
      const direction = inferDirection(folder);

      console.log(`  Subject:   ${email.subject}`);
      console.log(`  From:      ${email.from.emailAddress.address}`);
      console.log(`  Received:  ${email.receivedDateTime}`);
      console.log(`  Matter ID: ${matterId}`);
      console.log(`  Direction: ${direction}`);
      console.log(`  Preview:   ${email.bodyPreview?.substring(0, 100)}...`);

      await saveCommunication({
        matterId,
        conversationId: email.conversationId,
        messageId:      email.id,
        direction,
        fromAddress:    email.from.emailAddress.address,
        subject:        email.subject,
        bodyPreview:    email.bodyPreview ?? '',
        receivedAt:     email.receivedDateTime,
      });
      console.log(`  → Saved to matter_communications (matter ${matterId})`);

    } catch (err: any) {
      console.error(`  Failed to process message ${messageId}:`, err.response?.data ?? err.message);
    }
  }
});

// Health check
app.get('/health', (_req: Request, res: Response) => {
  res.json({ status: 'ok', webhookUrl: process.env.WEBHOOK_URL });
});

const PORT = process.env.PORT ?? 3001;
app.listen(PORT, () => {
  console.log(`Webhook server running on port ${PORT}`);
  console.log(`Webhook endpoint: POST http://localhost:${PORT}/webhook`);
  console.log(`\nMake sure your WEBHOOK_URL in .env points to this server (use ngrok for local dev)`);
  console.log(`Then run: npm run subscribe`);
});
