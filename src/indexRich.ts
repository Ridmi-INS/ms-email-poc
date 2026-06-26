import express, { Request, Response } from 'express';
import * as dotenv from 'dotenv';
import { decryptNotification } from './decryptNotification';
import { extractMatterId, inferDirection } from './fetchEmail';
import { getMatterIdByConversation, saveCommunication } from './communications';
import { getFolderBySubscriptionId } from './subscriptionStore';
dotenv.config();

const app = express();
app.use(express.json());

/**
 * Rich notification webhook — email fields arrive encrypted in the payload.
 * No secondary GET /me/messages/{id} call needed.
 *
 * Start this server: npm run dev-rich
 * Create subscriptions: npm run subscribe-rich
 */
app.post('/webhook-rich', async (req: Request, res: Response) => {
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
    if (notification.clientState !== 'ms-email-poc-rich-secret') {
      console.warn('Received notification with invalid clientState — ignoring');
      continue;
    }

    const messageId = notification.resourceData?.id;
    if (!messageId) continue;

    console.log(`\nNew rich notification received. Message ID: ${messageId}`);

    try {
      // Decrypt the embedded resource data — no API call needed
      const email = decryptNotification(notification.encryptedContent);

      // Resolve matter ID — from subject tag or existing thread
      let matterId = extractMatterId(email as any);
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
        messageId,
        direction,
        fromAddress:    email.from.emailAddress.address,
        subject:        email.subject,
        bodyPreview:    email.bodyPreview ?? '',
        receivedAt:     email.receivedDateTime,
      });
      console.log(`  → Saved to matter_communications (matter ${matterId})`);

    } catch (err: any) {
      console.error(`  Failed to process message ${messageId}:`, err.message);
    }
  }
});

// Health check
app.get('/health', (_req: Request, res: Response) => {
  res.json({ status: 'ok', webhookUrl: process.env.WEBHOOK_RICH_URL });
});

const PORT = process.env.PORT_RICH ?? 3002;
app.listen(PORT, () => {
  console.log(`Rich webhook server running on port ${PORT}`);
  console.log(`Webhook endpoint: POST http://localhost:${PORT}/webhook-rich`);
  console.log(`\nMake sure WEBHOOK_RICH_URL in .env points to this server (use ngrok for local dev)`);
  console.log(`Then run: npm run subscribe-rich`);
});
