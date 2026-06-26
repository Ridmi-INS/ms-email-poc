import { pool } from './db';

export interface CommunicationRecord {
  matterId: string;
  conversationId: string;
  messageId: string;
  direction: 'inbound' | 'outbound';
  fromAddress: string;
  subject: string;
  bodyPreview: string;
  receivedAt: string;
}

/**
 * Look up the matter ID for an existing conversation thread.
 * Returns undefined if this is the first message in the thread.
 */
export async function getMatterIdByConversation(conversationId: string): Promise<string | undefined> {
  const result = await pool.query<{ matter_id: string }>(
    'SELECT matter_id FROM matter_communications WHERE conversation_id = $1 LIMIT 1',
    [conversationId],
  );
  return result.rows[0]?.matter_id;
}

/**
 * Insert a new communication record.
 * Skips silently on duplicate message_id (idempotent).
 */
export async function saveCommunication(record: CommunicationRecord): Promise<void> {
  await pool.query(
    `INSERT INTO matter_communications
       (matter_id, conversation_id, message_id, direction, from_address, subject, body_preview, received_at)
     VALUES ($1, $2, $3, $4, $5, $6, $7, $8)
     ON CONFLICT (message_id) DO NOTHING`,
    [
      record.matterId,
      record.conversationId,
      record.messageId,
      record.direction,
      record.fromAddress,
      record.subject,
      record.bodyPreview,
      record.receivedAt,
    ],
  );
}
