import { pool } from './db';

const SQL = `
  CREATE TABLE IF NOT EXISTS matter_communications (
    id                SERIAL PRIMARY KEY,
    matter_id         VARCHAR(20)  NOT NULL,
    conversation_id   VARCHAR(255) NOT NULL,
    message_id        VARCHAR(255) NOT NULL UNIQUE,
    direction         VARCHAR(10)  NOT NULL CHECK (direction IN ('inbound', 'outbound')),
    from_address      VARCHAR(255) NOT NULL,
    subject           TEXT         NOT NULL,
    body_preview      TEXT,
    received_at       TIMESTAMPTZ  NOT NULL,
    created_at        TIMESTAMPTZ  NOT NULL DEFAULT NOW()
  );

  CREATE INDEX IF NOT EXISTS idx_mc_matter_id       ON matter_communications (matter_id);
  CREATE INDEX IF NOT EXISTS idx_mc_conversation_id ON matter_communications (conversation_id);
`;

(async () => {
  try {
    await pool.query(SQL);
    console.log('Migration complete — matter_communications table ready.');
  } catch (err: any) {
    console.error('Migration failed:', err.message);
    process.exit(1);
  } finally {
    await pool.end();
  }
})();
