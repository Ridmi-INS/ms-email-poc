import axios from 'axios';

export interface InternetMessageHeader {
  name: string;
  value: string;
}

export interface EmailMessage {
  id: string;
  subject: string;
  from: {
    emailAddress: { name: string; address: string };
  };
  toRecipients: {
    emailAddress: { name: string; address: string };
  }[];
  bodyPreview: string;
  body: {
    contentType: string;
    content: string;
  };
  internetMessageHeaders: InternetMessageHeader[];
  receivedDateTime: string;
  conversationId: string;
  parentFolderId: string;
}

// Matches [Matter:08067] anywhere in the subject line
const MATTER_ID_REGEX = /\[Matter:(\d+)\]/i;

/**
 * Fetch a single email by message ID.
 * internetMessageHeaders dropped — matter ID is now extracted from subject.
 */
export async function fetchEmail(accessToken: string, messageId: string): Promise<EmailMessage> {
  const select = [
    'id',
    'subject',
    'from',
    'toRecipients',
    'bodyPreview',
    'body',
    'receivedDateTime',
    'conversationId',
    'parentFolderId',
  ].join(',');

  const response = await axios.get(
    `https://graph.microsoft.com/v1.0/me/messages/${messageId}?$select=${select}`,
    {
      headers: { Authorization: `Bearer ${accessToken}` },
    },
  );

  return response.data as EmailMessage;
}

/**
 * Extract matter ID from the subject line.
 * Expects format: [Matter:08067] anywhere in the subject.
 * Works with replies since email clients preserve the subject (Re: [Matter:08067] ...).
 */
export function extractMatterId(email: EmailMessage): string | undefined {
  const match = email.subject?.match(MATTER_ID_REGEX);
  return match?.[1];
}

/**
 * Infer email direction from the well-known folder name.
 * Sent Items → outbound, everything else → inbound.
 */
export function inferDirection(folderName: string): 'inbound' | 'outbound' {
  return folderName.toLowerCase() === 'sentitems' ? 'outbound' : 'inbound';
}
