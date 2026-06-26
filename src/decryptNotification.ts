import crypto from 'crypto';
import fs from 'fs';
import path from 'path';

export interface RichEmailData {
  subject: string;
  from: {
    emailAddress: { name: string; address: string };
  };
  bodyPreview: string;
  receivedDateTime: string;
  conversationId: string;
}

/**
 * Decrypt a rich notification payload from MS Graph.
 *
 * Graph encrypts a symmetric AES-256-CBC key using your public cert (RSA-OAEP),
 * then encrypts the resource data with that symmetric key.
 * We reverse the process here using the private key.
 */
export function decryptNotification(encryptedContent: any): RichEmailData {
  const privateKeyPath = path.resolve(process.cwd(), 'private_key.pem');
  const privateKey = fs.readFileSync(privateKeyPath);

  // Decrypt the symmetric key using our RSA private key
  const symmetricKey = crypto.privateDecrypt(
    { key: privateKey, padding: crypto.constants.RSA_PKCS1_OAEP_PADDING },
    Buffer.from(encryptedContent.dataKey, 'base64'),
  );

  // IV is the first 16 bytes of the decrypted symmetric key (per MS Graph spec)
  const iv = symmetricKey.slice(0, 16);
  const decipher = crypto.createDecipheriv('aes-256-cbc', symmetricKey, iv);
  const decrypted = Buffer.concat([
    decipher.update(Buffer.from(encryptedContent.data, 'base64')),
    decipher.final(),
  ]);

  return JSON.parse(decrypted.toString('utf8'));
}
