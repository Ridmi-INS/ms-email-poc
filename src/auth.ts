import axios from 'axios';
import * as dotenv from 'dotenv';
dotenv.config();

export interface AccessTokenResult {
  accessToken: string;
  refreshToken: string;
}

/**
 * Exchange a refresh token for a fresh access token using MS identity platform.
 */
export async function getAccessToken(refreshToken: string): Promise<AccessTokenResult> {
  const params = new URLSearchParams({
    grant_type: 'refresh_token',
    refresh_token: refreshToken,
    client_id: process.env.MS_CLIENT_ID!,
    client_secret: process.env.MS_CLIENT_SECRET!,
    scope: 'User.Read Mail.Read Mail.Send offline_access',
  });

  const response = await axios.post(process.env.MS_TOKEN_ENDPOINT!, params.toString(), {
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
  });

  const { access_token, refresh_token } = response.data;

  if (!access_token) {
    throw new Error(`Failed to get access token: ${JSON.stringify(response.data)}`);
  }

  return {
    accessToken: access_token,
    refreshToken: refresh_token ?? refreshToken,
  };
}
