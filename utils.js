import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { Client } from '@microsoft/microsoft-graph-client';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

export const TOKEN_FILE_PATH = path.join(__dirname, '.access-token.txt');

export function getStoredAccessToken() {
  try {
    if (fs.existsSync(TOKEN_FILE_PATH)) {
      const tokenData = fs.readFileSync(TOKEN_FILE_PATH, 'utf8');
      try {
        const parsedToken = JSON.parse(tokenData);
        return parsedToken.token;
      } catch (parseError) {
        // Fallback to raw token
        return tokenData.trim();
      }
    }
  } catch (error) {
    console.error('Error reading access token file:', error.message);
  }
  return null;
}

export function saveAccessToken(token) {
  const tokenData = JSON.stringify({ token });
  fs.writeFileSync(TOKEN_FILE_PATH, tokenData);
}

export function createGraphClient(accessToken) {
  if (!accessToken) {
    throw new Error("Access token not found. Please authenticate first.");
  }

  return Client.init({
    authProvider: (done) => {
      done(null, accessToken);
    }
  });
}
