import { execFile } from 'child_process';
import { createSign } from 'crypto';
import fs from 'fs/promises';
import path from 'path';
import { promisify } from 'util';

const execFileAsync = promisify(execFile);

export interface GdriveBackupConfig {
  enabled: boolean;
  method: 'service_account' | 'rclone';
  folderId: string;
  serviceAccountJson: string;
  rcloneRemote: string;
  lastUploadAtISO?: string;
  lastUploadFileName?: string;
  lastUploadFileId?: string;
  lastError?: string;
}

export const DEFAULT_GDRIVE_BACKUP_CONFIG: GdriveBackupConfig = {
  enabled: false,
  method: 'service_account',
  folderId: '',
  serviceAccountJson: '',
  rcloneRemote: 'gdrive:MD-MKT-Backup',
};

export function normalizeGdriveBackupConfig(raw: unknown): GdriveBackupConfig {
  const obj = (raw && typeof raw === 'object' ? raw : {}) as Partial<GdriveBackupConfig>;
  return {
    enabled: Boolean(obj.enabled),
    method: obj.method === 'rclone' ? 'rclone' : 'service_account',
    folderId: typeof obj.folderId === 'string' ? obj.folderId.trim().slice(0, 200) : '',
    serviceAccountJson:
      typeof obj.serviceAccountJson === 'string' ? obj.serviceAccountJson.trim() : '',
    rcloneRemote:
      typeof obj.rcloneRemote === 'string' && obj.rcloneRemote.trim()
        ? obj.rcloneRemote.trim().slice(0, 200)
        : DEFAULT_GDRIVE_BACKUP_CONFIG.rcloneRemote,
    ...(typeof obj.lastUploadAtISO === 'string' ? { lastUploadAtISO: obj.lastUploadAtISO } : {}),
    ...(typeof obj.lastUploadFileName === 'string'
      ? { lastUploadFileName: obj.lastUploadFileName }
      : {}),
    ...(typeof obj.lastUploadFileId === 'string' ? { lastUploadFileId: obj.lastUploadFileId } : {}),
    ...(typeof obj.lastError === 'string' ? { lastError: obj.lastError } : {}),
  };
}

function base64UrlEncode(input: Buffer | string): string {
  const buf = typeof input === 'string' ? Buffer.from(input, 'utf8') : input;
  return buf.toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/g, '');
}

async function getServiceAccountAccessToken(serviceAccountJson: string): Promise<string> {
  let parsed: { client_email?: string; private_key?: string; token_uri?: string };
  try {
    parsed = JSON.parse(serviceAccountJson);
  } catch {
    throw new Error('Format JSON Service Account tidak valid.');
  }
  const clientEmail = parsed.client_email?.trim();
  const privateKey = parsed.private_key?.replace(/\\n/g, '\n').trim();
  const tokenUri = parsed.token_uri?.trim() || 'https://oauth2.googleapis.com/token';
  if (!clientEmail || !privateKey) {
    throw new Error('JSON Service Account harus memiliki client_email dan private_key.');
  }

  const nowSec = Math.floor(Date.now() / 1000);
  const header = base64UrlEncode(JSON.stringify({ alg: 'RS256', typ: 'JWT' }));
  const claim = base64UrlEncode(
    JSON.stringify({
      iss: clientEmail,
      scope: 'https://www.googleapis.com/auth/drive.file',
      aud: tokenUri,
      exp: nowSec + 3600,
      iat: nowSec,
    })
  );
  const unsigned = `${header}.${claim}`;
  const signer = createSign('RSA-SHA256');
  signer.update(unsigned);
  signer.end();
  const signature = base64UrlEncode(signer.sign(privateKey));
  const jwt = `${unsigned}.${signature}`;

  const tokenRes = await fetch(tokenUri, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer',
      assertion: jwt,
    }),
  });
  const tokenJson = (await tokenRes.json().catch(() => ({}))) as {
    access_token?: string;
    error_description?: string;
    error?: string;
  };
  if (!tokenRes.ok || !tokenJson.access_token) {
    throw new Error(
      tokenJson.error_description || tokenJson.error || `Gagal token OAuth2 (${tokenRes.status})`
    );
  }
  return tokenJson.access_token;
}

export async function uploadBackupFileToGdrive(params: {
  filePath: string;
  fileName: string;
  config: GdriveBackupConfig;
}): Promise<{ ok: boolean; fileId?: string; error?: string }> {
  const { filePath, fileName, config } = params;
  if (!config.enabled) {
    return { ok: false, error: 'Upload Google Drive belum diaktifkan.' };
  }

  try {
    if (config.method === 'rclone') {
      if (!config.rcloneRemote) {
        return { ok: false, error: 'Target rclone remote belum diisi.' };
      }
      await execFileAsync('rclone', ['copy', filePath, config.rcloneRemote], {
        timeout: 120_000,
      });
      return { ok: true, fileId: `${config.rcloneRemote}/${path.basename(fileName)}` };
    }

    if (!config.serviceAccountJson) {
      return { ok: false, error: 'Service Account JSON belum diisi.' };
    }
    const token = await getServiceAccountAccessToken(config.serviceAccountJson);
    const fileBuf = await fs.readFile(filePath);
    const mimeType = fileName.toLowerCase().endsWith('.gz')
      ? 'application/gzip'
      : 'application/json';

    const metadata: Record<string, unknown> = {
      name: fileName,
      mimeType,
      ...(config.folderId ? { parents: [config.folderId] } : {}),
    };

    const boundary = `mdmkt_gdrive_${Date.now().toString(36)}`;
    const metaPart = Buffer.from(
      `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${JSON.stringify(metadata)}\r\n--${boundary}\r\nContent-Type: ${mimeType}\r\n\r\n`,
      'utf8'
    );
    const endPart = Buffer.from(`\r\n--${boundary}--\r\n`, 'utf8');
    const body = Buffer.concat([metaPart, fileBuf, endPart]);

    const uploadRes = await fetch(
      'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&supportsAllDrives=true',
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': `multipart/related; boundary=${boundary}`,
        },
        body,
      }
    );
    const uploadJson = (await uploadRes.json().catch(() => ({}))) as {
      id?: string;
      error?: { message?: string };
    };
    if (!uploadRes.ok || !uploadJson.id) {
      return {
        ok: false,
        error: uploadJson.error?.message || `Gagal upload ke Google Drive (${uploadRes.status})`,
      };
    }
    return { ok: true, fileId: uploadJson.id };
  } catch (err) {
    return {
      ok: false,
      error: err instanceof Error ? err.message : 'Gagal mengunggah backup ke Google Drive.',
    };
  }
}
