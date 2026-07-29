/**
 * Copy a OneDrive item to another OneDrive location — server-to-server
 * (no bytes flow through Claude / the MCP client).
 *
 * Uses Microsoft Graph's async copy operation:
 *   POST /me/drive/items/{id}/copy
 *   Body: { parentReference: { driveId, id }, name }
 * The endpoint replies 202 Accepted with a Location header pointing at a
 * monitor URL. We poll it briefly until the copy is done or a timeout
 * elapses, then return the resulting DriveItem.
 */
const https = require('https');
const config = require('../config');
const { callGraphAPI } = require('../utils/graph-api');
const { ensureAuthenticated } = require('../auth');

const COPY_POLL_INTERVAL_MS = 1000;
const COPY_TIMEOUT_MS = 90 * 1000;

function normPath(p) {
  return String(p).replace(/^\/+|\/+$/g, '');
}

async function resolveItem(accessToken, ref) {
  if (ref.itemId) {
    return callGraphAPI(accessToken, 'GET', `me/drive/items/${encodeURIComponent(ref.itemId)}`);
  }
  return callGraphAPI(accessToken, 'GET', `me/drive/root:/${normPath(ref.path)}`);
}

async function resolveFolder(accessToken, folderPath) {
  const p = normPath(folderPath);
  if (p === '') return callGraphAPI(accessToken, 'GET', 'me/drive/root');
  return callGraphAPI(accessToken, 'GET', `me/drive/root:/${p}`);
}

/**
 * POST /me/drive/items/{id}/copy — returns Location header for monitor URL.
 */
function initiateCopy(accessToken, srcItemId, destParent, newName) {
  return new Promise((resolve, reject) => {
    const body = JSON.stringify({
      parentReference: { driveId: destParent.parentReference?.driveId || destParent.id ? destParent.parentReference?.driveId : undefined, id: destParent.id },
      name: newName
    });
    const url = `${config.GRAPH_API_ENDPOINT}me/drive/items/${encodeURIComponent(srcItemId)}/copy`;
    const req = https.request(url, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json',
        'Content-Length': Buffer.byteLength(body)
      }
    }, (res) => {
      const chunks = [];
      res.on('data', (c) => chunks.push(c));
      res.on('end', () => {
        if (res.statusCode === 202) {
          if (!res.headers.location) return reject(new Error('Graph copy accepted but returned no Location header.'));
          resolve(res.headers.location);
        } else {
          reject(new Error(`Copy request failed (status ${res.statusCode}): ${Buffer.concat(chunks).toString('utf8').slice(0, 400)}`));
        }
      });
    });
    req.on('error', reject);
    req.write(body);
    req.end();
  });
}

function pollMonitor(monitorUrl) {
  return new Promise((resolve, reject) => {
    https.get(monitorUrl, (res) => {
      const chunks = [];
      res.on('data', (c) => chunks.push(c));
      res.on('end', () => {
        const body = Buffer.concat(chunks).toString('utf8');
        try { resolve({ status: res.statusCode, body: body ? JSON.parse(body) : {} }); }
        catch { resolve({ status: res.statusCode, body: {} }); }
      });
    }).on('error', reject);
  });
}

async function waitForCopy(monitorUrl) {
  const start = Date.now();
  while (Date.now() - start < COPY_TIMEOUT_MS) {
    const { body } = await pollMonitor(monitorUrl);
    if (body.status === 'completed' || body.resourceId) {
      return body.resourceId;
    }
    if (body.status === 'failed') {
      throw new Error(`Copy failed: ${body.errorMessage || JSON.stringify(body)}`);
    }
    await new Promise((r) => setTimeout(r, COPY_POLL_INTERVAL_MS));
  }
  throw new Error(`Copy still pending after ${COPY_TIMEOUT_MS / 1000}s.`);
}

async function handleCopy(args) {
  const a = args || {};
  if (!a.sourcePath && !a.sourceItemId) {
    return { content: [{ type: 'text', text: "'sourcePath' or 'sourceItemId' is required." }] };
  }
  if (!a.destFolderPath && !a.destFolderItemId) {
    return { content: [{ type: 'text', text: "'destFolderPath' (target folder) or 'destFolderItemId' is required." }] };
  }

  try {
    const accessToken = await ensureAuthenticated();
    const [src, destParent] = await Promise.all([
      resolveItem(accessToken, { itemId: a.sourceItemId, path: a.sourcePath }),
      a.destFolderItemId
        ? callGraphAPI(accessToken, 'GET', `me/drive/items/${encodeURIComponent(a.destFolderItemId)}`)
        : resolveFolder(accessToken, a.destFolderPath)
    ]);
    if (!src || !src.id) return { content: [{ type: 'text', text: `Source not found.` }] };
    if (!destParent || !destParent.id) return { content: [{ type: 'text', text: `Destination folder not found.` }] };

    const newName = a.newName || src.name;
    const monitorUrl = await initiateCopy(accessToken, src.id, destParent, newName);
    const newItemId = await waitForCopy(monitorUrl);

    const item = await callGraphAPI(accessToken, 'GET', `me/drive/items/${encodeURIComponent(newItemId)}`);
    return {
      content: [{
        type: 'text',
        text:
          `Copied "${src.name}" → "${item.name}"\n\n` +
          `New ID: ${item.id}\n` +
          `Web URL: ${item.webUrl}\n` +
          `Size: ${item.size} bytes`
      }]
    };
  } catch (error) {
    if (error.message === 'Authentication required') {
      return { content: [{ type: 'text', text: "Authentication required. Use 'authenticate' first." }] };
    }
    return { content: [{ type: 'text', text: `Error copying item: ${error.message}` }] };
  }
}

module.exports = handleCopy;
