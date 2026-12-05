// Accesso a Dropbox via HTTP, senza SDK. Autenticazione OAuth PKCE
// (nessun segreto nel codice): il refresh token resta solo sul telefono.

const API = 'https://api.dropboxapi.com';
const CONTENT = 'https://content.dropboxapi.com';

export class ConflictError extends Error {}

// L'header Dropbox-API-Arg accetta solo ASCII.
function apiArg(obj) {
  return JSON.stringify(obj).replace(/[\u007f-￿]/g, c => '\\u' + c.charCodeAt(0).toString(16).padStart(4, '0'));
}

function b64url(bytes) {
  return btoa(String.fromCharCode(...new Uint8Array(bytes))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

async function errorText(resp) {
  const text = await resp.text();
  let msg;
  try { msg = JSON.parse(text).error_summary || text; } catch { msg = text; }
  if (msg.includes('missing_scope')) {
    return 'mancano i permessi. Su Dropbox, nella scheda Permissions dell\'app, spunta files.content.read e files.content.write, premi Submit, poi in Impostazioni scollega questo telefono e ricollegalo.';
  }
  return msg;
}

export class Dropbox {
  constructor({ appKey, refreshToken }) {
    this.appKey = appKey;
    this.refreshToken = refreshToken;
    this._token = null;
    this._exp = 0;
  }

  async token() {
    if (this._token && Date.now() < this._exp) return this._token;
    const resp = await fetch(`${API}/oauth2/token`, {
      method: 'POST',
      body: new URLSearchParams({ grant_type: 'refresh_token', refresh_token: this.refreshToken, client_id: this.appKey }),
    });
    if (!resp.ok) throw new Error('Accesso a Dropbox non valido o revocato: ' + await errorText(resp));
    const j = await resp.json();
    this._token = j.access_token;
    this._exp = Date.now() + (j.expires_in - 60) * 1000;
    return this._token;
  }

  // Restituisce {data, rev} oppure null se il file non esiste.
  async download(path) {
    const resp = await fetch(`${CONTENT}/2/files/download`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${await this.token()}`, 'Dropbox-API-Arg': apiArg({ path }) },
    });
    if (resp.status === 409) {
      const err = await errorText(resp);
      if (err.includes('not_found')) return null;
      throw new Error('Dropbox: ' + err);
    }
    if (!resp.ok) throw new Error('Dropbox: ' + await errorText(resp));
    const meta = JSON.parse(resp.headers.get('Dropbox-API-Result'));
    return { data: await resp.arrayBuffer(), rev: meta.rev };
  }

  // Nomi dei file nella cartella, oppure null se la cartella non esiste.
  async listFolder(path) {
    const resp = await fetch(`${API}/2/files/list_folder`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${await this.token()}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({ path, limit: 200 }),
    });
    if (resp.status === 409) {
      const err = await errorText(resp);
      if (err.includes('not_found')) return null;
      throw new Error('Dropbox: ' + err);
    }
    if (!resp.ok) throw new Error('Dropbox: ' + await errorText(resp));
    const j = await resp.json();
    return j.entries.map(e => (e['.tag'] === 'folder' ? e.name + '/' : e.name));
  }

  // Con rev: sovrascrive solo se nessuno ha modificato il file nel frattempo.
  // Senza rev: crea il file, fallendo se esiste già.
  async upload(path, blob, rev) {
    const mode = rev ? { '.tag': 'update', update: rev } : { '.tag': 'add' };
    const resp = await fetch(`${CONTENT}/2/files/upload`, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${await this.token()}`,
        'Content-Type': 'application/octet-stream',
        'Dropbox-API-Arg': apiArg({ path, mode, autorename: false, mute: false, strict_conflict: true }),
      },
      body: blob,
    });
    if (resp.status === 409) {
      const err = await errorText(resp);
      if (err.includes('conflict')) throw new ConflictError(err);
      throw new Error('Dropbox: ' + err);
    }
    if (!resp.ok) throw new Error('Dropbox: ' + await errorText(resp));
    return resp.json();
  }
}

export async function startAuth(appKey, redirectUri) {
  const verifier = b64url(crypto.getRandomValues(new Uint8Array(48)));
  const challenge = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
  localStorage.setItem('pkce_verifier', verifier);
  const url = new URL('https://www.dropbox.com/oauth2/authorize');
  url.search = new URLSearchParams({
    client_id: appKey,
    response_type: 'code',
    code_challenge: challenge,
    code_challenge_method: 'S256',
    token_access_type: 'offline',
    // Chiede esplicitamente i permessi: se l'app Dropbox non li ha, l'errore compare subito.
    scope: 'files.metadata.read files.content.read files.content.write',
    redirect_uri: redirectUri,
  });
  location.href = url.toString();
}

export async function finishAuth(appKey, code, redirectUri) {
  const verifier = localStorage.getItem('pkce_verifier');
  if (!verifier) throw new Error('Sessione di collegamento scaduta: riprova');
  const resp = await fetch(`${API}/oauth2/token`, {
    method: 'POST',
    body: new URLSearchParams({ code, grant_type: 'authorization_code', code_verifier: verifier, client_id: appKey, redirect_uri: redirectUri }),
  });
  localStorage.removeItem('pkce_verifier');
  if (!resp.ok) throw new Error('Collegamento a Dropbox fallito: ' + await errorText(resp));
  return (await resp.json()).refresh_token;
}
