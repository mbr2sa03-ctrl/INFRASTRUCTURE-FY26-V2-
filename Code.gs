/**
 * INFRASTRUCTURE MAP — fully standalone backend
 * ---------------------------------------------------------------
 * This is completely independent from the RC Mapping system: its own
 * Google Sheet, its own Apps Script project, its own login/user list.
 * Nothing here reads from or writes to the RC roster/RC mapping backend.
 *
 * SETUP:
 * 1. Create a NEW Google Sheet (any name, e.g. "Infrastructure Data").
 * 2. In that Sheet: Extensions > Apps Script.
 * 3. Delete any starter code, paste this whole file in, then Save.
 * 4. Set GOOGLE_CLIENT_ID below to the SAME Google Client ID used in
 *    index.html (needed to verify "Sign in with Google" tokens).
 * 5. Click Deploy > New deployment > select type "Web app".
 *      - Execute as:  Me
 *      - Who has access:  Anyone
 * 6. Click Deploy, authorize when asked, then copy the URL ending in /exec.
 * 7. Paste that URL into BOTH APPS_SCRIPT_URL and INFRA_APPS_SCRIPT_URL
 *    near the top of index.html (they're now the same URL, since this one
 *    script handles login AND infrastructure pins).
 *
 * FIRST-TIME ADMIN BOOTSTRAP:
 * The very first person to sign in with Google is automatically added to
 * the "Users" tab as role = admin. After that, an admin manages everyone
 * else's access by editing rows directly in the "Users" tab:
 *   name | email | pin | role
 * - email = the Google account email (for Google Sign-In), or a login
 *   code such as an email/username (for Name/Email + PIN sign-in).
 * - pin = optional 4-digit PIN, only needed for Name/Email + PIN sign-in.
 * - role = "admin" or "cvc" (or anything else you like - the app itself
 *   doesn't currently restrict features by role, it's just shown on-screen).
 *
 * This script auto-creates two tabs the first time it runs:
 *   "Infrastructure": id | district | commune | village | type | typeLabel
 *                     | name | notes | lat | lng | pinnedBy | timestamp
 *   "Users":          name | email | pin | role
 * ---------------------------------------------------------------
 */

// Must match the GOOGLE_CLIENT_ID constant in index.html, so this script can
// verify Google Sign-In tokens actually belong to your app.
const GOOGLE_CLIENT_ID = '139380412075-23i2nbbp93ptgo01s7skq8bmc9d702to.apps.googleusercontent.com';

const SHEET_NAME = 'Infrastructure';
const HEADERS = ['id', 'district', 'commune', 'village', 'type', 'typeLabel', 'name', 'notes', 'lat', 'lng', 'pinnedBy', 'timestamp'];

const USERS_SHEET_NAME = 'Users';
const USERS_HEADERS = ['name', 'email', 'pin', 'role'];

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getUsersSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(USERS_SHEET_NAME);
    sheet.appendRow(USERS_HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doPost(e) {
  let body = {};
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonOut_({ ok: false, error: 'Invalid request body.' });
  }

  try {
    switch (body.action) {
      case 'login':
        return jsonOut_(login_(body));
      case 'getLoginOptions':
        return jsonOut_(getLoginOptions_());
      case 'getInfrastructures':
        return jsonOut_(getInfrastructures_());
      case 'addInfrastructure':
        return jsonOut_(addInfrastructure_(body));
      case 'deleteInfrastructure':
        return jsonOut_(deleteInfrastructure_(body));
      default:
        return jsonOut_({ ok: false, error: 'Unknown action' });
    }
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

// Allow a simple GET check (visiting the /exec URL in a browser) so it's
// easy to confirm the deployment is live.
function doGet(e) {
  return jsonOut_({ ok: true, message: 'Infrastructure Map backend is running.' });
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* =========================================================================
   LOGIN: Google Sign-In (idToken) OR Name/Email + 4-digit PIN.
   Fully self-contained - reads/writes only the "Users" tab in this Sheet.
   ========================================================================= */

function login_(body) {
  if (body.idToken) return loginWithGoogle_(body.idToken);
  if (body.loginCode && body.pin) return loginWithPin_(body.loginCode, body.pin);
  return { ok: false, error: 'Missing login credentials.' };
}

function loginWithGoogle_(idToken) {
  let payload;
  try {
    const resp = UrlFetchApp.fetch(
      'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken),
      { muteHttpExceptions: true }
    );
    payload = JSON.parse(resp.getContentText());
  } catch (err) {
    return { ok: false, error: 'Could not verify Google sign-in. Try again.' };
  }

  if (!payload || payload.error || payload.aud !== GOOGLE_CLIENT_ID) {
    return { ok: false, error: 'Google sign-in could not be verified for this app.' };
  }

  const email = String(payload.email || '').trim().toLowerCase();
  if (!email) return { ok: false, error: 'No email found on this Google account.' };

  const sheet = getUsersSheet_();
  const values = sheet.getDataRange().getValues();
  const rows = values.slice(1);

  for (const r of rows) {
    if (String(r[1] || '').trim().toLowerCase() === email) {
      return { ok: true, user: { name: r[0] || email, email: email, role: r[3] || 'cvc' } };
    }
  }

  // Bootstrap: if the Users tab is completely empty, the first person to sign
  // in with Google becomes admin automatically, so someone can always get in.
  if (rows.length === 0) {
    const name = payload.name || email;
    sheet.appendRow([name, email, '', 'admin']);
    return { ok: true, user: { name: name, email: email, role: 'admin' } };
  }

  return { ok: false, error: 'This Google account (' + email + ') is not authorized. Ask an admin to add you in the Users tab.' };
}

function loginWithPin_(loginCode, pin) {
  const code = String(loginCode).trim().toLowerCase();
  const sheet = getUsersSheet_();
  const values = sheet.getDataRange().getValues();
  const rows = values.slice(1);

  for (const r of rows) {
    const rowEmail = String(r[1] || '').trim().toLowerCase();
    const rowPin = String(r[2] || '').trim();
    if (rowEmail === code) {
      if (!rowPin) return { ok: false, error: 'This account has no PIN set. Ask an admin to set one, or use Google Sign-In instead.' };
      if (rowPin !== String(pin).trim()) return { ok: false, error: 'Incorrect PIN.' };
      return { ok: true, user: { name: r[0] || rowEmail, email: rowEmail, role: r[3] || 'cvc' } };
    }
  }
  return { ok: false, error: 'No user found with that name/email.' };
}

// Powers the Name/Email suggestion list on the login screen. Only lists
// people who have a PIN set (Google-only admins don't need to show up here).
function getLoginOptions_() {
  const sheet = getUsersSheet_();
  const values = sheet.getDataRange().getValues();
  const rows = values.slice(1);
  const options = rows
    .filter(r => r[1] && r[2]) // has email and a pin
    .map(r => ({ name: r[0] || r[1], loginCode: r[1] }));
  return { ok: true, options: options };
}

/* =========================================================================
   INFRASTRUCTURE PINS
   ========================================================================= */

function getInfrastructures_() {
  const sheet = getSheet_();
  const values = sheet.getDataRange().getValues();
  const rows = values.slice(1); // skip header row
  const list = rows
    .filter(r => r[0]) // must have an id
    .map(r => ({
      id: r[0], district: r[1], commune: r[2], village: r[3],
      type: r[4], typeLabel: r[5], name: r[6], notes: r[7],
      lat: r[8], lng: r[9], pinnedBy: r[10], timestamp: r[11]
    }));
  return { ok: true, infrastructures: list };
}

function addInfrastructure_(body) {
  const required = ['district', 'commune', 'village', 'type', 'name', 'lat', 'lng'];
  for (const key of required) {
    if (body[key] === undefined || body[key] === null || body[key] === '') {
      return { ok: false, error: 'Missing field: ' + key };
    }
  }
  const sheet = getSheet_();
  const id = Utilities.getUuid();
  sheet.appendRow([
    id, body.district, body.commune, body.village,
    body.type, body.typeLabel || body.type, body.name, body.notes || '',
    body.lat, body.lng, body.pinnedBy || '', new Date()
  ]);
  return { ok: true, id: id };
}

function deleteInfrastructure_(body) {
  if (!body.id) return { ok: false, error: 'Missing id' };
  const sheet = getSheet_();
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(body.id)) {
      sheet.deleteRow(i + 1);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Pin not found (it may already be deleted).' };
}
