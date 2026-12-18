// Google Apps Script (free shared backend for ATT Office Attendance)
// 1. Create a Google Sheet, go to Extensions -> Apps Script, paste this code, Deploy -> Web app (Execute as: Me, Who has access: Anyone).
// 2. Paste the Web App URL into Profile -> Shared Portal Sync on both Admin and Staff devices.

const PROP = PropertiesService.getScriptProperties();

function doGet(e) {
  const room = (e && e.parameter && e.parameter.room) || 'att-yangon-2026';
  const raw = PROP.getProperty('ROOM_' + room);
  const state = raw ? JSON.parse(raw) : null;
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, room, state }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  const room = body.room || 'att-yangon-2026';
  const existingRaw = PROP.getProperty('ROOM_' + room);
  const existing = existingRaw ? JSON.parse(existingRaw) : { users: [], logs: [], leaves: [], settings: {} };
  const incoming = body.state || {};

  const usersByKey = {};
  (existing.users || []).forEach(u => { if (u && u.username) usersByKey[String(u.username).toLowerCase()] = u; });
  (incoming.users || []).forEach(u => { if (u && u.username) usersByKey[String(u.username).toLowerCase()] = Object.assign({}, usersByKey[String(u.username).toLowerCase()] || {}, u); });

  const merged = {
    settings: Object.assign({}, existing.settings || {}, incoming.settings || {}),
    users: Object.values(usersByKey),
    logs: incoming.logs || existing.logs || [],
    leaves: incoming.leaves || existing.leaves || []
  };

  PROP.setProperty('ROOM_' + room, JSON.stringify(merged));
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, room, usersCount: merged.users.length }))
    .setMimeType(ContentService.MimeType.JSON);
}
