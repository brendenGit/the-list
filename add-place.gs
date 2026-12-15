// Saves "Type it in" entries from The List site straight into the sheet.
// Setup: open the sheet > Extensions > Apps Script, paste this in, set your passcode,
// then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
/** @OnlyCurrentDoc  Limits the script's sheet access to this one spreadsheet. */
const PASSCODE = "change-me"; // Set your own here. Never put it in the website.

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return reply({ error: "Bad request" }); }
  if (PASSCODE === "change-me") return reply({ error: "Set your own passcode in the script first" });
  if (d.passcode !== PASSCODE) return reply({ error: "Wrong passcode" });
  if (!String(d.place || "").trim()) return reply({ error: "No place given" });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return reply({ message: save(d) }); }
  catch (err) { return reply({ error: String(err.message || err) }); }
  finally { lock.releaseLock(); }
}

function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function save(d) {
  const sheet = SpreadsheetApp.getActive().getSheetByName("Places");
  const head = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const col = name => {
    const i = head.indexOf(name);
    if (i < 0) throw new Error("Missing column " + name);
    return i + 1;
  };
  const found = find(String(d.place).trim());
  const plain = s => String(s).toLowerCase().replace(/’/g, "'").trim();
  const names = sheet.getRange(1, col("Place"), sheet.getLastRow(), 1).getValues().map(r => plain(r[0]));
  let row = names.indexOf(plain(found.name)) + 1;
  const isNew = row < 2;
  if (isNew) row = sheet.getLastRow() + 1;
  const set = (name, value) => {
    if (value === "" || value == null) return;
    // Text starting like a formula is stored as plain text.
    if (typeof value === "string" && /^[=+\-@]/.test(value)) value = "'" + value;
    sheet.getRange(row, col(name)).setValue(value);
  };
  if (isNew) {
    set("Place", found.name);
    set("Address", found.address);
    set("Latitude", found.lat);
    set("Longitude", found.lng);
    set("Map link", found.link);
  }
  if (d.rating) { set("Visited", "Went"); set("Our rating", d.rating); }
  set("Tags", d.tags);
  set("Note", d.note);
  return (isNew ? "Added " : "Updated ") + found.name + "." +
    (isNew && !found.lat ? " It couldn't be placed on the map, so add its address in the sheet." : "");
}

// Turns a typed name or a Google Maps link into name, address and map position.
function find(text) {
  let result = { name: "", address: "", lat: "", lng: "", link: "" };
  const m = text.match(/https:\/\/\S+/);
  if (m) {
    const url = expand(m[0]);
    result = Object.assign(result, readLink(url), { link: m[0] });
    // The phone's share text puts the name before the link.
    if (!result.name) result.name = text.slice(0, m.index).trim().split("\n")[0];
    if (!result.name) throw new Error("Couldn't read a name from that link. Type the name instead.");
  } else {
    Object.assign(result, splitAddress(text));
  }
  if (!result.lat || !result.address) {
    const geocoder = Maps.newGeocoder();
    const query = [result.name, result.address || "San Francisco, CA"].join(", ");
    const answer = result.lat ? geocoder.reverseGeocode(result.lat, result.lng) : geocoder.geocode(query);
    const hit = answer.results && answer.results[0];
    // A bare "San Francisco" match means the place itself wasn't found.
    if (hit && hit.types.indexOf("locality") < 0) {
      result.address = result.address || hit.formatted_address;
      if (!result.lat) { result.lat = hit.geometry.location.lat; result.lng = hit.geometry.location.lng; }
    }
  }
  return result;
}

// Short share links redirect to the full one. Only Google Maps addresses are followed.
function expand(url) {
  const google = /^https:\/\/(maps\.app\.goo\.gl|goo\.gl|(www\.|maps\.)?google\.com)\//;
  if (!google.test(url)) throw new Error("Use a Google Maps link");
  for (let i = 0; i < 5; i++) {
    const headers = UrlFetchApp.fetch(url, { followRedirects: false, muteHttpExceptions: true }).getHeaders();
    const next = headers.Location || headers.location;
    if (!next || !google.test(next)) break;
    url = next;
  }
  return url;
}

// "Bon, Nene, 2850 21st St" is the name "Bon, Nene" plus a street address.
function splitAddress(text) {
  const at = text.search(/,\s*\d/);
  return at < 0 ? { name: text, address: "" }
    : { name: text.slice(0, at).trim(), address: text.slice(at + 1).trim() };
}

function readLink(url) {
  const decode = s => { try { return decodeURIComponent(s.replace(/\+/g, " ")); } catch (e) { return s; } };
  const path = url.match(/\/maps\/place\/([^\/@?]+)/);
  const q = url.match(/[?&](?:q|query)=([^&]+)/);
  const text = path ? decode(path[1]) : q ? decode(q[1]) : "";
  const out = /^-?\d/.test(text) && /^[-\d., ]+$/.test(text) ? {} : text ? splitAddress(text) : {};
  const pin = url.match(/!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)/) || url.match(/@(-?\d+\.\d+),(-?\d+\.\d+)/);
  if (pin) { out.lat = Number(pin[1]); out.lng = Number(pin[2]); }
  return out;
}
