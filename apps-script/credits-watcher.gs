/**
 * Credits Watcher — Google Apps Script, bound to "Bryan DiMaio Audio Credits".
 *
 * Adds a "Watch" tab. Each row is a project you worked on that hasn't come out yet.
 * Once a day it looks each one up with Apple's public iTunes Search API (no key needed).
 * When it finds the release, it fills in the date, year and Apple Music link and marks
 * the row "found". Duet then asks you for your role(s) and Featured, and only after
 * you answer does a row go into Sheet1 (the tab the website reads).
 *
 * Song-level credits: when the match is a song on a multi-track release, the "Album"
 * column gets that release's name. Once a week, songs that came out as singles are
 * re-checked; if one later appears on an album, the row is marked "on album" with the
 * album name and album-track link, so Duet can update the Sheet1 row.
 *
 * This script never writes to Sheet1.
 *
 * Setup: Extensions > Apps Script, paste this file, run setup() once and approve.
 */

const WATCH_SHEET = 'Watch';
// New columns go at the END so existing column positions (and the Status..Link block) don't move.
const HEADERS = ['Artist', 'Title', 'Source', 'Added', 'Status',
                 'Found title', 'Release date', 'Year', 'Link', 'Checked', 'Asked', 'Artist ID',
                 'Album', 'Album link'];
// Artist ID (optional): Apple's artistId for the main artist. When set, only releases by that
// exact Apple artist can match. When empty, the artist name must match exactly (accents ignored),
// and the ID of the release that matches is saved so later lookups are pinned to it.
// Album: release name when the match is a song on a multi-track album/EP; blank for singles.
// Album link: set by checkAlbums() when a single later turns up on an album.
// Status values: watching | preorder | found | added | on album | skip
const COUNTRY = 'us';
const GIVE_UP_DAYS = 365;          // stop looking after a year
const ALBUM_WATCH_DAYS = 730;      // keep checking singles for a later album this long
const EMAIL_WHEN_FOUND = true;     // also email yourself when something turns up

function setup() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(WATCH_SHEET);
  if (!sh) {
    sh = ss.insertSheet(WATCH_SHEET, ss.getSheets().length); // after Sheet1, so the site's tab stays first
    sh.setFrozenRows(1);
  }
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold'); // also adds new columns
  ScriptApp.getProjectTriggers()
    .filter(t => ['checkReleases', 'checkAlbums'].includes(t.getHandlerFunction()))
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('checkReleases').timeBased().everyDays(1).atHour(9).create();
  ScriptApp.newTrigger('checkAlbums').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(10).create();
}

function checkReleases() {
  const sh = SpreadsheetApp.getActive().getSheetByName(WATCH_SHEET);
  const rows = sh.getDataRange().getValues();
  const col = Object.fromEntries(HEADERS.map((h, i) => [h, i]));
  const found = [];
  const now = new Date();

  for (let r = 1; r < rows.length; r++) {
    const row = rows[r];
    const status = String(row[col.Status] || 'watching').toLowerCase();
    if (!['watching', 'preorder', ''].includes(status)) continue;
    const artist = String(row[col.Artist] || '').trim();
    const title = String(row[col.Title] || '').trim();
    if (!artist || !title) continue;

    const added = row[col.Added] instanceof Date ? row[col.Added] : now;
    if ((now - added) / 864e5 > GIVE_UP_DAYS) {
      sh.getRange(r + 1, col.Status + 1).setValue('skip');
      continue;
    }

    const hit = lookup_(artist, title, String(row[col['Artist ID']] || '').trim());
    sh.getRange(r + 1, col.Checked + 1).setValue(now);
    Utilities.sleep(3500); // Apple allows roughly 20 lookups a minute — misses count too
    if (!hit) continue;

    const released = hit.date <= now;
    const out = [[released ? 'found' : 'preorder', hit.name, hit.date, hit.date.getFullYear(), hit.url]];
    sh.getRange(r + 1, col.Status + 1, 1, 5).setValues(out);
    sh.getRange(r + 1, col.Album + 1).setValue(hit.album);
    if (!row[col['Artist ID']]) sh.getRange(r + 1, col['Artist ID'] + 1).setValue(String(hit.artistId));
    if (released && status !== 'found') {
      found.push(`${artist} – ${hit.name}${hit.album ? ` (on ${hit.album})` : ''} (${hit.url})`);
    }
  }

  if (EMAIL_WHEN_FOUND && found.length) {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
      `Credits watcher: ${found.length} new release${found.length > 1 ? 's' : ''}`,
      found.join('\n') + '\n\nDuet will ask for your role(s) and Featured before anything goes in Sheet1.');
  }
}

/**
 * Weekly: for songs that came out as singles (Album blank, Link has ?i= or is a 1-track release),
 * look for a later multi-track release containing the same song by the same Apple artist.
 * Marks the row "on album" and fills Album + Album link; Duet then updates Sheet1.
 */
function checkAlbums() {
  const sh = SpreadsheetApp.getActive().getSheetByName(WATCH_SHEET);
  const rows = sh.getDataRange().getValues();
  const col = Object.fromEntries(HEADERS.map((h, i) => [h, i]));
  const hits = [];
  const now = new Date();
  const started = Date.now();

  for (let r = 1; r < rows.length; r++) {
    if (Date.now() - started > 5 * 60e3) break; // stay under Apps Script's 6-minute limit
    const row = rows[r];
    const status = String(row[col.Status] || '').toLowerCase();
    if (!['found', 'added'].includes(status)) continue;
    if (String(row[col.Album] || '').trim()) continue;
    const artistId = String(row[col['Artist ID']] || '').trim();
    const date = row[col['Release date']];
    if (!artistId || !(date instanceof Date)) continue;
    if ((now - date) / 864e5 > ALBUM_WATCH_DAYS) continue;

    const title = String(row[col['Found title']] || row[col.Title] || '').trim();
    const album = laterAlbum_(String(row[col.Artist]), title, artistId, date);
    Utilities.sleep(3500);
    if (!album) continue;

    sh.getRange(r + 1, col.Status + 1).setValue('on album');
    sh.getRange(r + 1, col.Album + 1, 1, 2).setValues([[album.name, album.url]]);
    hits.push(`${row[col.Artist]} – ${title} is now on ${album.name} (${album.url})`);
  }

  if (EMAIL_WHEN_FOUND && hits.length) {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
      `Credits watcher: ${hits.length} single${hits.length > 1 ? 's' : ''} now on an album`,
      hits.join('\n') + '\n\nDuet will move these under their album in Sheet1.');
  }
}

/** Looks a project up as a song, then as an album/EP. Returns {name, date, url, artistId, album} or null. */
function lookup_(artist, title, artistId) {
  const wantTitle = norm_(title);
  const wantArtists = splitArtists_(artist);
  for (const entity of ['song', 'album']) {
    const hits = search_(`${artist} ${title}`, entity).filter(x => {
      const name = norm_(entity === 'song' ? x.trackName : x.collectionName);
      const titleOk = name === wantTitle || name.startsWith(wantTitle + ' ');
      // Whole names only: "Keo C" is not "Kéo". With an ID, the Apple artist must be the same one.
      const artistOk = artistId
        ? String(x.artistId) === artistId
        : splitArtists_(x.artistName).some(b => wantArtists.includes(b));
      return titleOk && artistOk;
    });
    if (!hits.length) continue;
    hits.sort((a, b) => new Date(a.releaseDate) - new Date(b.releaseDate)); // first release, not a later compilation
    const h = hits[0];
    return {
      name: entity === 'song' ? h.trackName : h.collectionName,
      date: new Date(h.releaseDate),
      url: cleanUrl_(entity === 'song' ? h.trackViewUrl : h.collectionViewUrl),
      artistId: h.artistId,
      // A song on a multi-track release belongs to that album. An album/EP match is a whole
      // release: Album stays blank and Duet asks which songs you worked on.
      album: entity === 'song' && h.trackCount > 1 ? albumName_(h.collectionName) : '',
    };
  }
  return null;
}

/** Earliest multi-track release after `after` that contains the song, by the same Apple artist. */
function laterAlbum_(artist, title, artistId, after) {
  const want = norm_(title);
  const hits = search_(`${artist} ${title}`, 'song').filter(x =>
    String(x.artistId) === artistId &&
    norm_(x.trackName) === want &&
    x.trackCount > 1 &&
    new Date(x.releaseDate) > after &&
    !/ - single$/i.test(x.collectionName));
  if (!hits.length) return null;
  hits.sort((a, b) => new Date(a.releaseDate) - new Date(b.releaseDate));
  return { name: albumName_(hits[0].collectionName), url: cleanUrl_(hits[0].trackViewUrl) };
}

function search_(term, entity) {
  const url = `https://itunes.apple.com/search?term=${encodeURIComponent(term)}&country=${COUNTRY}` +
              `&media=music&entity=${entity}&limit=50`;
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return [];
  return JSON.parse(res.getContentText()).results || [];
}

function albumName_(s) {
  return String(s || '').replace(/\s+-\s+(single|ep)$/i, '').trim();
}

function norm_(s) {
  return String(s || '')
    .normalize('NFD').replace(/[̀-ͯ]/g, '')   // Kéo -> keo
    .toLowerCase()
    .replace(/\((feat|with|ft)\.?[^)]*\)|\[(feat|with|ft)\.?[^\]]*\]/g, '')
    .replace(/\s+-\s+(single|ep)$/, '')
    .replace(/[^a-z0-9 ]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function splitArtists_(s) {
  return String(s).split(/\s*(?:,|&| x | and |feat\.?|ft\.?)\s*/i).map(norm_).filter(Boolean);
}

function cleanUrl_(u) {
  // Drop Apple's tracking parameter, keep ?i= for single tracks.
  return String(u || '').replace(/([?&])uo=\d+&?/, '$1').replace(/[?&]$/, '');
}

/** Quick manual test from the editor: View > Logs. */
function testLookup() {
  Logger.log(JSON.stringify(lookup_('Bellah', 'Back To You')));
  Logger.log(JSON.stringify(lookup_('Kéo', 'Unconditional', '1491994605'))); // should be null until Kéo's song is out
  Logger.log(JSON.stringify(lookup_('Kéo', 'SHININ')));                       // album should be "Songs to Wake Up To"
}
