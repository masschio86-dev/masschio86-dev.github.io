/**
 * Channel Stats Hub – TikTok + Facebook Reels + YouTube Shorts
 *
 * Thuộc tính tập lệnh (Cài đặt dự án → Thuộc tính tập lệnh):
 *   TIKTOK_CLIENT_KEY, TIKTOK_CLIENT_SECRET   – app trên TikTok Developers
 *   FB_APP_ID, FB_APP_SECRET                  – app trên Meta for Developers
 *   FB_CONFIG_ID (không bắt buộc)             – chỉ khi app Meta dùng "Facebook Login for Business"
 *   YOUTUBE_API_KEY                           – API key trên Google Cloud
 *   TT_REDIRECT_URI (không bắt buộc)          – link tiktok-callback.html trên GitHub Pages (dùng cho bản Production)
 *
 * Chạy setup() một lần sau mỗi lần dán code mới, rồi Triển khai → phiên bản mới.
 */

const CFG = {
  TT_SCOPES: 'user.info.basic,user.info.stats,video.list',
  TT_PAGES: 3,                 // 3 trang × 20 = 60 video mới nhất mỗi kênh TikTok
  FB_V: 'v26.0',
  FB_SCOPES: 'pages_show_list,pages_read_engagement,read_insights,pages_manage_engagement,business_management',
  FB_REELS: 30,                // 30 reels mới nhất mỗi Page
  YT_VIDEOS: 50,               // 50 video mới nhất mỗi kênh YouTube
  SHORT_MAX_SEC: 180,          // video ≤ 3 phút tính là Short
  EVERY_MINUTES: 30,          // 1, 5, 10, 15 hoặc 30
  TZ: 'Asia/Ho_Chi_Minh'
};
const PLATFORMS = ['TikTok', 'Facebook', 'YouTube'];
const SH = { ch: 'Kenh', vid: 'Video', hist: 'Lich_su_ngay', ytIn: 'YouTube_Nhap' };
const HEAD = {
  ch:   ['key', 'Nền tảng', 'channel_id', 'Tên kênh', 'Follower', 'Cập nhật', 'Trạng thái'],
  vid:  ['key', 'Nền tảng', 'video_id', 'channel_id', 'Kênh', 'Loại', 'Tiêu đề', 'Ngày đăng', 'Link',
         'View', 'Like', 'Comment', 'Share', 'View lần trước', 'Cập nhật'],
  hist: ['key', 'Ngày', 'Nền tảng', 'channel_id', 'Kênh', 'Follower', 'Tổng view', 'Tổng like', 'Tổng share']
};
const TEXT_COLS = { ch: [3, 6], vid: [3, 4, 8, 15], hist: [2, 4] };
const SYNC_FUNCS = ['syncTikTok', 'syncFacebook', 'syncYouTube'];

/* ───────── Cài đặt ───────── */

function setup() {
  const ss = SpreadsheetApp.getActive();
  ['TikTok_Kenh', 'TikTok_Video', 'Lich_su'].forEach(n => { const s = ss.getSheetByName(n); if (s) ss.deleteSheet(s); });
  ensureSheet_(ss, SH.ch, HEAD.ch);
  ensureSheet_(ss, SH.vid, HEAD.vid);
  ensureSheet_(ss, SH.hist, HEAD.hist);
  let yt = ss.getSheetByName(SH.ytIn);
  if (!yt) {
    yt = ss.insertSheet(SH.ytIn);
    yt.getRange('A1').setValue('Kênh YouTube (link kênh, @handle hoặc ID) – mỗi dòng một kênh').setFontWeight('bold');
    yt.setColumnWidth(1, 420);
    yt.setFrozenRows(1);
  }
  ScriptApp.getProjectTriggers()
    .filter(t => SYNC_FUNCS.concat(['syncAll']).indexOf(t.getHandlerFunction()) >= 0)
    .forEach(t => ScriptApp.deleteTrigger(t));
  SYNC_FUNCS.forEach(f => ScriptApp.newTrigger(f).timeBased().everyMinutes(CFG.EVERY_MINUTES).create());
  Logger.log('Đã tạo sheet và lịch tự cập nhật mỗi ' + CFG.EVERY_MINUTES + ' phút cho cả 3 nền tảng.');
}

function ensureSheet_(ss, name, header) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return sh;
}

function P_() { return PropertiesService.getScriptProperties(); }
function prop_(k, required) {
  const v = P_().getProperty(k);
  if (!v && required) throw new Error('Chưa nhập ' + k + ' trong Cài đặt dự án → Thuộc tính tập lệnh.');
  return v;
}
function redirectUri_() { return ScriptApp.getService().getUrl(); }
/** Redirect URI riêng cho TikTok: link chuyển tiếp trên GitHub Pages nếu đã đặt TT_REDIRECT_URI, không thì link /exec. */
function ttRedirect_() { return prop_('TT_REDIRECT_URI', false) || redirectUri_(); }
function newState_(kind) {
  const s = Utilities.getUuid();
  CacheService.getScriptCache().put('st_' + s, kind, 1800);
  return s;
}

/* ───────── Web app ───────── */

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.code || p.error || p.error_reason) return handleCallback_(p);
  if (p.ch) return render_(buildChannel_(p.ch));
  return render_(buildData_());
}

function handleCallback_(p) {
  if (p.error || p.error_reason) {
    return render_({ message: 'Bị từ chối hoặc lỗi: ' + (p.error_description || p.error || p.error_reason), ok: false, home: redirectUri_() });
  }
  const cache = CacheService.getScriptCache();
  const kind = p.state && cache.get('st_' + p.state);
  if (!kind) return render_({ message: 'Phiên kết nối đã hết hạn. Quay lại dashboard và bấm Kết nối lần nữa.', ok: false, home: redirectUri_() });
  cache.remove('st_' + p.state);
  try {
    const text = kind === 'fb' ? fbCallback_(p.code) : ttCallback_(p.code);
    return render_({ message: text, ok: true, home: redirectUri_() });
  } catch (err) {
    return render_({ message: String(err.message || err), ok: false, home: redirectUri_() });
  }
}

function render_(d) {
  const t = HtmlService.createTemplateFromFile('Dashboard');
  t.d = d;
  return t.evaluate().setTitle('Channel Stats Hub').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ───────── Hàm dùng chung ───────── */

function num_(x) { return typeof x === 'number' ? x : (Number(x) || 0); }
function qs_(o) { return Object.keys(o).map(k => k + '=' + encodeURIComponent(o[k])).join('&'); }
function json_(url, opt) {
  const r = UrlFetchApp.fetch(url, Object.assign({ muteHttpExceptions: true }, opt || {}));
  return JSON.parse(r.getContentText());
}
function dstr_(v, len) {
  const s = v instanceof Date ? Utilities.formatDate(v, CFG.TZ, 'yyyy-MM-dd HH:mm') : String(v || '');
  return len ? s.slice(0, len) : s;
}

/** Chạy tất cả (dùng khi cần thử trong trình soạn thảo). */
function syncAll() {
  [syncTikTok, syncFacebook, syncYouTube].forEach(f => { try { f(); } catch (e) { Logger.log(f.name + ': ' + e); } });
}

/** Gỡ một kênh: removeChannel('TikTok' | 'Facebook', 'channel_id'). YouTube: xoá dòng trong tab YouTube_Nhap. */
function removeChannel(platform, id) {
  P_().deleteProperty((platform === 'TikTok' ? 'tt_tok_' : 'fb_page_') + id);
  const ss = SpreadsheetApp.getActive();
  [[SH.ch, HEAD.ch, TEXT_COLS.ch, 2], [SH.vid, HEAD.vid, TEXT_COLS.vid, 3]].forEach(([n, h, tc, col]) => {
    const sh = ss.getSheetByName(n);
    write_(sh, h, rows_(sh).filter(r => !(r[1] === platform && String(r[col]) === String(id))), tc);
  });
}

/* ───────── TikTok ───────── */

function ttAuthUrl_() {
  return 'https://www.tiktok.com/v2/auth/authorize/?' + qs_({
    client_key: prop_('TIKTOK_CLIENT_KEY', true), scope: CFG.TT_SCOPES, response_type: 'code',
    redirect_uri: ttRedirect_(), state: newState_('tt')
  });
}

function ttToken_(payload) {
  const j = json_('https://open.tiktokapis.com/v2/oauth/token/', {
    method: 'post', contentType: 'application/x-www-form-urlencoded', payload: payload
  });
  if (!j.access_token) throw new Error('TikTok không trả token: ' + JSON.stringify(j));
  const now = Date.now();
  P_().setProperty('tt_tok_' + j.open_id, JSON.stringify({
    a: j.access_token, r: j.refresh_token, e: now + j.expires_in * 1000, re: now + j.refresh_expires_in * 1000
  }));
  return j;
}

function ttCallback_(code) {
  const j = ttToken_({
    client_key: prop_('TIKTOK_CLIENT_KEY', true), client_secret: prop_('TIKTOK_CLIENT_SECRET', true),
    code: code, grant_type: 'authorization_code', redirect_uri: ttRedirect_()
  });
  let res;
  try { res = ttFetch_(j.open_id); } catch (e) { res = { id: j.open_id, error: String(e.message || e) }; }
  writeResults_('TikTok', [res], false);
  return 'Đã kết nối kênh TikTok "' + (res.name || j.open_id) + '". Đăng xuất TikTok, đăng nhập kênh tiếp theo rồi bấm Kết nối TikTok.';
}

function ttAccess_(openId) {
  const raw = P_().getProperty('tt_tok_' + openId);
  if (!raw) throw new Error('Chưa kết nối');
  const t = JSON.parse(raw);
  if (t.e - Date.now() > 30 * 60 * 1000) return t.a;
  if (t.re < Date.now()) throw new Error('Hết hạn, cần kết nối lại');
  return ttToken_({
    client_key: prop_('TIKTOK_CLIENT_KEY', true), client_secret: prop_('TIKTOK_CLIENT_SECRET', true),
    grant_type: 'refresh_token', refresh_token: t.r
  }).access_token;
}

function ttApi_(token, url, body) {
  const o = { method: body ? 'post' : 'get', headers: { Authorization: 'Bearer ' + token } };
  if (body) { o.contentType = 'application/json'; o.payload = JSON.stringify(body); }
  const j = json_(url, o);
  if (j.error && j.error.code && j.error.code !== 'ok') throw new Error(j.error.code + ': ' + j.error.message);
  return j.data || {};
}

function ttFetch_(openId) {
  const tok = ttAccess_(openId);
  const u = ttApi_(tok, 'https://open.tiktokapis.com/v2/user/info/?fields=open_id,display_name,follower_count').user || {};
  const fields = 'id,title,video_description,create_time,share_url,view_count,like_count,comment_count,share_count';
  let list = [], cursor = null;
  for (let i = 0; i < CFG.TT_PAGES; i++) {
    const body = { max_count: 20 };
    if (cursor) body.cursor = cursor;
    const d = ttApi_(tok, 'https://open.tiktokapis.com/v2/video/list/?fields=' + fields, body);
    list = list.concat(d.videos || []);
    if (!d.has_more) break;
    cursor = d.cursor;
  }
  return {
    id: openId, name: u.display_name || openId, followers: num_(u.follower_count),
    videos: list.map(v => ({
      id: v.id, title: v.title || v.video_description || '', type: 'Video',
      posted: v.create_time ? new Date(v.create_time * 1000) : null, url: v.share_url || '',
      views: num_(v.view_count), likes: num_(v.like_count), comments: num_(v.comment_count), shares: num_(v.share_count)
    }))
  };
}

function syncTikTok() {
  const ids = Object.keys(P_().getProperties()).filter(k => k.indexOf('tt_tok_') === 0).map(k => k.slice(7));
  if (!ids.length) return;
  const results = ids.map(id => { try { return ttFetch_(id); } catch (e) { return { id, error: String(e.message || e) }; } });
  writeResults_('TikTok', results, true);
}

/* ───────── Facebook ───────── */

function fbUrl_(path, params) { return 'https://graph.facebook.com/' + CFG.FB_V + '/' + path + '?' + qs_(params); }
function fbGet_(urlOrPath, params) {
  const j = json_(params ? fbUrl_(urlOrPath, params) : urlOrPath);
  if (j.error) throw new Error('Facebook: ' + j.error.message);
  return j;
}

function fbAuthUrl_() {
  const q = {
    client_id: prop_('FB_APP_ID', true), redirect_uri: redirectUri_(), state: newState_('fb'), response_type: 'code'
  };
  const cfgId = prop_('FB_CONFIG_ID', false);
  if (cfgId) q.config_id = cfgId; else q.scope = CFG.FB_SCOPES;
  return 'https://www.facebook.com/' + CFG.FB_V + '/dialog/oauth?' + qs_(q);
}

function fbCallback_(code) {
  const short = fbGet_('oauth/access_token', {
    client_id: prop_('FB_APP_ID', true), client_secret: prop_('FB_APP_SECRET', true),
    redirect_uri: redirectUri_(), code: code
  }).access_token;
  const n = fbSavePages_(short);
  try { syncFacebook(); } catch (e) { Logger.log(e); }
  return 'Đã kết nối ' + n + ' Page Facebook. Page token không hết hạn, không cần kết nối lại.';
}

/** Đổi user token sang loại dài hạn rồi lưu token của mọi Page mà tài khoản đó quản lý. */
function fbSavePages_(userToken) {
  const long = fbGet_('oauth/access_token', {
    grant_type: 'fb_exchange_token', client_id: prop_('FB_APP_ID', true),
    client_secret: prop_('FB_APP_SECRET', true), fb_exchange_token: userToken
  }).access_token;
  let res = fbGet_('me/accounts', { fields: 'id,name,access_token', limit: 100, access_token: long });
  let n = 0;
  while (true) {
    (res.data || []).forEach(pg => {
      P_().setProperty('fb_page_' + pg.id, JSON.stringify({ t: pg.access_token, name: pg.name }));
      n++;
    });
    if (res.paging && res.paging.next) res = fbGet_(res.paging.next); else break;
  }
  if (!n) throw new Error('Tài khoản này không quản lý Page nào, hoặc chưa tick chọn Page khi cấp quyền.');
  return n;
}

/** Cách dự phòng: dán user token lấy từ Graph API Explorer vào thuộc tính FB_USER_TOKEN rồi chạy hàm này. */
function connectFacebookFromToken() {
  const n = fbSavePages_(prop_('FB_USER_TOKEN', true));
  P_().deleteProperty('FB_USER_TOKEN');
  syncFacebook();
  Logger.log('Đã kết nối ' + n + ' Page.');
}

function fbVal_(x, key) {
  if (x && typeof x === 'object') {
    return Object.keys(x).reduce((s, k) => s + (!key || k.toUpperCase().indexOf(key) >= 0 ? num_(x[k]) : 0), 0);
  }
  return key ? 0 : num_(x);
}

function fbFetch_(id, tok) {
  const info = fbGet_(id, { fields: 'name,followers_count,fan_count', access_token: tok });
  const reels = fbGet_(id + '/video_reels', {
    fields: 'id,description,created_time,permalink_url', limit: CFG.FB_REELS, access_token: tok
  }).data || [];
  // Gộp toàn bộ lệnh đọc insights của các reel thành 1 lượt gọi (Graph API batch, tối đa 50)
  const metric = 'blue_reels_play_count,post_video_likes_by_reaction_type,post_video_social_actions';
  let bodies = [];
  if (reels.length) {
    const batch = reels.map(v => ({ method: 'GET', relative_url: v.id + '/video_insights?metric=' + metric }));
    const res = json_('https://graph.facebook.com/' + CFG.FB_V + '/', {
      method: 'post', payload: { access_token: tok, include_headers: 'false', batch: JSON.stringify(batch) }
    });
    bodies = Array.isArray(res) ? res.map(x => { try { return JSON.parse(x && x.body || '{}'); } catch (e) { return {}; } }) : [];
  }
  return {
    id, name: info.name, followers: num_(info.followers_count || info.fan_count),
    videos: reels.map((v, i) => {
      const m = {};
      try {
        ((bodies[i] || {}).data || []).forEach(d => {
          m[d.name] = d.values && d.values[0] ? d.values[0].value : 0;
        });
      } catch (e) { }
      const link = v.permalink_url || '';
      return {
        id: v.id, title: v.description || '', type: 'Reel',
        posted: v.created_time ? new Date(v.created_time) : null,
        url: link && link.indexOf('http') !== 0 ? 'https://www.facebook.com' + link : link,
        views: num_(m.blue_reels_play_count), likes: fbVal_(m.post_video_likes_by_reaction_type),
        comments: fbVal_(m.post_video_social_actions, 'COMMENT'), shares: fbVal_(m.post_video_social_actions, 'SHARE')
      };
    })
  };
}

function syncFacebook() {
  const props = P_().getProperties();
  const keys = Object.keys(props).filter(k => k.indexOf('fb_page_') === 0);
  if (!keys.length) return;
  const results = keys.map(k => {
    const id = k.slice(8), pg = JSON.parse(props[k]);
    try { return fbFetch_(id, pg.t); } catch (e) { return { id, name: pg.name, error: String(e.message || e) }; }
  });
  writeResults_('Facebook', results, true);
}

/* ───────── YouTube ───────── */

function ytApi_(path, params, key) {
  params.key = key;
  const j = json_('https://www.googleapis.com/youtube/v3/' + path + '?' + qs_(params));
  if (j.error) throw new Error('YouTube: ' + j.error.message);
  return j;
}

function isoSec_(d) {
  const m = String(d || '').match(/P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?/);
  return m ? (+m[1] || 0) * 86400 + (+m[2] || 0) * 3600 + (+m[3] || 0) * 60 + (+m[4] || 0) : 0;
}

function ytFetch_(input, key) {
  const q = { part: 'snippet,statistics,contentDetails' };
  let m;
  if ((m = input.match(/channel\/(UC[\w-]{20,})/))) q.id = m[1];
  else if (/^UC[\w-]{20,}$/.test(input)) q.id = input;
  else if ((m = input.match(/@([^/?#\s]+)/))) q.forHandle = '@' + decodeURIComponent(m[1]);
  else q.forHandle = '@' + input;
  const ch = (ytApi_('channels', q, key).items || [])[0];
  if (!ch) throw new Error('Không tìm thấy kênh "' + input + '"');
  let ids = [];
  try {
    ids = (ytApi_('playlistItems', {
      part: 'contentDetails', playlistId: ch.contentDetails.relatedPlaylists.uploads, maxResults: CFG.YT_VIDEOS
    }, key).items || []).map(i => i.contentDetails.videoId);
  } catch (e) {
    // Kênh chưa có video công khai thì YouTube báo "playlist cannot be found": coi như 0 video
    if (String(e.message).indexOf('playlist') < 0) throw e;
  }
  const vids = ids.length ? (ytApi_('videos', { part: 'snippet,statistics,contentDetails', id: ids.join(',') }, key).items || []) : [];
  return {
    id: ch.id, name: ch.snippet.title, followers: num_(ch.statistics.subscriberCount),
    videos: vids.map(v => {
      const short = isoSec_(v.contentDetails.duration) <= CFG.SHORT_MAX_SEC;
      return {
        id: v.id, title: v.snippet.title, type: short ? 'Short' : 'Video', posted: new Date(v.snippet.publishedAt),
        url: (short ? 'https://www.youtube.com/shorts/' : 'https://www.youtube.com/watch?v=') + v.id,
        views: num_(v.statistics.viewCount), likes: num_(v.statistics.likeCount),
        comments: num_(v.statistics.commentCount), shares: 0
      };
    })
  };
}

function syncYouTube() {
  const key = prop_('YOUTUBE_API_KEY', false);
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.ytIn);
  if (!key || !sh || sh.getLastRow() < 2) return;
  const inputs = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues()
    .map(r => String(r[0]).trim()).filter(Boolean);
  const seen = {};
  const results = inputs.map(inp => {
    try { return ytFetch_(inp, key); } catch (e) { return { id: inp, name: inp, error: String(e.message || e) }; }
  }).filter(r => (seen[r.id] ? false : (seen[r.id] = true)));
  writeResults_('YouTube', results, true);
}

/* ───────── Ghi vào Sheet ───────── */

function rows_(sh) { return sh.getDataRange().getValues().slice(1).filter(r => r[0] !== ''); }

function write_(sh, head, rows, textCols) {
  sh.clearContents();
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  if (!rows.length) return;
  (textCols || []).forEach(c => sh.getRange(2, c, rows.length, 1).setNumberFormat('@'));
  sh.getRange(2, 1, rows.length, head.length).setValues(rows.map(r => r.map(v => (v === null || v === undefined ? '' : v))));
}

/**
 * replaceAll = true: danh sách results là toàn bộ kênh của nền tảng (kênh không còn trong danh sách bị xoá khỏi Sheet).
 * replaceAll = false: chỉ thêm / cập nhật các kênh trong results.
 */
function writeResults_(platform, results, replaceAll) {
  const ss = SpreadsheetApp.getActive();
  const now = Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm');
  const today = now.slice(0, 10);
  const ok = results.filter(r => !r.error);
  const okIds = {}, allIds = {};
  ok.forEach(r => okIds[r.id] = 1);
  results.forEach(r => allIds[r.id] = 1);

  // Kênh
  const chSh = ss.getSheetByName(SH.ch);
  const oldCh = {};
  let ch = rows_(chSh);
  ch.forEach(r => oldCh[r[0]] = r);
  ch = ch.filter(r => !(r[1] === platform && (replaceAll || allIds[String(r[2])])));
  results.forEach(r => {
    const key = platform + '|' + r.id, o = oldCh[key];
    ch.push(r.error
      ? [key, platform, r.id, (o && o[3]) || r.name || r.id, o ? o[4] : '', o ? dstr_(o[5]) : '', 'Lỗi: ' + r.error]
      : [key, platform, r.id, r.name || r.id, r.followers || 0, now, 'OK']);
  });
  write_(chSh, HEAD.ch, ch, TEXT_COLS.ch);

  // Video
  const vSh = ss.getSheetByName(SH.vid);
  const oldV = {};
  let vids = rows_(vSh);
  vids.forEach(r => oldV[r[0]] = r);
  vids = vids.filter(r => {
    if (r[1] !== platform) return true;
    const c = String(r[3]);
    if (okIds[c]) return false;
    return !(replaceAll && !allIds[c]);
  }).map(r => { r[7] = dstr_(r[7]); r[14] = dstr_(r[14]); return r; });
  ok.forEach(r => r.videos.forEach(v => {
    const key = platform + '|' + v.id, o = oldV[key];
    vids.push([key, platform, String(v.id), r.id, r.name || r.id, v.type || '', String(v.title || '').slice(0, 150),
      v.posted ? Utilities.formatDate(v.posted, CFG.TZ, 'yyyy-MM-dd HH:mm') : '', v.url || '',
      v.views, v.likes, v.comments, v.shares, o ? num_(o[9]) : v.views, now]);
  }));
  write_(vSh, HEAD.vid, vids, TEXT_COLS.vid);

  // Lịch sử theo ngày
  const hSh = ss.getSheetByName(SH.hist);
  const hist = rows_(hSh).map(r => { r[1] = dstr_(r[1], 10); return r; });
  const idx = {};
  hist.forEach((r, i) => idx[r[0]] = i);
  ok.forEach(r => {
    const sum = k => r.videos.reduce((s, v) => s + (v[k] || 0), 0);
    const key = today + '|' + platform + '|' + r.id;
    const row = [key, today, platform, r.id, r.name || r.id, r.followers || 0, sum('views'), sum('likes'), sum('shares')];
    if (key in idx) hist[idx[key]] = row; else hist.push(row);
  });
  write_(hSh, HEAD.hist, hist, TEXT_COLS.hist);
}

/* ───────── Trang chi tiết một kênh ───────── */

function buildChannel_(key) {
  const ss = SpreadsheetApp.getActive();
  const home = redirectUri_();
  const ch = rows_(ss.getSheetByName(SH.ch)).filter(r => String(r[0]) === key)[0];
  if (!ch) return { message: 'Không tìm thấy kênh này (có thể đã bị gỡ).', ok: false, home };
  const platform = ch[1], id = String(ch[2]);
  const videos = rows_(ss.getSheetByName(SH.vid))
    .filter(r => r[1] === platform && String(r[3]) === id)
    .map(r => {
      const v = { title: String(r[6] || '(không tiêu đề)'), type: String(r[5]), posted: dstr_(r[7]), url: String(r[8] || ''),
        views: num_(r[9]), likes: num_(r[10]), comments: num_(r[11]), shares: num_(r[12]), gain: num_(r[9]) - num_(r[13]) };
      v.rate = v.views ? (v.likes + v.comments + v.shares) / v.views : 0;
      return v;
    })
    .sort((a, b) => (a.posted < b.posted ? 1 : -1));
  const sum = k => videos.reduce((s, v) => s + v[k], 0);
  const hist = rows_(ss.getSheetByName(SH.hist))
    .filter(r => r[2] === platform && String(r[3]) === id)
    .map(r => ({ day: dstr_(r[1], 10), followers: num_(r[5]), views: num_(r[6]), likes: num_(r[7]), shares: num_(r[8]) }))
    .sort((a, b) => (a.day < b.day ? -1 : 1));
  hist.forEach((h, i) => {
    const p = hist[i - 1];
    h.dFollowers = p ? h.followers - p.followers : null;
    h.dViews = p ? h.views - p.views : null;
  });
  const views = sum('views');
  return {
    channel: {
      platform, name: String(ch[3]), followers: num_(ch[4]), updated: dstr_(ch[5]), status: String(ch[6] || ''),
      count: videos.length, views, likes: sum('likes'), comments: sum('comments'), shares: sum('shares'), gain: sum('gain'),
      rate: views ? (sum('likes') + sum('comments') + sum('shares')) / views : 0
    },
    videos, hist: hist.slice(-30).reverse(), home
  };
}

function pct(x) { return (Math.round((Number(x) || 0) * 1000) / 10).toLocaleString('vi-VN') + '%'; }

/* ───────── Dữ liệu cho dashboard ───────── */

function buildData_() {
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(SH.ch)) return { message: 'Chưa chạy setup(). Mở Apps Script, chọn hàm setup và bấm Chạy.', ok: false, home: redirectUri_() };
  const chRows = rows_(ss.getSheetByName(SH.ch));
  const vRows = rows_(ss.getSheetByName(SH.vid));
  const per = {};
  vRows.forEach(r => {
    const k = r[1] + '|' + r[3];
    const p = per[k] || (per[k] = { views: 0, likes: 0, comments: 0, shares: 0, gain: 0 });
    p.views += num_(r[9]); p.likes += num_(r[10]); p.comments += num_(r[11]); p.shares += num_(r[12]);
    p.gain += num_(r[9]) - num_(r[13]);
  });
  const accounts = chRows.map(r => {
    const p = per[r[0]] || { views: 0, likes: 0, comments: 0, shares: 0, gain: 0 };
    return {
      key: String(r[0]), platform: r[1], name: String(r[3]), followers: num_(r[4]), views: p.views, likes: p.likes, shares: p.shares,
      gain: p.gain, updated: dstr_(r[5]), status: String(r[6] || '')
    };
  }).sort((a, b) => b.views - a.views);
  const videos = vRows.map(r => ({
    platform: r[1], channel: String(r[4]), type: String(r[5]), title: String(r[6] || '(không tiêu đề)'),
    posted: dstr_(r[7], 10), url: String(r[8] || ''),
    views: num_(r[9]), likes: num_(r[10]), comments: num_(r[11]), shares: num_(r[12]), gain: num_(r[9]) - num_(r[13])
  }));
  const agg = list => ({
    channels: list.length, followers: list.reduce((s, a) => s + a.followers, 0),
    views: list.reduce((s, a) => s + a.views, 0), likes: list.reduce((s, a) => s + a.likes, 0),
    shares: list.reduce((s, a) => s + a.shares, 0), gain: list.reduce((s, a) => s + a.gain, 0)
  });
  const byPlatform = PLATFORMS.map(p => Object.assign({ platform: p }, agg(accounts.filter(a => a.platform === p))));
  const connect = {}, setupHints = [];
  try { connect.tt = ttAuthUrl_(); } catch (e) { setupHints.push('TikTok: ' + e.message); }
  try { connect.fb = fbAuthUrl_(); } catch (e) { setupHints.push('Facebook: ' + e.message); }
  if (!prop_('YOUTUBE_API_KEY', false)) setupHints.push('YouTube: chưa nhập YOUTUBE_API_KEY.');
  return {
    totals: agg(accounts), byPlatform, accounts,
    topVideos: videos.slice().sort((a, b) => b.views - a.views).slice(0, 30),
    risingVideos: videos.filter(v => v.gain > 0).sort((a, b) => b.gain - a.gain).slice(0, 15),
    connect, setupHints, redirectUri: redirectUri_(), sheetUrl: ss.getUrl(), home: redirectUri_()
  };
}

function fmt(x) {
  x = Number(x) || 0;
  const a = Math.abs(x);
  if (a >= 1e9) return (x / 1e9).toFixed(1).replace('.0', '') + ' tỷ';
  if (a >= 1e6) return (x / 1e6).toFixed(1).replace('.0', '') + 'M';
  if (a >= 1e4) return (x / 1e3).toFixed(1).replace('.0', '') + 'K';
  return x.toLocaleString('vi-VN');
}
