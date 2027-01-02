// 黄果短剧 映匣/TVBox JS 源 v1.2.0（2026-12-31）
// v1.2.0 修时好时坏：v1.1.0 每次都要先拉发布页再逐条试镜像线路，
// 慢且容易超时刷不出来。改成官方 CloudFront 高速线路（publish.js
// 的 highSpeedUrls）优先直连，正常情况只发一次请求；高速线路全挂
// 才去发布页解析镜像线路兜底。列表请求 60 秒缓存+并发去重，
// 打开页面 homeVod 与 category 的重复请求只发一次。
// v1.1.0 修复真机列表为空：主站 huangguoai.com 手机直连常被墙，
// 改走发布页镜像线路（同 HGhub 黄果插件）：从 huangguoai.pages.dev /
// huang-guo.pages.dev 的 publish.js 解析 urls × subdomains 拼镜像域名，
// 逐个试到能返回数据为止并记住能用的线路；主站保留兜底。
// 接口：/api/videos、/api/videos/category/{id}、/api/search、
// /api/videos/{id}、POST /api/videos/{id}/episodes/{ep}/playback
// 播放返回直连 m3u8（streams.main），parse:0 直连播放，不走解析跳转。
// 封面为 AES 密文，映匣无法解密，故不填 vod_pic，避免破图。
// host 提供 req(url,{method,headers,data}) -> {code,content,headers}

const MAIN = 'https://huangguoai.com';
// 官方高速线路种子（publish.js 的 highSpeedUrls，2026-12-31 实测最稳）；
// 域名轮换后种子失效也没关系，失败会自动去发布页解析新线路。
const SEED_BASES = [
  'https://d2f1636icqru0f.cloudfront.net',
  'https://d2prlw64zv3q3a.cloudfront.net',
];
const PUBLISH_PAGES = ['https://huangguoai.pages.dev/', 'https://huang-guo.pages.dev/'];
const HEADERS = {
  'Referer': 'https://huangguoai.com/',
  'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
  'Accept': 'application/json',
};
const SIZE = 24;
const MAX_ATTEMPTS = 8;

let basesCache = null;   // 已解析的线路列表（镜像在前，主站兜底）
let workingBase = null;  // 上次成功返回数据的线路

async function rawReq(url, opts) {
  try {
    let p = req(url, opts || { method: 'GET', headers: HEADERS });
    // 单条线路最多等 6 秒，挂住就切下一条，不拖死整页（宿主无定时器则跳过）
    if (typeof setTimeout === 'function') {
      p = Promise.race([
        Promise.resolve(p).catch(() => null),
        new Promise(resolve => setTimeout(() => resolve(null), 6000)),
      ]);
    }
    const res = await p;
    if (!res) return null;
    if (typeof res === 'string') return res;
    return res.content != null ? String(res.content) : (res.data != null ? String(res.data) : null);
  } catch (e) {
    return null;
  }
}

function parseArray(js, name) {
  const m = new RegExp('(?:var|let|const)\\s+' + name + '\\s*=\\s*\\[([\\s\\S]*?)\\]').exec(js);
  if (!m) return [];
  const out = [];
  const re = /'([^']*)'|"([^"]*)"/g;
  let s;
  while ((s = re.exec(m[1]))) {
    const v = String(s[1] != null ? s[1] : s[2]).trim().toLowerCase();
    if (v) out.push(v);
  }
  return out;
}

function validHost(h) {
  return /^[a-z0-9]([a-z0-9-]*[a-z0-9])?(\.[a-z0-9]([a-z0-9-]*[a-z0-9])?)+$/.test(h)
    && !/^\d+\.\d+\.\d+\.\d+$/.test(h)
    && !/\.(local|internal|lan|home)$/.test(h);
}

async function resolveBases() {
  if (basesCache) return basesCache;
  const hosts = [];
  const seen = new Set(['huangguoai.com']);
  for (const page of PUBLISH_PAGES) {
    const js = await rawReq(page + 'publish.js', { method: 'GET', headers: HEADERS });
    if (!js) continue;
    // 官方高速线路排最前
    for (const u of parseArray(js, 'highSpeedUrls')) {
      const host = u.replace(/^https:\/\//, '').replace(/\/+$/, '');
      if (!validHost(host) || seen.has(host)) continue;
      seen.add(host);
      hosts.push('https://' + host);
    }
    const domains = parseArray(js, 'urls').map(d => d.replace(/\/+$/, ''));
    const subs = parseArray(js, 'subdomains');
    // 域名与子域名交错，任一域名被墙时后面还有别的域名可试
    const max = Math.max(domains.length, subs.length);
    for (let i = 0; i < max; i++) {
      for (const domain of domains) {
        if (!validHost(domain)) continue;
        const candidates = subs.length
          ? [subs[i % subs.length] + '.' + domain]
          : [domain];
        for (const host of candidates) {
          if (!validHost(host) || seen.has(host)) continue;
          seen.add(host);
          hosts.push('https://' + host);
        }
      }
      if (hosts.length >= 24) break;
    }
    if (hosts.length) break;
  }
  basesCache = hosts.concat([MAIN]);
  return basesCache;
}

const apiCache = {};   // GET 结果 60 秒缓存（打开页面重复请求只发一次）
const apiInflight = {}; // 并发相同请求去重

async function apiOnce(suffix, opts, bases, budget) {
  let attempts = 0;
  for (const base of bases) {
    if (attempts >= budget) break;
    attempts++;
    const text = await rawReq(base + suffix, opts);
    if (!text) continue;
    let data = null;
    try { data = JSON.parse(text); } catch (e) { continue; }
    if (data && typeof data.status === 'number') {
      if (data.status !== 1) continue;
      workingBase = base;
      return { ok: true, data: data.data !== undefined ? data.data : null, attempts };
    }
    if (data && typeof data === 'object') {
      workingBase = base;
      return { ok: true, data, attempts };
    }
  }
  return { ok: false, data: null, attempts };
}

async function apiFetch(path, query, body) {
  const qs = [];
  for (const k of Object.keys(query || {})) {
    const v = query[k];
    if (v !== undefined && v !== null && v !== '') qs.push(k + '=' + encodeURIComponent(String(v)));
  }
  const suffix = path + (qs.length ? '?' + qs.join('&') : '');
  const headers = Object.assign({}, HEADERS);
  if (body !== undefined) headers['Content-Type'] = 'application/json';
  const opts = {
    method: body === undefined ? 'GET' : 'POST',
    headers,
    data: body === undefined ? undefined : JSON.stringify(body),
  };

  // 第一阶段：记住的能用线路 + 高速线路种子，不拉发布页，正常一次成功
  const tried = new Set();
  let first = [];
  if (workingBase) first.push(workingBase);
  for (const b of SEED_BASES) if (!first.includes(b)) first.push(b);
  let r = await apiOnce(suffix, opts, first, MAX_ATTEMPTS);
  first.forEach(b => tried.add(b));
  if (r.ok) return r.data;

  // 第二阶段：去发布页解析最新高速+镜像线路，跳过已试过的继续试
  const rest = (await resolveBases()).filter(b => !tried.has(b));
  r = await apiOnce(suffix, opts, rest, 4);
  if (r.ok) return r.data;

  // 全部线路失败：清掉缓存，下次重新拉镜像
  basesCache = null;
  workingBase = null;
  return null;
}

async function api(path, query, body) {
  if (body !== undefined) return apiFetch(path, query, body);
  const key = path + '?' + JSON.stringify(query || {});
  const hit = apiCache[key];
  if (hit && Date.now() - hit.at < 60000) return hit.data;
  if (apiInflight[key]) return apiInflight[key];
  const p = apiFetch(path, query, body).then(data => {
    delete apiInflight[key];
    if (data) apiCache[key] = { at: Date.now(), data };
    return data;
  });
  apiInflight[key] = p;
  return p;
}

function strip(s) {
  return String(s == null ? '' : s).replace(/<[^>]+>/g, '').replace(/\s+/g, ' ').trim();
}

function vod(row) {
  const remarks = [];
  const count = Number(row.episode_count || row.total_episodes || 0);
  if (row.is_finished === true || row.is_finished === 1) remarks.push('完结');
  else if (count > 0) remarks.push('连载');
  if (count > 0) remarks.push('共' + count + '集');
  if (Array.isArray(row.tags) && row.tags.length) remarks.push(row.tags.slice(0, 3).join('/'));
  return {
    vod_id: String(row.id),
    vod_name: strip(row.title) || ('作品 ' + row.id),
    vod_pic: '',
    vod_remarks: remarks.join(' · '),
    vod_year: row.created_at ? String(row.created_at).slice(0, 4) : '',
    vod_content: strip(row.description || row.desc || ''),
  };
}

function itemsOf(data) {
  const rows = (data && (data.items || data.list)) || (Array.isArray(data) ? data : []);
  return rows.filter(r => r && r.id).map(vod);
}

function listResult(data, page) {
  const items = itemsOf(data);
  const pagination = (data && data.pagination) || {};
  const pages = Number(pagination.pages || 0);
  return JSON.stringify({
    page,
    pagecount: pages > 0 ? pages : (items.length >= SIZE ? page + 1 : page),
    limit: SIZE,
    total: Number(pagination.total || items.length),
    list: items,
  });
}

const CLASSES = [
  { type_id: 'all', type_name: '全部短剧' },
  { type_id: 'ai-duanju', type_name: 'AI短剧' },
  { type_id: 'ai-manju', type_name: 'AI漫剧' },
];

async function init(cfg) {}

async function home(filter) {
  return JSON.stringify({ class: CLASSES, filters: {} });
}

async function homeVod() {
  const data = await api('/api/videos', { page: 1, size: SIZE });
  return JSON.stringify({ list: itemsOf(data) });
}

async function category(tid, pg, filter, extend) {
  const page = parseInt(pg || '1', 10) || 1;
  const id = String(tid || 'all');
  const path = id === 'all' ? '/api/videos' : '/api/videos/category/' + encodeURIComponent(id);
  const data = await api(path, { page, size: SIZE });
  return listResult(data, page);
}

async function search(wd, quick, pg) {
  const page = parseInt(pg || '1', 10) || 1;
  const data = await api('/api/search', { q: String(wd || ''), type: 'video', page, size: SIZE });
  return listResult(data, page);
}

async function detail(id) {
  const vid = String(Array.isArray(id) ? id[0] : id);
  const data = await api('/api/videos/' + encodeURIComponent(vid));
  if (!data) return JSON.stringify({ list: [] });
  let eps = Array.isArray(data.episodes) ? data.episodes.filter(e => e && e.ep_num) : [];
  if (!eps.length) {
    const count = Math.min(Number(data.episode_count || data.total_episodes || 0), 5000);
    eps = [];
    for (let i = 1; i <= count; i++) eps.push({ ep_num: i });
  }
  const seen = new Set();
  const epStr = eps
    .filter(e => { const n = Number(e.ep_num); if (!n || seen.has(n)) return false; seen.add(n); return true; })
    .sort((a, b) => Number(a.ep_num) - Number(b.ep_num))
    .map(e => '第' + Number(e.ep_num) + '集$' + vid + '|' + Number(e.ep_num))
    .join('#');
  const item = vod(data);
  item.vod_play_from = '黄果短剧';
  item.vod_play_url = epStr;
  return JSON.stringify({ list: [item] });
}

async function play(flag, id, vipFlags) {
  const parts = String(id).split('|');
  const vid = parts[0], ep = parts[1] || '1';
  let url = '';
  const data = await api(
    '/api/videos/' + encodeURIComponent(vid) + '/episodes/' + encodeURIComponent(ep) + '/playback',
    null, {}
  );
  const streams = (data && data.streams) || {};
  url = String((data && data.video_url) || streams.main || streams.hevc || '');
  if (!url) {
    const old = await api('/api/videos/' + encodeURIComponent(vid) + '/play', { ep, page_texts: 0 });
    url = String((old && (old.video_url || old.video_url_hevc)) || '');
  }
  // 只给直连 m3u8，parse:0；拿不到就不给，不走解析跳转
  if (!/\.m3u8($|\?)/i.test(url)) return JSON.stringify({ parse: 0, url: '' });
  return JSON.stringify({
    parse: 0,
    url,
    header: { 'Referer': 'https://huangguoai.com/', 'User-Agent': HEADERS['User-Agent'] },
  });
}

export default { init, home, homeVod, category, detail, play, search };