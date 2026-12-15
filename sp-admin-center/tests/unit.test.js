require('./register');
const assert = require('assert');
const path = require('path');
const src = (p) => require(path.join(__dirname, '..', 'src', 'webparts', 'adminCenter', p));

const { SPClient, MIN_GAP_MS, MAX_CONCURRENCY, rowsOf, entityOf, nextLinkOf, odataString, CancelledError } = src('core/SPClient');
const { parseSearch, kqlQuote, SearchApi } = src('services/SearchApi');
const { AdminApi, classifyUser, toLogin, permissionLevel, changeToken, describeChange } = src('services/AdminApi');
const { evaluateHealth } = src('services/HealthEngine');
const { csvCell, toCsv } = src('services/exportCsv');
const { formatBytes } = src('services/format');
const { parseAddresses } = src('services/addresses');

const ORIGIN = 'https://contoso.sharepoint.com';
const tests = [];
const test = (name, fn) => tests.push([name, fn]);
const json = (body, status = 200, headers = {}) => new Response(JSON.stringify(body), { status, headers: Object.assign({ 'content-type': 'application/json' }, headers) });
const { SPHttpClient } = require('./mocks/sp-http');
const make = (handler) => new SPClient(new SPHttpClient(handler), ORIGIN);

// ---------------------------------------------------------------- SPClient
test('GET returns json and counts the request', async () => {
  const c = make(async () => json({ value: [1] }));
  assert.deepStrictEqual(await c.get(ORIGIN + '/_api/web'), { value: [1] });
  assert.strictEqual(c.stats.requests, 1);
});

test('identical GETs are served from cache and in-flight ones are shared', async () => {
  let calls = 0;
  const c = make(async () => {
    calls++;
    await new Promise((r) => setTimeout(r, 50));
    return json({ n: calls });
  });
  const [a, b] = await Promise.all([c.get(ORIGIN + '/_api/a'), c.get(ORIGIN + '/_api/a')]);
  assert.strictEqual(calls, 1, 'in-flight GET shared');
  assert.deepStrictEqual(a, b);
  await c.get(ORIGIN + '/_api/a');
  assert.strictEqual(calls, 1, 'second GET from cache');
  assert.ok(c.stats.cacheHits >= 1);
});

test('a write clears the read cache', async () => {
  let calls = 0;
  const c = make(async (m) => {
    if (m === 'GET') calls++;
    return json({ ok: 1 });
  });
  await c.get(ORIGIN + '/_api/a');
  await c.post(ORIGIN + '/_api/b', { x: 1 });
  await c.get(ORIGIN + '/_api/a');
  assert.strictEqual(calls, 2);
});

test('never exceeds MAX_CONCURRENCY and spaces request starts by MIN_GAP_MS', async () => {
  let active = 0;
  let peak = 0;
  const starts = [];
  const c = make(async () => {
    active++;
    peak = Math.max(peak, active);
    starts.push(Date.now());
    await new Promise((r) => setTimeout(r, 120));
    active--;
    return json({});
  });
  await Promise.all(Array.from({ length: 8 }, (_, i) => c.get(ORIGIN + '/_api/x' + i)));
  assert.ok(peak <= MAX_CONCURRENCY, 'peak concurrency ' + peak);
  for (let i = 1; i < starts.length; i++) {
    assert.ok(starts[i] - starts[i - 1] >= MIN_GAP_MS - 15, `gap ${starts[i] - starts[i - 1]}ms`);
  }
});

test('429 with Retry-After pauses the whole queue and retries', async () => {
  let n = 0;
  const times = [];
  const c = make(async () => {
    times.push(Date.now());
    n++;
    return n === 1 ? json({}, 429, { 'Retry-After': '1' }) : json({ ok: true });
  });
  const t0 = Date.now();
  const r = await c.get(ORIGIN + '/_api/t');
  assert.deepStrictEqual(r, { ok: true });
  assert.ok(Date.now() - t0 >= 950, 'waited for Retry-After');
  assert.strictEqual(c.stats.throttled, 1);
  assert.strictEqual(c.stats.retries, 1);
});

test('other queued requests wait during a throttle pause (global back-off)', async () => {
  let first = true;
  const starts = {};
  const c = make(async (m, url) => {
    starts[url] = (starts[url] || []).concat(Date.now());
    if (url.endsWith('/slow') && first) {
      first = false;
      return json({}, 503, { 'Retry-After': '1' });
    }
    return json({ url });
  });
  const t0 = Date.now();
  await Promise.all([c.get(ORIGIN + '/_api/slow'), c.get(ORIGIN + '/_api/other')]);
  // 'other' was queued behind the throttled request and must not have hit SharePoint before the pause ended
  const otherAt = starts[ORIGIN + '/_api/other'][0] - t0;
  assert.ok(otherAt >= 900, 'queued request must wait out the pause, started at ' + otherAt + 'ms');
  const secondSlow = starts[ORIGIN + '/_api/slow'][1] - t0;
  assert.ok(secondSlow >= 950);
});

test('gives up after repeated throttling and surfaces a friendly error', async () => {
  const c = make(async () => json({}, 429, { 'Retry-After': '0' }));
  await assert.rejects(() => c.get(ORIGIN + '/_api/never'), (e) => /throttling/i.test(e.message) && e.status === 429);
  assert.ok(c.stats.requests <= 5, 'bounded retries: ' + c.stats.requests);
});

test('RateLimit headers nearly exhausted slow the queue down before any 429', async () => {
  let n = 0;
  const c = make(async () => {
    n++;
    return json({}, 200, n === 1 ? { 'RateLimit-Limit': '100', 'RateLimit-Remaining': '5', 'RateLimit-Reset': '1' } : {});
  });
  await c.get(ORIGIN + '/_api/a');
  assert.ok(c.stats.pausedUntil > Date.now() - 50);
  const t = Date.now();
  await c.get(ORIGIN + '/_api/b');
  assert.ok(Date.now() - t >= 800, 'second request waited for the window');
});

test('blocks requests to any other origin', async () => {
  const c = make(async () => json({}));
  await assert.rejects(() => c.get('https://evil.example.com/_api/web'), /different origin/);
  await assert.rejects(() => c.get('https://contoso-admin.sharepoint.com/_api/web'), /different origin/);
  await assert.rejects(() => c.post(ORIGIN + '/_api/web', {}, {}, 'https://evil.example.com/'), /different origin/);
  assert.throws(() => c.assertSameOrigin('http://contoso.sharepoint.com/_api/web'));
});

test('cancelPending rejects queued requests but not finished ones', async () => {
  const c = make(async () => {
    await new Promise((r) => setTimeout(r, 100));
    return json({});
  });
  const ps = Array.from({ length: 6 }, (_, i) => c.get(ORIGIN + '/_api/q' + i).then(() => 'ok', (e) => (e instanceof CancelledError ? 'cancelled' : 'err')));
  await new Promise((r) => setTimeout(r, 20));
  c.cancelPending();
  const res = await Promise.all(ps);
  assert.ok(res.includes('cancelled'));
  assert.ok(res.includes('ok'), 'in-flight finished');
});

test('errors carry SharePoint message and 403 is explained', async () => {
  const c = make(async () => json({ error: { message: { value: 'Access denied.' } } }, 403));
  await assert.rejects(() => c.get(ORIGIN + '/_api/x'), (e) => e.status === 403 && /Access denied/.test(e.message) && /higher permissions/.test(e.message));
});

test('POST sends X-HTTP-Method + IF-MATCH for MERGE and passes webUrl', async () => {
  let seen;
  const c = make(async (m, url, cfg, opts) => {
    seen = { m, url, opts };
    return new Response(null, { status: 204 });
  });
  const r = await c.post(ORIGIN + '/sites/a/_api/web', { Title: 'x' }, { method: 'MERGE' }, ORIGIN + '/sites/a');
  assert.strictEqual(r, undefined);
  assert.strictEqual(seen.opts.headers['X-HTTP-Method'], 'MERGE');
  assert.strictEqual(seen.opts.headers['IF-MATCH'], '*');
  assert.strictEqual(seen.opts.webUrl, ORIGIN + '/sites/a');
  assert.strictEqual(seen.opts.body, '{"Title":"x"}');
});

test('response helpers handle v3 verbose, v4 and bare shapes', () => {
  assert.deepStrictEqual(rowsOf({ d: { results: [1, 2] } }), [1, 2]);
  assert.deepStrictEqual(rowsOf({ value: [3] }), [3]);
  assert.deepStrictEqual(rowsOf([4]), [4]);
  assert.deepStrictEqual(rowsOf(undefined), []);
  assert.deepStrictEqual(entityOf({ d: { a: 1 } }), { a: 1 });
  assert.deepStrictEqual(entityOf({ a: 1 }), { a: 1 });
  assert.strictEqual(nextLinkOf({ 'odata.nextLink': 'u' }), 'u');
  assert.strictEqual(nextLinkOf({ '@odata.nextLink': 'v' }), 'v');
  assert.strictEqual(nextLinkOf({ d: { __next: 'w' } }), 'w');
  assert.strictEqual(odataString("O'Brien"), "O''Brien");
});

// ---------------------------------------------------------------- search
const v3Search = {
  d: {
    query: {
      PrimaryQueryResult: {
        RelevantResults: {
          TotalRows: 2,
          Table: { Rows: { results: [{ Cells: { results: [{ Key: 'Title', Value: 'Site A' }, { Key: 'Path', Value: 'https://contoso.sharepoint.com/sites/a/' }, { Key: 'GroupId', Value: null }] } }] } }
        },
        RefinementResults: { Refiners: { results: [{ Name: 'FileType', Entries: { results: [{ RefinementName: 'docx', RefinementCount: '5' }, { RefinementName: 'pdf', RefinementCount: '9' }] } }] } }
      }
    }
  }
};
const v4Search = {
  PrimaryQueryResult: {
    RelevantResults: { TotalRows: 1, Table: { Rows: [{ Cells: [{ Key: 'Title', Value: 'B' }] }] } },
    RefinementResults: { Refiners: [{ Name: 'FileType', Entries: [{ RefinementName: 'xlsx', RefinementCount: '3' }] }] }
  }
};

test('parseSearch understands OData v3 verbose and v4 shapes', () => {
  const a = parseSearch(v3Search.d ? v3Search : v3Search);
  assert.strictEqual(a.total, 2);
  assert.strictEqual(a.rows[0].Title, 'Site A');
  assert.strictEqual(a.rows[0].GroupId, '');
  assert.deepStrictEqual(a.refiners.FileType, [{ name: 'docx', count: 5 }, { name: 'pdf', count: 9 }]);
  const b = parseSearch(v4Search);
  assert.strictEqual(b.rows[0].Title, 'B');
  assert.strictEqual(b.refiners.FileType[0].count, 3);
  assert.deepStrictEqual(parseSearch({}), { rows: [], total: 0, refiners: {} });
});

test('search requests use OData v3, quote paths and never enumerate beyond rowlimit', async () => {
  const urls = [];
  const cfgs = [];
  const c = make(async (m, url, cfg) => {
    urls.push(decodeURIComponent(url));
    cfgs.push(cfg);
    return json(v3Search);
  });
  const s = new SearchApi(c);
  const ft = await s.fileTypes(ORIGIN + '/sites/a/');
  assert.strictEqual(cfgs[0].v3, true, 'search must be OData 3');
  assert.ok(urls[0].includes(`querytext='IsDocument:1 Path:"${ORIGIN}/sites/a/*"'`), urls[0]);
  assert.ok(urls[0].includes('rowlimit=1'));
  assert.ok(urls[0].includes("refiners='FileType(filter=500/0/*)'"));
  assert.deepStrictEqual(ft.types.map((t) => t.type), ['pdf', 'docx'], 'sorted by count');
  assert.strictEqual(kqlQuote('a"b'), '"ab"', 'quotes cannot break out of KQL phrase');
});

test('fileTypes falls back to default refiner when the option is rejected (but not on 403)', async () => {
  let n = 0;
  const c = make(async (m, url) => {
    n++;
    return decodeURIComponent(url).includes('filter=500') ? json({ error: { message: 'bad' } }, 500) : json(v4Search);
  });
  const r = await new SearchApi(c).fileTypes(ORIGIN + '/sites/a');
  assert.strictEqual(r.topTenOnly, true);
  assert.strictEqual(r.types[0].type, 'xlsx');
  const denied = make(async () => json({ error: { message: 'no' } }, 403));
  await assert.rejects(() => new SearchApi(denied).fileTypes(ORIGIN + '/sites/a'), /Access denied/);
});

test('listSites honours maxSites (truncated) and marks sites on other domains as not manageable', async () => {
  const { c } = docIdSearch(3000);
  const r = await new SearchApi(c).listSites(ORIGIN, 1000);
  assert.strictEqual(r.sites.length, 1000);
  assert.strictEqual(r.truncated, true);
  const od = make(async () => json({ PrimaryQueryResult: { RelevantResults: { TotalRows: 1, Table: { Rows: [{ Cells: [{ Key: 'Title', Value: 'Bob' }, { Key: 'Path', Value: 'https://fabrikam.sharepoint.com/sites/bob' }, { Key: 'DocId', Value: '7' }, { Key: 'GroupId', Value: '00000000-0000-0000-0000-000000000000' }] }] } } } }));
  const r2 = await new SearchApi(od).listSites(ORIGIN);
  assert.strictEqual(r2.sites[0].manageable, false);
  assert.strictEqual(r2.sites[0].groupConnected, false);
});

// ---------------------------------------------------------------- admin api
test('classifyUser', () => {
  assert.strictEqual(classifyUser({ LoginName: 'i:0#.f|membership|bob@contoso.com', PrincipalType: 1 }), 'Member');
  assert.strictEqual(classifyUser({ LoginName: 'i:0#.f|membership|ext_x_gmail.com#ext#@contoso.onmicrosoft.com', PrincipalType: 1 }), 'Guest');
  assert.strictEqual(classifyUser({ LoginName: 'c:0-.f|rolemanager|spo-grid-all-users/abc', PrincipalType: 4 }), 'OrgWide');
  assert.strictEqual(classifyUser({ LoginName: 'c:0(.s|true', PrincipalType: 4 }), 'OrgWide');
  assert.strictEqual(classifyUser({ LoginName: 'c:0t.c|tenant|xyz', PrincipalType: 4 }), 'Group');
  assert.strictEqual(classifyUser({ LoginName: 'SHAREPOINT\\system', PrincipalType: 1 }), 'System');
  assert.strictEqual(classifyUser({ LoginName: 'x', PrincipalType: 1, IsShareByEmailGuestUser: true }), 'Guest');
});

test('toLogin builds claims for e-mail and leaves claims alone', () => {
  assert.strictEqual(toLogin(' a@b.com '), 'i:0#.f|membership|a@b.com');
  assert.strictEqual(toLogin('c:0t.c|tenant|1'), 'c:0t.c|tenant|1');
});

test('permissionLevel maps base permission masks', () => {
  assert.strictEqual(permissionLevel(4294967295, 2147483647), 'Full control');
  assert.strictEqual(permissionLevel(0, 0), 'No access');
  assert.strictEqual(permissionLevel(1, 0), 'Read');
  assert.strictEqual(permissionLevel(0x1 | 0x2 | 0x4 | 0x8, 0), 'Edit / contribute');
  const design = 0x1 | 0x2 | 0x4 | 0x8 | (2 ** 18) | (2 ** 24);
  assert.strictEqual(permissionLevel(design, 0), 'Design / manage');
});

test('changeToken ticks are exact (2020-01-01 = 637134336000000000)', () => {
  assert.strictEqual(changeToken('S', Date.UTC(2020, 0, 1)), '1;1;S;637134336000000000;-1');
  assert.strictEqual(changeToken('S', 0), '1;1;S;621355968000000000;-1');
});

test('describeChange maps types and categories', () => {
  const r = describeChange({ __metadata: { type: 'SP.ChangeGroup' }, ChangeType: 13, GroupId: 5, Time: '2025-01-02T03:04:05Z' });
  assert.deepStrictEqual([r.changeType, r.objectKind, r.objectId, r.severity], ['Member added', 'Group', '5', 'security']);
  assert.strictEqual(describeChange({ __metadata: { type: 'SP.ChangeList' }, ChangeType: 3, ListId: 'abc' }).severity, 'structure');
  assert.strictEqual(describeChange({ ChangeType: 2 }).severity, 'info');
  assert.strictEqual(describeChange({ ChangeType: 99 }).changeType, 'Change 99');
});

test('getUsers pages through nextLink with a hard cap of 5 pages', async () => {
  let calls = 0;
  const c = make(async (m, url) => {
    calls++;
    return json({ value: [{ Id: calls, Title: 'U' + calls, LoginName: 'i:0#.f|membership|u' + calls + '@c.com', PrincipalType: 1 }], 'odata.nextLink': ORIGIN + '/_api/web/siteusers?$skiptoken=' + calls });
  });
  const r = await new AdminApi(c).getUsers(ORIGIN);
  assert.strictEqual(calls, 5);
  assert.strictEqual(r.users.length, 5);
  assert.strictEqual(r.truncated, true);
});

test('getRecycleBin falls back to default ordering when $orderby is rejected, then sorts newest first', async () => {
  const urls = [];
  const c = make(async (m, url) => {
    urls.push(decodeURIComponent(url));
    if (url.includes('orderby')) return json({ error: { message: 'x' } }, 400);
    return json({ value: [{ Id: 'a', LeafName: 'old.docx', ItemState: 1, Size: '10', DeletedDate: '2024-01-01T00:00:00Z' }, { Id: 'b', LeafName: 'new.docx', ItemState: 2, Size: '5', DeletedDate: '2025-01-01T00:00:00Z' }] });
  });
  const items = await new AdminApi(c).getRecycleBin(ORIGIN, 300);
  assert.strictEqual(urls.length, 2);
  assert.ok(urls[0].includes('$orderby=DeletedDate desc') && !urls[1].includes('orderby'));
  assert.deepStrictEqual(items.map((i) => i.id), ['b', 'a']);
  assert.strictEqual(items[0].stage, 2);
  assert.ok(urls[0].includes('$top=300'));
});

test('ensureUser/addUserToGroup/removeUserFromGroup/setSiteAdmin build the right calls', async () => {
  const calls = [];
  const c = make(async (m, url, cfg, opts) => {
    calls.push({ m, url: decodeURIComponent(url), opts });
    return url.includes('ensureuser') ? json({ Id: 12, LoginName: 'i:0#.f|membership|a@b.com', Title: 'A' }) : new Response(null, { status: 204 });
  });
  const api = new AdminApi(c);
  const u = await api.ensureUser(ORIGIN + '/sites/a', 'a@b.com');
  assert.strictEqual(u.id, 12);
  assert.strictEqual(JSON.parse(calls[0].opts.body).logonName, 'i:0#.f|membership|a@b.com');
  await api.addUserToGroup(ORIGIN + '/sites/a', 7, u.loginName);
  assert.ok(calls[1].url.endsWith('/sites/a/_api/web/sitegroups/getbyid(7)/users'));
  assert.strictEqual(JSON.parse(calls[1].opts.body).LoginName, u.loginName);
  await api.removeUserFromGroup(ORIGIN + '/sites/a', 7, 12);
  assert.ok(calls[2].url.endsWith('/users/removebyid(12)'));
  await api.setSiteAdmin(ORIGIN + '/sites/a', 12, false);
  assert.strictEqual(calls[3].opts.headers['X-HTTP-Method'], 'MERGE');
  assert.deepStrictEqual(JSON.parse(calls[3].opts.body), { IsSiteAdmin: false });
});

test('getChanges posts a site-scope query with verbose metadata and no item/file changes', async () => {
  let sent;
  const c = make(async (m, url, cfg, opts) => {
    sent = { url, cfg, body: JSON.parse(opts.body) };
    return json({ d: { results: [{ __metadata: { type: 'SP.ChangeUser' }, ChangeType: 1, UserId: 3, Time: '2025-01-01T00:00:00Z' }, { __metadata: { type: 'SP.ChangeGroup' }, ChangeType: 13, GroupId: 4, Time: '2025-01-02T00:00:00Z' }] } });
  });
  const rows = await new AdminApi(c).getChanges(ORIGIN, 'SITEID', 7);
  assert.strictEqual(sent.cfg.v3, true);
  assert.strictEqual(sent.body.query.Item, false);
  assert.strictEqual(sent.body.query.File, false);
  assert.ok(/^1;1;SITEID;\d{18};-1$/.test(sent.body.query.ChangeTokenStart.StringValue), sent.body.query.ChangeTokenStart.StringValue);
  assert.strictEqual(rows[0].objectKind, 'Group', 'newest first');
});

test('getLists parses numbers delivered as strings and builds absolute library URLs', async () => {
  const c = make(async () => json({ value: [{ Id: 'g', Title: 'Docs', BaseType: 1, ItemCount: '5200', EnableVersioning: false, Hidden: false, NoCrawl: true, HasUniqueRoleAssignments: false, RootFolder: { ServerRelativeUrl: '/sites/a/Shared Documents' } }] }));
  const [l] = await new AdminApi(c).getLists(ORIGIN + '/sites/a');
  assert.strictEqual(l.itemCount, 5200);
  assert.strictEqual(l.kind, 'Library');
  assert.strictEqual(l.url, ORIGIN + '/sites/a/Shared Documents');
  assert.strictEqual(l.noCrawl, true);
});

// ---------------------------------------------------------------- health, csv, misc
const U = (o) => Object.assign({ id: 1, title: 'U', email: '', loginName: 'x', principalType: 1, isSiteAdmin: false, kind: 'Member' }, o);
const L = (o) => Object.assign({ id: 'i', title: 'L', description: '', kind: 'Library', baseTemplate: 101, itemCount: 10, versioning: true, minorVersions: false, moderation: false, hidden: false, noCrawl: false, uniquePermissions: false, isSystem: false, url: '', rootFolder: '' }, o);

test('health: clean site scores 100 with only good findings', () => {
  const h = evaluateHealth({
    site: { storageFraction: 0.2, readOnly: false },
    web: { lastModified: new Date() },
    users: [U({ isSiteAdmin: true }), U({ id: 2, isSiteAdmin: true })],
    lists: [L()]
  });
  assert.strictEqual(h.score, 100);
  assert.ok(h.findings.every((f) => f.severity === 'good'));
});

test('health: problems are found and penalised', () => {
  const h = evaluateHealth({
    site: { storageFraction: 0.95, readOnly: true },
    web: { lastModified: new Date(Date.now() - 400 * 86400000) },
    users: [U({ isSiteAdmin: true }), U({ id: 2, kind: 'Guest' }), U({ id: 3, kind: 'OrgWide', title: 'Everyone except external users' })],
    lists: [L({ itemCount: 6000, title: 'Big' }), L({ id: 'j', title: 'NoVer', versioning: false }), L({ id: 'k', noCrawl: true })]
  });
  const ids = h.findings.filter((f) => f.severity !== 'good').map((f) => f.id);
  ['storage', 'readonly', 'admins', 'orgwide', 'threshold', 'versioning', 'nocrawl', 'stale', 'guests'].forEach((id) => assert.ok(ids.includes(id), 'missing ' + id));
  assert.strictEqual(h.findings[0].severity, 'critical', 'sorted by severity');
  assert.ok(h.score < 60 && h.score >= 0, 'score ' + h.score);
});

test('health: hidden and system lists are ignored; score never negative', () => {
  const h = evaluateHealth({ lists: Array.from({ length: 30 }, (_, i) => L({ id: 'x' + i, itemCount: 9000, versioning: false })), site: { storageFraction: 1 }, users: [] });
  assert.ok(h.score >= 0);
  const h2 = evaluateHealth({ lists: [L({ hidden: true, itemCount: 99999 }), L({ isSystem: true, versioning: false })] });
  assert.ok(h2.findings.every((f) => f.severity === 'good'));
});

test('csv: formula injection is neutralised and quoting is correct', () => {
  assert.strictEqual(csvCell('=HYPERLINK("x")'), '"\'=HYPERLINK(""x"")"');
  assert.strictEqual(csvCell('+1'), "'+1");
  assert.strictEqual(csvCell('-2'), "'-2");
  assert.strictEqual(csvCell('@cmd'), "'@cmd");
  assert.strictEqual(csvCell('a,b'), '"a,b"');
  assert.strictEqual(csvCell(null), '');
  assert.strictEqual(csvCell(new Date(0)), '1970-01-01T00:00:00.000Z');
  assert.strictEqual(toCsv(['a', 'b'], [[1, 'x']]), 'a,b\r\n1,x');
});

test('format and address parsing', () => {
  assert.strictEqual(formatBytes(0), '0 B');
  assert.strictEqual(formatBytes(1536), '1.5 KB');
  assert.strictEqual(formatBytes(5 * 1024 ** 4), '5.0 TB');
  assert.deepStrictEqual(parseAddresses('a@b.com, A@B.com;c@d.com\nnot-an-email\n\n e@f.com '), ['a@b.com', 'c@d.com', 'e@f.com']);
});

// ---------------------------------------------------------------- storage growth
const GE = src('services/GrowthEngine');
const { GrowthStore, HISTORY_FILE } = src('services/GrowthStore');
const GBYTES = 1073741824;
const NOW = 1_800_000_000;
const pts = (gbList, stepDays = 1, frac = 0) => gbList.map((g, i) => [NOW - (gbList.length - 1 - i) * stepDays * 86400, Math.round(g * GBYTES), frac]);
const analyze = (gbList, step, frac, settings) => GE.analyzeSite('u', 't', pts(gbList, step, frac), Object.assign({}, GE.DEFAULT_SETTINGS, settings));

test('growth: single snapshot or <20h apart is a baseline, not an anomaly', () => {
  assert.strictEqual(analyze([10]).status, 'baseline');
  const close = GE.analyzeSite('u', 't', [[NOW - 3600, 1e9, 0], [NOW, 9e10, 0]], GE.DEFAULT_SETTINGS);
  assert.strictEqual(close.status, 'baseline');
});

test('growth: steady growth is ok', () => {
  const r = analyze([100, 100.2, 100.4, 100.6, 100.8, 101, 101.2, 101.4]);
  assert.strictEqual(r.status, 'ok');
  assert.deepStrictEqual(r.reasons, []);
});

test('growth: +40% and 8 GB in a week is flagged; small sites with big % are not', () => {
  const r = analyze([20, 21, 22, 23, 24, 25, 26, 28]); // 20 -> 28 GB in 7 days
  assert.ok(r.status === 'warning' || r.status === 'critical', r.status);
  assert.ok(/Grew 8\.0 GB \(\+40%\) in 7\.0 days/.test(r.reasons[0]), r.reasons[0]);
  const tiny = analyze([0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8]); // +700% but under 5 GB
  assert.strictEqual(tiny.status, 'ok');
});

test('growth: huge absolute growth is critical even if the site is big (percentage small)', () => {
  const r = analyze([1000, 1010, 1020, 1030, 1040, 1050, 1060, 1100]); // +100 GB / week = 10%
  assert.strictEqual(r.status, 'critical');
});

test('growth: shrinking sites are never flagged for growth', () => {
  assert.strictEqual(analyze([100, 90, 80, 70, 60, 50, 40, 30]).status, 'ok');
});

test('growth: a spike far above the usual daily rate is flagged', () => {
  const r = analyze([50, 50.1, 50.2, 50.3, 50.4, 50.5, 50.6, 50.7, 50.8, 56.8], 1, 0, { gbPerWeek: 5, pctPerWeek: 500 });
  assert.ok(r.reasons.some((x) => /Latest growth/.test(x)), JSON.stringify(r.reasons));
  assert.strictEqual(r.status, 'warning');
});

test('growth: quota forecast warns at <=30 days and is critical at <=14 days', () => {
  // 100 GB used = 80% of a 125 GB quota, +1 GB/day -> 25 days to full
  const warn = analyze([93, 94, 95, 96, 97, 98, 99, 100], 1, 800, { gbPerWeek: 500, hugeGbPerWeek: 500 });
  assert.strictEqual(warn.status, 'warning');
  assert.ok(Math.round(warn.daysToFull) === 25);
  // +2 GB/day -> 12.5 days
  const crit = analyze([86, 88, 90, 92, 94, 96, 98, 100], 1, 800, { gbPerWeek: 500, hugeGbPerWeek: 500 });
  assert.strictEqual(crit.status, 'critical');
  const calm = analyze([99, 99.1, 99.2, 99.3, 99.4, 99.5, 99.6, 99.7], 1, 800);
  assert.strictEqual(calm.status, 'ok');
});

test('growth: irregular intervals are normalised per day', () => {
  // 2 snapshots 14 days apart, +14 GB (1 GB/day = 7 GB/week on 28 GB = 25%)
  const r = GE.analyzeSite('u', 't', [[NOW - 14 * 86400, 28 * GBYTES, 0], [NOW, 42 * GBYTES, 0]], GE.DEFAULT_SETTINGS);
  assert.ok(Math.abs(r.growth7Bytes - 7 * GBYTES) < GBYTES * 0.01);
  assert.strictEqual(r.status, 'warning');
});

test('growth: addPoint replaces within 6h, appends after, sorts and caps at 90', () => {
  let p = [[1000, 1, 0]];
  p = GE.addPoint(p, [1000 + 3600, 2, 0]);
  assert.deepStrictEqual(p, [[4600, 2, 0]]);
  p = GE.addPoint(p, [4600 + 7 * 3600, 3, 0]);
  assert.strictEqual(p.length, 2);
  let big = [];
  for (let i = 0; i < 120; i++) big = GE.addPoint(big, [i * 86400, i, 0]);
  assert.strictEqual(big.length, GE.MAX_POINTS);
  assert.strictEqual(big[big.length - 1][1], 119);
});

test('growth: normalizeDoc survives junk and keeps valid data', () => {
  assert.deepStrictEqual(GE.normalizeDoc(null).sites, {});
  assert.deepStrictEqual(GE.normalizeDoc('x').sites, {});
  const d = GE.normalizeDoc({ settings: { pctPerWeek: 40, gbPerWeek: -1, bogus: 1 }, sites: { a: { title: 'A', s: [[2, 5, 0], ['x', 1], [1, 4, 10], [3, -5, 0]] }, b: 'nope', c: { s: 'nope' } }, lastCapture: '77' });
  assert.strictEqual(d.settings.pctPerWeek, 40);
  assert.strictEqual(d.settings.gbPerWeek, GE.DEFAULT_SETTINGS.gbPerWeek, 'invalid value falls back');
  assert.deepStrictEqual(Object.keys(d.sites), ['a']);
  assert.deepStrictEqual(d.sites.a.s, [[1, 4, 10], [2, 5, 0]], 'sorted, junk dropped');
  assert.strictEqual(d.lastCapture, 77);
});

test('growth: analyzeAll sorts critical first, then by weekly growth', () => {
  const doc = GE.emptyDoc();
  doc.sites.calm = { title: 'calm', s: pts([10, 10, 10, 10, 10, 10, 10, 10]) };
  doc.sites.bad = { title: 'bad', s: pts([100, 110, 120, 130, 140, 150, 160, 200]) };
  const all = GE.analyzeAll(doc);
  assert.deepStrictEqual(all.map((a) => a.url), ['bad', 'calm']);
  assert.strictEqual(GE.anomaliesOf(all).length, 1);
});

// A tiny in-memory SharePoint for the history file and per-site usage.
function growthEnv(opts = {}) {
  const env = { file: opts.file === undefined ? undefined : opts.file, writes: 0, usageCalls: [], usage: opts.usage || {}, failUsage: opts.failUsage || (() => false), clock: 0 };
  const client = make(async (m, url, cfg, o) => {
    const u = decodeURIComponent(url);
    if (u.includes('GetFileByServerRelativeUrl')) {
      assert.ok(u.includes(`/sites/admin/SiteAssets/${HISTORY_FILE}`), u);
      return env.file === undefined ? json({ error: { message: 'File Not Found.' } }, 404) : new Response(env.file, { status: 200, headers: { 'content-type': 'application/json' } });
    }
    if (u.includes('Files/add')) {
      assert.ok(u.includes(`GetFolderByServerRelativeUrl('/sites/admin/SiteAssets')`) && u.includes(`url='${HISTORY_FILE}',overwrite=true`), u);
      assert.strictEqual(typeof o.body, 'string');
      env.file = o.body;
      env.writes++;
      return json({ Name: HISTORY_FILE });
    }
    const site = u.replace(/\/_api.*/, '');
    env.usageCalls.push(site);
    if (env.failUsage(site)) return json({ error: { message: 'Access denied' } }, 403);
    return json({ Usage: { Storage: String(env.usage[site] || 1000), StoragePercentageUsed: 0.5 } });
  });
  const store = new GrowthStore(client, new AdminApi(client), ORIGIN + '/sites/admin/');
  return { env, store, client };
}

test('store: missing file loads as empty; track writes one file with the right path/body', async () => {
  const { env, store } = growthEnv();
  assert.deepStrictEqual((await store.load()).sites, {});
  const r = await store.track([{ url: ORIGIN + '/sites/a/', title: 'A' }, { url: ORIGIN + '/sites/b', title: 'B' }, { url: ORIGIN + '/sites/a', title: 'dup' }]);
  assert.strictEqual(r.added, 2);
  assert.deepStrictEqual(Object.keys(JSON.parse(env.file).sites), [ORIGIN + '/sites/a', ORIGIN + '/sites/b']);
});

test('store: tracking is capped at 500 sites', async () => {
  const { store } = growthEnv();
  const many = Array.from({ length: 520 }, (_, i) => ({ url: ORIGIN + '/sites/s' + i, title: 'S' + i }));
  const r = await store.track(many);
  assert.strictEqual(r.added, 500);
  assert.strictEqual(r.capped, true);
});

test('store: capture takes one usage request per site, merges, and skips fresh snapshots', async () => {
  const { env, store } = growthEnv({ usage: { [ORIGIN + '/sites/a']: 5 * GBYTES, [ORIGIN + '/sites/b']: 7 } });
  await store.track([{ url: ORIGIN + '/sites/a', title: 'A' }, { url: ORIGIN + '/sites/b', title: 'B' }]);
  let progress = 0;
  const r = await store.capture({ onProgress: () => progress++ });
  assert.strictEqual(r.captured, 2);
  assert.strictEqual(env.usageCalls.length, 2);
  assert.strictEqual(progress, 2);
  const doc = JSON.parse(env.file);
  assert.strictEqual(doc.sites[ORIGIN + '/sites/a'].s[0][1], 5 * GBYTES);
  assert.strictEqual(doc.sites[ORIGIN + '/sites/a'].s[0][2], 500, 'per-mille of quota');
  assert.ok(doc.lastCapture > 0);
  const again = await store.capture();
  assert.strictEqual(again.skipped, 2);
  assert.strictEqual(env.usageCalls.length, 2, 'no requests for fresh snapshots');
  const forced = await store.capture({ force: true });
  assert.strictEqual(forced.captured, 2);
  assert.strictEqual(JSON.parse(env.file).sites[ORIGIN + '/sites/a'].s.length, 1, 'forced re-capture within 6h replaces the point');
});

test('store: failures are reported per site and do not stop the others', async () => {
  const { env, store } = growthEnv({ failUsage: (s) => s.endsWith('/bad') });
  await store.track([{ url: ORIGIN + '/sites/ok', title: 'ok' }, { url: ORIGIN + '/sites/bad', title: 'bad' }]);
  const r = await store.capture();
  assert.strictEqual(r.captured, 1);
  assert.strictEqual(r.failed.length, 1);
  assert.ok(/Access denied/.test(r.failed[0].message));
  assert.strictEqual(JSON.parse(env.file).sites[ORIGIN + '/sites/ok'].s.length, 1);
});

test('store: circuit breaker stops after 10 consecutive failures instead of hammering', async () => {
  const { env, store } = growthEnv({ failUsage: () => true });
  await store.track(Array.from({ length: 60 }, (_, i) => ({ url: ORIGIN + '/sites/s' + i, title: 'S' })));
  const r = await store.capture();
  assert.strictEqual(r.aborted, true);
  assert.ok(env.usageCalls.length <= 12, 'requests made: ' + env.usageCalls.length);
});

test('store: cancel stops early but keeps what was captured', async () => {
  const { env, store } = growthEnv();
  await store.track(Array.from({ length: 30 }, (_, i) => ({ url: ORIGIN + '/sites/s' + i, title: 'S' })));
  let n = 0;
  const r = await store.capture({ shouldCancel: () => n >= 6, onProgress: () => n++ });
  assert.strictEqual(r.cancelled, true);
  assert.ok(r.captured >= 6 && r.captured < 30);
  const saved = Object.keys(JSON.parse(env.file).sites).filter((u) => JSON.parse(env.file).sites[u].s.length === 1).length;
  assert.strictEqual(saved, r.captured);
});

test('store: writes merge with another admin\'s concurrent changes (re-read before write)', async () => {
  const { env, store } = growthEnv();
  await store.track([{ url: ORIGIN + '/sites/a', title: 'A' }]);
  // another admin tracks site c in between
  const other = JSON.parse(env.file);
  other.sites[ORIGIN + '/sites/c'] = { title: 'C', s: [[1, 1, 0]] };
  env.file = JSON.stringify(other);
  await store.track([{ url: ORIGIN + '/sites/b', title: 'B' }]);
  assert.deepStrictEqual(Object.keys(JSON.parse(env.file).sites).sort(), [ORIGIN + '/sites/a', ORIGIN + '/sites/b', ORIGIN + '/sites/c']);
});

test('store: a 404 on save explains the Site Assets requirement; invalid JSON is reported', async () => {
  const bad = make(async (m, url) => (url.includes('Files/add') ? json({ error: { message: 'not found' } }, 404) : json({ error: { message: 'File Not Found.' } }, 404)));
  const s1 = new GrowthStore(bad, new AdminApi(bad), ORIGIN + '/sites/admin');
  await assert.rejects(() => s1.track([{ url: ORIGIN + '/sites/a', title: 'A' }]), /Site Assets library was not found/);
  const junk = make(async () => new Response('not json', { status: 200 }));
  await assert.rejects(() => new GrowthStore(junk, new AdminApi(junk), ORIGIN + '/sites/admin').load(), /not valid JSON/);
});

test('client: raw bodies are sent as-is (file content), not double-encoded', async () => {
  let body;
  const c = make(async (m, u, cfg, o) => { body = o.body; return json({}); });
  await c.post(ORIGIN + '/_api/x', '{"a":1}', { raw: true });
  assert.strictEqual(body, '{"a":1}');
});

// ---------------------------------------------------------------- tenant CSV import
const { parseCsv, detectDelimiter } = src('services/csv');
const SI = src('services/StorageImport');
const TG = src('services/TenantGrowth');
const { TenantStore, INDEX_FILE } = src('services/TenantStore');

test('csv: quotes, embedded commas/newlines, CRLF, BOM, blank lines', () => {
  const bom = String.fromCharCode(0xfeff);
  const rows = parseCsv(bom + 'Url,Title,Note\r\nhttps://a/sites/x,"Finance, Global","say ""hi""\nline2"\r\n\r\nhttps://a/sites/y,Plain,\r\n');
  assert.deepStrictEqual(rows, [['Url', 'Title', 'Note'], ['https://a/sites/x', 'Finance, Global', 'say "hi"\nline2'], ['https://a/sites/y', 'Plain', '']]);
  assert.deepStrictEqual(parseCsv('a;b\n1;2'), [['a', 'b'], ['1', '2']], 'semicolon detected');
  assert.strictEqual(detectDelimiter('a\tb\tc'), '\t');
  assert.deepStrictEqual(parseCsv('a,b\n1,2'), [['a', 'b'], ['1', '2']], 'no trailing newline');
  assert.deepStrictEqual(parseCsv(''), []);
});

test('import: parseNumber handles locales and junk', () => {
  const n = SI.parseNumber;
  assert.strictEqual(n('1234'), 1234);
  assert.strictEqual(n('1,234,567'), 1234567);
  assert.strictEqual(n('1,234.56'), 1234.56);
  assert.strictEqual(n('1.234,56'), 1234.56);
  assert.strictEqual(n('12,5'), 12.5);
  assert.strictEqual(n(' 42 GB '), 42);
  assert.strictEqual(n('1.2E+9'), 1.2e9);
  assert.ok(isNaN(n('')) && isNaN(n('n/a')) && isNaN(n(undefined)));
});

test('import: column and unit detection for typical exports', () => {
  const spo = [['Url', 'Title', 'StorageUsageCurrent', 'StorageQuota', 'LastContentModifiedDate'], ['https://t.sharepoint.com/sites/a', 'A', '1500', '1048576', ''], ['https://t.sharepoint.com/sites/b', 'B', '300', '1048576', '']];
  const m1 = SI.detectMapping(spo[0], spo);
  assert.deepStrictEqual([m1.url, m1.storage, m1.storageUnit, m1.quota, m1.quotaUnit, m1.title], ['Url', 'StorageUsageCurrent', 'mb', 'StorageQuota', 'mb', 'Title']);
  const flow = [['SiteUrl', 'StorageUsed', 'StorageQuota', 'TimeDeleted'], ['https://t.sharepoint.com/sites/a', '5368709120', '1099511627776', ''], ['https://t.sharepoint.com/sites/b', '104857600', '1099511627776', '']];
  const m2 = SI.detectMapping(flow[0], flow);
  assert.deepStrictEqual([m2.url, m2.storage, m2.storageUnit, m2.quotaUnit, m2.deleted], ['SiteUrl', 'StorageUsed', 'bytes', 'bytes', 'TimeDeleted']);
  const gb = [['Site URL', 'Storage used (GB)'], ['https://t.sharepoint.com/sites/a', '12.5']];
  assert.strictEqual(SI.detectMapping(gb[0], gb).storageUnit, 'gb');
  assert.strictEqual(SI.detectMapping(['Name', 'Foo'], [['Name', 'Foo']]), undefined, 'no url/storage columns -> no guess');
  assert.strictEqual(SI.unitFromHeader('StorageUsedMB'), 'mb');
  assert.strictEqual(SI.unitFromHeader('SizeInBytes'), 'bytes');
  assert.strictEqual(SI.unitFromHeader('StorageUsageCurrent'), undefined);
});

test('import: buildSnapshot converts units, skips deleted / OneDrive / bad rows, de-duplicates, stores relative paths', () => {
  const O = 'https://t.sharepoint.com';
  const rows = [
    ['SiteUrl', 'Title', 'Used', 'Quota', 'Deleted'],
    [O + '/sites/a/', 'Alpha', '2048', '1048576', ''],
    [O + '/sites/b', 'Beta', '1,024', '', ''],
    [O + '/sites/gone', 'Gone', '5', '', '2025-01-01'],
    ['https://t-my.sharepoint.com/personal/bob', 'Bob', '9', '', ''],
    [O + '/sites/bad', 'Bad', 'n/a', '', ''],
    ['not a url', 'x', '1', '', ''],
    [O + '/SITES/A', 'Alpha again', '4096', '1048576', ''],
    [O, 'Root', '10', '', '']
  ];
  const map = { url: 'SiteUrl', storage: 'Used', storageUnit: 'mb', quota: 'Quota', quotaUnit: 'mb', title: 'Title', deleted: 'Deleted', includeDeleted: false, excludeOneDrive: true };
  const r = SI.buildSnapshot(rows, map, O, 1000);
  assert.deepStrictEqual(r.data.u, ['/sites/a', '/sites/b', '/']);
  assert.strictEqual(r.data.b[0], 4096 * 1048576, 'duplicate (case-insensitive) keeps the later row');
  assert.strictEqual(r.data.b[1], 1024 * 1048576, 'thousands separator');
  assert.strictEqual(r.data.q[0], 4, 'per-mille of quota (4096/1048576 = 0.39% -> 4)');
  assert.strictEqual(r.data.q[1], 0, 'no quota');
  assert.deepStrictEqual({ ...r.stats }, { rows: 8, kept: 3, noUrl: 1, badNumber: 1, deleted: 1, archived: 0, oneDrive: 1, duplicates: 1 });
  assert.strictEqual(r.titles['/sites/b'], 'Beta');
  assert.strictEqual(SI.fromPath('/sites/a', O), O + '/sites/a');
  assert.strictEqual(SI.fromPath('/', O), O);
  const withOd = SI.buildSnapshot(rows, Object.assign({}, map, { excludeOneDrive: false }), O, 1);
  assert.strictEqual(withOd.stats.oneDrive, 0);
  assert.ok(withOd.data.u.indexOf('https://t-my.sharepoint.com/personal/bob') >= 0, 'other origins stay absolute');
});

const snap = (t, sites) => ({ t, u: Object.keys(sites), b: Object.values(sites).map((g) => Math.round(g * GBYTES)), q: Object.keys(sites).map(() => 0) });
const D = 86400;

test('tenant: selectSnapshots keeps latest + nearest to 7/1/14… days, at most 8', () => {
  const metas = Array.from({ length: 40 }, (_, i) => ({ t: NOW - (39 - i) * D, file: 'f' + i, sites: 1, bytes: 1 }));
  const sel = TG.selectSnapshots(metas, 8);
  assert.strictEqual(sel.length, 8);
  assert.strictEqual(sel[sel.length - 1].file, 'f39');
  assert.ok(sel.some((m) => NOW - m.t === 7 * D), 'a snapshot exactly 7 days back');
  assert.ok(sel.every((m, i) => i === 0 || m.t > sel[i - 1].t), 'ascending, no duplicates');
  assert.strictEqual(TG.selectSnapshots(metas.slice(0, 1)).length, 1);
  assert.deepStrictEqual(TG.selectSnapshots([]), []);
});

test('tenant: analyzeTenant finds the fast grower across snapshots, matching paths case-insensitively', () => {
  const O = 'https://t.sharepoint.com';
  const days = [7, 5, 3, 2, 1, 0];
  const snaps = days.map((d, i) => snap(NOW - d * D, {
    '/sites/Fast': 20 + i * 6,          // 20 -> 50 GB in 5 steps
    '/sites/calm': 100 + i * 0.1,
    '/sites/shrink': 80 - i * 3,
    ...(i === days.length - 1 ? { '/sites/new': 7 } : {})
  }));
  snaps[snaps.length - 1].u[0] = '/sites/fast'; // case differs in the latest snapshot
  const s = TG.analyzeTenant(snaps, GE.DEFAULT_SETTINGS, { '/sites/fast': 'Fast Site' }, O, NOW);
  assert.strictEqual(s.sites, 4);
  assert.strictEqual(s.basedOnSnapshots, 6);
  assert.strictEqual(s.anomalies.length, 1);
  assert.strictEqual(s.anomalies[0].url, O + '/sites/fast');
  assert.strictEqual(s.anomalies[0].title, 'Fast Site');
  assert.ok(s.anomalies[0].spark.length === 6, 'full series found despite the case change');
  assert.strictEqual(s.growers[0].url, O + '/sites/fast');
  assert.strictEqual(s.largest[0].url, O + '/sites/calm');
  assert.ok(s.totalBytes > 0 && s.growth7Bytes > 0);
  assert.strictEqual(TG.analyzeTenant([], GE.DEFAULT_SETTINGS, {}, O, NOW).sites, 0);
});

test('tenant: analysis of 17,000 sites x 8 snapshots is fast and bounded', () => {
  const sites = {};
  for (let i = 0; i < 17000; i++) sites['/sites/s' + i] = 10 + (i % 50);
  const snaps = [7, 6, 5, 4, 3, 2, 1, 0].map((d, i) => {
    const o = {};
    Object.keys(sites).forEach((k, j) => (o[k] = sites[k] + (j % 997 === 0 ? i * 3 : i * 0.01)));
    return snap(NOW - d * D, o);
  });
  const t0 = Date.now();
  const s = TG.analyzeTenant(snaps, GE.DEFAULT_SETTINGS, {}, 'https://t.sharepoint.com', NOW);
  const ms = Date.now() - t0;
  assert.strictEqual(s.sites, 17000);
  assert.ok(s.anomalies.length > 0 && s.anomalies.length <= TG.MAX_ANOMALIES);
  assert.ok(s.largest.length === TG.TOP_N);
  assert.ok(ms < 8000, 'took ' + ms + 'ms');
  const size = JSON.stringify(s).length;
  assert.ok(size < 400000, 'summary stays small: ' + size);
});

// In-memory SharePoint document library for the TenantStore.
function tenantEnv(opts = {}) {
  const env = { files: Object.assign({}, opts.files), calls: [], deleted: [], writes: [] };
  const client = make(async (m, url, cfg, o) => {
    const u = decodeURIComponent(url);
    env.calls.push(m + ' ' + u.replace(ORIGIN, ''));
    const fileM = /GetFileByServerRelativeUrl\('([^']+)'\)(\/\$value)?/.exec(u);
    if (fileM && m === 'GET') {
      const p = fileM[1];
      if (env.files[p] === undefined) return json({ error: { message: 'File Not Found.' } }, 404);
      if (fileM[2]) return new Response(env.files[p], { status: 200 });
      return json({ Name: p.split('/').pop(), ServerRelativeUrl: p, TimeLastModified: '2026-10-02T03:00:00Z', Length: String(env.files[p].length) });
    }
    if (fileM && o.headers && o.headers['X-HTTP-Method'] === 'DELETE') {
      env.deleted.push(fileM[1]);
      delete env.files[fileM[1]];
      return new Response(null, { status: 204 });
    }
    const add = /GetFolderByServerRelativeUrl\('([^']+)'\)\/Files\/add\(url='([^']+)',overwrite=true\)/.exec(u);
    if (add && m === 'POST') {
      env.files[add[1] + '/' + add[2]] = o.body;
      env.writes.push(add[2]);
      return json({ Name: add[2] });
    }
    if (/GetFolderByServerRelativeUrl\('([^']+)'\)\/Files\?/.test(u)) {
      return json({ value: [{ Name: 'old.csv', ServerRelativeUrl: '/sites/admin/Shared Documents/old.csv', TimeLastModified: '2026-09-01T00:00:00Z', Length: '10' }, { Name: 'notes.txt', ServerRelativeUrl: '/x/notes.txt' }, { Name: 'New.CSV', ServerRelativeUrl: '/sites/admin/Shared Documents/New.CSV', TimeLastModified: '2026-10-02T00:00:00Z', Length: '2048' }] });
    }
    if (/\/Folders\?/.test(u)) return json({ value: [{ Name: 'Forms', ServerRelativeUrl: '/a/Forms' }, { Name: 'Storage', ServerRelativeUrl: '/a/Storage' }] });
    if (/web\/lists\?/.test(u)) return json({ value: [{ Title: 'Documents', Hidden: false, RootFolder: { ServerRelativeUrl: '/sites/admin/Shared Documents' } }, { Title: 'Hidden', Hidden: true, RootFolder: { ServerRelativeUrl: '/x' } }] });
    return json({ error: { message: 'unexpected ' + u } }, 500);
  });
  return { env, store: new TenantStore(client, ORIGIN + '/sites/admin'), client };
}

const csvFor = (gbBySite) => 'SiteUrl,Title,StorageUsed\r\n' + Object.keys(gbBySite).map((k) => `${ORIGIN}${k},"${k.slice(7)}",${Math.round(gbBySite[k] * GBYTES)}`).join('\r\n') + '\r\n';
const MAPPING = { url: 'SiteUrl', storage: 'StorageUsed', storageUnit: 'bytes', quotaUnit: 'mb', title: 'Title', excludeOneDrive: true };

test('tenant store: first import writes one snapshot + index; baseline has no anomalies', async () => {
  const { env, store } = tenantEnv();
  const r = await store.importCsv(csvFor({ '/sites/a': 10, '/sites/b': 20 }), MAPPING, { t: NOW, fileName: 'sites.csv', modified: NOW }, GE.DEFAULT_SETTINGS);
  assert.strictEqual(r.stats.kept, 2);
  assert.strictEqual(r.summary.anomalies.length, 0);
  assert.deepStrictEqual(env.writes.sort(), [INDEX_FILE, `admin-center-snap-${NOW}.json`].sort());
  const idx = JSON.parse(env.files['/sites/admin/SiteAssets/' + INDEX_FILE]);
  assert.strictEqual(idx.snapshots.length, 1);
  assert.strictEqual(idx.summary.sites, 2);
  assert.strictEqual(idx.mapping.storage, 'StorageUsed', 'mapping remembered for next time');
  assert.deepStrictEqual(Object.keys(JSON.parse(env.files[`/sites/admin/SiteAssets/admin-center-snap-${NOW}.json`])).sort(), ['b', 'q', 's', 'titles', 'u', 'v']);
});

test('tenant store: later imports detect fast growth; the index summary is what the dashboard reads', async () => {
  const { env, store } = tenantEnv();
  for (let d = 7; d >= 0; d--) {
    await store.importCsv(csvFor({ '/sites/hot': 20 + (7 - d) * 5, '/sites/calm': 100 }), MAPPING, { t: NOW - d * D, fileName: 'sites.csv' }, GE.DEFAULT_SETTINGS);
  }
  const idx = await store.loadIndex(true);
  assert.strictEqual(idx.snapshots.length, 8);
  assert.strictEqual(idx.summary.anomalies.length, 1);
  assert.strictEqual(idx.summary.anomalies[0].title, 'hot');
  assert.ok(/Grew/.test(idx.summary.anomalies[0].reasons[0]));
});

test('tenant store: a snapshot within 6 h replaces the earlier one (and its file is deleted)', async () => {
  const { env, store } = tenantEnv();
  await store.importCsv(csvFor({ '/sites/a': 10 }), MAPPING, { t: NOW, fileName: 'a.csv' }, GE.DEFAULT_SETTINGS);
  const r = await store.importCsv(csvFor({ '/sites/a': 11 }), MAPPING, { t: NOW + 3600, fileName: 'a.csv' }, GE.DEFAULT_SETTINGS);
  assert.strictEqual(r.replaced, true);
  const idx = JSON.parse(env.files['/sites/admin/SiteAssets/' + INDEX_FILE]);
  assert.strictEqual(idx.snapshots.length, 1);
  assert.deepStrictEqual(env.deleted, [`/sites/admin/SiteAssets/admin-center-snap-${NOW}.json`]);
});

test('tenant store: retention keeps the newest 60 snapshots and deletes older files', async () => {
  const { env, store } = tenantEnv();
  const snapshots = Array.from({ length: 60 }, (_, i) => ({ t: NOW - (60 - i) * D, file: `admin-center-snap-${NOW - (60 - i) * D}.json`, sites: 1, bytes: 1 }));
  snapshots.forEach((s) => (env.files['/sites/admin/SiteAssets/' + s.file] = JSON.stringify({ v: 1, u: ['/sites/a'], b: [1], q: [0] })));
  env.files['/sites/admin/SiteAssets/' + INDEX_FILE] = JSON.stringify({ v: 1, snapshots });
  await store.importCsv(csvFor({ '/sites/a': 10 }), MAPPING, { t: NOW, fileName: 'a.csv' }, GE.DEFAULT_SETTINGS);
  const idx = JSON.parse(env.files['/sites/admin/SiteAssets/' + INDEX_FILE]);
  assert.strictEqual(idx.snapshots.length, 60);
  assert.deepStrictEqual(env.deleted, [`/sites/admin/SiteAssets/${snapshots[0].file}`]);
});

test('tenant store: an import costs about a dozen requests however many sites (17,000 here)', async () => {
  const { env, store } = tenantEnv();
  const big = {};
  for (let i = 0; i < 17000; i++) big['/sites/s' + i] = 10 + (i % 40);
  for (let d = 10; d >= 1; d--) {
    const sn = snap(NOW - d * D, big);
    env.files[`/sites/admin/SiteAssets/admin-center-snap-${sn.t}.json`] = JSON.stringify({ v: 1, u: sn.u, b: sn.b, q: sn.q });
  }
  env.files['/sites/admin/SiteAssets/' + INDEX_FILE] = JSON.stringify({ v: 1, snapshots: Array.from({ length: 10 }, (_, k) => ({ t: NOW - (10 - k) * D, file: `admin-center-snap-${NOW - (10 - k) * D}.json`, sites: 17000, bytes: 1 })) });
  env.calls.length = 0;
  const csv = csvFor(Object.assign({}, big, { '/sites/s5': 400 }));
  const r = await store.importCsv(csv, MAPPING, { t: NOW, fileName: 'sites.csv' }, GE.DEFAULT_SETTINGS);
  assert.strictEqual(r.stats.kept, 17000);
  assert.ok(env.calls.length <= 14, 'requests: ' + env.calls.length + '\n' + env.calls.join('\n'));
  assert.ok(r.summary.anomalies.some((a) => a.url.endsWith('/sites/s5')), 'the 400 GB jump is flagged');
  const idxSize = env.files['/sites/admin/SiteAssets/' + INDEX_FILE].length;
  assert.ok(idxSize < 400000, 'index (read by the dashboard) stays small: ' + idxSize);
});

test('tenant store: recalculate re-analyses stored snapshots with new thresholds; empty store is handled', async () => {
  const { store } = tenantEnv();
  assert.strictEqual(await store.recalculate(GE.DEFAULT_SETTINGS), undefined);
  for (let d = 7; d >= 0; d--) await store.importCsv(csvFor({ '/sites/hot': 20 + (7 - d) * 2, '/sites/calm': 100 }), MAPPING, { t: NOW - d * D, fileName: 'a.csv' }, GE.DEFAULT_SETTINGS);
  assert.strictEqual((await store.loadIndex(true)).summary.anomalies.length, 1, '+14 GB (+70%) in a week is flagged by default');
  const strict = await store.recalculate(Object.assign({}, GE.DEFAULT_SETTINGS, { pctPerWeek: 200, hugeGbPerWeek: 500 }));
  assert.strictEqual(strict.anomalies.length, 0);
  assert.strictEqual((await store.loadIndex(true)).summary.anomalies.length, 0, 'recalculated summary is saved');
  const back = await store.recalculate(GE.DEFAULT_SETTINGS);
  assert.strictEqual(back.anomalies.length, 1);
  assert.strictEqual(back.anomalies[0].title, 'hot', 'titles survive a recalculation');
});

test('tenant store: lists libraries, folders (not Forms) and CSV files newest first; reads text', async () => {
  const { env, store } = tenantEnv({ files: { '/sites/admin/Shared Documents/New.CSV': 'a,b' } });
  assert.deepStrictEqual((await store.listLibraries()).map((l) => l.title), ['Documents']);
  assert.deepStrictEqual((await store.listFolders('/a')).map((f) => f.name), ['Storage']);
  const files = await store.listCsvFiles('/sites/admin/Shared Documents');
  assert.deepStrictEqual(files.map((f) => f.name), ['New.CSV', 'old.csv']);
  assert.strictEqual(await store.readCsv('/sites/admin/Shared Documents/New.CSV'), 'a,b');
  const info = await store.getFileInfo('/sites/admin/Shared Documents/New.CSV');
  assert.strictEqual(info.name, 'New.CSV');
});

test('tenant store: file and folder listings are never served from cache (a new CSV must be found)', async () => {
  let n = 0;
  const c = make(async (m, url) => {
    n++;
    return /Files\?/.test(decodeURIComponent(url)) ? json({ value: Array.from({ length: n }, (_, i) => ({ Name: `f${i}.csv`, ServerRelativeUrl: `/a/f${i}.csv`, TimeLastModified: '2026-01-0' + (i + 1) + 'T00:00:00Z', Length: '1' })) }) : json({ value: [] });
  });
  const store = new TenantStore(c, ORIGIN + '/sites/admin');
  assert.strictEqual((await store.listCsvFiles('/a')).length, 1);
  assert.strictEqual((await store.listCsvFiles('/a')).length, 2, 'second listing reflects the new file');
});

test('tenant store: a CSV with the wrong columns explains itself instead of saving nothing silently', async () => {
  const { store } = tenantEnv();
  await assert.rejects(() => store.importCsv('a,b\n1,2\n', { url: 'a', storage: 'b', storageUnit: 'mb', quotaUnit: 'mb', excludeOneDrive: true }, { t: NOW, fileName: 'x.csv' }, GE.DEFAULT_SETTINGS), /No usable site rows/);
});

// ---------------------------------------------------------------- v1.3: activity fix, bulk remove, org-wide, site states
const AA = src('services/AdminApi');

test('activity: ChangeQuery no longer sends Feature, and drops any property SharePoint rejects, then retries', async () => {
  const sent = [];
  const c = make(async (m, url, cfg, o) => {
    const body = JSON.parse(o.body);
    sent.push(Object.keys(body.query));
    if ('Navigation' in body.query) {
      return json({ error: { code: '-1, Microsoft.SharePoint.Client.InvalidClientQueryException', message: { lang: 'en-US', value: "The property 'Navigation' does not exist on type 'SP.ChangeQuery'. Make sure to only use property names that are defined by the type." } } }, 400);
    }
    return json({ d: { results: [{ __metadata: { type: 'SP.ChangeGroup' }, ChangeType: 13, GroupId: 4, Time: '2026-10-01T00:00:00Z' }] } });
  });
  const rows = await new AdminApi(c).getChanges(ORIGIN, 'SITE', 7);
  assert.strictEqual(rows.length, 1);
  assert.strictEqual(sent.length, 2, 'one retry');
  assert.ok(sent.every((k) => k.indexOf('Feature') < 0), 'Feature is never sent');
  assert.ok(sent[1].indexOf('Navigation') < 0 && sent[1].indexOf('ChangeTokenStart') >= 0, 'only the rejected property is dropped');
});

test('activity: other errors are not retried, and the retry loop is bounded', async () => {
  let n = 0;
  const denied = make(async () => { n++; return json({ error: { message: { value: 'Access denied.' } } }, 403); });
  await assert.rejects(() => new AdminApi(denied).getChanges(ORIGIN, 'S', 7), /Access denied/);
  assert.strictEqual(n, 1);
  let m = 0;
  const props = ['Add', 'Update', 'DeleteObject', 'Restore', 'Rename', 'Site'];
  const stubborn = make(async () => { const p = props[m++ % props.length]; return json({ error: { message: { value: `The property '${p}' does not exist on type 'SP.ChangeQuery'.` } } }, 400); });
  await assert.rejects(() => new AdminApi(stubborn).getChanges(ORIGIN, 'S', 7), /does not exist/);
  assert.ok(m <= 5, 'gave up after ' + m + ' attempts');
  assert.strictEqual(AA.unsupportedChangeQueryProperty({ status: 400, message: "400: The property 'Feature' does not exist on type 'SP.ChangeQuery'." }), 'Feature');
  assert.strictEqual(AA.unsupportedChangeQueryProperty({ status: 500, message: "The property 'Feature' does not exist on type 'SP.ChangeQuery'." }), undefined);
});

test('people: matchUsers finds users by e-mail, claims login or account name; reports the rest', () => {
  const users = [
    { id: 1, title: 'Ann', email: 'Ann@Contoso.com', loginName: 'i:0#.f|membership|ann@contoso.com', principalType: 1, isSiteAdmin: false, kind: 'Member' },
    { id: 2, title: 'Guest', email: '', loginName: 'i:0#.f|membership|bob_fabrikam.com#ext#@contoso.onmicrosoft.com', principalType: 1, isSiteAdmin: false, kind: 'Guest' },
    { id: 3, title: 'Everyone', email: '', loginName: 'c:0(.s|true', principalType: 4, isSiteAdmin: false, kind: 'OrgWide' }
  ];
  const r = AA.matchUsers(['ann@contoso.com', 'ANN@contoso.com', 'bob_fabrikam.com#ext#@contoso.onmicrosoft.com', 'c:0(.s|true', 'nobody@x.com'], users);
  assert.deepStrictEqual(r.matched.map((u) => u.id), [1, 2, 3]);
  assert.deepStrictEqual(r.unmatched, ['nobody@x.com']);
  assert.ok(AA.isOrgWideLogin('c:0-.f|rolemanager|spo-grid-all-users/abc') && AA.isOrgWideLogin('c:0(.s|true'));
  assert.ok(!AA.isOrgWideLogin('i:0#.f|membership|a@b.com'));
});

test('people: removing a direct permission deletes the role assignment of that principal', async () => {
  let seen;
  const c = make(async (m, url, cfg, o) => { seen = { url: decodeURIComponent(url), o }; return new Response(null, { status: 204 }); });
  await new AdminApi(c).removeRoleAssignment(ORIGIN + '/sites/a', 17);
  assert.ok(seen.url.endsWith('/sites/a/_api/web/roleassignments/getbyprincipalid(17)'));
  assert.strictEqual(seen.o.headers['X-HTTP-Method'], 'DELETE');
});

test('import: archive values and deleted values are recognised', () => {
  ['FullyArchived', 'RecentlyArchived', 'Reactivating', 'True', 'Archived', '2026-01-02'].forEach((v) => assert.ok(SI.isArchivedValue(v), v));
  ['', 'NotArchived', 'Not Archived', 'none', 'false', '0', 'No', 'null'].forEach((v) => assert.ok(!SI.isArchivedValue(v), v));
  assert.ok(SI.isDeletedValue('2026-01-01') && !SI.isDeletedValue('') && !SI.isDeletedValue('null'));
  const m = SI.detectMapping(['SiteUrl', 'StorageUsed', 'ArchiveStatus', 'TimeDeleted'], [['SiteUrl', 'StorageUsed', 'ArchiveStatus', 'TimeDeleted']]);
  assert.strictEqual(m.archived, 'ArchiveStatus');
  assert.strictEqual(m.includeDeleted, true);
});

test('import: sites are kept as active / archived / deleted; deleted can still be skipped', () => {
  const O = 'https://t.sharepoint.com';
  const rows = [
    ['SiteUrl', 'StorageUsed', 'ArchiveStatus', 'TimeDeleted'],
    [O + '/sites/a', '10', 'NotArchived', ''],
    [O + '/sites/b', '20', 'FullyArchived', ''],
    [O + '/sites/c', '30', '', '2026-09-01'],
    [O + '/sites/d', '40', 'RecentlyArchived', '2026-09-02']
  ];
  const map = { url: 'SiteUrl', storage: 'StorageUsed', storageUnit: 'mb', quotaUnit: 'mb', archived: 'ArchiveStatus', deleted: 'TimeDeleted', includeDeleted: true, excludeOneDrive: true };
  const r = SI.buildSnapshot(rows, map, O, 1);
  assert.deepStrictEqual(r.data.s, [0, 1, 2, 2], 'deleted wins over archived');
  assert.strictEqual(r.stats.kept, 4);
  assert.strictEqual(r.stats.archived, 1);
  assert.strictEqual(r.stats.deleted, 2);
  const skip = SI.buildSnapshot(rows, Object.assign({}, map, { includeDeleted: false }), O, 1);
  assert.deepStrictEqual(skip.data.u, ['/sites/a', '/sites/b']);
  assert.strictEqual(skip.stats.deleted, 2);
});

test('tenant: segments total each state; deleted sites never raise growth alerts', () => {
  const O = 'https://t.sharepoint.com';
  const mk = (t, gbA, gbB, gbC) => ({ t, u: ['/sites/a', '/sites/b', '/sites/c'], b: [gbA, gbB, gbC].map((g) => g * GBYTES), q: [0, 0, 0], s: [0, 1, 2] });
  const snaps = [mk(NOW - 7 * D, 10, 50, 30), mk(NOW, 40, 51, 90)];
  const s = TG.analyzeTenant(snaps, GE.DEFAULT_SETTINGS, {}, O, NOW);
  assert.deepStrictEqual([s.segments.active.sites, s.segments.archived.sites, s.segments.deleted.sites], [1, 1, 1]);
  assert.strictEqual(s.segments.deleted.bytes, 90 * GBYTES);
  assert.strictEqual(s.segments.active.bytes, 40 * GBYTES);
  assert.deepStrictEqual(s.anomalies.map((a) => a.url), [O + '/sites/a'], 'the deleted site grew 60 GB but is not alerted');
  assert.ok(s.largest.every((r) => r.state !== 2));
  assert.strictEqual(s.anomalies[0].state, 0);
  const old = TG.analyzeTenant([{ t: NOW, u: ['/x'], b: [1], q: [0] }], GE.DEFAULT_SETTINGS, {}, O, NOW);
  assert.strictEqual(old.segments.active.sites, 1, 'snapshots without states count as active');
});

// ---------------------------------------------------------------- v1.4: full inventory, tenant dashboard
const CAP = src('services/capacity');

function docIdSearch(total, opts = {}) {
  const calls = [];
  const c = make(async (m, url) => {
    const u = decodeURIComponent(url);
    calls.push(u);
    const qt = /querytext='([^']*)'/.exec(u)[1];
    const after = /IndexDocId>(\d+)/.exec(qt);
    const start = after ? Number(after[1]) : Number((/startrow=(\d+)/.exec(u) || [0, 0])[1]);
    const rows = [];
    for (let id = start + 1; id <= Math.min(total, start + 500); id++) {
      const cells = [{ Key: 'Title', Value: 'S' + id }, { Key: 'Path', Value: ORIGIN + '/sites/s' + id }, { Key: 'WebTemplate', Value: 'GROUP' }];
      if (!opts.noDocId) cells.push({ Key: 'DocId', Value: String(id) });
      rows.push({ Cells: cells });
    }
    return json({ PrimaryQueryResult: { RelevantResults: { TotalRows: total, Table: { Rows: rows } } } });
  });
  return { c, calls };
}

test('inventory: 17,500 sites are all fetched with DocId paging (35 requests, no 5,000 cap)', async () => {
  const { c, calls } = docIdSearch(17500);
  let progress = 0;
  const r = await new SearchApi(c).listSites(ORIGIN, undefined, (n) => (progress = n));
  assert.strictEqual(r.sites.length, 17500);
  assert.strictEqual(r.truncated, false);
  assert.strictEqual(calls.length, 36, 'last short page ends it');
  assert.ok(calls[0].includes("sortlist='[DocId]:ascending'") && calls[1].includes('IndexDocId>500'), calls[1]);
  assert.strictEqual(progress, 17500);
  assert.strictEqual(new Set(r.sites.map((s) => s.url)).size, 17500, 'no duplicates');
});

test('inventory: without DocId it falls back to startrow paging and still gets everything', async () => {
  const { c, calls } = docIdSearch(1200, { noDocId: true });
  const r = await new SearchApi(c).listSites(ORIGIN);
  assert.strictEqual(r.sites.length, 1200);
  assert.ok(calls.some((u) => /startrow=1000/.test(u)), 'used startrow');
});

test('import: template, Teams and last-activity columns are detected and stored compactly', () => {
  const O = 'https://t.sharepoint.com';
  const rows = [
    ['SiteUrl', 'StorageUsed', 'TemplateName', 'IsTeamsConnected', 'LastActivityOn'],
    [O + '/sites/a', '10', 'GROUP#0', 'True', '2026-09-30T10:00:00Z'],
    [O + '/sites/b', '20', 'SITEPAGEPUBLISHING#0', 'False', ''],
    [O + '/sites/c', '30', 'group#0', '1', '/Date(1767225600000)/']
  ];
  const m = SI.detectMapping(rows[0], rows.slice(1));
  assert.deepStrictEqual([m.template, m.teams, m.lastActivity], ['TemplateName', 'IsTeamsConnected', 'LastActivityOn']);
  const r = SI.buildSnapshot(rows, m, O, 1);
  assert.deepStrictEqual(r.data.tpl, ['GROUP#0', 'SITEPAGEPUBLISHING#0']);
  assert.deepStrictEqual(r.data.tp, [0, 1, 0], 'case-insensitive template dictionary');
  assert.deepStrictEqual(r.data.tm, [1, 0, 1]);
  assert.strictEqual(r.data.la[1], 0);
  assert.strictEqual(r.data.la[2], Math.floor(1767225600000 / 86400000));
  const plain = SI.buildSnapshot([['SiteUrl', 'StorageUsed'], [O + '/sites/a', '1']], { url: 'SiteUrl', storage: 'StorageUsed', storageUnit: 'mb', quotaUnit: 'mb', excludeOneDrive: true }, O, 1);
  assert.strictEqual(plain.data.tp, undefined, 'no extra arrays when columns are not mapped');
});

test('tenant dashboard: inventory overview counts, bands, Teams, top 50 (deleted kept apart)', () => {
  const O = 'https://t.sharepoint.com';
  const n = 120;
  const today = Math.floor((NOW * 1000) / 86400000);
  const snap = { t: NOW, u: [], b: [], q: [], s: [], tp: [], tpl: ['GROUP#0', 'SITEPAGEPUBLISHING#0'], tm: [], la: [] };
  for (let i = 0; i < n; i++) {
    snap.u.push('/sites/s' + i);
    snap.b.push((i + 1) * GBYTES);
    snap.q.push(0);
    snap.s.push(i === 119 ? 2 : i % 10 === 0 ? 1 : 0);
    snap.tp.push(i % 3 === 0 ? 1 : 0);
    snap.tm.push(i % 2);
    snap.la.push(i < 5 ? 0 : today - i * 4);
  }
  const typeOf = (t) => (t.indexOf('GROUP') === 0 ? 'Team site (M365 group)' : 'Communication site');
  const o = TG.summarizeInventory(snap, { '/sites/s118': 'Big one' }, O, NOW, typeOf);
  assert.strictEqual(o.sites, 120);
  assert.deepStrictEqual([o.activeSites, o.archivedSites, o.deletedSites], [107, 12, 1]);
  assert.strictEqual(o.deletedBytes, 120 * GBYTES);
  assert.strictEqual(o.top.length, 50);
  assert.strictEqual(o.top[0].url, O + '/sites/s118', 'deleted s119 is not in the top list');
  assert.strictEqual(o.top[0].title, 'Big one');
  assert.strictEqual(o.sizeBands.reduce((s, b) => s + b.count, 0), 119);
  assert.strictEqual(o.sizeBands[0].count, 0);
  assert.strictEqual(o.sizeBands[1].count, 9, '1-10 GB: sites of 1..9 GB');
  assert.strictEqual(o.teamsSites, 59);
  assert.ok(o.byType.length === 2 && o.byType.reduce((s, b) => s + b.count, 0) === 119);
  assert.strictEqual(o.activity[o.activity.length - 1].count, 5, 'unknown activity');
  const bare = TG.summarizeInventory({ t: NOW, u: ['/x'], b: [1], q: [0] }, {}, O, NOW, typeOf);
  assert.strictEqual(bare.teamsSites, undefined);
  assert.strictEqual(bare.byType, undefined);
  assert.strictEqual(bare.activity, undefined);
});

test('tenant dashboard: capacity maths (archived billed separately; deleted optional)', () => {
  const TB = 1099511627776;
  const o = { activeBytes: 400 * TB, archivedBytes: 50 * TB, deletedBytes: 10 * TB };
  const c = CAP.capacityOf(o, 600, true);
  assert.strictEqual(c.usedBytes, 410 * TB);
  assert.strictEqual(c.leftBytes, 190 * TB);
  assert.ok(Math.abs(c.fraction - 410 / 600) < 1e-9);
  assert.strictEqual(CAP.capacityOf(o, 600, false).usedBytes, 400 * TB);
  assert.strictEqual(CAP.capacityOf(o, undefined, true).leftBytes, undefined);
  assert.strictEqual(CAP.formatTB(434.8 * TB), '435 TB');
  assert.strictEqual(CAP.formatTB(18.88 * TB), '18.9 TB');
  assert.strictEqual(CAP.formatTB(0.5 * TB), '0.50 TB');
});

test('tenant store: import stores the overview; capacity is saved and survives later imports', async () => {
  const { env, store } = tenantEnv();
  const csv = 'SiteUrl,Title,StorageUsed,TemplateName,IsTeamsConnected\r\n' + [1, 2, 3].map((i) => `${ORIGIN}/sites/x${i},"X ${i}",${i * GBYTES},GROUP#0,${i === 1 ? 'True' : 'False'}`).join('\r\n');
  const m = SI.detectMapping(parseCsv(csv)[0], parseCsv(csv).slice(1));
  await store.importCsv(csv, m, { t: NOW - 2 * D, fileName: 'a.csv' }, GE.DEFAULT_SETTINGS);
  let idx = await store.loadIndex(true);
  assert.strictEqual(idx.overview.sites, 3);
  assert.strictEqual(idx.overview.teamsSites, 1);
  assert.strictEqual(idx.overview.top[0].title, 'X 3');
  await store.saveCapacity(603.03, false);
  await store.importCsv(csv, m, { t: NOW, fileName: 'b.csv' }, GE.DEFAULT_SETTINGS);
  idx = await store.loadIndex(true);
  assert.strictEqual(idx.capacityTB, 603.03, 'capacity kept across imports');
  assert.strictEqual(idx.countDeleted, false);
  const snapFull = await store.loadLatestSnapshot();
  assert.strictEqual(snapFull.u.length, 3);
  assert.strictEqual(snapFull.titles['/sites/x2'], 'X 2', 'titles travel with the snapshot');
  assert.deepStrictEqual(snapFull.tm, [1, 0, 0]);
  const re = await store.recalculate(GE.DEFAULT_SETTINGS);
  assert.ok(re);
  idx = await store.loadIndex(true);
  assert.strictEqual(idx.overview.top[0].title, 'X 3', 'recalculate rebuilds the overview with titles');
});

// ---------------------------------------------------------------- v1.5: read-only locks
const RO = require(path.join(__dirname, '..', 'src', 'shared', 'readOnlyLocks'));
const { LockService, BANNER_COMPONENT_ID } = src('services/LockService');

const FULL = { id: 1073741829, name: 'Full Control', kind: 5, hidden: false };
const EDIT = { id: 1073741830, name: 'Edit', kind: 6, hidden: false };
const CONTRIB = { id: 1073741827, name: 'Contribute', kind: 3, hidden: false };
const READ = { id: 1073741826, name: 'Read', kind: 2, hidden: false };
const LIMITED = { id: 1073741825, name: 'Limited Access', kind: 1, hidden: true };
const CUSTOM = { id: 1073741930, name: 'Approve only', kind: 0, hidden: false };
const A = (principalId, title, bindings) => ({ principalId, title, login: 'x', principalType: 8, bindings });

test('locks: planner sets edit-capable principals to Read, keeps owners, leaves readers and system levels alone', () => {
  const plan = RO.planReadOnly([
    A(3, 'Owners', [FULL]),
    A(4, 'Members', [EDIT]),
    A(5, 'Visitors', [READ]),
    A(6, 'Approvers', [CUSTOM, READ]),
    A(7, 'Limited', [LIMITED]),
    A(8, 'Contrib', [CONTRIB, LIMITED])
  ], READ.id, 'Read', [3]);
  assert.deepStrictEqual(plan.map((p) => p.principalId), [4, 6, 8]);
  const members = plan[0];
  assert.deepStrictEqual([members.add, members.remove, members.after], [[READ.id], [EDIT.id], ['Read']]);
  assert.deepStrictEqual([plan[1].add, plan[1].remove], [[], [CUSTOM.id]], 'already has Read: only remove the custom level');
  assert.deepStrictEqual(plan[2].remove, [CONTRIB.id], 'Limited Access is never removed');
});

test('locks: restore puts original levels back, removes the Read the lock added, keeps later grants', () => {
  const saved = [{ principalId: 4, title: 'Members', roleDefIds: [EDIT.id] }, { principalId: 5, title: 'Visitors', roleDefIds: [READ.id] }];
  const current = [A(4, 'Members', [READ]), A(5, 'Visitors', [READ]), A(9, 'Added later', [EDIT])];
  const plan = RO.planRestore(saved, current, READ.id);
  assert.deepStrictEqual(plan.map((p) => [p.principalId, p.add, p.remove]), [[4, [EDIT.id], [READ.id]]]);
  const removed = RO.planRestore([{ principalId: 4, title: 'M', roleDefIds: [EDIT.id] }], [], READ.id);
  assert.deepStrictEqual(removed[0].add, [EDIT.id], 'principal removed meanwhile gets its access back');
});

test('locks: banner matching by page path, library view id= parameter, most specific lock, no false prefix match', () => {
  const locks = [
    { id: 'a', scope: 'web', path: '/sites/hr', title: 'HR', message: 'site', at: 1 },
    { id: 'b', scope: 'list', path: '/sites/hr/Shared Documents', title: 'Docs', message: 'lib', at: 1 },
    { id: 'c', scope: 'folder', path: '/sites/hr/Shared Documents/Payroll', title: 'Payroll', message: 'folder', at: 1 }
  ];
  assert.strictEqual(RO.matchLock(locks, '/sites/hr/SitePages/Home.aspx', '').id, 'a');
  assert.strictEqual(RO.matchLock(locks, '/sites/hr/Shared%20Documents/Forms/AllItems.aspx', '').id, 'b');
  assert.strictEqual(RO.matchLock(locks, '/sites/hr/Shared%20Documents/Forms/AllItems.aspx', '?id=%2Fsites%2Fhr%2FShared%20Documents%2FPayroll%2F2026&viewid=1').id, 'c');
  assert.strictEqual(RO.matchLock(locks.slice(2), '/sites/hr/Shared%20Documents/Forms/AllItems.aspx', '?id=%2Fsites%2Fhr%2FShared%20Documents%2FPayrollArchive'), undefined, 'PayrollArchive is not inside Payroll');
  assert.strictEqual(RO.matchLock(locks, '/sites/hrteam/SitePages/x.aspx', ''), undefined, '/sites/hrteam is not /sites/hr');
  assert.strictEqual(RO.matchLock([], '/sites/hr', ''), undefined);
});

// Stateful fake SharePoint: role assignments per object, inheritance, custom actions, files.
function lockEnv(opts = {}) {
  const W = ORIGIN + '/sites/hr';
  const defs = { [FULL.id]: FULL, [EDIT.id]: EDIT, [CONTRIB.id]: CONTRIB, [READ.id]: READ, [LIMITED.id]: LIMITED, [CUSTOM.id]: CUSTOM };
  const env = {
    calls: [],
    files: {},
    actions: [],
    isAdmin: opts.isAdmin !== false,
    objects: {
      web: { unique: true, ra: { 3: [FULL.id], 4: [EDIT.id], 5: [READ.id], 11: [LIMITED.id] } },
      'list:L1': { unique: false, ra: null },
      'list:L2': { unique: true, ra: { 3: [FULL.id], 4: [CONTRIB.id], 12: [EDIT.id] } },
      'item:L1:7': { unique: false, ra: null }
    },
    failOn: opts.failOn
  };
  const titles = { 3: 'HR Owners', 4: 'HR Members', 5: 'HR Visitors', 11: 'Limited user', 12: 'Project team' };
  const parentOf = (k) => (k === 'item:L1:7' ? 'list:L1' : k === 'web' ? null : 'web');
  const effective = (k) => (env.objects[k].unique ? env.objects[k].ra : effective(parentOf(k)));
  const keyOf = (u) => {
    const item = /lists\(guid'([^']+)'\)\/items\((\d+)\)/.exec(u);
    if (item) return `item:${item[1]}:${item[2]}`;
    const list = /lists\(guid'([^']+)'\)/.exec(u);
    if (list) return `list:${list[1]}`;
    return 'web';
  };
  const client = make(async (m, url, cfg, o) => {
    const u = decodeURIComponent(url);
    env.calls.push(m + ' ' + u.replace(W, ''));
    if (env.failOn && env.failOn(u)) return json({ error: { message: { value: 'Boom' } } }, 500);
    const hdr = o.headers || {};
    if (/GetFileByServerRelativeUrl/.test(u)) {
      const p = /\('([^']+)'\)/.exec(u)[1];
      return env.files[p] === undefined ? json({ error: { message: 'File Not Found.' } }, 404) : new Response(env.files[p], { status: 200 });
    }
    if (/Files\/add/.test(u)) {
      const folder = /GetFolderByServerRelativeUrl\('([^']+)'\)/.exec(u)[1];
      if (opts.noAssets && !env.assetsCreated) return json({ error: { message: 'File Not Found.' } }, 404);
      env.files[folder + '/' + /url='([^']+)'/.exec(u)[1]] = o.body;
      return json({});
    }
    if (/EnsureSiteAssetsLibrary/.test(u)) { env.assetsCreated = true; return json({}); }
    if (/ListItemAllFields/.test(u)) return json({ Id: 7, ParentList: { Id: 'L1' } });
    if (/roledefinitions\/getbytype\(2\)/.test(u)) return json({ Id: READ.id, Name: 'Read' });
    if (/AssociatedOwnerGroup/.test(u)) return json({ Id: 3 });
    if (/currentuser/.test(u)) return json({ IsSiteAdmin: env.isAdmin });
    if (/UserCustomActions/.test(u)) {
      const idm = /UserCustomActions\('([^']+)'\)/.exec(u);
      if (m === 'GET') return json({ value: env.actions.filter((a) => a.ClientSideComponentId === BANNER_COMPONENT_ID) });
      if (idm && hdr['X-HTTP-Method'] === 'DELETE') { env.actions = env.actions.filter((a) => a.Id !== idm[1]); return new Response(null, { status: 204 }); }
      if (idm && hdr['X-HTTP-Method'] === 'MERGE') { Object.assign(env.actions.filter((a) => a.Id === idm[1])[0], JSON.parse(o.body)); return new Response(null, { status: 204 }); }
      const b = JSON.parse(o.body); env.actions.push(Object.assign({ Id: 'ca' + env.actions.length }, b)); return json(b);
    }
    const k = keyOf(u);
    const obj = env.objects[k];
    if (/breakroleinheritance/.test(u)) { obj.ra = JSON.parse(JSON.stringify(effective(parentOf(k)))); obj.unique = true; return new Response(null, { status: 200 }); }
    if (/resetroleinheritance/.test(u)) { obj.unique = false; obj.ra = null; return new Response(null, { status: 200 }); }
    const add = /addroleassignment\(principalid=(\d+),roledefid=(\d+)\)/.exec(u);
    if (add) { assert.ok(obj.unique, 'never change inherited permissions'); const r = obj.ra; r[add[1]] = (r[add[1]] || []).filter((x) => x !== +add[2]).concat(+add[2]); return new Response(null, { status: 200 }); }
    const rem = /removeroleassignment\(principalid=(\d+),roledefid=(\d+)\)/.exec(u);
    if (rem) { const r = obj.ra; r[rem[1]] = (r[rem[1]] || []).filter((x) => x !== +rem[2]); if (!r[rem[1]].length) delete r[rem[1]]; return new Response(null, { status: 200 }); }
    if (/\/roleassignments\?/.test(u)) {
      const ra = effective(k);
      return json({ value: Object.keys(ra).map((pid) => ({ PrincipalId: +pid, Member: { Title: titles[pid], LoginName: 'g' + pid, PrincipalType: 8 }, RoleDefinitionBindings: ra[pid].map((id) => ({ Id: id, Name: defs[id].name, RoleTypeKind: defs[id].kind, Hidden: defs[id].hidden })) })) });
    }
    if (/HasUniqueRoleAssignments/.test(u)) return json({ HasUniqueRoleAssignments: obj.unique });
    return json({ error: { message: 'unexpected ' + u } }, 500);
  });
  return { env, svc: new LockService(client), W };
}
const snapshot = (env) => JSON.stringify(Object.keys(env.objects).map((k) => [k, env.objects[k].unique, env.objects[k].ra && Object.keys(env.objects[k].ra).sort().map((p) => [p, env.objects[k].ra[p].slice().sort()])]));

test('locks: locking a site sets members to Read (owners kept), banner registered; unlock restores exactly', async () => {
  const { env, svc, W } = lockEnv();
  const before = snapshot(env);
  const t = { scope: 'web', title: 'HR', path: '/sites/hr' };
  const rec = await svc.lock(W, t, 'Migration in progress', { keepOwners: true, includeUniqueLists: true }, [{ id: 'L2', title: 'Projects' }], 'admin@contoso.com');
  assert.deepStrictEqual(env.objects.web.ra[4], [READ.id], 'members -> Read');
  assert.deepStrictEqual(env.objects.web.ra[3], [FULL.id], 'owners kept');
  assert.deepStrictEqual(env.objects.web.ra[11], [LIMITED.id], 'limited access untouched');
  assert.deepStrictEqual(env.objects['list:L2'].ra[12], [READ.id], 'unique list locked too');
  assert.deepStrictEqual(env.objects['list:L2'].ra[4], [READ.id]);
  assert.strictEqual(env.actions.length, 1);
  const props = JSON.parse(env.actions[0].ClientSideComponentProperties);
  assert.deepStrictEqual(props.locks.map((l) => [l.path, l.message, l.scope]), [['/sites/hr', 'Migration in progress', 'web']]);
  assert.strictEqual(env.actions[0].Location, 'ClientSideExtension.ApplicationCustomizer');
  const stored = JSON.parse(env.files['/sites/hr/SiteAssets/admin-center-locks.json']);
  assert.strictEqual(stored.locks[0].status, 'locked');
  await svc.unlock(W, rec.id);
  assert.strictEqual(snapshot(env), before, 'permissions exactly as before');
  assert.strictEqual(env.actions.length, 0, 'banner removed with the last lock');
  assert.deepStrictEqual(JSON.parse(env.files['/sites/hr/SiteAssets/admin-center-locks.json']).locks, []);
});

test('locks: an inheriting library is given its own permissions to lock, and inherits again on unlock', async () => {
  const { env, svc, W } = lockEnv();
  const rec = await svc.lock(W, { scope: 'list', title: 'Documents', path: '/sites/hr/Shared Documents', listId: 'L1' }, 'Read only', { keepOwners: true, includeUniqueLists: false }, [], 'me');
  assert.strictEqual(env.objects['list:L1'].unique, true);
  assert.deepStrictEqual(env.objects['list:L1'].ra[4], [READ.id]);
  assert.deepStrictEqual(env.objects.web.ra[4], [EDIT.id], 'the site itself is untouched');
  await svc.unlock(W, rec.id);
  assert.strictEqual(env.objects['list:L1'].unique, false, 'inherits again');
});

test('locks: folder lock works on the folder item; two locks share one banner; unlocking one keeps the other', async () => {
  const { env, svc, W } = lockEnv();
  const f = await svc.lock(W, { scope: 'folder', title: 'Payroll', path: '/sites/hr/Shared Documents/Payroll', folderPath: '/sites/hr/Shared Documents/Payroll' }, 'Payroll frozen', { keepOwners: true, includeUniqueLists: false }, [], 'me');
  assert.deepStrictEqual(env.objects['item:L1:7'].ra[4], [READ.id]);
  await svc.lock(W, { scope: 'list', title: 'Projects', path: '/sites/hr/Projects', listId: 'L2' }, 'Projects closed', { keepOwners: true, includeUniqueLists: false }, [], 'me');
  assert.strictEqual(env.actions.length, 1);
  assert.strictEqual(JSON.parse(env.actions[0].ClientSideComponentProperties).locks.length, 2);
  await svc.unlock(W, f.id);
  assert.strictEqual(env.objects['item:L1:7'].unique, false);
  const left = JSON.parse(env.actions[0].ClientSideComponentProperties).locks;
  assert.deepStrictEqual(left.map((l) => l.title), ['Projects']);
  await svc.updateMessage(W, (await svc.loadLocks(W))[0].id, 'New text');
  assert.strictEqual(JSON.parse(env.actions[0].ClientSideComponentProperties).locks[0].message, 'New text');
});

test('locks: owners can only be set to Read by choice; a second lock on the same path is refused', async () => {
  const { env, svc, W } = lockEnv();
  await svc.lock(W, { scope: 'web', title: 'HR', path: '/sites/hr' }, 'm', { keepOwners: false, includeUniqueLists: false }, [], 'me');
  assert.deepStrictEqual(env.objects.web.ra[3], [READ.id], 'owners to Read when not kept');
  await assert.rejects(() => svc.lock(W, { scope: 'web', title: 'HR', path: '/sites/hr/' }, 'm', { keepOwners: true, includeUniqueLists: false }, [], 'me'), /already locked/);
});

test('locks: an interrupted lock is recorded first, so unlock still restores what changed', async () => {
  let n = 0;
  const { env, svc, W } = lockEnv({ failOn: (u) => /removeroleassignment/.test(u) && ++n === 2 });
  const before = snapshot(env);
  await assert.rejects(() => svc.lock(W, { scope: 'web', title: 'HR', path: '/sites/hr' }, 'm', { keepOwners: true, includeUniqueLists: true }, [{ id: 'L2', title: 'Projects' }], 'me'), /Boom/);
  const locks = await svc.loadLocks(W);
  assert.strictEqual(locks.length, 1);
  assert.strictEqual(locks[0].status, 'locking');
  env.failOn = undefined;
  await svc.unlock(W, locks[0].id);
  assert.strictEqual(snapshot(env), before, 'fully restored after a half-applied lock');
});

test('locks: a later grant made while locked survives unlock; Site Assets is created when missing', async () => {
  const { env, svc, W } = lockEnv({ noAssets: true });
  const rec = await svc.lock(W, { scope: 'list', title: 'Projects', path: '/sites/hr/Projects', listId: 'L2' }, 'm', { keepOwners: true, includeUniqueLists: false }, [], 'me');
  assert.ok(env.assetsCreated, 'Site Assets ensured');
  env.objects['list:L2'].ra[20] = [CONTRIB.id];
  await svc.unlock(W, rec.id);
  assert.deepStrictEqual(env.objects['list:L2'].ra[20], [CONTRIB.id], 'grant made by someone else kept');
  assert.deepStrictEqual(env.objects['list:L2'].ra[4], [CONTRIB.id]);
  assert.deepStrictEqual(env.objects['list:L2'].ra[12], [EDIT.id]);
});

test('locks: preview changes nothing and lists who would change', async () => {
  const { env, svc, W } = lockEnv();
  const before = snapshot(env);
  const p = await svc.preview(W, { scope: 'web', title: 'HR', path: '/sites/hr' }, { keepOwners: true, includeUniqueLists: true }, [{ id: 'L2', title: 'Projects' }]);
  assert.strictEqual(snapshot(env), before);
  assert.deepStrictEqual(p.objects.map((o) => [o.object.title, o.changes.map((c) => c.title)]), [['HR', ['HR Members']], ['Projects', ['HR Members', 'Project team']]]);
  assert.ok(!env.calls.some((c) => /^POST/.test(c)), 'no writes in preview');
});

// ---------------------------------------------------------------- Microsoft Graph
const { GraphClient, GraphAccessError, scopesFromToken, isConsentError } = src('core/GraphClient');
const G = src('services/GraphApi');
const { buildSnapshot: buildSnap } = src('services/StorageImport');
const { reportTime, isStaleGuest } = G;

const gres = (body, status = 200, headers = {}) => ({
  ok: status >= 200 && status < 300,
  status,
  statusText: String(status),
  headers: { get: (n) => headers[n] || headers[n.toLowerCase()] || null },
  text: async () => (typeof body === 'string' ? body : JSON.stringify(body))
});
const graphWith = (handler, scopes) => {
  const calls = [];
  let connects = 0;
  const c = new GraphClient(async () => {
    connects++;
    return async (url, method, headers, body) => {
      calls.push(method + ' ' + url);
      return handler(url, method, headers, body);
    };
  }, scopes ? async () => scopes : undefined);
  return { c, calls, connects: () => connects };
};

test('graph: no token is requested until the first Graph call', async () => {
  const g = graphWith(async () => gres({ value: [] }));
  assert.strictEqual(g.connects(), 0);
  await g.c.get('/v1.0/groups');
  assert.strictEqual(g.connects(), 1);
});

test('graph: refuses URLs outside graph.microsoft.com (including a forged nextLink)', async () => {
  const g = graphWith(async () => gres({ value: [1], '@odata.nextLink': 'https://evil.example.com/steal' }));
  await assert.rejects(() => g.c.getAll('/v1.0/users', 100), /outside Microsoft Graph/);
  assert.throws(() => g.c.resolve('https://graph.microsoft.com.evil.com/v1.0/me'), /outside/);
});

test('graph: getAll follows nextLink and stops at maxItems', async () => {
  let n = 0;
  const g = graphWith(async () => {
    n++;
    return gres({ value: [n, n], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/users?$skiptoken=' + n });
  });
  const res = await g.c.getAll('/v1.0/users', 5);
  assert.deepStrictEqual(res.items, [1, 1, 2, 2, 3, 3]);
  assert.strictEqual(res.truncated, true);
});

test('graph: 429 honours Retry-After then succeeds', async () => {
  let n = 0;
  const g = graphWith(async () => (++n === 1 ? gres('', 429, { 'Retry-After': '1' }) : gres({ ok: 1 })));
  const t0 = Date.now();
  assert.deepStrictEqual(await g.c.get('/v1.0/x', { cacheTtlMs: 0 }), { ok: 1 });
  assert.ok(Date.now() - t0 >= 950, 'waited for Retry-After');
  assert.strictEqual(g.c.stats.throttled, 1);
});

test('graph: missing consent becomes a "not approved" GraphAccessError', async () => {
  const c = new GraphClient(async () => async () => {
    throw new Error('AADSTS65001: The user or administrator has not consented to use the application');
  });
  const e = await c.get('/v1.0/me').catch((x) => x);
  assert.ok(e instanceof GraphAccessError && e.notApproved, 'notApproved');
  assert.match(e.message, /Global Administrator/);
  const g = graphWith(async () => gres({ error: { code: 'Authorization_RequestDenied', message: 'Insufficient privileges' } }, 403));
  const e2 = await g.c.get('/v1.0/groups').catch((x) => x);
  assert.ok(e2 instanceof GraphAccessError && !e2.notApproved && e2.status === 403);
  assert.ok(isConsentError('AADSTS65001') && !isConsentError('timeout'));
});

test('graph: scopes are read from the token and broader scopes count', async () => {
  const payload = Buffer.from(JSON.stringify({ scp: 'Reports.Read.All User.ReadWrite.All' })).toString('base64').replace(/=+$/, '').replace(/\+/g, '-').replace(/\//g, '_');
  const scopes = scopesFromToken('h.' + payload + '.s');
  assert.deepStrictEqual(scopes, ['Reports.Read.All', 'User.ReadWrite.All']);
  assert.ok(G.hasScope(scopes, 'reports.read.all'));
  assert.ok(G.hasScope(scopes, 'User.Read.All'), 'User.ReadWrite.All implies User.Read.All');
  assert.ok(!G.hasScope(scopes, 'Group.ReadWrite.All'));
  assert.deepStrictEqual(scopesFromToken('garbage'), []);
  const g = graphWith(async () => gres({}), ['A']);
  assert.deepStrictEqual(await g.c.grantedScopes(), ['A']);
});

test('graph: writes clear the cache and send $ref bodies; ids must be GUIDs', async () => {
  const gid = '11111111-2222-3333-4444-555555555555';
  const uid = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee';
  const bodies = [];
  const g = graphWith(async (url, method, h, body) => {
    bodies.push([method, url, body]);
    return method === 'GET' ? gres({ value: [] }) : gres('', 204);
  });
  const api = new G.GraphApi(g.c);
  await api.getGroupPeople(gid, 'owners');
  await api.addToGroup(gid, 'owners', uid);
  await api.getGroupPeople(gid, 'owners');
  assert.strictEqual(bodies.filter((b) => b[0] === 'GET').length, 2, 'cache dropped after write');
  const post = bodies.find((b) => b[0] === 'POST');
  assert.strictEqual(post[1], `https://graph.microsoft.com/v1.0/groups/${gid}/owners/$ref`);
  assert.deepStrictEqual(JSON.parse(post[2]), { '@odata.id': `https://graph.microsoft.com/v1.0/directoryObjects/${uid}` });
  await api.removeFromGroup(gid, 'members', uid);
  assert.strictEqual(bodies[bodies.length - 1][1], `https://graph.microsoft.com/v1.0/groups/${gid}/members/${uid}/$ref`);
  await assert.rejects(() => api.removeFromGroup(gid, 'members', '../../users'), /Not a valid id/);
});

test('graph: usage report JSON and CSV give the same snapshot; concealed rows are counted', async () => {
  const jsonBody = JSON.stringify({ value: [
    { reportRefreshDate: '2026-10-17', siteUrl: ORIGIN + '/sites/hr', storageUsedInBytes: 2147483648, storageAllocatedInBytes: 27487790694400, isDeleted: false, lastActivityDate: '2026-10-15', rootWebTemplate: 'Group', ownerDisplayName: 'HR', fileCount: 10 },
    { reportRefreshDate: '2026-10-17', siteUrl: ORIGIN + '/sites/old', storageUsedInBytes: 1024, storageAllocatedInBytes: 1048576, isDeleted: true, lastActivityDate: '', rootWebTemplate: 'Team Site' },
    { reportRefreshDate: '2026-10-17', siteUrl: '', storageUsedInBytes: 5 }
  ] });
  const csvBody = '﻿Report Refresh Date,Site Id,Site URL,Owner Display Name,Is Deleted,Last Activity Date,File Count,Active File Count,Page View Count,Visited Page Count,Storage Used (Byte),Storage Allocated (Byte),Root Web Template,Owner Principal Name,Report Period\n' +
    `2026-10-17,x,${ORIGIN}/sites/hr,HR,False,2026-10-15,10,1,1,1,2147483648,27487790694400,Group,hr@x,7\n` +
    `2026-10-17,y,${ORIGIN}/sites/old,,True,,0,0,0,0,1024,1048576,Team Site,,7\n` +
    '2026-10-17,z,,,False,,0,0,0,0,5,5,Group,,7\n';
  const a = G.usageTable(G.reportRecords(jsonBody));
  const b = G.usageTable(G.reportRecords(csvBody));
  assert.deepStrictEqual(a.rows.map((r) => r.slice(0, 6)), b.rows.map((r) => r.slice(0, 6)));
  assert.strictEqual(a.sites, 2);
  assert.strictEqual(a.concealed, 1);
  assert.strictEqual(a.refreshDate, '2026-10-17');
  const snap = buildSnap(a.rows, G.USAGE_MAPPING, ORIGIN, 1000);
  assert.deepStrictEqual(snap.data.u, ['/sites/hr', '/sites/old']);
  assert.deepStrictEqual(snap.data.b, [2147483648, 1024]);
  assert.deepStrictEqual(snap.data.s, [0, 2], 'deleted kept as deleted');
  assert.strictEqual(snap.data.q[0], 0 + Math.round((2147483648 / 27487790694400) * 1000));
});

test('graph: report falls back to the v1.0 CSV when the JSON format is rejected', async () => {
  const g = graphWith(async (url) => (/\/beta\//.test(url) ? gres({ error: { code: 'BadRequest', message: 'format' } }, 400) : gres(`Report Refresh Date,Site URL,Storage Used (Byte)\n2026-10-17,${ORIGIN}/sites/a,7\n`)));
  const t = await new G.GraphApi(g.c).siteUsage('D7');
  assert.strictEqual(t.sites, 1);
  assert.ok(g.calls.some((c) => /v1\.0\/reports\/getSharePointSiteUsageDetail\(period='D7'\)$/.test(c)));
  const denied = graphWith(async () => gres({ error: { code: 'Forbidden', message: 'no' } }, 403));
  await assert.rejects(() => new G.GraphApi(denied.c).siteUsage('D7'), (e) => e.status === 403 && denied.calls.length === 1);
});

test('graph: trends keep only the "All" series and sort by date', () => {
  const recs = G.reportRecords(JSON.stringify({ value: [
    { reportDate: '2026-10-02', siteType: 'All', storageUsedInBytes: 20 },
    { reportDate: '2026-10-01', siteType: 'All', storageUsedInBytes: 10 },
    { reportDate: '2026-10-01', siteType: 'Team', storageUsedInBytes: 3 }
  ] }));
  assert.deepStrictEqual(G.trendPoints(recs, ['storageusedinbytes']), [{ date: '2026-10-01', value: 10 }, { date: '2026-10-02', value: 20 }]);
  const counts = G.reportRecords('Report Refresh Date,Total,Active,Report Date,Report Period\n2026-10-17,100,40,2026-10-16,180\n');
  assert.deepStrictEqual(G.trendPoints(counts, ['total'], ['active']), [{ date: '2026-10-16', value: 100, value2: 40 }]);
});

test('graph: ownerless counting ignores non-user owners; guests fall back without sign-in data', async () => {
  const grp = G.toGroup({ id: 'g', displayName: 'G', resourceProvisioningOptions: ['Team'], owners: [{ '@odata.type': '#microsoft.graph.servicePrincipal', id: 's' }] });
  assert.strictEqual(grp.ownerCount, 0);
  assert.ok(grp.isTeam);
  const g = graphWith(async (url) => (/signInActivity/.test(url) ? gres({ error: { code: 'Authorization_RequestDenied', message: 'AuditLog' } }, 403) : gres({ value: [{ id: '1', displayName: 'Ann', createdDateTime: '2020-01-01T00:00:00Z', externalUserState: 'PendingAcceptance' }] })));
  const res = await new G.GraphApi(g.c).listGuests();
  assert.strictEqual(res.signInKnown, false);
  assert.strictEqual(res.guests.length, 1);
  assert.ok(isStaleGuest(res.guests[0], false));
  const recent = G.toGuest({ id: '2', createdDateTime: new Date().toISOString(), signInActivity: { lastSignInDateTime: '2019-01-01T00:00:00Z', lastNonInteractiveSignInDateTime: new Date().toISOString() } });
  assert.ok(!isStaleGuest(recent, true), 'latest of the sign-in dates counts');
});

test('graph: report snapshot time is noon UTC on the refresh date, never in the future', () => {
  const now = Date.parse('2026-10-19T08:00:00Z') / 1000;
  assert.strictEqual(reportTime('2026-10-17', now), Date.parse('2026-10-17T12:00:00Z') / 1000);
  assert.strictEqual(reportTime('2026-10-19', now), now);
  assert.strictEqual(reportTime(undefined, now), now);
});

// ---------------------------------------------------------------- grant access by URL
const AR = src('services/AccessResolver');

test('access url: plain paths, views, forms, Office links, access denied pages', () => {
  const P = (u) => AR.parseAccessUrl(u, ORIGIN);
  let r = P(ORIGIN + '/sites/fin/proj/Shared%20Documents/Budgets/2026.xlsx?web=1');
  assert.strictEqual(r.path, '/sites/fin/proj/Shared Documents/Budgets/2026.xlsx');
  r = P(ORIGIN + '/sites/fin/proj/Shared%20Documents/Forms/AllItems.aspx?id=%2Fsites%2Ffin%2Fproj%2FShared%20Documents%2FBudgets&viewid=abc');
  assert.strictEqual(r.path, '/sites/fin/proj/Shared Documents/Budgets');
  assert.ok(!r.listPage);
  r = P(ORIGIN + '/sites/fin/proj/Shared%20Documents/Forms/AllItems.aspx');
  assert.strictEqual(r.path, '/sites/fin/proj/Shared Documents');
  assert.ok(r.listPage);
  r = P(ORIGIN + '/sites/fin/Lists/Tasks/DispForm.aspx?ID=5&Source=x');
  assert.deepStrictEqual([r.path, r.itemId, r.listPage], ['/sites/fin/Lists/Tasks', 5, true]);
  r = P(ORIGIN + '/sites/fin/Lists/Tasks/AllItems.aspx');
  assert.deepStrictEqual([r.path, r.listPage], ['/sites/fin/Lists/Tasks', true]);
  r = P(ORIGIN + '/sites/fin/SitePages/Home.aspx');
  assert.strictEqual(r.path, '/sites/fin/SitePages/Home.aspx');
  assert.ok(!r.listPage);
  r = P(ORIGIN + '/:x:/r/sites/fin/proj/Shared%20Documents/Budgets/2026.xlsx?d=w2c1d3e4f5a6b7c8d9e0f1a2b3c4d5e6f&csf=1');
  assert.strictEqual(r.fileId, '2c1d3e4f-5a6b-7c8d-9e0f-1a2b3c4d5e6f');
  r = P(ORIGIN + '/sites/fin/proj/_layouts/15/Doc.aspx?sourcedoc=%7B2C1D3E4F-5A6B-7C8D-9E0F-1A2B3C4D5E6F%7D&file=2026.xlsx&action=default');
  assert.deepStrictEqual([r.path, r.fileId], ['/sites/fin/proj', '2c1d3e4f-5a6b-7c8d-9e0f-1a2b3c4d5e6f']);
  r = P(ORIGIN + '/sites/fin/_layouts/15/AccessDenied.aspx?Source=' + encodeURIComponent(ORIGIN + '/sites/fin/proj/Shared Documents/Budgets/2026.xlsx') + '&correlation=1&Type=item&name=%7Baaaa1111-0000-0000-0000-000000000001%7D&listItemId=11');
  assert.strictEqual(r.path, '/sites/fin/proj/Shared Documents/Budgets/2026.xlsx');
  assert.strictEqual(r.itemId, 11);
  assert.ok(/Access denied/.test(r.notes.join(' ')));
  // Access denied page that wraps an Office link.
  r = P(ORIGIN + '/sites/fin/_layouts/15/AccessDenied.aspx?Source=' + encodeURIComponent(ORIGIN + '/sites/fin/proj/_layouts/15/Doc.aspx?sourcedoc={2C1D3E4F-5A6B-7C8D-9E0F-1A2B3C4D5E6F}&file=a.docx'));
  assert.strictEqual(r.fileId, '2c1d3e4f-5a6b-7c8d-9e0f-1a2b3c4d5e6f');
  r = P(ORIGIN + '/:w:/s/fin/EabcDEFtoken?e=x');
  assert.ok(r.sharingLink);
  assert.strictEqual(P('/sites/fin').url, ORIGIN + '/sites/fin');
  assert.throws(() => P('not a url'), /full https/);
});

test('access: ManagePermissions bit is read from EffectiveBasePermissions', () => {
  assert.ok(AR.canManagePermissions({ Low: '4294967295', High: '2147483647' }));
  assert.ok(AR.canManagePermissions({ Low: String(Math.pow(2, 24) + 1), High: '0' }));
  assert.ok(!AR.canManagePermissions({ Low: '1011030767', High: '432' }), 'Contribute cannot manage permissions');
});

function accessEnv(opts = {}) {
  const env = { calls: [], posts: [] };
  const FIN = ORIGIN + '/sites/fin';
  const PROJ = FIN + '/proj';
  const L1 = 'aaaa1111-0000-0000-0000-000000000001';
  const L2 = 'aaaa2222-0000-0000-0000-000000000002';
  const MANAGE = { Low: '4294967295', High: '2147483647' };
  const READ = { Low: '138612833', High: '176' };
  const webs = {
    [FIN]: { Title: 'Finance', ServerRelativeUrl: '/sites/fin', HasUniqueRoleAssignments: true, parent: null },
    [PROJ]: { Title: 'Projects', ServerRelativeUrl: '/sites/fin/proj', HasUniqueRoleAssignments: false, parent: '/sites/fin' }
  };
  const lists = {
    [L1]: { web: PROJ, Id: L1, Title: 'Documents', BaseType: 1, HasUniqueRoleAssignments: false, root: '/sites/fin/proj/Shared Documents' },
    [L2]: { web: FIN, Id: L2, Title: 'Tasks', BaseType: 0, HasUniqueRoleAssignments: true, root: '/sites/fin/Lists/Tasks' }
  };
  const items = {
    '/sites/fin/proj/Shared Documents/Budgets': { Id: 10, list: L1, FileSystemObjectType: 1, FileLeafRef: 'Budgets', HasUniqueRoleAssignments: true },
    '/sites/fin/proj/Shared Documents/Budgets/2026': { Id: 12, list: L1, FileSystemObjectType: 1, FileLeafRef: '2026', HasUniqueRoleAssignments: false },
    '/sites/fin/proj/Shared Documents/Budgets/2026/q1.xlsx': { Id: 11, list: L1, FileSystemObjectType: 0, FileLeafRef: 'q1.xlsx', HasUniqueRoleAssignments: false, UniqueId: '2c1d3e4f-5a6b-7c8d-9e0f-1a2b3c4d5e6f' },
    '/sites/fin/Lists/Tasks/5_.000': { Id: 5, list: L2, FileSystemObjectType: 0, FileLeafRef: '5_.000', Title: 'Close books', HasUniqueRoleAssignments: false }
  };
  const ra = { 'item:10': [{ PrincipalId: 7, Member: { Title: 'Budget owners', LoginName: 'Budget owners', PrincipalType: 8 }, RoleDefinitionBindings: [{ Name: 'Edit', RoleTypeKind: 6 }] }, { PrincipalId: 8, Member: { Title: 'Readers', LoginName: 'Readers', PrincipalType: 8 }, RoleDefinitionBindings: [{ Name: 'Read', RoleTypeKind: 2 }] }] };
  const itemJson = (path, it) => ({ Id: it.Id, FileLeafRef: it.FileLeafRef, Title: it.Title, FileRef: path, FileSystemObjectType: it.FileSystemObjectType, HasUniqueRoleAssignments: it.HasUniqueRoleAssignments, EffectiveBasePermissions: opts.readOnlyItems ? READ : MANAGE, ParentList: { Id: it.list, Title: lists[it.list].Title, BaseType: lists[it.list].BaseType } });
  const listJson = (l) => ({ Id: l.Id, Title: l.Title, BaseType: l.BaseType, HasUniqueRoleAssignments: l.HasUniqueRoleAssignments, EffectiveBasePermissions: MANAGE, RootFolder: { ServerRelativeUrl: l.root } });
  const pOf = (u) => { const m = /@p='([^']*)'/.exec(u); return m ? m[1].replace(/''/g, "'") : ''; };
  const client = make(async (m, url, cfg, o) => {
    const u = decodeURIComponent(url);
    env.calls.push(m + ' ' + u.replace(ORIGIN, ''));
    const webOf = Object.keys(webs).sort((a, b) => b.length - a.length).find((w) => u.indexOf(w + '/_api/') === 0);
    if (/GetWebUrlFromPageUrl/.test(u)) {
      if (opts.noWebUrlApi) return json({ error: { message: { value: 'nope' } } }, 500);
      const page = JSON.parse(o.body).pageFullUrl;
      const w = Object.keys(webs).sort((a, b) => b.length - a.length).find((x) => decodeURIComponent(page).toLowerCase().indexOf(x.toLowerCase()) === 0);
      return json({ value: w || ORIGIN });
    }
    if (m === 'POST' && /breakroleinheritance|addroleassignment/.test(u)) { env.posts.push(u.replace(ORIGIN, '')); return json(undefined, 200); }
    if (opts.denyWeb && webOf === opts.denyWeb) return json({ error: { message: { value: 'Access denied.' } } }, 403);
    if (/\/_api\/web\?\$select=Url$/.test(u)) {
      const base = u.replace(/\/_api\/web.*$/, '');
      if (opts.denyWeb && base.toLowerCase().indexOf(opts.denyWeb.toLowerCase()) === 0) return json({ error: { message: { value: 'Access denied.' } } }, 403);
      const w = Object.keys(webs).sort((a, b) => b.length - a.length).find((x) => base.toLowerCase().indexOf(x.toLowerCase()) === 0);
      return w ? json({ Url: w }) : json({ Url: ORIGIN });
    }
    if (webOf && /\/_api\/web\?\$select=Title/.test(u)) {
      const w = webs[webOf];
      return json({ Title: w.Title, Url: webOf, ServerRelativeUrl: w.ServerRelativeUrl, HasUniqueRoleAssignments: w.HasUniqueRoleAssignments, EffectiveBasePermissions: MANAGE, ParentWeb: w.parent ? { ServerRelativeUrl: w.parent } : null });
    }
    const byPath = /Get(File|Folder)ByServerRelativePath\(decodedurl=@p\)\/ListItemAllFields/.exec(u);
    if (byPath) {
      const path = pOf(u);
      const it = items[path];
      if (!it) return json({ error: { message: { value: 'File Not Found.' } } }, 404);
      const isFolder = it.FileSystemObjectType === 1;
      if ((byPath[1] === 'Folder') !== isFolder) return json({ error: { message: { value: 'Not found' } } }, 404);
      return json(itemJson(path, it));
    }
    const byId = /GetFileById\('([^']+)'\)/.exec(u);
    if (byId) {
      const path = Object.keys(items).find((k) => items[k].UniqueId === byId[1]);
      return path ? json(itemJson(path, items[path])) : json({ error: { message: { value: 'nf' } } }, 404);
    }
    if (/GetList\(@p\)/.test(u)) {
      const l = Object.values(lists).find((x) => x.root.toLowerCase() === pOf(u).toLowerCase());
      return l ? json(listJson(l)) : json({ error: { message: { value: 'List does not exist' } } }, 404);
    }
    const it = /lists\(guid'([^']+)'\)\/items\((\d+)\)\?/.exec(u);
    if (it) {
      const path = Object.keys(items).find((k) => items[k].list === it[1] && items[k].Id === Number(it[2]));
      return json(itemJson(path, items[path]));
    }
    const ras = /lists\(guid'([^']+)'\)\/items\((\d+)\)\/roleassignments/.exec(u);
    if (ras) return json({ value: ra['item:' + ras[2]] || [] });
    const li = /lists\(guid'([^']+)'\)\?/.exec(u);
    if (li) return json(listJson(lists[li[1]]));
    if (/roledefinitions\?/.test(u)) return json({ value: [{ Id: 1, Name: 'Full Control', Order: 1 }, { Id: 2, Name: 'Limited Access', RoleTypeKind: 1, Hidden: true, Order: 160 }, { Id: 3, Name: 'Edit', Order: 48 }, { Id: 4, Name: 'Read', Order: 128, Description: 'Can view' }] });
    return json({ error: { message: { value: 'no route ' + u } } }, 404);
  });
  return { env, client, resolver: new AR.AccessResolver(client, FIN), L1, FIN, PROJ };
}

test('access: a file in a subsite resolves with its full chain and permission source', async () => {
  const { resolver } = accessEnv();
  const r = await resolver.resolve(ORIGIN + '/sites/fin/proj/Shared%20Documents/Budgets/2026/q1.xlsx');
  assert.deepStrictEqual(r.chain.map((o) => [o.kind, o.title, o.hasUnique]), [['site', 'Finance', true], ['web', 'Projects', false], ['library', 'Documents', false], ['folder', 'Budgets', true], ['folder', '2026', false], ['file', 'q1.xlsx', false]]);
  assert.strictEqual(r.target.kind, 'file');
  assert.strictEqual(r.source.title, 'Budgets', 'inherits from the Budgets folder');
  assert.ok(r.target.api.endsWith("/sites/fin/proj/_api/web/lists(guid'aaaa1111-0000-0000-0000-000000000001')/items(11)"));
});

test('access: Access denied page and Office links resolve to the exact file', async () => {
  const { resolver } = accessEnv();
  const denied = ORIGIN + '/sites/fin/_layouts/15/AccessDenied.aspx?Source=' + encodeURIComponent(ORIGIN + '/sites/fin/proj/Shared Documents/Budgets/2026/q1.xlsx') + '&correlation=x&Type=item&name=%7Baaaa1111-0000-0000-0000-000000000001%7D&listItemId=11';
  const a = await resolver.resolve(denied);
  assert.strictEqual(a.target.title, 'q1.xlsx');
  const b = await resolver.resolve(ORIGIN + '/:x:/r/sites/fin/proj/Shared%20Documents/Budgets/2026/q1.xlsx?d=w2c1d3e4f5a6b7c8d9e0f1a2b3c4d5e6f');
  assert.strictEqual(b.target.itemId, 11);
  const c = await resolver.resolve(ORIGIN + '/sites/fin/proj/Shared%20Documents/Forms/AllItems.aspx?id=%2Fsites%2Ffin%2Fproj%2FShared%20Documents%2FBudgets');
  assert.deepStrictEqual([c.target.kind, c.target.title, c.source.title], ['folder', 'Budgets', 'Budgets']);
  const d = await resolver.resolve(ORIGIN + '/sites/fin/Lists/Tasks/DispForm.aspx?ID=5');
  assert.deepStrictEqual([d.target.kind, d.target.title, d.source.kind], ['item', 'Close books', 'list']);
  const e = await resolver.resolve(ORIGIN + '/sites/fin/proj/Shared%20Documents');
  assert.deepStrictEqual([e.target.kind, e.source.kind], ['library', 'site']);
  const f = await resolver.resolve(ORIGIN + '/sites/fin/proj');
  assert.deepStrictEqual([f.target.kind, f.target.title, f.source.title], ['web', 'Projects', 'Finance']);
});

test('access: a moved or deleted file resolves to the nearest folder that exists', async () => {
  const { resolver } = accessEnv();
  const r = await resolver.resolve(ORIGIN + '/sites/fin/proj/Shared%20Documents/Budgets/2026/old-name.xlsx');
  assert.strictEqual(r.target.title, '2026');
  assert.ok(/nearest parent/.test(r.notes.join(' ')));
});

test('access: works without GetWebUrlFromPageUrl by probing, and reports a site you cannot open', async () => {
  const a = accessEnv({ noWebUrlApi: true });
  const r = await a.resolver.resolve(ORIGIN + '/sites/fin/proj/Shared%20Documents/Budgets/2026/q1.xlsx');
  assert.strictEqual(r.target.title, 'q1.xlsx');
  const b = accessEnv({ noWebUrlApi: true, denyWeb: ORIGIN + '/sites/fin/proj' });
  const d = await b.resolver.resolve(ORIGIN + '/sites/fin/proj/Shared%20Documents/Budgets/2026/q1.xlsx');
  assert.strictEqual(d.target.accessible, false);
  assert.strictEqual(d.target.path, '/sites/fin/proj');
  assert.ok(/site collection administrator/.test(d.notes.join(' ')));
});

test('access: grant breaks inheritance only when asked, then adds the role', async () => {
  const { resolver, env } = accessEnv();
  const r = await resolver.resolve(ORIGIN + '/sites/fin/proj/Shared%20Documents/Budgets/2026/q1.xlsx');
  await assert.rejects(() => resolver.grant(r.target, 42, 3, false), /inherits its permissions/);
  assert.strictEqual(env.posts.length, 0, 'nothing changed when refused');
  await resolver.grant(r.target, 42, 3, true);
  assert.deepStrictEqual(env.posts.map((p) => p.replace(/^.*items\(11\)\//, '')), ['breakroleinheritance(copyRoleAssignments=true,clearSubscopes=false)', 'roleassignments/addroleassignment(principalid=42,roledefid=3)']);
  env.posts.length = 0;
  await resolver.grant(r.source, 42, 4, false);
  assert.deepStrictEqual(env.posts.map((p) => p.replace(/^.*items\(10\)\//, '')), ['roleassignments/addroleassignment(principalid=42,roledefid=4)'], 'source folder: no inheritance break');
  const roles = await resolver.roleDefinitions(ORIGIN + '/sites/fin/proj');
  assert.deepStrictEqual(roles.map((x) => x.name), ['Full Control', 'Edit', 'Read'], 'limited access hidden, ordered');
  const as = await resolver.assignments(r.source);
  assert.deepStrictEqual(as.map((x) => [x.title, x.principalType, x.roles.join()]), [['Budget owners', 8, 'Edit'], ['Readers', 8, 'Read']]);
});

test('access: without Manage Permissions the object is marked so', async () => {
  const { resolver } = accessEnv({ readOnlyItems: true });
  const r = await resolver.resolve(ORIGIN + '/sites/fin/proj/Shared%20Documents/Budgets/2026/q1.xlsx');
  assert.strictEqual(r.target.canManage, false);
  assert.strictEqual(r.chain[0].canManage, true);
});

// ---------------------------------------------------------------- create site
const SC = src('services/SiteCreator');

test('create site: URL names, validation and PowerShell commands', () => {
  assert.strictEqual(SC.urlNameFromTitle('Finance – Région Ouest 2026!'), 'FinanceRgionOuest2026'.replace('Rgion', 'Region'));
  assert.ok(SC.validAlias('fin-2026_x') && !SC.validAlias('-bad') && !SC.validAlias('has space') && !SC.validAlias(''));
  const t = SC.BUILT_IN_TEMPLATES.find((x) => x.key === 'cls-sts0');
  const ps = SC.powerShellFor({ template: t, title: "Bob's site", managedPath: 'sites', alias: 'bob', description: '', lcid: 1033, owner: '', isPublic: false }, ORIGIN, 'me@contoso.com');
  assert.ok(ps.includes("New-SPOSite -Url 'https://contoso.sharepoint.com/sites/bob' -Title 'Bob''s site' -Owner 'me@contoso.com' -Template 'STS#0' -LocaleId 1033"), ps);
  assert.ok(ps.includes('contoso-admin.sharepoint.com'));
  const g = SC.powerShellFor({ template: SC.BUILT_IN_TEMPLATES.find((x) => x.route === 'group'), title: 'T', managedPath: 'teams', alias: 't1', description: '', lcid: 1033, owner: 'o@x.com', isPublic: true, hubId: 'h' }, ORIGIN, '');
  assert.ok(/New-PnPSite -Type TeamSite -Title 'T' -Alias 't1' -IsPublic:\$true -Lcid 1033 -Owners 'o@x.com'/.test(g), g);
});

test('create site: communication / group requests, templates and availability', async () => {
  const posts = [];
  let status = 0;
  const client = make(async (m, url, cfg, o) => {
    const u = decodeURIComponent(url);
    if (/GetSiteDesigns/.test(u)) return json({ value: [{ Id: 'dddd0000-0000-0000-0000-000000000001', Title: 'Project hub', WebTemplate: '68' }, { Id: 'dddd0000-0000-0000-0000-000000000002', Title: 'Dept team', WebTemplate: '64' }, { Id: 'x', Title: 'Odd', WebTemplate: '99' }] });
    if (/SPSiteManager\/status/.test(u)) return json({ SiteStatus: status });
    if (/GetValidSiteUrlFromAlias/.test(u)) return json({ value: ORIGIN + '/teams/fin2' });
    if (/SPSiteManager\/create/.test(u)) { posts.push(['spsite', JSON.parse(o.body)]); return json({ SiteId: 'x', SiteStatus: 2, SiteUrl: ORIGIN + '/sites/fin' }); }
    if (/CreateGroupEx/.test(u)) { posts.push(['group', JSON.parse(o.body)]); return json({ GroupId: 'gggg0000-0000-0000-0000-000000000001', SiteStatus: 1, SiteUrl: '' }); }
    if (/GetSiteStatus/.test(u)) return json({ SiteStatus: 2, SiteUrl: ORIGIN + '/teams/fin' });
    if (/JoinHubSite|AddSiteDesignTaskToCurrentWeb/.test(u)) { posts.push(['after', u.replace(ORIGIN, '')]); return json(undefined, 200); }
    return json({ error: { message: { value: 'no route ' + u } } }, 404);
  });
  const c = new SC.SiteCreator(client, ORIGIN + '/sites/it');
  const all = await c.templates();
  assert.deepStrictEqual(all.filter((t) => t.group === 'Your organisation').map((t) => [t.title, t.route, t.webTemplate]), [['Project hub', 'spsite', 'SITEPAGEPUBLISHING#0'], ['Dept team', 'group', 'GROUP#0']]);
  const showcase = all.find((t) => t.key === 'comm-showcase');
  const req = { template: showcase, title: 'Finance', managedPath: 'sites', alias: 'fin', description: 'd', lcid: 1036, owner: 'boss@contoso.com', isPublic: false, hubId: 'hhhh' };
  assert.deepStrictEqual(await c.checkAvailable(req), { ok: true, message: ORIGIN + '/sites/fin is available.', url: ORIGIN + '/sites/fin' });
  status = 2;
  assert.strictEqual((await c.checkAvailable(req)).ok, false);
  const res = await c.create(req);
  assert.deepStrictEqual(posts[0], ['spsite', { request: { Title: 'Finance', Url: ORIGIN + '/sites/fin', Lcid: 1036, Description: 'd', WebTemplate: 'SITEPAGEPUBLISHING#0', ShareByEmailEnabled: false, SiteDesignId: '6142d2a0-63a5-4ba0-aede-d9fefca2c767', Owner: 'boss@contoso.com' } }]);
  assert.strictEqual(res.status, 2);
  assert.deepStrictEqual(await c.finish(req, res), ['Joined the hub.']);
  assert.ok(posts.some((p) => p[0] === 'after' && /\/sites\/fin\/_api\/site\/JoinHubSite\('hhhh'\)/.test(p[1])));
  // Group site with an organisation template: alias taken suggestion, then create + status + template.
  const dept = all.find((t) => t.title === 'Dept team');
  const g = { template: dept, title: 'Fin', managedPath: 'teams', alias: 'fin', description: '', lcid: 1033, owner: '', isPublic: true };
  const avail = await c.checkAvailable(g);
  assert.deepStrictEqual([avail.ok, avail.suggestion], [false, 'fin2']);
  const gr = await c.create(g);
  assert.deepStrictEqual(posts.find((p) => p[0] === 'group')[1], { displayName: 'Fin', alias: 'fin', isPublic: true, optionalParams: { Description: '', CreationOptions: ['SPSiteLanguage:1033'] } });
  assert.strictEqual(gr.status, 1);
  assert.strictEqual(await c.refreshStatus(gr), 2);
  assert.strictEqual(gr.url, ORIGIN + '/teams/fin');
  const done = await c.finish(g, gr);
  assert.ok(/Applying "Dept team"/.test(done[0]));
  await assert.rejects(() => c.create({ ...g, template: SC.BUILT_IN_TEMPLATES.find((x) => x.route === 'powershell') }), /PowerShell/);
});

// ---------------------------------------------------------------- sites & M365 groups
const SGX = src('services/siteGroupsExport');
const { realGuid } = src('services/SearchApi');

test('sites & groups: search GroupId / RelatedGroupId are read; empty GUIDs ignored', async () => {
  assert.strictEqual(realGuid('{EE000000-0000-0000-0000-00000000ABCD}'), 'ee000000-0000-0000-0000-00000000abcd');
  assert.strictEqual(realGuid('00000000-0000-0000-0000-000000000000'), undefined);
  assert.strictEqual(realGuid(''), undefined);
  const c = make(async () => json({ d: { query: { PrimaryQueryResult: { RelevantResults: { TotalRows: 2, Table: { Rows: { results: [
    { Cells: { results: [{ Key: 'Title', Value: 'Team' }, { Key: 'Path', Value: ORIGIN + '/sites/team' }, { Key: 'WebTemplate', Value: 'GROUP' }, { Key: 'GroupId', Value: 'ee000000-0000-0000-0000-000000000001' }, { Key: 'DocId', Value: '1' }] } },
    { Cells: { results: [{ Key: 'Title', Value: 'Chan' }, { Key: 'Path', Value: ORIGIN + '/sites/team-chan' }, { Key: 'WebTemplate', Value: 'TEAMCHANNEL' }, { Key: 'GroupId', Value: '00000000-0000-0000-0000-000000000000' }, { Key: 'RelatedGroupId', Value: 'ee000000-0000-0000-0000-000000000001' }, { Key: 'DocId', Value: '2' }] } }
  ] } } } } } } }));
  const r = await new SearchApi(c).listSites(ORIGIN + '/sites/it');
  assert.deepStrictEqual(r.sites.map((x) => [x.groupConnected, x.groupId, x.relatedGroupId]), [[true, 'ee000000-0000-0000-0000-000000000001', undefined], [false, undefined, 'ee000000-0000-0000-0000-000000000001']]);
});

const gid = (n) => 'ee000000-0000-0000-0000-' + String(n).padStart(12, '0');
const person = (n, extra) => Object.assign({ '@odata.type': '#microsoft.graph.user', id: 'aaaaaaaa-0000-0000-0000-' + String(n).padStart(12, '0'), displayName: 'User ' + n, mail: 'u' + n + '@contoso.com', userType: 'Member' }, extra || {});

test('sites & groups: owners and members of many groups are read 10 groups per batch, with retries and extra pages', async () => {
  const batches = [];
  let throttledOnce = false;
  const g = graphWith(async (url, method, h, body) => {
    if (/\$batch$/.test(url)) {
      const reqs = JSON.parse(body).requests;
      batches.push(reqs.length);
      return gres({ responses: reqs.map((r) => {
        const m = /\/groups\/([^/]+)\/(owners|members)/.exec(r.url);
        if (m[1] === gid(3)) return { id: r.id, status: 404, body: { error: { message: 'gone' } } };
        if (m[1] === gid(2) && m[2] === 'members' && !throttledOnce) { throttledOnce = true; return { id: r.id, status: 429, headers: { 'Retry-After': '1' }, body: {} }; }
        if (m[1] === gid(4) && m[2] === 'members') return { id: r.id, status: 200, body: { value: [person(40)], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/groups/' + gid(4) + '/members?$skiptoken=x' } };
        return { id: r.id, status: 200, body: { value: m[2] === 'owners' ? [person(1)] : [person(1), person(2, { userType: 'Guest' })] } };
      }) });
    }
    if (/skiptoken=x/.test(url)) return gres({ value: [person(41), person(42)] });
    return gres({ error: { message: 'no route' } }, 404);
  });
  const api = new G.GraphApi(g.c);
  const ids = Array.from({ length: 12 }, (_, i) => gid(i + 1));
  const progress = [];
  const mem = await api.membershipMany(ids.concat([gid(1)]), (d, t) => progress.push(d + '/' + t));
  assert.deepStrictEqual(batches, [20, 1, 4], '12 groups = 10 + 2 groups; only the throttled part is retried');
  assert.strictEqual(mem[gid(1)].members.length, 2);
  assert.strictEqual(mem[gid(2)].members.length, 2, 'retried after 429');
  assert.strictEqual(mem[gid(3)].error, 'Group not found (deleted?)');
  assert.deepStrictEqual(mem[gid(4)].members.map((p) => p.displayName), ['User 40', 'User 41', 'User 42'], 'next page followed');
  assert.deepStrictEqual(progress, ['0/12', '10/12', '12/12']);
  // Second call: everything but the failed group comes from the cache.
  batches.length = 0;
  await api.membershipMany(ids);
  assert.deepStrictEqual(batches, [2]);
  // Stop between batches.
  const api2 = new G.GraphApi(g.c);
  let calls = 0;
  const part = await api2.membershipMany(ids, () => undefined, () => ++calls > 1);
  assert.strictEqual(Object.keys(part).length, 10);
});

test('sites & groups: group directory and export rows (per site and per person)', async () => {
  const g = graphWith(async () => gres({ value: [{ id: gid(1).toUpperCase(), displayName: 'Finance', mail: 'fin@contoso.com', visibility: 'Private', resourceProvisioningOptions: ['Team'] }] }));
  const dir = await new G.GraphApi(g.c).groupDirectory();
  assert.deepStrictEqual(dir[gid(1)], { id: gid(1).toUpperCase(), displayName: 'Finance', mail: 'fin@contoso.com', visibility: 'Private', isTeam: true });
  const sites = [
    { url: ORIGIN + '/sites/fin', title: 'Finance', template: 'GROUP#0', groupConnected: true, groupId: gid(1), manageable: true },
    { url: ORIGIN + '/sites/intranet', title: 'Intranet', template: 'SITEPAGEPUBLISHING#0', groupConnected: false, manageable: true },
    { url: ORIGIN + '/sites/fin-ch', title: 'Finance - Audit', template: 'TEAMCHANNEL#1', groupConnected: false, relatedGroupId: gid(1), manageable: true },
    { url: ORIGIN + '/sites/old', title: 'Old', template: 'GROUP#0', groupConnected: true, groupId: gid(9), manageable: true }
  ];
  const ann = { id: '1', displayName: 'Ann', mail: 'ann@contoso.com', type: 'user' };
  const bob = { id: '2', displayName: 'Bob', userPrincipalName: 'bob_ext#EXT#@contoso.onmicrosoft.com', userType: 'Guest', type: 'user' };
  const access = {
    [sites[0].url]: SGX.fromGroupMembership({ owners: [ann], members: [ann, bob], truncated: false }),
    [sites[1].url]: { source: 'sharepoint', owners: [ann], members: [bob], visitors: [{ id: '9', displayName: 'Everyone except external users', type: 'group' }], admins: [ann], ownerGroup: 'Intranet Owners', memberGroup: 'Intranet Members', visitorGroup: 'Intranet Visitors', truncated: false },
    [sites[2].url]: { source: 'sharepoint', owners: [], members: [], visitors: [], truncated: false },
    [sites[3].url]: { ...SGX.fromGroupMembership({ owners: [], members: [], truncated: false, error: 'Group not found (deleted?)' }) }
  };
  const accessOf = (x) => access[x.url];
  const bySite = SGX.siteGroupRows(sites, dir, accessOf, 'site');
  assert.strictEqual(bySite.length, 4);
  assert.strictEqual(bySite[0].length, SGX.SITE_HEADERS.length);
  const col = (row, name) => row[SGX.SITE_HEADERS.indexOf(name)];
  assert.deepStrictEqual([col(bySite[0], 'Membership from'), col(bySite[0], 'Group name'), col(bySite[0], 'Owners (count)'), col(bySite[0], 'Members')], ['Microsoft 365 group', 'Finance', 1, 'Ann <ann@contoso.com>; Bob <bob_ext#EXT#@contoso.onmicrosoft.com>']);
  assert.deepStrictEqual([col(bySite[0], 'Visitors (count)'), col(bySite[0], 'Site admins')], ['', '']);
  assert.deepStrictEqual([col(bySite[1], 'Membership from'), col(bySite[1], 'Microsoft 365 group'), col(bySite[1], 'Owners'), col(bySite[1], 'Members (count)'), col(bySite[1], 'Visitors'), col(bySite[1], 'Site admins')], ['SharePoint groups', 'No', 'Ann <ann@contoso.com>', 1, 'Everyone except external users', 'Ann <ann@contoso.com>']);
  assert.ok(/Teams channel site/.test(col(bySite[2], 'Note')));
  assert.deepStrictEqual([col(bySite[3], 'Owners (count)'), col(bySite[3], 'Note')], ['', 'Group not found (deleted?)']);
  const byPerson = SGX.siteGroupRows(sites, dir, accessOf, 'person');
  assert.strictEqual(byPerson[0].length, SGX.PERSON_HEADERS.length);
  assert.deepStrictEqual(byPerson.map((r) => [r[0].replace(ORIGIN, ''), r[3], r[4], r[5], r[7]]), [
    ['/sites/fin', 'Finance', 'Owner', 'Ann', 'Member'],
    ['/sites/fin', 'Finance', 'Member', 'Ann', 'Member'],
    ['/sites/fin', 'Finance', 'Member', 'Bob', 'Guest'],
    ['/sites/intranet', 'Intranet Owners', 'Owner', 'Ann', 'Member'],
    ['/sites/intranet', 'Intranet Members', 'Member', 'Bob', 'Guest'],
    ['/sites/intranet', 'Intranet Visitors', 'Visitor', 'Everyone except external users', 'Group'],
    ['/sites/intranet', '', 'Site collection admin', 'Ann', 'Member'],
    ['/sites/fin-ch', '', 'No owners or members', '', 'Teams channel site: membership is the channel\u2019s'],
    ['/sites/old', '', '', '', 'Group not found (deleted?)']
  ]);
  const notRead = SGX.siteGroupRows([sites[1]], dir, () => undefined, 'site');
  assert.ok(/stopped early/.test(notRead[0][SGX.SITE_HEADERS.indexOf('Note')]));
});

test('sites & groups: a site’s SharePoint Owners / Members / Visitors and admins in one or two requests', async () => {
  const calls = [];
  const u = (Id, Title, LoginName, extra) => Object.assign({ Id, Title, LoginName, Email: '', PrincipalType: 1 }, extra || {});
  const web = {
    AssociatedOwnerGroup: { Id: 3, Title: 'HR Owners', Users: [u(5, 'Ann', 'i:0#.f|membership|ann@contoso.com', { Email: 'ann@contoso.com' }), u(1, 'System Account', 'SHAREPOINT\\system')] },
    AssociatedMemberGroup: { Id: 4, Title: 'HR Members', Users: [u(7, 'Bob', 'i:0#.f|membership|bob_fabrikam.com#ext#@contoso.onmicrosoft.com'), u(8, 'Everyone except external users', 'c:0-.f|rolemanager|spo-grid-all-users/abc', { PrincipalType: 4 })] },
    AssociatedVisitorGroup: null
  };
  let rejectExpand = false;
  const c = make(async (m, url) => {
    const d = decodeURIComponent(url);
    calls.push(d.replace(ORIGIN, ''));
    if (/\/sites\/locked\//.test(d)) return json({ error: { message: { value: 'Access denied.' } } }, 403);
    if (/siteusers\?\$filter=IsSiteAdmin eq true/.test(d)) return json({ value: [u(5, 'Ann', 'i:0#.f|membership|ann@contoso.com')] });
    if (/sitegroups\/getbyid\((\d)\)\/users/.test(d)) { const id = Number(/getbyid\((\d)\)/.exec(d)[1]); return json({ value: (id === 3 ? web.AssociatedOwnerGroup : web.AssociatedMemberGroup).Users }); }
    if (/_api\/web\?\$select=.*Users/.test(d)) return rejectExpand ? json({ error: { message: { value: 'bad expand' } } }, 400) : json(web);
    if (/_api\/web\?\$select=Associated/.test(d)) return json({ AssociatedOwnerGroup: { Id: 3, Title: 'HR Owners' }, AssociatedMemberGroup: { Id: 4, Title: 'HR Members' }, AssociatedVisitorGroup: null });
    return json({ error: { message: { value: 'no route ' + d } } }, 404);
  });
  const api = new AdminApi(c);
  const a = await api.siteAccess(ORIGIN + '/sites/hr', false);
  assert.strictEqual(calls.length, 1, 'one request without admins');
  assert.deepStrictEqual([a.source, a.ownerGroup, a.memberGroup, a.visitorGroup], ['sharepoint', 'HR Owners', 'HR Members', undefined]);
  assert.deepStrictEqual(a.owners.map((p) => [p.displayName, p.mail]), [['Ann', 'ann@contoso.com']], 'system account dropped');
  assert.deepStrictEqual(a.members.map((p) => [p.displayName, p.userType, p.type]), [['Bob', 'Guest', 'user'], ['Everyone except external users', 'Member', 'group']]);
  assert.strictEqual(a.admins, undefined);
  calls.length = 0;
  const b = await api.siteAccess(ORIGIN + '/sites/hr', true);
  assert.strictEqual(calls.length, 2);
  assert.deepStrictEqual(b.admins.map((p) => p.userPrincipalName), ['ann@contoso.com']);
  rejectExpand = true;
  calls.length = 0;
  const f = await api.siteAccess(ORIGIN + '/sites/hr', false);
  assert.deepStrictEqual([f.owners.length, f.members.length], [1, 2], 'fallback reads each group');
  assert.strictEqual(calls.length, 4, 'combined (refused) + groups + 2 group reads');
  const locked = await api.siteAccess(ORIGIN + '/sites/locked', true);
  assert.ok(/No access to this site/.test(locked.error));
});

test('sites: OneDrive personal sites are left out of every site list', async () => {
  const { isOneDriveSite } = src('services/SearchApi');
  assert.ok(isOneDriveSite('https://contoso-my.sharepoint.com/personal/ann_contoso_com'));
  assert.ok(isOneDriveSite('https://contoso-my.sharepoint.com'));
  assert.ok(isOneDriveSite('https://contoso.sharepoint.com/personal/x'));
  assert.ok(isOneDriveSite('https://contoso.sharepoint.com/sites/x', 'SPSPERS#10'));
  assert.ok(!isOneDriveSite('https://contoso.sharepoint.com/sites/personal-finance'));
  assert.ok(!isOneDriveSite('https://contoso.sharepoint.com/sites/my-team', 'STS#3'));
  const queries = [];
  const row = (title, path, tpl, doc) => ({ Cells: { results: [{ Key: 'Title', Value: title }, { Key: 'Path', Value: path }, { Key: 'WebTemplate', Value: tpl }, { Key: 'DocId', Value: String(doc) }] } });
  const c = make(async (m, url) => {
    queries.push(decodeURIComponent(url));
    return json({ d: { query: { PrimaryQueryResult: { RelevantResults: { TotalRows: 3, Table: { Rows: { results: [
      row('Finance', ORIGIN + '/sites/fin', 'GROUP', 1),
      row('Ann', 'https://contoso-my.sharepoint.com/personal/ann_contoso_com', 'SPSPERS', 2),
      row('Intranet', ORIGIN, 'SITEPAGEPUBLISHING', 3)
    ] } } } } } } });
  });
  const r = await new SearchApi(c).listSites(ORIGIN + '/sites/it');
  assert.deepStrictEqual(r.sites.map((x) => x.title), ['Finance', 'Intranet']);
  assert.strictEqual(r.oneDriveHidden, 1);
  assert.ok(/querytext='contentclass:STS_Site IndexDocId>0'/.test(queries[0]), 'plain query; OneDrive left out by address: ' + queries[0]);
});

// ---------------------------------------------------------------- export: Excel limits

test('export: long people cells are split between addresses into extra columns, never across rows', () => {
  const many = Array.from({ length: 3000 }, (_, i) => `user${i}@contoso.com`).join('; ');
  assert.ok(many.length > SGX.EXCEL_CELL_LIMIT);
  const parts = SGX.splitList(many, SGX.EXCEL_CELL_LIMIT);
  assert.ok(parts.length >= 2 && parts.every((p) => p.length <= SGX.EXCEL_CELL_LIMIT), String(parts.length));
  assert.strictEqual(parts.join('; '), many, 'nothing lost, split only at separators');
  assert.ok(parts.every((p) => /^user\d+@contoso\.com/.test(p) && /@contoso\.com$/.test(p)));
  const fitted = SGX.fitForExcel(['Site URL', 'Members', 'Note'], [['https://a', many, 'x'], ['https://b', 'one@contoso.com', '']]);
  const n = fitted.headers.length - 2;
  assert.ok(n >= 6, 'about 8,000 characters per part: ' + n);
  assert.deepStrictEqual(fitted.headers, ['Site URL'].concat(Array.from({ length: n }, (_, k) => `Members (part ${k + 1})`), ['Note']));
  assert.deepStrictEqual(fitted.rows[1], ['https://b', 'one@contoso.com'].concat(Array(n - 1).fill(''), ['']));
  assert.strictEqual(fitted.rows[0].slice(1, 1 + n).filter((x) => x).join('; '), many);
  const csv = toCsv(fitted.headers, fitted.rows);
  assert.strictEqual(csv.split('\r\n').length, 3, 'one line per row');
  const same = SGX.fitForExcel(['A'], [['short']]);
  assert.deepStrictEqual(same, { headers: ['A'], rows: [['short']] });
});

test('export: people as "Name <e-mail>", line breaks removed, never a broken row', () => {
  assert.strictEqual(SGX.personLabel('Ann Lee', 'ann@contoso.com'), 'Ann Lee <ann@contoso.com>');
  assert.strictEqual(SGX.personLabel('ann@contoso.com', 'ANN@contoso.com'), 'ANN@contoso.com', 'no repeat when the name is the address');
  assert.strictEqual(SGX.personLabel('Everyone except external users', ''), 'Everyone except external users');
  assert.strictEqual(SGX.personLabel('Lee;\r\n Ann <x>', ' ann@contoso.com\n'), 'Lee, Ann x <ann@contoso.com>', 'separator, brackets and line breaks cleaned');
  assert.strictEqual(SGX.peopleText([{ id: '1', displayName: 'A', mail: 'a@c.com', type: 'user' }, { id: '2', displayName: 'B', userPrincipalName: 'b@c.com', type: 'user' }]), 'A <a@c.com>; B <b@c.com>');
  const fitted = SGX.fitForExcel(['Site', 'Owners'], [['X\r\nY', 'Ann <a@c.com>']]);
  assert.deepStrictEqual(fitted, { headers: ['Site', 'Owners'], rows: [['X Y', 'Ann <a@c.com>']] });
  assert.strictEqual(toCsv(fitted.headers, fitted.rows).split('\r\n').length, 2);
});

test('release fixes: OneDrive check is anchored, root-site locks show the banner, paths with # are encoded, ; cells are quoted', () => {
  const { isOneDriveSite } = src('services/SearchApi');
  assert.ok(!isOneDriveSite(ORIGIN + '/sites/personal'));
  assert.ok(!isOneDriveSite(ORIGIN + '/teams/x/personal/notes'));
  assert.ok(isOneDriveSite(ORIGIN + '/personal/ann_contoso_com'));
  const { matchLock } = src('../../shared/readOnlyLocks');
  const rootLock = { path: '', message: 'Root is read-only', scope: 'web' };
  assert.strictEqual(matchLock([rootLock], '/SitePages/Home.aspx', ''), rootLock);
  assert.strictEqual(matchLock([rootLock], '/', ''), rootLock);
  const { encodePathLiteral } = src('core/SPClient');
  assert.strictEqual(encodePathLiteral("/sites/a/Shared Documents/Q1 #2/What?/O'Neil"), "/sites/a/Shared%20Documents/Q1%20%232/What%3F/O''Neil");
  assert.strictEqual(csvCell('a@x.com;b@x.com'), '"a@x.com;b@x.com"');
});

test('release fixes: group site check uses the URL SharePoint reports (/sites/ or /teams/)', async () => {
  const client = make(async (m, url) => {
    const u = decodeURIComponent(url);
    if (/GetValidSiteUrlFromAlias/.test(u)) return json({ value: ORIGIN + '/sites/fin' });
    if (/SPSiteManager\/status/.test(u)) return json({ SiteStatus: 0 });
    return json({ value: [] });
  });
  const c = new SC.SiteCreator(client, ORIGIN + '/sites/it');
  const g = { template: SC.BUILT_IN_TEMPLATES.find((x) => x.route === 'group'), title: 'Fin', managedPath: 'teams', alias: 'fin', description: '', lcid: 1033, owner: '', isPublic: false };
  const r = await c.checkAvailable(g);
  assert.deepStrictEqual([r.ok, r.url], [true, ORIGIN + '/sites/fin'], 'not reported as taken just because the tenant uses /sites/');
});

test('release fixes: a failed admin read keeps the owners and members of the site', async () => {
  const c = make(async (m, url) => {
    const d = decodeURIComponent(url);
    if (/IsSiteAdmin eq true/.test(d)) return json({ error: { message: { value: 'Access denied.' } } }, 403);
    return json({ AssociatedOwnerGroup: { Id: 3, Title: 'X Owners', Users: [{ Id: 5, Title: 'Ann', LoginName: 'i:0#.f|membership|ann@contoso.com', Email: 'ann@contoso.com', PrincipalType: 1 }] }, AssociatedMemberGroup: null, AssociatedVisitorGroup: null });
  });
  const a = await new AdminApi(c).siteAccess(ORIGIN + '/sites/x', true);
  assert.strictEqual(a.error, undefined);
  assert.strictEqual(a.owners.length, 1);
  assert.strictEqual(a.adminsError, 'Site admins: no access');
  const row = SGX.siteGroupRows([{ url: ORIGIN + '/sites/x', title: 'X', template: 'STS#3', groupConnected: false, manageable: true }], {}, () => a, 'site')[0];
  assert.ok(/Site admins: no access/.test(row[SGX.SITE_HEADERS.indexOf('Note')]));
});

// ---------------------------------------------------------------- Microsoft 365 tools
const MR = src('services/m365Review');

test('m365: group review flags', () => {
  const u = (id, extra) => Object.assign({ id, displayName: 'U' + id, type: 'user', userType: 'Member' }, extra || {});
  const g = (owners, extra) => Object.assign({ id: 'g', displayName: 'G', visibility: 'Private', description: 'About', isTeam: false, owners }, extra || {});
  assert.deepStrictEqual(MR.reviewFlags(g([])), ['No owner']);
  assert.deepStrictEqual(MR.reviewFlags(g([u('1')])), ['One owner']);
  assert.deepStrictEqual(MR.reviewFlags(g([u('1'), u('2', { userPrincipalName: 'x_y.com#EXT#@contoso.onmicrosoft.com', userType: undefined })])), ['Guest owner']);
  assert.deepStrictEqual(MR.reviewFlags(g([u('1'), u('2')], { visibility: 'Public', description: ' ' }), { guests: 3 }), ['Public with guests', 'No description']);
  assert.deepStrictEqual(MR.reviewFlags(g([u('1'), u('2')], { visibility: 'Public' }), { guests: 0 }), []);
  assert.deepStrictEqual(MR.reviewFlags(g([u('1'), { id: 'app', displayName: 'App', type: 'servicePrincipal' }])), ['One owner'], 'apps are not owners');
});

test('m365: offboarding plan puts sole-owner groups first and counts other owners', () => {
  const ref = (id, name) => ({ id, displayName: name, mail: name.toLowerCase() + '@x.com' });
  const owners = {
    a: [{ id: 'LEAVER', displayName: 'Leaver', type: 'user' }],
    b: [{ id: 'leaver', displayName: 'Leaver', type: 'user' }, { id: 'p2', displayName: 'P2', type: 'user' }],
    c: undefined
  };
  const rows = MR.planOffboarding([ref('b', 'Beta'), ref('a', 'Alpha'), ref('c', 'Gamma')], [ref('a', 'Alpha'), ref('d', 'Delta')], owners, 'Leaver');
  assert.deepStrictEqual(rows.map((r) => [r.group.displayName, r.isOwner, r.isMember, r.otherOwners]), [
    ['Alpha', true, true, 0],
    ['Beta', true, false, 1],
    ['Gamma', true, false, undefined],
    ['Delta', false, true, undefined]
  ]);
});

test('m365: compare members and orphaned-site owner states', () => {
  const p = (id) => ({ id, displayName: 'P' + id, type: 'user' });
  const c = MR.compareMembers([p('1'), p('2'), p('3')], [p('3'), p('4')]);
  assert.deepStrictEqual([c.onlyA.map((x) => x.id), c.onlyB.map((x) => x.id), c.both.map((x) => x.id)], [['1', '2'], ['4'], ['3']]);
  const st = { a: { exists: true, enabled: true }, b: { exists: false, enabled: false }, c: { exists: true, enabled: false }, d: { exists: true, enabled: true, unknown: true } };
  const look = (x) => st[x.id];
  assert.strictEqual(MR.ownerState([], look).state, 'No owners');
  assert.strictEqual(MR.ownerState([{ id: 'everyone', type: 'group', displayName: 'Everyone' }], look).state, 'No owners', 'groups are not people');
  assert.strictEqual(MR.ownerState([p('b'), p('c')], look).state, 'All owners have left');
  assert.deepStrictEqual(MR.ownerState([p('b'), p('a')], look).state, 'One active owner');
  assert.strictEqual(MR.ownerState([p('a'), p('d')], look).state, 'OK', 'unknown status counts as active');
  assert.strictEqual(MR.personKey({ id: 'ID1', userPrincipalName: 'A@X.COM', mail: 'm@x.com' }, true), 'id1');
  assert.strictEqual(MR.personKey({ id: '5', userPrincipalName: 'A@X.COM', mail: 'm@x.com' }, false), 'a@x.com');
  assert.strictEqual(MR.daysSince(new Date(Date.now() - 3.5 * 86400000)), 3);
  assert.strictEqual(MR.daysSince(undefined), undefined);
});

test('m365: usage report rows for groups and teams (JSON and CSV names)', () => {
  const gj = G.groupActivityRows(G.reportRecords(JSON.stringify({ value: [{ groupDisplayName: 'Fin', groupId: 'AB-1', isDeleted: false, ownerPrincipalName: 'o@x', lastActivityDate: '2026-01-02', groupType: 'Private', memberCount: 5, externalMemberCount: 2, exchangeReceivedEmailCount: 7, sharePointActiveFileCount: 1, sharePointTotalFileCount: 9, sharePointSiteStorageUsedInBytes: 100 }] })));
  assert.deepStrictEqual(gj[0], { id: 'ab-1', name: 'Fin', isDeleted: false, owner: 'o@x', type: 'Private', lastActivity: new Date('2026-01-02T00:00:00Z'), members: 5, guests: 2, emailsReceived: 7, activeFiles: 1, files: 9, siteBytes: 100 });
  const gc = G.groupActivityRows(G.reportRecords('Report Refresh Date,Group Display Name,Is Deleted,Owner Principal Name,Last Activity Date,Group Type,Member Count,External Member Count,Exchange Received Email Count,SharePoint Active File Count,SharePoint Total File Count,SharePoint Site Storage Used (Byte),Group Id,Report Period\n2026-10-28,Fin,False,o@x,,Public,5,0,0,0,0,0,ab-2,180\n'));
  assert.deepStrictEqual([gc[0].id, gc[0].lastActivity, gc[0].isDeleted, gc[0].type], ['ab-2', undefined, false, 'Public']);
  const t = G.teamActivityRows(G.reportRecords(JSON.stringify({ value: [{ teamName: 'T', teamId: 'TID', teamType: 'Private', lastActivityDate: '', activeUsers: 0, activeChannels: 1, postMessages: 2, replyMessages: 3, meetingsOrganized: 4, guests: 1 }] })));
  assert.deepStrictEqual(t[0], { id: 'tid', name: 'T', type: 'Private', lastActivity: undefined, activeUsers: 0, activeChannels: 1, messages: 5, meetings: 4, guests: 1 });
});

test('m365: Graph calls for lifecycle, people and status lookups', async () => {
  const calls = [];
  const g = graphWith(async (url, method, h, body) => {
    calls.push(method + ' ' + decodeURIComponent(url).replace('https://graph.microsoft.com', ''));
    if (/\$batch$/.test(url)) {
      const reqs = JSON.parse(body).requests;
      return gres({ responses: reqs.map((r) => {
        if (/\/users\//.test(r.url)) {
          const key = decodeURIComponent(r.url.split('/users/')[1].split('?')[0]);
          if (key === 'gone@x.com') return { id: r.id, status: 404, body: { error: { code: 'Request_ResourceNotFound' } } };
          if (key === 'busy@x.com') return { id: r.id, status: 500, body: {} };
          return { id: r.id, status: 200, body: { id: 'u-' + key, accountEnabled: key !== 'off@x.com', userType: 'Member' } };
        }
        return { id: r.id, status: 200, body: { value: [{ '@odata.type': '#microsoft.graph.user', id: 'o1', displayName: 'Owner' }] } };
      }) });
    }
    if (/deletedItems\/microsoft\.graph\.group/.test(url)) return gres({ value: [{ id: gid(1), displayName: 'Old', groupTypes: ['Unified'], deletedDateTime: '2026-10-20T00:00:00Z' }, { id: gid(2), displayName: 'Sec', groupTypes: [] }] });
    if (/\/memberOf\/microsoft\.graph\.group/.test(url)) return gres({ value: [{ id: gid(3).toUpperCase(), displayName: 'M365', groupTypes: ['Unified'] }, { id: gid(4), displayName: 'Security', groupTypes: [] }] });
    if (/\/groups\?\$filter/.test(url)) return gres({ value: [{ id: gid(5), displayName: "O'Brien team", mail: 'ob@x.com' }] });
    return gres('', 204);
  });
  const api = new G.GraphApi(g.c);
  const del = await api.deletedGroups();
  assert.deepStrictEqual(del.map((x) => x.displayName), ['Old'], 'security groups are left out');
  await api.restoreGroup(gid(1));
  await api.deleteGroup(gid(1));
  assert.ok(calls.indexOf('POST /v1.0/directory/deletedItems/' + gid(1) + '/restore') >= 0);
  assert.ok(calls.indexOf('DELETE /v1.0/groups/' + gid(1)) >= 0);
  await assert.rejects(() => api.deleteGroup('../me'), /Not a valid id/);
  const mine = await api.userGroups(gid(9), 'memberOf');
  assert.deepStrictEqual(mine, [{ id: gid(3), displayName: 'M365', mail: '' }]);
  const st = await api.userStatus(['A@x.com', 'gone@x.com', 'off@x.com', 'busy@x.com', 'a@x.com', '']);
  assert.deepStrictEqual(Object.keys(st).sort(), ['a@x.com', 'busy@x.com', 'gone@x.com', 'off@x.com']);
  assert.deepStrictEqual([st['a@x.com'].enabled, st['gone@x.com'].exists, st['off@x.com'].enabled, st['busy@x.com'].unknown], [true, false, false, true]);
  const owners = await api.ownersMany(Array.from({ length: 25 }, (_, i) => gid(i + 1)));
  assert.strictEqual(Object.keys(owners).length, 25);
  assert.strictEqual(calls.filter((c) => /\$batch/.test(c)).length, 1 + 2, '4 users in 1 batch; 25 groups in 2 batches');
  const found = await api.searchGroups("O'Br");
  assert.strictEqual(found[0].displayName, "O'Brien team");
  assert.ok(calls.some((c) => /startswith\(displayName,'O''Br'\)/.test(c)), 'quote escaped');
});

// ---------------------------------------------------------------- file counts & subsites
test('storage: file counts add up the per-type counts instead of trusting search\'s estimated total', async () => {
  const queries = [];
  const refined = (total, entries) => json({ d: { query: { PrimaryQueryResult: { RelevantResults: { TotalRows: total, Table: { Rows: { results: [] } } }, RefinementResults: { Refiners: { results: [{ Name: 'FileType', Entries: { results: entries.map(([n, c]) => ({ RefinementName: n, RefinementCount: String(c) })) } }] } } } } } });
  const c = make(async (m, url) => {
    const q = decodeURIComponent(url);
    queries.push(q);
    if (/SPWebUrl/.test(q)) return refined(120, [['pdf', 900], ['docx', 100]]);
    if (/LastModifiedTime</.test(q)) return refined(5111, [['pdf', 1500000], ['xlsx', 400000]]);
    return refined(5120, [['pdf', 1564045], ['xlsx', 439218], ['msg', 186260]]);
  });
  const sa = new SearchApi(c);
  const t = await sa.fileTypes(ORIGIN + '/sites/Nigeria');
  assert.strictEqual(t.total, 1564045 + 439218 + 186260, 'not the 5,120 estimate');
  const stale = await sa.staleCounts(ORIGIN + '/sites/Nigeria', [1]);
  assert.strictEqual(stale[0].count, 1900000);
  const top = await sa.topLevelFileCount(ORIGIN + '/sites/Nigeria');
  assert.strictEqual(top, 1000);
  assert.ok(queries.some((q) => /querytext='IsDocument:1 SPWebUrl:"https:\/\/contoso\.sharepoint\.com\/sites\/Nigeria"'/.test(q)), 'top-level only uses SPWebUrl');
});

test('subsites: tree walked level by level, parents before children; storage from metrics', async () => {
  const calls = [];
  const W = (path, title, unique, extra) => Object.assign({ Id: path, Title: title, Url: ORIGIN + path, ServerRelativeUrl: path, WebTemplate: 'STS', Configuration: 3, Created: '2020-01-01T00:00:00Z', LastItemUserModifiedDate: '2026-10-01T00:00:00Z', HasUniqueRoleAssignments: unique }, extra || {});
  const tree = {
    '/sites/n': [W('/sites/n/b', 'Bravo', true), W('/sites/n/a', 'Alpha', false)],
    '/sites/n/a': [W('/sites/n/a/x', 'X-ray', true)],
    '/sites/n/b': [],
    '/sites/n/a/x': []
  };
  const c = make(async (m, url) => {
    const u = decodeURIComponent(url);
    calls.push(u.replace(ORIGIN, ''));
    const web = u.replace(ORIGIN, '').split('/_api/')[0];
    if (/\/_api\/web\/webs\?/.test(u)) return json({ value: tree[web] || [] });
    if (/\/_api\/web\/rootfolder\?\$select=StorageMetrics/.test(u)) return web === '/sites/n/b' ? json({ error: { message: { value: 'denied' } } }, 403) : json({ StorageMetrics: { TotalSize: '2147483648', TotalFileCount: '42' } });
    if (/\/_api\/web\?\$select=/.test(u)) return json(W('/sites/n', 'Nigeria', false));
    return json({ error: { message: { value: 'no route ' + u } } }, 404);
  });
  const api = new AdminApi(c);
  const r = await api.subsiteTree(ORIGIN + '/sites/n');
  assert.deepStrictEqual(r.webs.map((w) => [w.depth, w.title, w.hasUniquePermissions]), [[0, 'Nigeria', true], [1, 'Alpha', false], [2, 'X-ray', true], [1, 'Bravo', true]]);
  assert.strictEqual(r.webs[2].parentUrl, ORIGIN + '/sites/n/a');
  assert.strictEqual(r.webs[0].template, 'STS#3');
  assert.strictEqual(calls.filter((x) => /web\/webs/.test(x)).length, 4, 'one request per web');
  const capped = await new AdminApi(c).subsiteTree(ORIGIN + '/sites/n', 2);
  assert.deepStrictEqual([capped.webs.length, capped.truncated], [2, true]);
  assert.deepStrictEqual(await api.webStorage(ORIGIN + '/sites/n/a'), { bytes: 2147483648, files: 42 });
  assert.strictEqual(await api.webStorage(ORIGIN + '/sites/n/b'), undefined, 'no access: no size, no error');

  const SX = src('services/subsitesExport');
  const rows = SX.subsiteRows([
    { web: r.webs[0], size: { bytes: 1073741824, files: 10 } },
    { web: r.webs[1], size: { bytes: 2147483648, files: 42 } },
    { web: r.webs[2], size: undefined, access: { source: 'sharepoint', owners: [{ id: '1', displayName: 'Ann', mail: 'ann@x.com', type: 'user' }], members: [], visitors: [], ownerGroup: 'X Owners', truncated: false } }
  ]);
  const col = (row, h) => row[SX.SUBSITE_HEADERS.indexOf(h)];
  assert.strictEqual(rows[0].length, SX.SUBSITE_HEADERS.length);
  assert.deepStrictEqual([col(rows[0], 'Permissions'), col(rows[0], 'Size (GB)'), col(rows[0], 'Note')], ['Top-level site', 1, 'Top-level site (size excludes subsites)']);
  assert.deepStrictEqual([col(rows[1], 'Permissions'), col(rows[1], 'Owners'), col(rows[1], 'Files')], ['Inherits from parent', '', 42]);
  assert.deepStrictEqual([col(rows[2], 'Permissions'), col(rows[2], 'Owners group'), col(rows[2], 'Owners'), col(rows[2], 'Note'), col(rows[2], 'Last modified')], ['Unique', 'X Owners', 'Ann <ann@x.com>', 'Size not available', '2026-10-01']);
});

// ---------------------------------------------------------------- access report
const AS = src('services/AccessScan');

function accessTenant() {
  const calls = [];
  const FULL = { Low: '4294967295', High: '2147483647' };
  const READ = { Low: '138612833', High: '176' };
  const NONE = { Low: '0', High: '0' };
  const lists = [
    { Id: 'l1', Title: 'Documents', BaseType: 1, HasUniqueRoleAssignments: false, IsSystemList: false, RootFolder: { ServerRelativeUrl: '/sites/a/Shared Documents' } },
    { Id: 'l2', Title: 'Contracts', BaseType: 1, HasUniqueRoleAssignments: true, IsSystemList: false, RootFolder: { ServerRelativeUrl: '/sites/a/Contracts' } },
    { Id: 'l3', Title: 'Tasks', BaseType: 0, HasUniqueRoleAssignments: true, IsSystemList: false, RootFolder: { ServerRelativeUrl: '/sites/a/Lists/Tasks' } },
    { Id: 'l4', Title: 'Site Assets', BaseType: 1, HasUniqueRoleAssignments: false, IsSystemList: true, RootFolder: { ServerRelativeUrl: '/sites/a/SiteAssets' } }
  ];
  const ra = (pid, name) => ({ PrincipalId: pid, RoleDefinitionBindings: [{ Name: name, RoleTypeKind: name === 'Limited Access' ? 1 : 2 }] });
  const c = make(async (m, url) => {
    const u = decodeURIComponent(url);
    calls.push(u.replace(ORIGIN, ''));
    if (/\/sites\/locked\//.test(u)) return json({ error: { message: { value: 'Access denied.' } } }, 403);
    if (/\/sites\/a\/_api\/web\/getusereffectivepermissions/.test(u)) return json(/ann@/.test(u) ? READ : NONE);
    if (/\/sites\/a\/_api\/web\/lists\(guid'l2'\)\/getusereffectivepermissions/.test(u)) return json(/bob@/.test(u) ? FULL : NONE);
    if (/\/sites\/b\/_api\/web\/getusereffectivepermissions/.test(u)) return json(NONE);
    if (/\/_api\/web\/lists\?/.test(u)) return json({ value: lists });
    if (/\/sites\/a\/_api\/web\/siteusers\?\$filter/.test(u)) return /tenant\|1111/.test(u) ? json({ value: [{ Id: 21, LoginName: 'c:0t.c|tenant|1111' }] }) : json({ value: [] });
    if (/\/sites\/b\/_api\/web\/siteusers\?\$filter/.test(u)) return json({ value: [] });
    if (/siteusers\/getbyid\(21\)\/groups/.test(u)) return json({ value: [{ Id: 5, Title: 'A Visitors' }] });
    if (/\/_api\/web\/roleassignments\?/.test(u)) return json({ value: [ra(5, 'Read'), ra(21, 'Limited Access'), ra(3, 'Full Control')] });
    if (/lists\(guid'l2'\)\/roleassignments/.test(u)) return json({ value: [ra(21, 'Contribute')] });
    return json({ error: { message: { value: 'no route ' + u } } }, 404);
  });
  return { calls, scanner: new AS.AccessScanner(c, ORIGIN + '/sites/it') };
}

test('access report: a person gets the site, inherited libraries and libraries with own permissions', async () => {
  const { calls, scanner } = accessTenant();
  const ann = await scanner.scanSite({ url: ORIGIN + '/sites/a', title: 'A' }, { kind: 'user', key: 'ann@contoso.com', label: 'Ann' }, true);
  assert.deepStrictEqual(ann.map((r) => [r.object, r.title, r.level, r.unique]), [['Site', 'A', 'Read', false], ['Library', 'Documents', 'Read', false]], 'system libraries and lists are left out; no access to Contracts');
  assert.ok(calls.some((x) => /getusereffectivepermissions\(@v\)\?@v='i:0#\.f\|membership\|ann@contoso\.com'$/.test(x)), calls[0]);
  assert.strictEqual(calls.length, 3, 'site + lists + one library with own permissions');
  calls.length = 0;
  const bob = await scanner.scanSite({ url: ORIGIN + '/sites/a', title: 'A' }, { kind: 'user', key: 'bob@contoso.com', label: 'Bob' }, true);
  assert.deepStrictEqual(bob.map((r) => [r.object, r.title, r.level, r.how]), [['Library', 'Contracts', 'Full control', 'Effective permission (own permissions)']], 'access to one library only');
  calls.length = 0;
  const siteOnly = await scanner.scanSite({ url: ORIGIN + '/sites/a', title: 'A' }, { kind: 'user', key: 'ann@contoso.com', label: 'Ann' }, false);
  assert.strictEqual(siteOnly.length, 1);
  assert.strictEqual(calls.length, 1, 'one request per site without libraries');
});

test('access report: a group costs one request on sites where it is absent; direct and via SharePoint groups elsewhere', async () => {
  const { calls, scanner } = accessTenant();
  const g = { kind: 'security', key: '1111', label: 'Sec' };
  assert.deepStrictEqual(AS.groupClaims(g), ['c:0t.c|tenant|1111']);
  assert.deepStrictEqual(AS.groupClaims({ kind: 'm365', key: 'ABC', label: 'M' }), ['c:0o.c|federateddirectoryclaimprovider|abc', 'c:0o.c|federateddirectoryclaimprovider|abc_o']);
  assert.deepStrictEqual(await scanner.scanSite({ url: ORIGIN + '/sites/b', title: 'B' }, g, true), []);
  assert.strictEqual(calls.length, 1, 'absent: one request');
  calls.length = 0;
  const rows = await scanner.scanSite({ url: ORIGIN + '/sites/a', title: 'A' }, g, true);
  assert.deepStrictEqual(rows.map((r) => [r.object, r.title, r.level, r.how]), [
    ['Site', 'A', 'Read', 'SharePoint group: A Visitors'],
    ['Library', 'Documents', 'Read', 'Inherits from site'],
    ['Library', 'Contracts', 'Contribute', 'Direct']
  ]);
  assert.ok(/LoginName eq 'c:0t\.c\|tenant\|1111'/.test(calls[0]));
  assert.strictEqual(AS.matchAssignments([{ PrincipalId: 9, RoleDefinitionBindings: [{ Name: 'Limited Access', RoleTypeKind: 1 }] }], [9], []), undefined, 'limited access alone is not access');
  await assert.rejects(() => scanner.scanSite({ url: ORIGIN + '/sites/locked', title: 'L' }, g, true), (e) => /cannot open/.test(AS.scanError(e)));
});

test('access report: the job saves, resumes interrupted sites first, and exports rows', async () => {
  const store = {};
  global.window = global.window || {};
  const had = global.window.localStorage;
  global.window.localStorage = { getItem: (k) => (k in store ? store[k] : null), setItem: (k, v) => { store[k] = String(v); }, removeItem: (k) => { delete store[k]; } };
  try {
    const sites = [{ url: 'u0', title: 't0' }, { url: 'u1', title: 't1' }, { url: 'u2', title: 't2' }, { url: 'u3', title: 't3' }];
    const job = { v: 1, id: 'x', principal: { kind: 'user', key: 'ann@x.com', label: 'Ann' }, includeLibraries: true, speed: 'gentle', next: 3, pending: [1], rows: [{ siteUrl: 'u0', siteTitle: 't0', object: 'Site', title: 't0', url: 'u0', level: 'Read', how: 'Effective permission', unique: false }], failed: [], started: 1, saved: 1, finished: false, total: 4 };
    assert.ok(await AS.saveJob(job, sites));
    const back = await AS.loadJob();
    assert.deepStrictEqual(back.sites, sites);
    assert.deepStrictEqual(AS.remaining(back.job), [1, 3], 'the interrupted site first, then the rest');
    assert.deepStrictEqual(AS.accessRows('Ann', back.job.rows)[0], ['Ann', 'u0', 't0', 'Site', 't0', 'u0', 'Read', 'Effective permission', '']);
    store['spAdminCenter.accessScan.sites.v1'] = JSON.stringify([['u0', 't0']]);
    assert.strictEqual(await AS.loadJob(), undefined, 'a site list that does not match the job is ignored');
    await AS.clearJob();
    assert.strictEqual(await AS.loadJob(), undefined);
    global.window.localStorage = { setItem: () => { throw new Error('QuotaExceeded'); }, getItem: () => null, removeItem: () => undefined };
    assert.strictEqual(await AS.saveJob(job, sites), false, 'a full storage is reported, not thrown');
  } finally {
    global.window.localStorage = had;
  }
});

test('sites: a search that rejects the DocId query falls back to startrow paging instead of failing', async () => {
  const queries = [];
  const c = make(async (m, url) => {
    const q = decodeURIComponent(url);
    queries.push(q);
    if (/IndexDocId/.test(q)) return json({ error: { message: { value: "We didn't understand your search terms. Make sure they're using proper syntax." } } }, 400);
    return json({ d: { query: { PrimaryQueryResult: { RelevantResults: { TotalRows: 2, Table: { Rows: { results: [
      { Cells: { results: [{ Key: 'Title', Value: 'Fin' }, { Key: 'Path', Value: ORIGIN + '/sites/fin' }, { Key: 'WebTemplate', Value: 'STS' }] } },
      { Cells: { results: [{ Key: 'Title', Value: 'Ann' }, { Key: 'Path', Value: 'https://contoso-my.sharepoint.com/personal/ann' }, { Key: 'WebTemplate', Value: 'SPSPERS' }] } }
    ] } } } } } } });
  });
  const r = await new SearchApi(c).listSites(ORIGIN + '/sites/it');
  assert.deepStrictEqual(r.sites.map((x) => x.title), ['Fin']);
  assert.strictEqual(r.oneDriveHidden, 1);
  assert.ok(/querytext='contentclass:STS_Site'/.test(queries[1]) && /startrow|sortlist='LastModifiedTime/.test(queries[1]), queries[1]);
});

// ---------------------------------------------------------------- site collection admins (bulk)
const SAB = src('services/SiteAdminBulk');

function adminTenant() {
  const calls = [];
  const posts = [];
  const L = (upn) => 'i:0#.f|membership|' + upn;
  const sites = {
    '/sites/a': { admins: [{ Id: 1, LoginName: L('me@contoso.com') }, { Id: 2, LoginName: L('bob@contoso.com') }], meAdmin: true },
    '/sites/b': { admins: [{ Id: 7, LoginName: L('carol@contoso.com') }], meAdmin: false },
    '/sites/c': { admins: [{ Id: 1, LoginName: L('me@contoso.com') }], meAdmin: true }
  };
  const c = make(async (m, url, cfg, o) => {
    const u = decodeURIComponent(url);
    const path = u.replace(ORIGIN, '').split('/_api/')[0];
    calls.push(m + ' ' + u.replace(ORIGIN, ''));
    if (/\/sites\/locked\//.test(u)) return json({ error: { message: { value: 'Access denied.' } } }, 403);
    if (/\/sites\/down\//.test(u)) throw new TypeError('Failed to fetch');
    const s = sites[path];
    if (m === 'GET' && /siteusers\?\$filter=IsSiteAdmin eq true/.test(u)) return json({ value: s.admins });
    if (m === 'GET' && /web\/currentuser/.test(u)) return json({ Id: 1, LoginName: L('me@contoso.com'), IsSiteAdmin: s.meAdmin });
    if (m === 'POST' && /web\/ensureuser/.test(u)) {
      const logon = JSON.parse(o.body).logonName;
      posts.push(path + ' ensure ' + logon);
      if (/nobody/.test(logon)) return json({ error: { message: { value: 'The specified user i:0#.f|membership|nobody@contoso.com could not be found.' } } }, 500);
      return json({ Id: 40, LoginName: logon, Title: 'x' });
    }
    if (m === 'POST' && /siteusers\/getbyid\((\d+)\)/.test(u)) {
      posts.push(path + ' set ' + /getbyid\((\d+)\)/.exec(u)[1] + ' ' + JSON.parse(o.body).IsSiteAdmin + ' ' + o.headers['X-HTTP-Method']);
      return json(undefined, 204);
    }
    return json({ error: { message: { value: 'no route ' + u } } }, 404);
  });
  return { calls, posts, bulk: new SAB.SiteAdminBulk(c, L('me@contoso.com')) };
}

test('site admins: accounts, URLs and the PowerShell script', () => {
  assert.strictEqual(SAB.upnOf('i:0#.f|membership|Ann@Contoso.com'), 'ann@contoso.com');
  assert.ok(SAB.sameAccount('i:0#.f|membership|ann@contoso.com', 'ANN@contoso.com'));
  assert.ok(!SAB.sameAccount('i:0#.f|membership|ann@contoso.com', 'anne@contoso.com'));
  assert.deepStrictEqual(SAB.toAccount('Ann@Contoso.com'), { login: 'i:0#.f|membership|ann@contoso.com', upn: 'ann@contoso.com', label: 'ann@contoso.com' });
  const urls = SAB.parseSiteUrls(`${ORIGIN}/sites/Finance/Shared%20Documents/x.docx\n/sites/hr\n${ORIGIN}/sites/finance;https://fabrikam.sharepoint.com/sites/x, ${ORIGIN}/teams/t1/`, ORIGIN);
  assert.deepStrictEqual(urls.map((u) => u.url), [ORIGIN + '/sites/Finance', ORIGIN + '/sites/hr', ORIGIN + '/teams/t1'], 'site roots, same tenant, no duplicates');
  const ps = SAB.powerShellFor([
    { siteUrl: ORIGIN + "/sites/o'brien", siteTitle: 'x', account: 'a', upn: 'ann@contoso.com', before: 'Not admin', outcome: '', changed: false, blocked: true, error: false },
    { siteUrl: ORIGIN + '/sites/ok', siteTitle: 'x', account: 'a', upn: 'ann@contoso.com', before: 'Admin', outcome: '', changed: false, blocked: false, error: false }
  ], 'add', ORIGIN);
  assert.ok(ps.includes("Connect-SPOService -Url 'https://contoso-admin.sharepoint.com'"));
  assert.ok(ps.includes("@('https://contoso.sharepoint.com/sites/o''brien', 'ann@contoso.com')"), 'quotes escaped');
  assert.ok(!ps.includes('/sites/ok'), 'only the sites that need it');
  assert.ok(ps.includes('-IsSiteCollectionAdmin $true'));
  assert.ok(SAB.powerShellFor([], 'remove', ORIGIN).includes('-IsSiteCollectionAdmin $false'));
});

test('site admins: add on a site where I am admin; already-admin and unknown accounts are reported', async () => {
  const { calls, posts, bulk } = adminTenant();
  const accts = ['ann@contoso.com', 'bob@contoso.com', 'nobody@contoso.com'].map((x) => SAB.toAccount(x));
  const rows = await bulk.processSite({ url: ORIGIN + '/sites/a', title: 'A' }, accts, 'add', true);
  assert.deepStrictEqual(rows.map((r) => [r.upn, r.before, r.outcome, r.changed, r.error]), [
    ['ann@contoso.com', 'Not admin', 'Added', true, false],
    ['bob@contoso.com', 'Admin', 'Already a site collection admin', false, false],
    ['nobody@contoso.com', 'Not admin', 'Not changed: account not found', false, true]
  ]);
  assert.deepStrictEqual(posts, ['/sites/a ensure i:0#.f|membership|ann@contoso.com', '/sites/a set 40 true MERGE', '/sites/a ensure i:0#.f|membership|nobody@contoso.com']);
  assert.strictEqual(calls.filter((x) => /^GET/.test(x)).length, 1, 'one read: I am in the admins list');
});

test('site admins: removal never leaves a site without an admin and handles me last', async () => {
  const { posts, bulk } = adminTenant();
  const accts = ['me@contoso.com', 'bob@contoso.com'].map((x) => SAB.toAccount(x));
  const rows = await bulk.processSite({ url: ORIGIN + '/sites/a', title: 'A' }, accts, 'remove', true);
  assert.deepStrictEqual(rows.map((r) => [r.upn, r.outcome]), [['me@contoso.com', 'Skipped: it is the only site collection admin'], ['bob@contoso.com', 'Removed']], 'rows in the order given; bob removed first');
  assert.deepStrictEqual(posts, ['/sites/a set 2 false MERGE']);
  posts.length = 0;
  const two = await bulk.processSite({ url: ORIGIN + '/sites/a', title: 'A' }, [SAB.toAccount('me@contoso.com')], 'remove', true);
  assert.strictEqual(two[0].outcome, 'Removed (you are no longer a site collection admin here)');
  const none = await bulk.processSite({ url: ORIGIN + '/sites/c', title: 'C' }, [SAB.toAccount('carol@contoso.com')], 'remove', true);
  assert.strictEqual(none[0].outcome, 'Not a site collection admin');
});

test('site admins: preview changes nothing; sites where I am not admin or cannot open are left for PowerShell', async () => {
  const { calls, posts, bulk } = adminTenant();
  const prev = await bulk.processSite({ url: ORIGIN + '/sites/a', title: 'A' }, [SAB.toAccount('ann@contoso.com'), SAB.toAccount('bob@contoso.com')], 'remove', false);
  assert.deepStrictEqual(prev.map((r) => r.outcome), ['Not a site collection admin', 'Would be removed']);
  assert.deepStrictEqual(posts, [], 'no writes in a preview');
  const b = await bulk.processSite({ url: ORIGIN + '/sites/b', title: 'B' }, [SAB.toAccount('ann@contoso.com'), SAB.toAccount('carol@contoso.com')], 'add', true);
  assert.deepStrictEqual(b.map((r) => [r.outcome.substring(0, 12), r.blocked]), [['Not changed:', true], ['Already a si', false]]);
  assert.ok(calls.some((x) => /web\/currentuser/.test(x)), 'checks my own rights when I am not in the list');
  assert.deepStrictEqual(posts, []);
  const locked = await bulk.processSite({ url: ORIGIN + '/sites/locked', title: 'L' }, [SAB.toAccount('ann@contoso.com')], 'add', true);
  assert.deepStrictEqual([locked[0].outcome, locked[0].blocked, locked[0].before], ['Not changed: you cannot open this site', true, 'Unknown']);
  await assert.rejects(() => bulk.processSite({ url: ORIGIN + '/sites/down', title: 'D' }, [SAB.toAccount('ann@contoso.com')], 'add', true), /Failed to fetch/, 'connection problems are thrown so the run can pause');
});

test('site admins: the job saves and resumes like the access report', async () => {
  const store = {};
  global.window = global.window || {};
  const had = global.window.localStorage;
  global.window.localStorage = { getItem: (k) => (k in store ? store[k] : null), setItem: (k, v) => { store[k] = String(v); }, removeItem: (k) => { delete store[k]; } };
  try {
    const sites = [{ url: 'u0', title: 't0' }, { url: 'u1', title: 't1' }, { url: 'u2', title: 't2' }];
    const job = { v: 1, id: 'x', action: 'add', apply: true, accounts: [SAB.toAccount('ann@contoso.com')], speed: 'gentle', next: 2, pending: [0], rows: [], failed: [], started: 1, saved: 1, finished: false, total: 3 };
    assert.ok(await SAB.saveAdminJob(job, sites));
    const back = await SAB.loadAdminJob();
    assert.deepStrictEqual(SAB.remainingAdmin(back.job), [0, 2]);
    assert.strictEqual(store['spAdminCenter.accessScan.job.v1'], undefined, 'separate from the access report');
    await SAB.clearAdminJob();
    assert.strictEqual(await SAB.loadAdminJob(), undefined);
  } finally {
    global.window.localStorage = had;
  }
});

// ---------------------------------------------------------------- permission matrix
const PM = src('services/PermissionMatrix');

function matrixTenant() {
  const calls = [];
  const L = (upn) => 'i:0#.f|membership|' + upn;
  const role = (name, kind) => ({ results: [{ Name: name, RoleTypeKind: kind || 0 }] });
  const ra = (member, name, kind) => ({ PrincipalId: member.Id, Member: member, RoleDefinitionBindings: role(name, kind) });
  const OWN = { Id: 3, Title: 'M Owners', PrincipalType: 8, LoginName: 'M Owners' };
  const MEM = { Id: 4, Title: 'M Members', PrincipalType: 8, LoginName: 'M Members' };
  const SG = { Id: 20, Title: 'SG', PrincipalType: 4, LoginName: 'c:0t.c|tenant|11111111-1111-1111-1111-111111111111' };
  const ALL = { Id: 21, Title: 'Everyone except external users', PrincipalType: 4, LoginName: 'c:0-.f|rolemanager|spo-grid-all-users/abc' };
  const BOB = { Id: 30, Title: 'Bob', PrincipalType: 1, LoginName: L('bob@contoso.com') };
  const ANN = { Id: 31, Title: 'Ann', PrincipalType: 1, LoginName: L('ann@contoso.com') };
  const D = '/sites/m/Shared Documents';
  const routes = [
    [/\/sites\/m\/_api\/web\/siteusers\?\$filter=IsSiteAdmin/, () => ({ value: [{ LoginName: L('me@contoso.com') }] })],
    [/\/sites\/m\/_api\/web\/sitegroups\/getbyid\(3\)\/users/, () => ({ value: [{ LoginName: L('owner@contoso.com') }] })],
    [/\/sites\/m\/_api\/web\/sitegroups\/getbyid\(4\)\/users/, () => ({ value: [{ LoginName: L('ann@contoso.com') }, { LoginName: 'c:0o.c|federateddirectoryclaimprovider|22222222-2222-2222-2222-222222222222' }] })],
    [/\/sites\/m\/_api\/web\?\$select/, () => ({ Title: 'M', Url: ORIGIN + '/sites/m', ServerRelativeUrl: '/sites/m', HasUniqueRoleAssignments: true })],
    [/\/sites\/m\/_api\/web\/roleassignments/, () => ({ value: [ra(OWN, 'Full Control'), ra(MEM, 'Edit'), ra(SG, 'Read'), ra(ANN, 'Limited Access', 1)] })],
    [/\/sites\/m\/_api\/web\/lists\?/, () => ({ value: [
      { Id: 'd', Title: 'Documents', BaseType: 1, ItemCount: 5, HasUniqueRoleAssignments: false, RootFolder: { ServerRelativeUrl: D } },
      { Id: 'h', Title: 'HR', BaseType: 1, ItemCount: 0, HasUniqueRoleAssignments: true, RootFolder: { ServerRelativeUrl: '/sites/m/HR' } },
      { Id: 't', Title: 'Tasks', BaseType: 0, ItemCount: 1, HasUniqueRoleAssignments: false, RootFolder: { ServerRelativeUrl: '/sites/m/Lists/Tasks' } },
      { Id: 's', Title: 'Sys', BaseType: 0, ItemCount: 1, IsSystemList: true, RootFolder: { ServerRelativeUrl: '/sites/m/Sys' } }
    ] })],
    [/lists\(guid'h'\)\/roleassignments/, () => ({ value: [ra(SG, 'Contribute'), ra(ANN, 'Limited Access', 1)] })],
    [/lists\(guid'd'\)\/items\?.*skiptoken/, () => ({ value: [
      { Id: 5, FileRef: D + '/Secret', FileLeafRef: 'Secret', FSObjType: 1, HasUniqueRoleAssignments: true },
      { Id: 6, FileRef: D + '/Secret/x.docx', FileLeafRef: 'x.docx', FSObjType: 0, HasUniqueRoleAssignments: true }
    ] })],
    [/lists\(guid'd'\)\/items\?/, () => ({ value: [
      { Id: 1, FileRef: D + '/a.docx', FileLeafRef: 'a.docx', FSObjType: 0, HasUniqueRoleAssignments: false },
      { Id: 3, FileRef: D + '/Secret/plan.docx', FileLeafRef: 'plan.docx', FSObjType: 0, HasUniqueRoleAssignments: false }
    ], 'odata.nextLink': ORIGIN + "/sites/m/_api/web/lists(guid'd')/items?%24skiptoken=Paged%3dTRUE%26p_ID%3d3&$top=5000" })],
    [/lists\(guid'd'\)\/items\(5\)\/roleassignments/, () => ({ value: [ra(BOB, 'Full Control')] })],
    [/lists\(guid'd'\)\/items\(6\)\/roleassignments/, () => ({ value: [ra(ALL, 'Read')] })],
    [/lists\(guid'd'\)\/items\(5\)\/getusereffectivepermissions/, () => ({ Low: 4294967295, High: 2147483647 })],
    [/lists\(guid'd'\)\/items\(6\)\/getusereffectivepermissions/, () => ({ Low: 0, High: 0 })],
    [/lists\(guid'h'\)\/getusereffectivepermissions/, () => ({ Low: 0, High: 0 })],
    [/\/sites\/m\/_api\/web\/getusereffectivepermissions/, () => ({ Low: 0, High: 0 })],
    [/lists\(guid't'\)\/items\?/, () => ({ value: [{ Id: 1, Title: 'Fix it', FileRef: '/sites/m/Lists/Tasks/1_.000', FileLeafRef: '1_.000', FSObjType: 0, HasUniqueRoleAssignments: false }] })],
    [/\/sites\/m\/_api\/web\/webs/, () => ({ value: [
      { Title: 'Sub', Url: ORIGIN + '/sites/m/sub', ServerRelativeUrl: '/sites/m/sub', HasUniqueRoleAssignments: false },
      { Title: 'Sub2', Url: ORIGIN + '/sites/m/sub2', ServerRelativeUrl: '/sites/m/sub2', HasUniqueRoleAssignments: true }
    ] })],
    [/\/sites\/m\/sub2\/_api\/web\/roleassignments/, () => ({ value: [ra(ANN, 'Read')] })],
    [/\/sites\/m\/sub2\/_api\/web\/getusereffectivepermissions/, () => ({ Low: 0, High: 0 })],
    [/\/sites\/m\/sub2?\/_api\/web\/lists\?/, () => ({ value: [] })],
    [/\/sites\/m\/sub2?\/_api\/web\/webs/, () => ({ value: [] })]
  ];
  const c = make(async (m, url) => {
    const u = decodeURIComponent(url);
    calls.push(u.replace(ORIGIN, ''));
    if (/\/sites\/locked\//.test(u)) return json({ error: { message: { value: 'Access denied.' } } }, 403);
    // Most specific sub-site routes first.
    const sub = routes.filter(([re]) => /\/sites\/m\/sub/.test(re.source)).concat(routes.filter(([re]) => !/\/sites\/m\/sub/.test(re.source)));
    for (const [re, fn] of sub) {
      if (re.test(u)) return json(fn());
    }
    return json({ error: { message: { value: 'no route ' + u } } }, 404);
  });
  return { calls, scanner: new PM.PermissionMatrixScanner(c) };
}

const P_ANN = { kind: 'user', key: 'ann@contoso.com', label: 'Ann', groups: { '22222222-2222-2222-2222-222222222222': 'Team' } };
const P_BOB = { kind: 'user', key: 'bob@contoso.com', label: 'Bob', groups: { '11111111-1111-1111-1111-111111111111': 'SG' } };
const P_SG = { kind: 'security', key: '11111111-1111-1111-1111-111111111111', label: 'SG (security group)', groups: {} };
const P_GUEST = { kind: 'user', key: 'carol_x.com#ext#@contoso.onmicrosoft.com', label: 'Carol', groups: {}, external: true };
const P_ME = { kind: 'user', key: 'me@contoso.com', label: 'Me', groups: {} };

test('permission matrix: claims, groups, Everyone and guests', () => {
  assert.strictEqual(PM.claimMatch('i:0#.f|membership|Ann@contoso.com', P_ANN), 'Direct');
  assert.strictEqual(PM.claimMatch('c:0o.c|federateddirectoryclaimprovider|22222222-2222-2222-2222-222222222222', P_ANN), 'Via group Team');
  assert.strictEqual(PM.claimMatch('c:0o.c|federateddirectoryclaimprovider|22222222-2222-2222-2222-222222222222_o', P_ANN), undefined, 'members are not owners');
  assert.strictEqual(PM.claimMatch('c:0o.c|federateddirectoryclaimprovider|22222222-2222-2222-2222-222222222222_o', Object.assign({}, P_ANN, { owns: { '22222222-2222-2222-2222-222222222222': 'Team' } })), 'Owner of Team');
  assert.strictEqual(PM.claimMatch('c:0t.c|tenant|11111111-1111-1111-1111-111111111111', P_SG), 'Direct');
  assert.strictEqual(PM.claimMatch('c:0(.s|true', P_GUEST), 'Everyone');
  assert.strictEqual(PM.claimMatch('c:0-.f|rolemanager|spo-grid-all-users/abc', P_GUEST), undefined, 'guests are external');
  assert.strictEqual(PM.claimMatch('c:0-.f|rolemanager|spo-grid-all-users/abc', P_BOB), 'Everyone except external users');
  assert.strictEqual(PM.claimMatch('c:0-.f|rolemanager|spo-grid-all-users/abc', P_SG), undefined, 'a group is not "everyone"');
  assert.strictEqual(PM.claimMatch('i:0#.f|membership|bob@contoso.com', P_SG), undefined);
});

test('permission matrix: a whole site down to files, with how', async () => {
  const { scanner, calls } = matrixTenant();
  const ps = [P_ANN, P_BOB, P_SG, P_GUEST, P_ME];
  const { rows, notes } = await scanner.scanSite({ url: ORIGIN + '/sites/m/', title: 'M' }, ps, { subsites: true, lists: true, depth: 'unique', noAccessRows: false }, () => false);
  assert.deepStrictEqual(notes, []);
  const by = (name) => rows.filter((r) => r.name === name)[0];
  const cell = (name, i) => (by(name) ? by(name).cells[i] : 'missing');
  // Site: Ann through the Members group, Bob and SG through SG, me as site collection admin; Limited Access ignored.
  assert.deepStrictEqual(cell('M', 0), { l: 'Edit', h: 'SharePoint group M Members' });
  assert.deepStrictEqual(cell('M', 1), { l: 'Read', h: 'Via group SG' });
  assert.deepStrictEqual(cell('M', 2), { l: 'Read', h: 'Direct' });
  assert.strictEqual(cell('M', 3), null);
  assert.deepStrictEqual(cell('M', 4), { l: 'Full Control', h: 'Site collection admin' });
  // HR has its own permissions: Ann only has Limited Access there = no access.
  assert.strictEqual(cell('HR', 0), null);
  assert.deepStrictEqual(cell('HR', 2), { l: 'Contribute', h: 'Direct' });
  assert.ok(by('HR').unique);
  // Inheriting library and list take the site's answer; system lists are left out.
  assert.deepStrictEqual(cell('Documents', 0), cell('M', 0));
  assert.ok(by('Tasks') && by('Tasks').type === 'List');
  assert.ok(!by('Sys'));
  // Only objects with their own permissions (folder came after its file in id order: page 2).
  const files = rows.filter((r) => ['Folder', 'File', 'Item'].indexOf(r.type) >= 0).map((r) => r.type + ' ' + r.name);
  assert.deepStrictEqual(files, ['Folder Shared Documents/Secret', 'File Shared Documents/Secret/x.docx']);
  assert.deepStrictEqual(cell('Shared Documents/Secret', 1), { l: 'Full Control', h: 'Direct' });
  assert.strictEqual(cell('Shared Documents/Secret', 0), null);
  assert.deepStrictEqual(cell('Shared Documents/Secret/x.docx', 1), { l: 'Read', h: 'Everyone except external users' });
  assert.strictEqual(cell('Shared Documents/Secret/x.docx', 3), null, 'guest');
  assert.strictEqual(by('Shared Documents/Secret').url, ORIGIN + '/sites/m/Shared Documents/Secret');
  // Subsites: inherited one copies the site; the unique one is read.
  assert.deepStrictEqual(cell('Sub', 0), cell('M', 0));
  assert.strictEqual(by('Sub').type, 'Subsite');
  assert.deepStrictEqual(cell('Sub2', 0), { l: 'Read', h: 'Direct' });
  // One role-assignment request per object with its own permissions; group members once each.
  assert.strictEqual(calls.filter((u) => /roleassignments/.test(u)).length, 5);
  assert.strictEqual(calls.filter((u) => /sitegroups/.test(u)).length, 2);
  assert.strictEqual(calls.filter((u) => /lists\(guid'h'\)\/items/.test(u)).length, 0, 'empty list not read');
});

test('permission matrix: every item (inherited from the nearest folder), lists only, no-access rows', async () => {
  const all = await matrixTenant().scanner.scanSite({ url: ORIGIN + '/sites/m', title: 'M' }, [P_BOB, P_ANN], { subsites: false, lists: true, depth: 'all', noAccessRows: false }, () => false);
  const by = (name) => all.rows.filter((r) => r.name === name)[0];
  assert.deepStrictEqual(by('Shared Documents/Secret/plan.docx').cells[0], { l: 'Full Control', h: 'Direct' }, 'inherits from the unique folder');
  assert.ok(!by('Shared Documents/Secret/plan.docx').unique);
  assert.deepStrictEqual(by('Shared Documents/a.docx').cells[0], { l: 'Read', h: 'Via group SG' }, 'inherits from the library');
  assert.strictEqual(by('Tasks/Fix it').type, 'Item');
  assert.strictEqual(by('Tasks/Fix it').url, ORIGIN + '/sites/m/Lists/Tasks/DispForm.aspx?ID=1');
  assert.ok(!all.rows.some((r) => r.type === 'Subsite'));
  const shallow = await matrixTenant().scanner.scanSite({ url: ORIGIN + '/sites/m', title: 'M' }, [P_GUEST], { subsites: false, lists: false, depth: 'lists', noAccessRows: true }, () => false);
  assert.deepStrictEqual(shallow.rows.map((r) => r.type + ' ' + r.name + ' ' + (r.cells[0] ? 'yes' : 'no')), ['Site M no', 'Library Documents no', 'Library HR no']);
  const none = await matrixTenant().scanner.scanSite({ url: ORIGIN + '/sites/m', title: 'M' }, [P_GUEST], { subsites: true, lists: true, depth: 'all', noAccessRows: false }, () => false);
  assert.deepStrictEqual(none.rows, []);
});

test('permission matrix: effective-permission fallback, stop, and errors', async () => {
  const dave = { kind: 'user', key: 'bob@contoso.com', label: 'Bob (effective)' };
  const t = matrixTenant();
  const r = await t.scanner.scanSite({ url: ORIGIN + '/sites/m', title: 'M' }, [dave], { subsites: false, lists: false, depth: 'unique', noAccessRows: false }, () => false);
  assert.deepStrictEqual(r.rows.map((x) => x.name + ' ' + x.cells[0].l + ' ' + x.cells[0].h), ['Shared Documents/Secret Full control Effective permission']);
  assert.ok(t.calls.some((u) => /items\(5\)\/getusereffectivepermissions\(@v\)\?@v='i:0#.f\|membership\|bob@contoso.com'/.test(u)));
  let n = 0;
  await assert.rejects(() => matrixTenant().scanner.scanSite({ url: ORIGIN + '/sites/m', title: 'M' }, [P_BOB], { subsites: true, lists: true, depth: 'all', noAccessRows: false }, () => ++n > 3), (e) => e instanceof CancelledError);
  await assert.rejects(() => matrixTenant().scanner.scanSite({ url: ORIGIN + '/sites/locked', title: 'L' }, [P_BOB], { subsites: true, lists: true, depth: 'all', noAccessRows: false }, () => false), (e) => /cannot open/.test(PM.matrixError(e)));
});

test('permission matrix: CSV exports', () => {
  const rows = [
    { site: 's', web: 's', type: 'Site', name: 'S', url: 's', unique: true, cells: [{ l: 'Read', h: 'Direct' }, null] },
    { site: 's', web: 's', type: 'File', name: 'D/f.docx', url: 's/D/f.docx', unique: false, cells: [null, { l: 'Edit', h: 'Via group X' }] }
  ];
  const ps = [{ label: 'Ann' }, { label: 'SG' }];
  const m = PM.matrixCsv(ps, rows);
  assert.deepStrictEqual(m.headers, ['Site collection', 'Site', 'Type', 'Name', 'URL', 'Own permissions', 'Ann', 'Ann - how', 'SG', 'SG - how']);
  assert.deepStrictEqual(m.rows[1], ['s', 's', 'File', 'D/f.docx', 's/D/f.docx', 'Inherits', '', '', 'Edit', 'Via group X']);
  const d = PM.detailedCsv(ps, rows);
  assert.strictEqual(d.rows.length, 2);
  assert.deepStrictEqual(d.rows[0].slice(-3), ['Ann', 'Read', 'Direct']);
  assert.deepStrictEqual(d.rows[1].slice(-3), ['SG', 'Edit', 'Via group X']);
});

// ---------------------------------------------------------------- site source (CSV) and subsites
const SRC = src('services/siteSource');
const ASC = src('services/AccessScan');

test('site list from the imported CSV: archived apart, deleted and OneDrive left out', async () => {
  const tenant = {
    loadIndex: async () => ({ snapshots: [{ file: 'x', t: 1764000000 }], mapping: { archived: 'Archive status' }, lastFile: { name: 'sites.csv' } }),
    loadLatestSnapshot: async () => ({
      t: 1764000000,
      u: ['/sites/a', '/sites/b', '/sites/c', 'https://contoso-my.sharepoint.com/personal/x', '/', '/sites/A'],
      b: [1, 2, 3, 4, 5, 6],
      q: [],
      s: [0, 1, 2, 0, 0, 0],
      titles: { '/sites/a': 'Alpha' }
    })
  };
  const r = await SRC.csvSites(tenant, ORIGIN + '/sites/it');
  assert.deepStrictEqual(r.sites, [{ url: ORIGIN + '/sites/a', title: 'Alpha' }, { url: ORIGIN, title: 'contoso.sharepoint.com' }]);
  assert.deepStrictEqual(r.archived, [{ url: ORIGIN + '/sites/b', title: 'b' }]);
  assert.ok(r.archiveKnown);
  assert.strictEqual(r.at.getTime(), 1764000000 * 1000);
  assert.strictEqual(r.file, 'sites.csv');
  const none = await SRC.csvSites({ loadIndex: async () => ({ snapshots: [] }), loadLatestSnapshot: async () => undefined }, ORIGIN);
  assert.strictEqual(none, undefined);
  const noArchive = await SRC.csvSites({ loadIndex: async () => ({ snapshots: [], mapping: {} }), loadLatestSnapshot: async () => ({ t: 1, u: ['/sites/a'], b: [1], q: [] }) }, ORIGIN);
  assert.ok(!noArchive.archiveKnown);
});

function subsiteTenant() {
  const calls = [];
  const READ = { Low: '138612833', High: '176' };
  const NONE = { Low: '0', High: '0' };
  const c = make(async (m, url) => {
    const u = decodeURIComponent(url).replace(ORIGIN, '');
    calls.push(u);
    const web = u.split('/_api/')[0];
    const api = u.split('/_api/')[1];
    if (/^web\/webs/.test(api)) {
      if (web === '/sites/p') return json({ value: [{ Title: 'Child', Url: ORIGIN + '/sites/p/child', HasUniqueRoleAssignments: false }, { Title: 'Own', Url: ORIGIN + '/sites/p/own', HasUniqueRoleAssignments: true }] });
      if (web === '/sites/p/own') return json({ value: [{ Title: 'Deep', Url: ORIGIN + '/sites/p/own/deep', HasUniqueRoleAssignments: false }] });
      return json({ value: [] });
    }
    if (/getusereffectivepermissions/.test(api)) return json(web === '/sites/p' ? NONE : READ);
    if (/^web\/lists\?/.test(api)) return json({ value: [{ Id: 'l', Title: 'Docs', BaseType: 1, HasUniqueRoleAssignments: false, RootFolder: { ServerRelativeUrl: web + '/Docs' } }] });
    if (/siteusers\?\$filter/.test(api)) return json({ value: web === '/sites/p' ? [{ Id: 9, LoginName: 'c:0t.c|tenant|x' }] : [] });
    if (/siteusers\/getbyid\(9\)\/groups/.test(api)) return json({ value: [] });
    if (/^web\/roleassignments/.test(api)) return json({ value: web === '/sites/p/own' ? [{ PrincipalId: 9, RoleDefinitionBindings: [{ Name: 'Edit', RoleTypeKind: 6 }] }] : [] });
    return json({ error: { message: { value: 'no route ' + u } } }, 404);
  });
  return { c, calls };
}

test('subsites: "has subsites" check, and the access report scanning every subsite', async () => {
  const t = subsiteTenant();
  assert.strictEqual(await SRC.hasSubsites(t.c, ORIGIN + '/sites/p/'), true);
  assert.strictEqual(await SRC.hasSubsites(t.c, ORIGIN + '/sites/q'), false);
  assert.ok(/\/sites\/p\/_api\/web\/webs\?\$select=Id&\$top=1$/.test(t.calls[0]), t.calls[0]);
  const scanner = new ASC.AccessScanner(t.c, ORIGIN + '/sites/it');
  // Person: no access on the top site, Read on the subsite with its own permissions, inherited below it.
  const rows = await scanner.scanSite({ url: ORIGIN + '/sites/p', title: 'P' }, { kind: 'user', key: 'ann@contoso.com', label: 'Ann' }, true, true);
  const lvl = rows.length ? rows[0].level : '';
  assert.ok(lvl && lvl !== 'No access', lvl);
  assert.deepStrictEqual(rows.map((r) => [r.object, r.title, r.level, r.how]), [
    ['Subsite', 'Own', lvl, 'Effective permission (own permissions)'],
    ['Library', 'Docs', lvl, 'Inherits from subsite'],
    ['Subsite', 'Deep', lvl, 'Inherits from parent site'],
    ['Library', 'Docs', lvl, 'Inherits from subsite']
  ]);
  assert.strictEqual(rows[2].url, ORIGIN + '/sites/p/own/deep');
  assert.ok(!t.calls.some((u) => /\/sites\/p\/child\/_api\/web\/getusereffectivepermissions/.test(u)), 'an inheriting subsite costs no permission check');
  // Without subsites: only the top site.
  assert.deepStrictEqual(await scanner.scanSite({ url: ORIGIN + '/sites/p', title: 'P' }, { kind: 'user', key: 'ann@contoso.com', label: 'Ann' }, false, false), []);
  // Group: found in the site collection, Edit on the subsite with its own permissions and the one below.
  const gr = await scanner.scanSite({ url: ORIGIN + '/sites/p', title: 'P' }, { kind: 'security', key: 'x', label: 'G' }, false, true);
  assert.deepStrictEqual(gr.map((r) => [r.object, r.title, r.level]), [['Subsite', 'Own', 'Edit'], ['Subsite', 'Deep', 'Edit']]);
  // A group unknown to the site collection never pays for the subsite listing.
  const t2 = subsiteTenant();
  assert.deepStrictEqual(await new ASC.AccessScanner(t2.c, ORIGIN).scanSite({ url: ORIGIN + '/sites/q', title: 'Q' }, { kind: 'security', key: 'x', label: 'G' }, true, true), []);
  assert.strictEqual(t2.calls.length, 1);
});

// ---------------------------------------------------------------- CSV from any site, folder or subfolder
function otherSiteEnv() {
  const calls = [];
  const c = make(async (m, url) => {
    const u = decodeURIComponent(url).replace(ORIGIN, '');
    calls.push(u);
    // Sites that exist: /sites/reports and its subsite /sites/reports/fin; /sites/secret denies.
    const web = u.split('/_api/')[0];
    if (/\/_api\/web\?\$select=Url,Title/.test(u)) {
      if (web === '/sites/reports' || web === '/sites/reports/fin') return json({ Url: ORIGIN + web, Title: web === '/sites/reports' ? 'Reports' : 'Finance', ServerRelativeUrl: web });
      if (web === '/sites/secret') return json({ error: { message: 'Access denied.' } }, 403);
      return json({ error: { message: 'Not found' } }, 404);
    }
    if (/GetList\('\/sites\/reports\/Shared Documents'\)\/items/.test(u)) {
      // Like SharePoint: the hidden File_x0020_Size field cannot be selected on items.
      if (/File_x0020_Size/.test(u)) return json({ error: { message: { value: "The field or property 'File_x0020_Size' does not exist." } } }, 400);
      const D = '/sites/reports/Shared Documents';
      if (/skiptoken/.test(u)) return json({ value: [{ FileLeafRef: 'Sites 2026-12-08.csv', FileRef: D + '/PowerBI Dashboard/2026/12/Sites 2026-12-08.csv', FSObjType: 0, Modified: '2026-12-08T06:00:00Z', File: { Length: '900' } }] });
      return json({
        value: [
          { FileLeafRef: 'PowerBI Dashboard', FileRef: D + '/PowerBI Dashboard', FSObjType: 1 },
          { FileLeafRef: 'top.csv', FileRef: D + '/top.csv', FSObjType: 0, Modified: '2026-12-01T00:00:00Z', File: { Length: '10' } },
          { FileLeafRef: 'Sites 2026-12-07.csv', FileRef: D + '/PowerBI Dashboard/2026/12/Sites 2026-12-07.csv', FSObjType: 0, Modified: '2026-12-07T06:00:00Z', File: { Length: '800' } },
          { FileLeafRef: 'readme.txt', FileRef: D + '/PowerBI Dashboard/readme.txt', FSObjType: 0 },
          { FileLeafRef: 'x.csv', FileRef: D + '/PowerBI Dashboards-old/x.csv', FSObjType: 0 }
        ],
        'odata.nextLink': ORIGIN + "/sites/reports/_api/web/GetList('/sites/reports/Shared%20Documents')/items?%24skiptoken=Paged%3dTRUE%26p_ID%3d5&%24top=5000"
      });
    }
    if (/GetFileByServerRelativeUrl\('[^']+'\)\/\$value/.test(u)) return new Response('a,b\n', { status: 200 });
    return json({ error: { message: 'unexpected ' + u } }, 500);
  });
  return { c, calls, store: new TenantStore(c, ORIGIN + '/sites/admin') };
}

test('CSV import: any site, library or folder address resolves to its site and folder', async () => {
  const { store, calls } = otherSiteEnv();
  assert.deepStrictEqual(await store.resolveLocation(ORIGIN + '/sites/reports'), { webUrl: ORIGIN + '/sites/reports', title: 'Reports', folder: undefined });
  assert.deepStrictEqual(await store.resolveLocation(ORIGIN + '/sites/reports/Shared%20Documents/PowerBI%20Dashboard'), { webUrl: ORIGIN + '/sites/reports', title: 'Reports', folder: '/sites/reports/Shared Documents/PowerBI Dashboard' });
  assert.deepStrictEqual(
    await store.resolveLocation(ORIGIN + '/sites/reports/Shared%20Documents/Forms/AllItems.aspx?id=%2Fsites%2Freports%2FShared%20Documents%2FPowerBI%20Dashboard%2F2026&viewid=x'),
    { webUrl: ORIGIN + '/sites/reports', title: 'Reports', folder: '/sites/reports/Shared Documents/PowerBI Dashboard/2026' }
  );
  assert.deepStrictEqual(await store.resolveLocation(ORIGIN + '/sites/reports/fin/Docs/a'), { webUrl: ORIGIN + '/sites/reports/fin', title: 'Finance', folder: '/sites/reports/fin/Docs/a' }, 'subsite wins');
  assert.strictEqual((await store.resolveLocation(ORIGIN + '/sites/reports/Shared%20Documents/x.csv')).folder, undefined, 'a file address opens its site');
  await assert.rejects(() => store.resolveLocation(ORIGIN + '/sites/secret/Shared%20Documents'), /do not have access/);
  await assert.rejects(() => store.resolveLocation('https://evil.example.com/sites/a'), /Only sites on/);
  await assert.rejects(() => store.resolveLocation('reports'), /full address/);
  assert.ok(calls.every((u) => !/evil/.test(u)));
});

test('CSV import: files in subfolders are found, newest first, with where they are', async () => {
  const { store, calls } = otherSiteEnv();
  const r = await store.listCsvFilesDeep('/sites/reports/Shared Documents', '/sites/reports/Shared Documents/PowerBI Dashboard', ORIGIN + '/sites/reports');
  assert.deepStrictEqual(r.files.map((f) => [f.name, f.where]), [['Sites 2026-12-08.csv', '2026/12'], ['Sites 2026-12-07.csv', '2026/12']]);
  assert.strictEqual(r.files[0].size, 900);
  assert.ok(!r.truncated);
  assert.ok(calls.some((u) => /^\/sites\/reports\/_api\/web\/GetList/.test(u)), 'read on the other site');
  const all = await store.listCsvFilesDeep('/sites/reports/Shared Documents', '/sites/reports/Shared Documents', ORIGIN + '/sites/reports');
  assert.deepStrictEqual(all.files.map((f) => f.where), ['PowerBI Dashboard/2026/12', 'PowerBI Dashboard/2026/12', '', 'PowerBI Dashboards-old']);
  const cut = await store.listCsvFilesDeep('/sites/reports/Shared Documents', '/sites/reports/Shared Documents', ORIGIN + '/sites/reports', 5);
  assert.ok(cut.truncated);
  await store.readCsv('/sites/reports/Shared Documents/top.csv', ORIGIN + '/sites/reports');
  assert.ok(/^\/sites\/reports\/_api\/web\/GetFileByServerRelativeUrl\('\/sites\/reports\/Shared Documents\/top.csv'\)\/\$value$/.test(calls[calls.length - 1]), calls[calls.length - 1]);
  assert.throws(() => store.readCsv('/x.csv', 'https://evil.example.com/sites/a'), /Only sites on/);
});

test('CSV import: the source site, library and subfolder setting are remembered for "import newest"', async () => {
  const { env, store } = tenantEnv();
  await store.importCsv(csvFor({ '/sites/a': 10 }), MAPPING, { t: NOW, fileName: 's.csv', folder: '/sites/reports/Shared Documents/PowerBI Dashboard', folderWeb: ORIGIN + '/sites/reports', library: '/sites/reports/Shared Documents', deep: true, modified: NOW }, GE.DEFAULT_SETTINGS);
  let idx = await store.loadIndex(true);
  assert.strictEqual(idx.folderWeb, ORIGIN + '/sites/reports');
  assert.strictEqual(idx.library, '/sites/reports/Shared Documents');
  assert.strictEqual(idx.deep, true);
  // A live sync (no folder) keeps where the CSV comes from.
  await store.importCsv(csvFor({ '/sites/a': 11 }), MAPPING, { t: NOW + 86400, fileName: 'sync', keepMapping: true }, GE.DEFAULT_SETTINGS);
  idx = await store.loadIndex(true);
  assert.strictEqual(idx.folderWeb, ORIGIN + '/sites/reports');
  assert.strictEqual(idx.deep, true);
  // A local file from this site: back to this site.
  await store.importCsv(csvFor({ '/sites/a': 12 }), MAPPING, { t: NOW + 2 * 86400, fileName: 'x.csv', folder: '/sites/admin/Shared Documents', modified: NOW }, GE.DEFAULT_SETTINGS);
  idx = await store.loadIndex(true);
  assert.strictEqual(idx.folderWeb, undefined);
  assert.strictEqual(idx.deep, false);
  assert.ok(env.writes.length > 0);
});

test('lost sign-in: a 401/403 or network error counts as a lost session only when the home site stops answering too', async () => {
  const SES = src('services/session.ts');
  const { HttpError, CancelledError } = src('core/SPClient.ts');
  let homeUp = true;
  const c = make(async (m, url) => (homeUp || !/currentuser/.test(url) ? json({ Id: 1 }) : json({ error: { message: { value: 'Unauthorized' } } }, 401)));
  const home = ORIGIN + '/sites/admin';
  assert.strictEqual(await SES.lostSession(c, home, new HttpError(403, 'Access denied', ORIGIN + '/sites/x')), false, 'home still answers: that one site is closed to you');
  homeUp = false;
  assert.strictEqual(await SES.lostSession(c, home, new HttpError(401, 'x', ORIGIN + '/sites/x')), true, 'home does not answer either: the sign-in is gone');
  assert.strictEqual(await SES.lostSession(c, home, new TypeError('Failed to fetch')), true, 'a dropped connection pauses too');
  assert.strictEqual(await SES.lostSession(c, home, new HttpError(404, 'Not found', ORIGIN + '/sites/x')), false, 'a missing site is that site, not the session');
  assert.strictEqual(SES.maybeSessionError(new CancelledError()), false);
});

test('long scans: storage falls back to localStorage without IndexedDB, and worker-free timers still fire', async () => {
  const JS = src('services/jobStore.ts');
  const T = src('core/timer.ts');
  const store = {};
  global.window = global.window || {};
  const had = global.window.localStorage;
  global.window.localStorage = { getItem: (k) => (k in store ? store[k] : null), setItem: (k, v) => { store[k] = String(v); }, removeItem: (k) => { delete store[k]; } };
  try {
    const job = { v: 1, total: 1, saved: 0, autoResume: true };
    assert.strictEqual(await JS.saveJobRecord('k.job', 'k.sites', job, [{ url: 'u', title: 't' }]), true);
    const back = await JS.loadJobRecord('k.job', 'k.sites');
    assert.strictEqual(back.job.autoResume, true, 'the "carry on by itself" flag survives a reload');
    assert.deepStrictEqual(back.sites, [{ url: 'u', title: 't' }]);
    await JS.dropRecords(['k.job', 'k.sites']);
    assert.strictEqual(await JS.loadJobRecord('k.job', 'k.sites'), undefined);
  } finally {
    global.window.localStorage = had;
  }
  const t0 = Date.now();
  await T.sleep(30);
  assert.ok(Date.now() - t0 >= 25);
  let fired = 0;
  const cancel = T.later(() => fired++, 20);
  cancel();
  await T.sleep(40);
  assert.strictEqual(fired, 0, 'a cancelled timer never fires');
  assert.strictEqual(await T.keepAwake('test', async () => 7), 7, 'without Web Locks the work just runs');
});

test('external sharing: the CSV sharing column is read in every form and kept with the snapshot', async () => {
  const SI = src('services/StorageImport.ts');
  assert.deepStrictEqual(['Anyone', 'New and existing guests', 'Existing guests', 'Only people in your organization', 'ExternalUserAndGuestSharing', 'ExternalUserSharingOnly', 'ExistingExternalUserSharingOnly', 'Disabled', '2', '1', '3', '0', '', 'whatever'].map(SI.sharingLevel), [4, 3, 2, 1, 4, 3, 2, 1, 4, 3, 2, 1, 0, 0]);
  const rows = [['URL', 'Storage used (GB)', 'External sharing'], ['https://contoso.sharepoint.com/sites/a', '1', 'Anyone'], ['https://contoso.sharepoint.com/sites/b', '2', 'Only people in your organization']];
  const map = SI.detectMapping(rows[0], rows.slice(1));
  assert.strictEqual(map.sharing, 'External sharing', 'found by its name');
  const r = SI.buildSnapshot(rows, map, 'https://contoso.sharepoint.com', 1);
  assert.deepStrictEqual(r.data.sh, [4, 1]);
  const old = { url: 'URL', storage: 'Storage used (GB)', storageUnit: 'gb', quotaUnit: 'mb', excludeOneDrive: true };
  assert.strictEqual(SI.withNewColumns(old, rows[0]).sharing, 'External sharing', 'a mapping saved before the column existed picks it up');
  assert.strictEqual(SI.withNewColumns(Object.assign({}, old, { sharing: '' }), rows[0]).sharing, '', 'an explicit "none" stays');
});

test('external sharing: shared files come from search in DocId pages, with list and item ids', async () => {
  const ES = src('services/ExternalSharing.ts');
  const queries = [];
  const row = (doc, path, folder) => ({ Cells: [
    { Key: 'DocId', Value: String(doc) }, { Key: 'Path', Value: path }, { Key: 'Title', Value: 'x' }, { Key: 'SPSiteUrl', Value: ORIGIN + '/sites/a' }, { Key: 'SPWebUrl', Value: ORIGIN + '/sites/a' },
    { Key: 'IsContainer', Value: folder ? 'true' : 'false' }, { Key: 'ListId', Value: '{11111111-2222-3333-4444-555555555555}' }, { Key: 'ListItemID', Value: '7' }, { Key: 'FileLeafRef', Value: path.split('/').pop() }
  ] });
  const c = make(async (m, url) => {
    const q = decodeURIComponent(url);
    queries.push(q);
    const last = Number(/IndexDocId>(\d+)/.exec(q)[1]);
    const rows = last === 0 ? Array.from({ length: 500 }, (_, i) => row(i + 1, ORIGIN + '/sites/a/Shared Documents/f' + i + '.docx')) : last === 500 ? [row(501, ORIGIN + '/sites/a/Shared Documents/Folder', true)] : [];
    return json({ PrimaryQueryResult: { RelevantResults: { TotalRows: 501, Table: { Rows: rows } } } });
  });
  const r = await ES.findSharedFiles(new SearchApi(c), ORIGIN + '/sites/admin', { siteUrl: ORIGIN + '/sites/a/' });
  assert.strictEqual(r.files.length, 501);
  assert.strictEqual(queries.length, 2, 'one request per 500');
  assert.ok(/ViewableByExternalUsers:true/.test(queries[0]) && /Path:"https:\/\/contoso\.sharepoint\.com\/sites\/a\/\*"/.test(queries[0]), queries[0]);
  assert.strictEqual(r.files[0].listId, '11111111-2222-3333-4444-555555555555');
  assert.strictEqual(r.files[0].itemId, 7);
  assert.strictEqual(r.files[500].folder, true);
});

test('external sharing: who can open a file, from its own permissions and sharing-link groups', async () => {
  const ES = src('services/ExternalSharing.ts');
  assert.deepStrictEqual(ES.sharingLinkKind('SharingLinks.abc.AnonymousView.def'), { how: 'Anyone link', access: 'View' });
  assert.deepStrictEqual(ES.sharingLinkKind('SharingLinks.abc.OrganizationEdit.def'), { how: 'People in your organization link', access: 'Edit' });
  assert.deepStrictEqual(ES.sharingLinkKind('SharingLinks.abc.Flexible.def'), { how: 'Specific people link' });
  assert.strictEqual(ES.sharingLinkKind('Finance Members'), undefined);
  const base = ORIGIN + "/sites/a/_api/web/lists(guid'L')/items(7)";
  const c = make(async (m, url) => {
    const u = decodeURIComponent(url);
    if (u === base + '?$select=Id,HasUniqueRoleAssignments') return json({ HasUniqueRoleAssignments: true });
    if (u.indexOf(base + '/roleassignments') === 0) return json({ value: [
      { PrincipalId: 1, Member: { Id: 1, Title: 'SharingLinks.x.AnonymousEdit.y', PrincipalType: 8 }, RoleDefinitionBindings: [{ Name: 'Contribute', RoleTypeKind: 3 }] },
      { PrincipalId: 2, Member: { Id: 2, Title: 'SharingLinks.x.Flexible.z', PrincipalType: 8 }, RoleDefinitionBindings: [{ Name: 'Read', RoleTypeKind: 2 }] },
      { PrincipalId: 3, Member: { Id: 3, Title: 'Finance Owners', PrincipalType: 8 }, RoleDefinitionBindings: [{ Name: 'Full Control', RoleTypeKind: 5 }] },
      { PrincipalId: 4, Member: { Id: 4, Title: 'Pat', LoginName: 'i:0#.f|membership|pat_fabrikam.com#ext#@contoso.onmicrosoft.com', PrincipalType: 1 }, RoleDefinitionBindings: [{ Name: 'Edit', RoleTypeKind: 6 }] },
      { PrincipalId: 5, Member: { Id: 5, Title: 'Lim', LoginName: 'i:0#.f|membership|lim@contoso.com', PrincipalType: 1 }, RoleDefinitionBindings: [{ Name: 'Limited Access', RoleTypeKind: 1 }] }
    ] });
    if (/sitegroups\/getbyid\(2\)\/users/.test(u)) return json({ value: [{ Title: 'Sam Guest', LoginName: 'i:0#.f|membership|sam_x.com#ext#@contoso.onmicrosoft.com' }, { Title: 'Ann', LoginName: 'i:0#.f|membership|ann@contoso.com' }] });
    if (/sitegroups\/getbyid\(3\)\/users/.test(u)) return json({ value: [{ Title: 'Owner', LoginName: 'i:0#.f|membership|o@contoso.com' }] });
    return json({ error: { message: 'unexpected ' + u } }, 500);
  });
  const w = await ES.fileSharing(c, ORIGIN + '/sites/a', 'L', 7);
  assert.ok(w.unique);
  assert.deepStrictEqual(w.entries.map((e) => [e.how, e.access, e.external]), [
    ['Anyone link', 'Edit', true],
    ['Specific people link', 'Read', true],
    ['Direct permission', 'Edit', true],
    ['SharePoint group', 'Full Control', false]
  ], 'limited access left out; external first');
  assert.strictEqual(ES.describeEntry(w.entries[1]), 'Specific people link · Read · Sam Guest (external); Ann');
  const inh = make(async () => json({ HasUniqueRoleAssignments: false }));
  const w2 = await ES.fileSharing(inh, ORIGIN + '/sites/a', 'L', 7);
  assert.ok(!w2.unique && w2.entries.length === 0 && /no permissions of its own/.test(w2.notes[0]));
});

test('external sharing: guests per site with how they have access (one request without guests)', async () => {
  const ES = src('services/ExternalSharing.ts');
  const calls = [];
  const c = make(async (m, url) => {
    const u = decodeURIComponent(url);
    calls.push(u);
    if (/\/sites\/none\/_api\/web\/siteusers/.test(u)) return json({ value: [{ Id: 1, Title: 'Ann', LoginName: 'i:0#.f|membership|ann@contoso.com', Groups: [] }] });
    if (/\/sites\/g\/_api\/web\/siteusers/.test(u)) return json({ value: [
      { Id: 9, Title: 'Pat', Email: 'pat@fabrikam.com', LoginName: 'i:0#.f|membership|pat_fabrikam.com#ext#@contoso.onmicrosoft.com', Groups: [{ Id: 4, Title: 'G Visitors' }, { Id: 20, Title: 'SharingLinks.a.Flexible.b' }, { Id: 21, Title: 'SharingLinks.c.Flexible.d' }] },
      { Id: 10, Title: 'Old', Email: 'old@x.com', LoginName: 'i:0#.f|membership|urn%3aspo%3aguest#old@x.com', Groups: [] },
      { Id: 11, Title: 'Dir', LoginName: 'i:0#.f|membership|dir_y.com#ext#@contoso.onmicrosoft.com', IsSiteAdmin: true, Groups: [] }
    ] });
    if (/\/sites\/g\/_api\/web\/roleassignments/.test(u)) return json({ value: [{ PrincipalId: 11, Member: { Id: 11, PrincipalType: 1 }, RoleDefinitionBindings: [{ Name: 'Edit', RoleTypeKind: 6 }] }] });
    return json({ error: { message: 'unexpected ' + u } }, 500);
  });
  assert.deepStrictEqual(await ES.siteGuests(c, { url: ORIGIN + '/sites/none', title: 'None' }), []);
  assert.strictEqual(calls.length, 1, 'no guests: one request');
  const rows = await ES.siteGuests(c, { url: ORIGIN + '/sites/g', title: 'G', sharing: 3 });
  assert.deepStrictEqual(rows.map((r) => [r.name, r.how]), [
    ['Pat', 'SharePoint group: G Visitors; Sharing links on 2 items'],
    ['Old', 'Files or folders shared directly (or access already removed)'],
    ['Dir', 'Site collection admin; Direct on the site: Edit']
  ]);
  assert.deepStrictEqual(ES.guestCsvRows(rows)[0].slice(0, 4), [ORIGIN + '/sites/g', 'G', 'New and existing guests', 'Pat']);
});

test('audit log: query body, date checks, record flattening and external detection', async () => {
  const PA = src('services/PurviewAudit.ts');
  const now = Date.parse('2026-12-11T12:00:00Z');
  const p = { preset: 'external', from: '2026-12-01T00:00:00.000Z', to: '2026-12-11T00:00:00.000Z', users: ['ann@contoso.com'], object: ORIGIN + '/sites/a/*' };
  assert.strictEqual(PA.validateParams(p, now), undefined);
  assert.match(PA.validateParams(Object.assign({}, p, { from: '2026-01-01T00:00:00Z' }), now), /keeps 180 days/);
  assert.match(PA.validateParams(Object.assign({}, p, { to: '2026-11-01T00:00:00Z' }), now), /before the end/);
  assert.match(PA.validateParams(Object.assign({}, p, { object: 'sites/a' }), now), /https/);
  const b = PA.queryBody(p, 'L');
  assert.strictEqual(b['@odata.type'], '#microsoft.graph.security.auditLogQuery');
  assert.deepStrictEqual(b.recordTypeFilters, ['sharePoint', 'sharePointFileOperation', 'sharePointSharingOperation', 'sharePointListOperation']);
  assert.ok(b.operationFilters.indexOf('AnonymousLinkCreated') >= 0 && b.operationFilters.indexOf('FileAccessed') < 0);
  assert.deepStrictEqual(b.userPrincipalNameFilters, ['ann@contoso.com']);
  assert.deepStrictEqual(b.objectIdFilters, [ORIGIN + '/sites/a/*']);
  assert.strictEqual(PA.queryBody(Object.assign({}, p, { preset: 'all', users: [], object: undefined }), 'L').operationFilters, undefined, 'all: no operation filter');
  const row = PA.flattenRecord({ createdDateTime: '2026-12-05T10:00:00Z', operation: 'SharingInvitationCreated', userPrincipalName: 'ann@contoso.com', auditData: { SiteUrl: ORIGIN + '/sites/a/', ObjectId: ORIGIN + '/sites/a/Shared Documents/x.docx', ItemType: 'File', TargetUserOrGroupName: 'pat@fabrikam.com', TargetUserOrGroupType: 'Guest', ClientIP: '1.2.3.4', EventData: '<Type>Edit</Type><MembersCanShare>Yes</MembersCanShare>' } });
  assert.deepStrictEqual([row.user, row.operation, row.item, row.target, row.targetType, row.clientIp, row.details, row.external], ['ann@contoso.com', 'SharingInvitationCreated', ORIGIN + '/sites/a/Shared Documents/x.docx', 'pat@fabrikam.com', 'Guest', '1.2.3.4', 'Type: Edit; MembersCanShare: Yes', true]);
  assert.strictEqual(PA.isExternalEvent('SharingSet', 'Finance Members', 'SharePointGroup'), false);
  assert.strictEqual(PA.isExternalEvent('AnonymousLinkUsed', '', ''), true);
  assert.strictEqual(PA.isExternalEvent('AddedToSecureLink', 'i:0#.f|membership|pat_f.com#ext#@contoso.onmicrosoft.com', 'Member'), true);
  assert.strictEqual(PA.flattenRecord({ operation: 'FileAccessed', auditData: '{"ObjectId":"u"}' }).item, 'u', 'auditData as a string too');
});

test('audit log: a query is started, followed and its records read page by page through Graph', async () => {
  const PA = src('services/PurviewAudit.ts');
  let polls = 0;
  const g = graphWith(async (url, method, headers, body) => {
    if (method === 'POST' && /\/v1\.0\/security\/auditLog\/queries$/.test(url)) {
      const b = JSON.parse(body);
      assert.ok(/^SharePoint Admin Center: /.test(b.displayName));
      return gres({ id: 'q1', status: 'notStarted' }, 201);
    }
    if (/queries\/q1\?\$select=id,status/.test(url)) return gres({ id: 'q1', status: ++polls < 2 ? 'running' : 'succeeded' });
    if (/queries\/q1\/records\?\$top=1000$/.test(url)) return gres({ value: [{ createdDateTime: '2026-12-01T00:00:00Z', operation: 'FileAccessed', auditData: { ObjectId: 'a' } }], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/security/auditLog/queries/q1/records?$skiptoken=2' });
    if (/skiptoken=2/.test(url)) return gres({ value: [{ createdDateTime: '2026-12-03T00:00:00Z', operation: 'AnonymousLinkUsed', auditData: { ObjectId: 'b' } }] });
    return gres({ error: { message: 'unexpected ' + url } }, 500);
  });
  const a = new PA.PurviewAudit(g.c);
  const j = await a.start({ preset: 'files', from: '2026-12-01', to: '2026-12-02', users: [] });
  assert.strictEqual(j.queryId, 'q1');
  assert.strictEqual(await a.status('q1'), 'running');
  assert.strictEqual(await a.status('q1'), 'succeeded', 'status is never cached');
  const r = await a.records('q1');
  assert.deepStrictEqual(r.rows.map((x) => [x.item, x.external]), [['b', true], ['a', false]], 'newest first');
  assert.strictEqual(r.truncated, false);
  const G2 = src('services/GraphApi.ts');
  assert.ok(G2.GRAPH_PERMISSIONS.some((x) => x.scope === 'AuditLogsQuery-SharePoint.Read.All'));
  assert.ok(G2.hasScope(['AuditLogsQuery.Read.All'], 'AuditLogsQuery-SharePoint.Read.All'), 'the broader audit scope counts');
});

test('site owners: group sites from the group, others from the Owners group, cached a week', async () => {
  const O = src('services/siteOwners.ts');
  const G1 = '11111111-2222-3333-4444-555555555555';
  const c = make(async (m, url) => {
    const d = decodeURIComponent(url);
    if (/\/sites\/team\/_api\/site/.test(d)) return json({ GroupId: G1 });
    if (/_api\/site\?/.test(d)) return json({ GroupId: '00000000-0000-0000-0000-000000000000' });
    return json({ error: { message: { value: 'no route' } } }, 404);
  });
  const ann = { displayName: 'Ann', mail: 'ann@contoso.com' };
  const api = {
    siteAccess: async (url) =>
      /locked/.test(url)
        ? { owners: [], members: [], visitors: [], error: 'No access to this site' }
        : { owners: /team/.test(url) ? [{ displayName: 'Team Owners', mail: '' }] : [ann], members: [], visitors: [], admins: [{ displayName: 'Zoe', mail: 'zoe@contoso.com' }] }
  };
  const asked = [];
  const graph = { ownersMany: async (ids) => { asked.push(...ids); return { [G1]: [{ displayName: 'Bob', mail: 'bob@contoso.com' }, ann] }; } };
  const cache = {};
  let progress = 0;
  await O.readSiteOwners(c, api, graph, [ORIGIN + '/sites/team/', ORIGIN + '/sites/hr', ORIGIN + '/sites/locked'], cache, { onProgress: (d) => (progress = d) });
  assert.strictEqual(progress, 3);
  assert.deepStrictEqual(asked, [G1]);
  const team = cache[O.ownersKey(ORIGIN + '/sites/TEAM')];
  assert.strictEqual(team.from, 'Microsoft 365 group');
  assert.deepStrictEqual(O.ownerCells(team), ['Microsoft 365 group', '2', 'bob@contoso.com; ann@contoso.com', 'zoe@contoso.com', '']);
  assert.deepStrictEqual(O.ownerCells(cache[O.ownersKey(ORIGIN + '/sites/hr')]).slice(0, 3), ['SharePoint Owners group', '1', 'ann@contoso.com']);
  assert.deepStrictEqual(O.ownerCells(cache[O.ownersKey(ORIGIN + '/sites/locked')]), ['', '', '', '', 'No access to this site']);
  assert.deepStrictEqual(O.ownerCells(undefined), ['', '', '', '', 'Owners not read']);
  assert.strictEqual(O.OWNER_HEADERS.length, 5);
  // Only missing or week-old sites are read again; duplicates once.
  const now = Date.now();
  cache[O.ownersKey(ORIGIN + '/sites/hr')].at = now - O.OWNERS_MAX_AGE_MS - 1;
  assert.deepStrictEqual(O.sitesToRead([ORIGIN + '/sites/team', ORIGIN + '/sites/hr', ORIGIN + '/sites/HR/', ORIGIN + '/sites/new'], cache, now), [ORIGIN + '/sites/hr', ORIGIN + '/sites/new']);
  // Graph failing keeps the Owners group and says so.
  const c2 = {};
  await O.readSiteOwners(c, api, { ownersMany: async () => { throw new Error('403'); } }, [ORIGIN + '/sites/team'], c2);
  const t2 = c2[O.ownersKey(ORIGIN + '/sites/team')];
  assert.strictEqual(t2.from, 'SharePoint Owners group');
  assert.ok(/could not be read/.test(t2.error));
  // Stop is honoured.
  await assert.rejects(O.readSiteOwners(c, api, undefined, [ORIGIN + '/sites/hr'], {}, { shouldStop: () => true }), (e) => e.name === 'CancelledError' || /cancel/i.test(String(e)));
});

test('permission matrix speed: two at a time, groups read once, slim item fields, estimates', async () => {
  // inPairs: order kept, never more than two running, first error stops.
  let running = 0, peak = 0;
  const out = await PM.inPairs([30, 10, 20, 5, 1], async (ms, k) => { running++; peak = Math.max(peak, running); await new Promise((r) => setTimeout(r, ms)); running--; return k; });
  assert.deepStrictEqual(out, [0, 1, 2, 3, 4]);
  assert.strictEqual(peak, 2);
  let after = 0;
  await assert.rejects(PM.inPairs([1, 2, 3, 4, 5, 6], async (x) => { if (x === 2) throw new Error('boom'); await new Promise((r) => setTimeout(r, 5)); after++; }), /boom/);
  assert.ok(after <= 2, 'stops soon after an error');
  // A scan reads each SharePoint group once, even with objects read in parallel.
  const { scanner, calls } = matrixTenant();
  await scanner.scanSite({ url: ORIGIN + '/sites/m', title: 'M' }, [P_ANN, P_BOB, P_SG], { subsites: true, lists: true, depth: 'unique', noAccessRows: false }, () => false);
  for (const id of [3, 4]) assert.strictEqual(calls.filter((u) => u.indexOf(`sitegroups/getbyid(${id})/users`) >= 0).length, 1, 'group ' + id + ' read once');
  const lib = calls.filter((u) => /lists\(guid'd'\)\/items\?\$select/.test(u))[0];
  assert.ok(lib && !/Title|FileLeafRef/.test(lib), 'library items: no Title or FileLeafRef: ' + lib);
  assert.ok(calls.some((u) => /lists\(guid't'\)\/items\?\$select=Id,Title,/.test(u)), 'list items keep Title');
  // Estimates from measured sites.
  const t = {};
  assert.strictEqual(PM.matrixEstimate(t, 'unique', false, 100, 'gentle'), undefined, 'nothing measured');
  [2000, 4000, 3000].forEach((ms) => PM.addTiming(t, 'unique', false, ms));
  assert.strictEqual(t.unique.sites, 3);
  assert.strictEqual(Math.round(t.unique.ms), 3000);
  assert.strictEqual(PM.matrixEstimate(t, 'unique', false, 100, 'gentle'), 100 * 3.5);
  assert.ok(PM.matrixEstimate(t, 'unique', false, 100, 'normal') < 300);
  assert.strictEqual(PM.matrixEstimate(t, 'unique', true, 100, 'gentle'), undefined, 'with subsites is measured separately');
  for (let i = 0; i < 500; i++) PM.addTiming(t, 'lists', false, 1000);
  assert.strictEqual(t.lists.sites, 200, 'average follows the last 200 sites');
});

test('owners & members from the imported site list: group found in the Owners group, saved results reused', async () => {
  const M = src('services/csvMembers.ts');
  const X = src('services/siteGroupsExport.ts');
  const { spPrincipal } = src('services/AdminApi');
  const G = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee';
  const owner = spPrincipal({ Id: 9, Title: 'Team Owners', LoginName: 'c:0o.c|federateddirectoryclaimprovider|' + G.toUpperCase() + '_o', PrincipalType: 4 });
  const member = spPrincipal({ Id: 10, Title: 'Team Members', LoginName: 'c:0o.c|federateddirectoryclaimprovider|' + G, PrincipalType: 4 });
  assert.strictEqual(owner.groupClaim, G + '_o');
  assert.strictEqual(spPrincipal({ Id: 1, Title: 'Ann', LoginName: 'i:0#.f|membership|ann@contoso.com', PrincipalType: 1 }).groupClaim, undefined);
  const access = (owners, members) => ({ source: 'sharepoint', owners, members, visitors: [], truncated: false, ownerGroup: 'O', memberGroup: 'M' });
  assert.strictEqual(M.groupIdOf(access([owner], [member])), G);
  assert.strictEqual(M.groupIdOf(access([member], [])), undefined, 'a group added as a member of Owners does not make it a group site');
  // One request per site through siteAccess; group id kept.
  const calls = [];
  const api = { siteAccess: async (url, admins) => { calls.push([url, admins]); return /team/.test(url) ? access([owner], [member]) : /locked/.test(url) ? { ...access([], []), error: 'No access to this site' } : access([{ displayName: 'Ann', mail: 'ann@contoso.com', type: 'user' }], []); } };
  const team = await M.readSiteMembers(api, { url: ORIGIN + '/sites/team/', title: 'Team' }, true);
  const hr = await M.readSiteMembers(api, { url: ORIGIN + '/sites/hr', title: 'HR' }, false);
  const locked = await M.readSiteMembers(api, { url: ORIGIN + '/sites/locked', title: 'L' }, false);
  assert.deepStrictEqual(calls, [[ORIGIN + '/sites/team', true], [ORIGIN + '/sites/hr', false], [ORIGIN + '/sites/locked', false]]);
  assert.strictEqual(team.groupId, G);
  assert.strictEqual(hr.groupId, undefined);
  // Which sites to read: new, old, failed, or without admins when admins are wanted.
  const now = Date.now();
  const cache = {};
  [team, hr, locked].forEach((e) => (cache[e.url.toLowerCase()] = e));
  hr.at = now - 10 * 86400000;
  const sites = [{ url: ORIGIN + '/sites/team' }, { url: ORIGIN + '/sites/HR/' }, { url: ORIGIN + '/sites/locked' }, { url: ORIGIN + '/sites/new' }];
  assert.deepStrictEqual(M.membersToRead(sites, cache, now - 7 * 86400000, false), [1, 2, 3]);
  assert.deepStrictEqual(M.membersToRead(sites, cache, now - 30 * 86400000, false), [2, 3]);
  assert.deepStrictEqual(M.membersToRead([{ url: ORIGIN + '/sites/team' }, { url: ORIGIN + '/sites/hr' }], cache, 0, true), [1], 'hr was read without admins');
  // Before Graph: SharePoint groups with a note, counts kept.
  const row = M.csvSiteRow({ url: ORIGIN + '/sites/team', title: 'Team', template: 'GROUP#0' }, team);
  assert.deepStrictEqual([row.groupConnected, row.groupId], [true, G]);
  let out = X.siteGroupRows([row], {}, () => M.entryAccess(team, true), 'site')[0];
  assert.strictEqual(out[9], 1, 'owners count shown');
  assert.ok(/not read yet/.test(out[16]));
  // Graph: the group's real owners and members replace them; admins kept.
  team.access.admins = [{ displayName: 'Zoe', mail: 'zoe@contoso.com', type: 'user' }];
  const asked = [];
  const graph = { membershipMany: async (ids) => { asked.push(...ids); return { [G]: { owners: [{ displayName: 'Bob', mail: 'bob@contoso.com', type: 'user' }], members: [{ displayName: 'Ann', mail: 'ann@contoso.com', type: 'user' }, { displayName: 'Cy', mail: 'cy@contoso.com', type: 'user' }], truncated: false } }; } };
  await M.readGroupMembers(graph, [team, hr], () => false);
  assert.deepStrictEqual(asked, [G]);
  assert.ok(team.graphAt);
  out = X.siteGroupRows([row], { [G]: { displayName: 'Team', mail: 'team@contoso.com', visibility: 'Private', isTeam: true } }, () => M.entryAccess(team, true), 'site')[0];
  assert.deepStrictEqual([out[3], out[5], out[9], out[10], out[11], out[15], out[16]], [out[3], 'Team', 1, 'Bob <bob@contoso.com>', 2, 'Zoe <zoe@contoso.com>', '']);
  assert.ok(/365/.test(out[3]));
  // Unread sites say so.
  assert.ok(/Not read/.test(X.siteGroupRows([M.csvSiteRow({ url: ORIGIN + '/sites/new', title: 'N' }, undefined)], {}, () => undefined, 'site')[0][16]));
  // A site list from the CSV carries the template.
  assert.ok(/site\.template = tpl/.test(require('fs').readFileSync(require('path').join(__dirname, '..', 'src/webparts/adminCenter/services/siteSource.ts'), 'utf8')));
});

test('export: e-mail addresses only, and an Excel workbook that opens', async () => {
  const X = src('services/siteGroupsExport.ts');
  const ppl = [
    { displayName: 'Ann Smith', mail: 'ann@contoso.com', type: 'user' },
    { displayName: 'Bob', userPrincipalName: 'bob@contoso.com', type: 'user' },
    { displayName: 'ANN dup', mail: 'Ann@contoso.com', type: 'user' },
    { displayName: 'Everyone except external users', type: 'group' }
  ];
  assert.strictEqual(X.emailsText(ppl), 'ann@contoso.com; bob@contoso.com; Everyone except external users', 'addresses only, each once; no-address entries keep their name');
  const site = { url: ORIGIN + '/sites/a', title: 'A', template: 'STS#3', groupConnected: false, manageable: true };
  const acc = { source: 'sharepoint', owners: ppl.slice(0, 1), members: ppl.slice(1, 2), visitors: [], truncated: false, admins: ppl.slice(0, 2) };
  const e = X.siteGroupRows([site], {}, () => acc, 'site', 'email')[0];
  assert.deepStrictEqual([e[10], e[12], e[15]], ['ann@contoso.com', 'bob@contoso.com', 'ann@contoso.com; bob@contoso.com']);
  const n = X.siteGroupRows([site], {}, () => acc, 'site')[0];
  assert.strictEqual(n[10], 'Ann Smith <ann@contoso.com>', 'Name <e-mail> stays available');

  const XL = src('services/xlsx.ts');
  assert.deepStrictEqual([0, 25, 26, 701, 702].map(XL.colName), ['A', 'Z', 'AA', 'ZZ', 'AAA']);
  assert.strictEqual(XL.crc32(new TextEncoder().encode('123456789')), 0xcbf43926);
  const zlib = require('zlib');
  const unzip = (buf) => {
    const out = {};
    const b = Buffer.from(buf);
    let p = 0;
    while (b.readUInt32LE(p) === 0x04034b50) {
      const method = b.readUInt16LE(p + 8), crc = b.readUInt32LE(p + 14), size = b.readUInt32LE(p + 18), nlen = b.readUInt16LE(p + 26), xlen = b.readUInt16LE(p + 28);
      const name = b.slice(p + 30, p + 30 + nlen).toString();
      const body = b.slice(p + 30 + nlen + xlen, p + 30 + nlen + xlen + size);
      const data = method === 8 ? zlib.inflateRawSync(body) : body;
      assert.strictEqual(XL.crc32(new Uint8Array(data)), crc, 'crc of ' + name);
      out[name] = data.toString('utf8');
      p += 30 + nlen + xlen + size;
    }
    assert.strictEqual(b.readUInt32LE(b.length - 22), 0x06054b50, 'end of central directory');
    assert.strictEqual(b.readUInt16LE(b.length - 12), Object.keys(out).length);
    return out;
  };
  const headers = ['Site URL', 'Owners', 'Count'];
  const rows = [[ORIGIN + '/sites/a', 'ann@contoso.com; bob@contoso.com', 2], ['=HYPERLINK("x")', 'A & B <c>\u0001', ''], [null, undefined, 3.5]];
  for (const compress of [false, true]) {
    const files = unzip(await XL.toXlsx(headers, rows, 'Owners and members', compress));
    assert.deepStrictEqual(Object.keys(files).sort(), ['[Content_Types].xml', '_rels/.rels', 'xl/_rels/workbook.xml.rels', 'xl/styles.xml', 'xl/workbook.xml', 'xl/worksheets/sheet1.xml']);
    const sheet = files['xl/worksheets/sheet1.xml'];
    assert.ok(/<c r="A1" t="inlineStr" s="1"><is><t xml:space="preserve">Site URL<\/t>/.test(sheet), 'bold header');
    assert.ok(/<c r="C2"><v>2<\/v><\/c>/.test(sheet), 'numbers as numbers');
    assert.ok(sheet.indexOf('<t xml:space="preserve">=HYPERLINK(&quot;x&quot;)</t>') > 0 && sheet.indexOf('<f>') < 0, 'formula-looking text stays text');
    assert.ok(sheet.indexOf('A &amp; B &lt;c&gt;</t>') > 0, 'escaped, control characters removed');
    assert.ok(/<row r="4"><c r="C4"><v>3.5<\/v><\/c><\/row>/.test(sheet), 'empty cells left out');
    assert.ok(/<autoFilter ref="A1:C4"\/>/.test(sheet) && /state="frozen"/.test(sheet));
    assert.ok(/<sheet name="Owners and members"/.test(files['xl/workbook.xml']));
  }
  await assert.rejects(XL.toXlsx(['a'], { length: XL.XLSX_MAX_ROWS }), /Too many rows/);
});

// ---------------------------------------------------------------- runner
(async () => {
  let failed = 0;
  for (const [name, fn] of tests) {
    const t0 = Date.now();
    try {
      await fn();
      console.log(`  ok   ${name} (${Date.now() - t0}ms)`);
    } catch (e) {
      failed++;
      console.log(`  FAIL ${name}\n       ${e && e.stack ? e.stack.split('\n').slice(0, 4).join('\n       ') : e}`);
    }
  }
  console.log(`\n${tests.length - failed}/${tests.length} passed`);
  process.exit(failed ? 1 : 0);
})();
