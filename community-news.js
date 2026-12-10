const FEEDS = [
  { category: "calamba", label: "Calamba City", query: '"Calamba City" Laguna news when:7d' },
  { category: "sto_tomas", label: "Santo Tomas, Batangas", query: '"Santo Tomas" Batangas news when:7d' },
  { category: "inc", label: "Iglesia ni Cristo", query: '"Iglesia ni Cristo" INC Philippines news when:7d' },
  { category: "national", label: "Philippines", query: "Philippines national news when:7d" },
  { category: "sara_duterte", label: "Sara Duterte / impeachment", query: '"Sara Duterte" impeachment Philippines when:7d' },
  { category: "rodrigo_duterte", label: "Rodrigo Duterte", query: '"Rodrigo Duterte" Philippines news when:7d' },
  { category: "global", label: "World news", query: 'world news when:7d (CNN OR BBC OR Reuters OR "Associated Press" OR "Al Jazeera")' },
  { category: "breaking", label: "Breaking and emergency news", query: '(Philippines OR Laguna OR Batangas) (breaking OR emergency OR disaster OR evacuation OR earthquake OR typhoon OR flood OR fire) when:1d' }
];
let newsTableReady = false;
async function ensureNewsTable(env) {
  if (newsTableReady) return;
  await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_community_news (id TEXT PRIMARY KEY, category TEXT NOT NULL, title TEXT NOT NULL, source TEXT, url TEXT NOT NULL UNIQUE, summary TEXT, published_at TEXT, collected_at TEXT NOT NULL)").run();
  await env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_community_news_recent ON offic8_community_news(category,published_at DESC)").run();
  newsTableReady = true;
}
function decodeXml(value) {
  return String(value || "").replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, "$1").replace(/<[^>]*>/g, " ")
    .replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n))).replace(/&#x([\da-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16)))
    .replace(/\s+/g, " ").trim();
}
function tagValue(xml, tag) {
  const m = xml.match(new RegExp("<" + tag + "(?:\\s[^>]*)?>([\\s\\S]*?)</" + tag + ">", "i"));
  return m ? decodeXml(m[1]) : "";
}
async function fetchFeed(feed) {
  const url = "https://news.google.com/rss/search?q=" + encodeURIComponent(feed.query) + "&hl=en-PH&gl=PH&ceid=PH:en";
  const response = await fetch(url, { headers: { "user-agent": "OFFIC8 Community News Collector/1.0", "accept": "application/rss+xml, application/xml, text/xml" }, signal: AbortSignal.timeout(12000) });
  if (!response.ok) throw new Error("News feed returned HTTP " + response.status);
  const xml = await response.text();
  return [...xml.matchAll(new RegExp("<item(?:\\s[^>]*)?>([\\s\\S]*?)</item>", "gi"))].slice(0, 12).map(match => {
    const item = match[1], title = tagValue(item, "title"), link = tagValue(item, "link");
    const source = tagValue(item, "source") || "Google News";
    const description = tagValue(item, "description").slice(0, 700);
    const published = tagValue(item, "pubDate");
    const date = published && Number.isFinite(Date.parse(published)) ? new Date(published).toISOString() : null;
    if (!title || !/^https:\/\//i.test(link)) return null;
    return { category: feed.category, title: title.slice(0, 400), source: source.slice(0, 160), url: link.slice(0, 2000), summary: description, published_at: date };
  }).filter(Boolean);
}
export async function collectCommunityNews(env) {
  await ensureNewsTable(env);
  const outcomes = await Promise.allSettled(FEEDS.map(fetchFeed));
  const articles = outcomes.flatMap(x => x.status === "fulfilled" ? x.value : []);
  const collectedAt = new Date().toISOString();
  if (articles.length) {
    const statements = articles.map(a => env.DB.prepare("INSERT INTO offic8_community_news (id,category,title,source,url,summary,published_at,collected_at) VALUES (?,?,?,?,?,?,?,?) ON CONFLICT(url) DO UPDATE SET title=excluded.title,source=excluded.source,summary=excluded.summary,published_at=excluded.published_at,collected_at=excluded.collected_at")
      .bind(crypto.randomUUID(), a.category, a.title, a.source, a.url, a.summary, a.published_at, collectedAt));
    for (let i = 0; i < statements.length; i += 50) await env.DB.batch(statements.slice(i, i + 50));
  }
  await env.DB.prepare("DELETE FROM offic8_community_news WHERE collected_at < ?").bind(new Date(Date.now() - 14 * 86400000).toISOString()).run();
  return { ok: true, collected: articles.length, feeds: FEEDS.length, failedFeeds: outcomes.filter(x => x.status === "rejected").length, collectedAt };
}
// Lightweight breaking/emergency-only check, separate from the twice-daily full collection.
export async function collectBreakingNews(env) {
  await ensureNewsTable(env);
  const feed = FEEDS.find(item => item.category === "breaking");
  const articles = await fetchFeed(feed);
  const collectedAt = new Date().toISOString();
  if (articles.length) {
    const statements = articles.map(a => env.DB.prepare("INSERT INTO offic8_community_news (id,category,title,source,url,summary,published_at,collected_at) VALUES (?,?,?,?,?,?,?,?) ON CONFLICT(url) DO UPDATE SET title=excluded.title,source=excluded.source,summary=excluded.summary,published_at=excluded.published_at,collected_at=excluded.collected_at")
      .bind(crypto.randomUUID(), a.category, a.title, a.source, a.url, a.summary, a.published_at, collectedAt));
    for (let i = 0; i < statements.length; i += 50) await env.DB.batch(statements.slice(i, i + 50));
  }
  return { ok: true, collected: articles.length, category: "breaking", collectedAt };
}
export async function getCommunityNews(env, { category = "", limit = 30, hours = 168 } = {}) {
  await ensureNewsTable(env);
  const cutoff = new Date(Date.now() - Math.max(1, Math.min(720, Number(hours) || 168)) * 3600000).toISOString();
  const cap = Math.max(1, Math.min(60, Number(limit) || 30));
  const cat = FEEDS.some(f => f.category === category) ? category : "";
  const sql = "SELECT id,category,title,source,url,summary,published_at,collected_at FROM offic8_community_news WHERE COALESCE(published_at,collected_at)>=? " + (cat ? "AND category=? " : "") + "ORDER BY COALESCE(published_at,collected_at) DESC LIMIT ?";
  const rows = (await (cat ? env.DB.prepare(sql).bind(cutoff, cat, cap) : env.DB.prepare(sql).bind(cutoff, cap)).all()).results || [];
  return { items: rows, categories: FEEDS.map(({category,label}) => ({category,label})), lastCollectedAt: rows.reduce((v,r) => !v || r.collected_at > v ? r.collected_at : v, null) };
}
