// Day Planner: keeps the app on the phone so it opens offline, and shows reminders.
// Data calls to Google are never cached.
const CACHE = "dp-v12";
const SHELL = ["./", "index.html", "manifest.webmanifest", "icon-day-192.png", "icon-day-512.png", "icon-day-maskable-192.png", "icon-day-maskable-512.png", "favicon-48.png", "badge-96.png",
  "fonts/montserrat-latin.woff2", "fonts/eb-garamond-latin.woff2", "fonts/pinyon-script-latin.woff2"];
self.addEventListener("install", e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL.map(u => new Request(u, {cache: "reload"})))).then(() => self.skipWaiting())); });
self.addEventListener("activate", e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE && k !== "dp-meta").map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener("fetch", e => {
  const r = e.request;
  if(r.method !== "GET") return;
  const u = new URL(r.url);
  if(u.origin !== location.origin) return;
  if(u.pathname.includes("/__dp_")) return;
  if(r.mode === "navigate"){   // newest app when online, saved copy when not
    e.respondWith(fetch(r).then(res => { const c = res.clone(); caches.open(CACHE).then(x => x.put("index.html", c)); return res; }).catch(() => caches.match("index.html")));
    return;
  }
  e.respondWith(caches.match(r).then(hit => {
    const net = fetch(r).then(res => { if(res.ok || res.type === "opaque"){ const c = res.clone(); caches.open(CACHE).then(x => x.put(r, c)); } return res; }).catch(() => hit);
    return hit || net;
  }));
});

// ---- reminders ----
// The script in your Sheet sends an empty push when a task's time comes. This asks the script
// which tasks are due (or, offline, uses the list the app last saved here) and shows them.
const meta = name => new URL("./__dp_" + name, self.registration.scope).href;
async function readMeta(name){ try{ const c = await caches.open("dp-meta"); const r = await c.match(meta(name)); return r ? await r.json() : null; }catch{ return null; } }
async function writeMeta(name, v){ try{ const c = await caches.open("dp-meta"); await c.put(meta(name), new Response(JSON.stringify(v))); }catch{} }
async function fromScript(){
  const link = await readMeta("link");
  if(!link || !link.url || !link.key) return null;
  const ctl = new AbortController(), to = setTimeout(() => ctl.abort(), 9000);
  try{
    const r = await fetch(link.url, {method:"POST", body: JSON.stringify({key: link.key, action: "pending"}), headers: {"Content-Type": "text/plain;charset=utf-8"}, redirect: "follow", signal: ctl.signal});
    const j = await r.json();
    return j && j.ok && Array.isArray(j.data.items) ? j.data.items : null;
  }catch{ return null; } finally { clearTimeout(to); }
}
async function fromPhone(){
  const soon = await readMeta("soon"); if(!soon || !Array.isArray(soon.items)) return [];
  const now = Date.now(), lead = (Number(soon.lead) || 0) * 60000;
  return soon.items.filter(i => { const at = Date.parse(`${i.due}T${i.time}:00+05:30`) - lead; return at <= now + 90000 && at > now - 10*60000; });
}
async function onPush(){
  let items = await fromScript();
  if(!items) items = await fromPhone();
  const shown = (await readMeta("shown")) || [];
  let fresh = items.filter(i => i && i.key && !shown.includes(i.key)), quiet = false;
  if(!fresh.length && items.length){ fresh = [items[items.length - 1]]; quiet = true; }
  if(!fresh.length) fresh = [{key: "general", title: "Day Planner", body: "It's time for your next task."}];
  for(const i of fresh){
    await self.registration.showNotification(i.title || "Day Planner", {
      body: i.body || "", tag: i.key, renotify: false, silent: quiet,
      icon: "icon-day-192.png", badge: "badge-96.png", data: {url: self.registration.scope}, vibrate: [120, 60, 120]
    });
  }
  await writeMeta("shown", shown.concat(fresh.map(i => i.key)).slice(-80));
}
self.addEventListener("push", e => { e.waitUntil(onPush()); });
self.addEventListener("notificationclick", e => {
  e.notification.close();
  const url = (e.notification.data && e.notification.data.url) || self.registration.scope;
  e.waitUntil(self.clients.matchAll({type: "window", includeUncontrolled: true}).then(cs => {
    for(const c of cs) if(c.url.startsWith(self.registration.scope) && "focus" in c) return c.focus();
    return self.clients.openWindow(url);
  }));
});
