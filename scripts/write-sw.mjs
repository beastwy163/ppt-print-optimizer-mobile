import { readdirSync, writeFileSync } from 'node:fs';
import { join, relative } from 'node:path';
const root = 'dist';
const base = '/ppt-print-optimizer-mobile/';
function walk(dir) { return readdirSync(dir, { withFileTypes: true }).flatMap(e => e.isDirectory() ? walk(join(dir,e.name)) : [join(dir,e.name)]); }
const files = walk(root).map(p => base + relative(root,p).replaceAll('\\','/')).filter(p => p !== '/sw.js');
const version = 'ppt-optimizer-' + Date.now();
const code = `const CACHE=${JSON.stringify(version)}; const ASSETS=${JSON.stringify([base,...files])};
self.addEventListener('install',e=>{e.waitUntil(caches.open(CACHE).then(c=>c.addAll(ASSETS)).then(()=>self.skipWaiting()));});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(k=>k.startsWith('ppt-optimizer-')&&k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim()));});
self.addEventListener('fetch',e=>{if(e.request.method!=='GET'||new URL(e.request.url).origin!==self.location.origin)return; e.respondWith(caches.match(e.request).then(hit=>hit||fetch(e.request)));});
`;
writeFileSync(join(root,'sw.js'),code);
console.log('Offline assets:', files.length);
