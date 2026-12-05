// Menyusun folder www/ dari index.html asli (tidak perlu mengubah index.html Anda).
import fs from 'fs';
fs.rmSync('www', { recursive: true, force: true });
fs.mkdirSync('www', { recursive: true });
for (const f of fs.readdirSync('pwa')) fs.copyFileSync('pwa/' + f, 'www/' + f);
let html = fs.readFileSync('index.html', 'utf8');
const head = '<link rel="manifest" href="manifest.webmanifest">\n<meta name="theme-color" content="#2f5fd0">\n<link rel="apple-touch-icon" href="icon-192.png">\n<script src="config.js"></script>\n<script src="bridge.js"></script>\n';
if (!html.includes('bridge.js')) html = html.replace('<head>', '<head>\n' + head);
const sw = "<script>if('serviceWorker' in navigator&&location.protocol==='https:'&&location.hostname!=='localhost')addEventListener('load',function(){navigator.serviceWorker.register('sw.js')})</script>\n";
const i = html.lastIndexOf('</body>');
html = html.slice(0, i) + sw + html.slice(i);
fs.writeFileSync('www/index.html', html);
console.log('www/ siap');
