// Ajustes sobre el proyecto Android que genera "npx cap add android":
//  - nombre de la app: Vendedor
//  - permitir HTTP (el servidor de la PC va por WiFi local, sin https)
//  - permisos de avisos y red
//  - icono propio y color de fondo
const fs = require('fs');
const path = require('path');

const MAIN = path.join('android', 'app', 'src', 'main');
if (!fs.existsSync(MAIN)) { console.error('No existe ' + MAIN + ' (falta "npx cap add android")'); process.exit(1); }

// 1) AndroidManifest
const mp = path.join(MAIN, 'AndroidManifest.xml');
let m = fs.readFileSync(mp, 'utf8');
if (!/usesCleartextTraffic/.test(m)) m = m.replace('<application', '<application android:usesCleartextTraffic="true"');
['android.permission.INTERNET', 'android.permission.ACCESS_NETWORK_STATE', 'android.permission.POST_NOTIFICATIONS', 'android.permission.VIBRATE'].forEach(function (p) {
  if (m.indexOf(p) < 0) m = m.replace('</manifest>', '    <uses-permission android:name="' + p + '" />\n</manifest>');
});
fs.writeFileSync(mp, m);

// 2) Nombre visible
const sp = path.join(MAIN, 'res', 'values', 'strings.xml');
let s = fs.readFileSync(sp, 'utf8');
s = s.replace(/(<string name="app_name">)[^<]*(<\/string>)/, '$1Vendedor$2')
     .replace(/(<string name="title_activity_main">)[^<]*(<\/string>)/, '$1Vendedor$2');
fs.writeFileSync(sp, s);

// 3) Iconos (assets/res/** -> android/app/src/main/res/**)
function copiar(origen, destino) {
  if (!fs.existsSync(origen)) return;
  fs.mkdirSync(destino, { recursive: true });
  fs.readdirSync(origen, { withFileTypes: true }).forEach(function (e) {
    const o = path.join(origen, e.name), d = path.join(destino, e.name);
    if (e.isDirectory()) copiar(o, d); else fs.copyFileSync(o, d);
  });
}
copiar(path.join('assets', 'res'), path.join(MAIN, 'res'));

// 4) Fondo del icono adaptable
const bg = path.join(MAIN, 'res', 'values', 'ic_launcher_background.xml');
fs.writeFileSync(bg, '<?xml version="1.0" encoding="utf-8"?>\n<resources>\n    <color name="ic_launcher_background">#14425F</color>\n</resources>\n');

console.log('Android preparado: nombre Vendedor, HTTP permitido, icono propio.');
