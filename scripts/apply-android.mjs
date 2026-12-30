// Aplica icono, pantalla de arranque, versión y firma al proyecto Android generado por Capacitor.
// Se ejecuta solo (hook "capacitor:sync:after" de package.json) y también desde el workflow. Es idempotente.
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const root = process.env.CAPACITOR_ROOT_DIR || process.cwd();
const res = path.join(root, 'android/app/src/main/res');
const tag = '[docmaster]';

if (!fs.existsSync(res)) { console.log(tag, 'No hay proyecto android todavía; nada que aplicar.'); process.exit(0); }

const walk = (d, fn) => {
  for (const e of fs.readdirSync(d, { withFileTypes: true })) {
    const p = path.join(d, e.name);
    e.isDirectory() ? walk(p, fn) : fn(p);
  }
};

// 1. Quitar iconos y splash de la plantilla de Capacitor
let removed = 0;
walk(res, p => {
  const n = path.basename(p);
  if (n === 'splash.png' || n.startsWith('ic_launcher')) { fs.rmSync(p); removed++; }
});

// 2. Copiar los recursos de DocMaster (iconos, splash con logo)
fs.cpSync(path.join(root, 'resources/android/res'), res, { recursive: true });

// 3. Comprobar que quedaron los nuestros
const same = (a, b) => fs.readFileSync(a).equals(fs.readFileSync(b));
for (const d of ['mdpi', 'hdpi', 'xhdpi', 'xxhdpi', 'xxxhdpi']) {
  for (const f of ['ic_launcher.png', 'ic_launcher_round.png', 'ic_launcher_foreground.png', 'ic_launcher_bg.png']) {
    const a = path.join(root, 'resources/android/res', 'mipmap-' + d, f), b = path.join(res, 'mipmap-' + d, f);
    if (!fs.existsSync(b) || !same(a, b)) throw new Error(tag + ' El icono no se aplicó: ' + b);
  }
}
const xml = path.join(res, 'mipmap-anydpi-v26/ic_launcher.xml');
if (!fs.readFileSync(xml, 'utf8').includes('ic_launcher_bg')) throw new Error(tag + ' El icono adaptable no es el de DocMaster');

// 3b. "Abrir con": plugin nativo + MainActivity + filtros de intent en el manifiesto
const cfg = JSON.parse(fs.readFileSync(path.join(root, 'capacitor.config.json'), 'utf8'));
const javaDir = path.join(root, 'android/app/src/main/java', ...cfg.appId.split('.'));
fs.mkdirSync(javaDir, { recursive: true });
for (const f of ['MainActivity.java', 'IncomingFilePlugin.java']) {
  const src = fs.readFileSync(path.join(root, 'resources/android/java', f), 'utf8').split('__APP_ID__').join(cfg.appId);
  fs.writeFileSync(path.join(javaDir, f), src);
}
const mimes = [
  'application/pdf',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  'application/vnd.ms-excel', 'text/plain', 'text/csv', 'text/comma-separated-values'
];
const exts = ['docx', 'xlsx', 'xls', 'pptx', 'pdf', 'txt', 'csv'];
const bs = '\\\\'; // dos barras invertidas, como exige el XML del manifiesto
const head = '<action android:name="android.intent.action.VIEW"/>\n            <category android:name="android.intent.category.DEFAULT"/>\n            <category android:name="android.intent.category.BROWSABLE"/>';
const pathData = exts.flatMap(e => ['.*', '.*' + bs + '..*', '.*' + bs + '..*' + bs + '..*']
  .map(p => '<data android:pathPattern="' + p + bs + '.' + e + '"/>')).join('\n            ');
const filters = `
        <!-- docmaster-open-with -->
        <intent-filter>
            ${head}
            <data android:scheme="content"/>
            <data android:scheme="file"/>
            ${mimes.map(m => '<data android:mimeType="' + m + '"/>').join('\n            ')}
        </intent-filter>
        <intent-filter>
            ${head}
            <data android:scheme="content"/>
            <data android:host="*"/>
            <data android:mimeType="*/*"/>
            ${pathData}
        </intent-filter>
`;
const mf = path.join(root, 'android/app/src/main/AndroidManifest.xml');
let man = fs.readFileSync(mf, 'utf8');
if (!man.includes('docmaster-open-with')) {
  if (!man.includes('</activity>')) throw new Error(tag + ' No se encontró la actividad en el manifiesto');
  man = man.replace('</activity>', filters + '        </activity>');
  fs.writeFileSync(mf, man);
}
if (!fs.readFileSync(mf, 'utf8').includes('android.intent.action.VIEW')) throw new Error(tag + ' No se pudo añadir "Abrir con"');

// 4. Versión: versionName desde package.json; versionCode siempre creciente (minutos desde 1970),
//    así Android acepta la actualización aunque cambies de repositorio o se reinicie el contador de Actions
const pkg = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8'));
const gradle = path.join(root, 'android/app/build.gradle');
let g = fs.readFileSync(gradle, 'utf8');
const code = String(Math.floor(Date.now() / 60000));
g = g.replace(/versionCode\s+\d+/, 'versionCode ' + code).replace(/versionName\s+"[^"]*"/, 'versionName "' + pkg.version + '"');

// 5. Firma fija: el mismo archivo resources/debug.keystore en TODAS las compilaciones.
//    Si la firma cambia, Android se niega a actualizar y hay que desinstalar la app.
const ks = path.join(root, 'resources/debug.keystore');
if (!fs.existsSync(ks)) throw new Error(tag + ' Falta resources/debug.keystore: sin él las actualizaciones no se pueden instalar encima.');
if (!g.includes('docmaster-signing')) {
  if (!/\n\s*buildTypes\s*\{/.test(g)) throw new Error(tag + ' No se encontró buildTypes en build.gradle');
  const block = "    // docmaster-signing\n    signingConfigs {\n        debug {\n            storeFile file('../../resources/debug.keystore')\n"
    + "            storePassword 'android'\n            keyAlias 'androiddebugkey'\n            keyPassword 'android'\n        }\n    }\n";
  g = g.replace(/\n(\s*)buildTypes\s*\{/, '\n' + block + '$1buildTypes {');
}
fs.writeFileSync(gradle, g);
if (process.env.CI) {
  const dir = path.join(os.homedir(), '.android');
  fs.mkdirSync(dir, { recursive: true });
  fs.copyFileSync(ks, path.join(dir, 'debug.keystore'));
}

console.log(tag, 'Icono de DocMaster aplicado (' + removed + ' archivos de plantilla reemplazados). Versión ' + pkg.version + ', código de versión ' + code + '. Firma fija: resources/debug.keystore.');
