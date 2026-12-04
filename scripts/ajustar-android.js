// Ajusta o projeto Android gerado pelo Capacitor:
// - endereço de retorno do login Microsoft (com.paulo.minhasfinancas://auth)
// - ícones do app
// - versão do app (vem do número do build no GitHub, se existir)
const fs = require('fs');
const path = require('path');

const raiz = path.join(__dirname, '..');
const res = path.join(raiz, 'android/app/src/main/res');
const manifest = path.join(raiz, 'android/app/src/main/AndroidManifest.xml');

// 1) intent-filter do login
let xml = fs.readFileSync(manifest, 'utf8');
if (!xml.includes('com.paulo.minhasfinancas" android:host="auth"')) {
  const filtro = `
            <intent-filter>
                <action android:name="android.intent.action.VIEW" />
                <category android:name="android.intent.category.DEFAULT" />
                <category android:name="android.intent.category.BROWSABLE" />
                <data android:scheme="com.paulo.minhasfinancas" android:host="auth" />
            </intent-filter>
`;
  const i = xml.indexOf('</activity>');
  if (i < 0) throw new Error('MainActivity não encontrada no AndroidManifest.xml');
  xml = xml.slice(0, i) + filtro + '        ' + xml.slice(i);
  fs.writeFileSync(manifest, xml);
  console.log('Login: intent-filter adicionado');
}

// 2) ícones
const anydpi = path.join(res, 'mipmap-anydpi-v26');
if (fs.existsSync(anydpi)) fs.rmSync(anydpi, { recursive: true, force: true });
for (const d of ['mdpi', 'hdpi', 'xhdpi', 'xxhdpi', 'xxxhdpi']) {
  const origem = path.join(raiz, 'android-config/icons/mipmap-' + d + '.png');
  const pasta = path.join(res, 'mipmap-' + d);
  fs.mkdirSync(pasta, { recursive: true });
  for (const nome of ['ic_launcher.png', 'ic_launcher_round.png', 'ic_launcher_foreground.png']) fs.copyFileSync(origem, path.join(pasta, nome));
}
console.log('Ícones copiados');

// 3) versão
const gradle = path.join(raiz, 'android/app/build.gradle');
let g = fs.readFileSync(gradle, 'utf8');
const versao = require(path.join(raiz, 'package.json')).version;
const build = parseInt(process.env.GITHUB_RUN_NUMBER || '1', 10);
g = g.replace(/versionCode\s+\d+/, 'versionCode ' + build).replace(/versionName\s+"[^"]*"/, 'versionName "' + versao + '.' + build + '"');
fs.writeFileSync(gradle, g);
console.log('Versão', versao + '.' + build);
