#!/usr/bin/env node
/**
 * Cifra un informe nuevo para la sección "Últimos informes" de la landing.
 * Genera public/informes/<slug>.html (pantalla de contraseña) y los PDF cifrados <slug>*.pdf.bin.
 * Usa como plantilla la pantalla de contraseña de un informe existente.
 *
 * Uso:
 *   node tools/cifrar-informe.js --slug bullrich-enero-2027 \
 *     --html /ruta/informe.html --pdf /ruta/informe.pdf [--pdf-celular /ruta/informe_celular.pdf] \
 *     --titulo "Atributos de imagen · Patricia Bullrich" \
 *     --meta "Informe de impacto digital · Argentina · 1/12 al 31/12/2026" \
 *     [--pass themdata2026] [--plantilla public/informes/scoring-2027.html]
 */
const fs = require('fs'), path = require('path'), crypto = require('crypto');

const args = {};
for (let i = 2; i < process.argv.length; i += 2) args[process.argv[i].replace(/^--/, '')] = process.argv[i + 1];
const need = ['slug', 'html', 'titulo', 'meta'];
for (const k of need) if (!args[k]) { console.error('Falta --' + k); process.exit(1); }
if (!/^[a-z0-9-]+$/.test(args.slug)) { console.error('--slug solo admite minúsculas, números y guiones'); process.exit(1); }

const PASS = args.pass || 'themdata2026';
const ITER = 600000;
const raiz = path.resolve(__dirname, '..');
const dir = path.join(raiz, 'public', 'informes');
const plantilla = fs.readFileSync(path.resolve(args.plantilla || path.join(dir, 'scoring-2027.html')), 'utf8');

function cifrar(buf) {
  const salt = crypto.randomBytes(16), iv = crypto.randomBytes(12);
  const key = crypto.pbkdf2Sync(PASS, salt, ITER, 32, 'sha256');
  const c = crypto.createCipheriv('aes-256-gcm', key, iv);
  return { salt, iv, ct: Buffer.concat([c.update(buf), c.final(), c.getAuthTag()]) };
}
const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const html = cifrar(fs.readFileSync(args.html));
const pdfs = [];
[['pdf', 'Descargar PDF', false, ''], ['pdf-celular', 'PDF para celular', true, '-celular']].forEach(([k, label, mobile, suf]) => {
  if (!args[k]) return;
  const data = fs.readFileSync(args[k]);
  if (!data.slice(0, 5).toString().startsWith('%PDF')) { console.error(args[k] + ' no parece un PDF'); process.exit(1); }
  const e = cifrar(data), file = args.slug + suf + '.pdf.bin';
  fs.writeFileSync(path.join(dir, file), Buffer.concat([e.salt, e.iv, e.ct]));
  pdfs.push({ file, name: path.basename(args[k]), label, mobile });
});

const P = { s: html.salt.toString('base64'), v: html.iv.toString('base64'), i: ITER, c: html.ct.toString('base64'), pdfs };
let out = plantilla.replace(/var P = \{[\s\S]*?\};\n/, () => 'var P = ' + JSON.stringify(P) + ';\n')
  .replace(/<title>[\s\S]*?<\/title>/, () => '<title>' + esc(args.titulo) + ' · Acceso reservado · Them!</title>')
  .replace(/<h1>[\s\S]*?<\/h1>/, () => '<h1>' + esc(args.titulo) + '</h1>')
  .replace(/<p class="meta">[\s\S]*?<\/p>/, () => '<p class="meta">' + esc(args.meta) + '</p>');
if (!out.includes(P.v)) { console.error('No pude usar la plantilla'); process.exit(1); }
fs.writeFileSync(path.join(dir, args.slug + '.html'), out);
console.log('Listo: public/informes/' + args.slug + '.html' + (pdfs.length ? ' + ' + pdfs.map(p => p.file).join(', ') : ''));
