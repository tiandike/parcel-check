const fs = require('node:fs');
const path = require('node:path');
const root = __dirname;
const out = path.resolve(root, 'dist');
fs.mkdirSync(out, { recursive: true });
let html = fs.readFileSync(path.join(root, 'index.template.html'), 'utf8');
for (const [slot, file] of [['STYLE', 'style.css'], ['VENDOR', 'vendor/xlsx.full.min.js'], ['CORE', 'core.js'], ['APP', 'app.js']]) {
  let content = fs.readFileSync(path.join(root, file), 'utf8');
  if (slot !== 'STYLE') content = content.replace(/<\/script/gi, '<\\/script');
  html = html.replace('/*' + slot + '*/', () => content);
}
fs.writeFileSync(path.join(out, 'index.html'), html);
fs.copyFileSync(path.join(root, 'vendor/LICENSE'), path.join(out, 'SheetJS-LICENSE.txt'));
console.log(JSON.stringify({ output: out, bytes: Buffer.byteLength(html), vendor: 'SheetJS CE 0.20.3', build: '0.1.0' }));
