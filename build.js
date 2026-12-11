// Reconstruit l'outil en un seul fichier HTML à partir de index.html, styles.css et des scripts.
// Utilisation : node build.js
const fs = require('fs');
const path = require('path');

const dir = __dirname;
const out = path.join(dir, 'Preparation_FR_DI_Account_Reconciliation.html');

let html = fs.readFileSync(path.join(dir, 'index.html'), 'utf8');

html = html.replace(/<link rel="stylesheet" href="([^"]+)">/g, (m, href) =>
  `<style>\n${fs.readFileSync(path.join(dir, href), 'utf8')}</style>`);

html = html.replace(/<script src="([^"]+)"><\/script>/g, (m, file) =>
  `<script>\n${fs.readFileSync(path.join(dir, file), 'utf8').replace(/<\/script/gi, '<\\/script')}\n</script>`);

fs.writeFileSync(out, html);
console.log(`OK : ${path.basename(out)} (${(html.length / 1024 / 1024).toFixed(2)} Mo)`);
