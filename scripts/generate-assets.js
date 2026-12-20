'use strict';

const fs = require('fs');
const path = require('path');

const ASSETS_DIR = path.join(__dirname, '../assets');
const OPTIMIZED_DIR = path.join(ASSETS_DIR, 'optimized');
const lightOutputPath = path.join(__dirname, '../ClientAssets.html');
const heavyOutputPath = path.join(__dirname, '../ClientAssetsHeavy.html');

function resolveAssetUri(webpName, pngName) {
  const webpPath = path.join(OPTIMIZED_DIR, webpName);
  if (fs.existsSync(webpPath)) {
    return 'data:image/webp;base64,' + fs.readFileSync(webpPath).toString('base64');
  }
  const pngPath = path.join(ASSETS_DIR, pngName);
  return 'data:image/png;base64,' + fs.readFileSync(pngPath).toString('base64');
}

console.log('Reading image assets...');
const logo = resolveAssetUri('logo.webp', 'logo PUSJARSKPP-01.png');
const logoSosmed = resolveAssetUri('sosmed.webp', 'LOGO SOSMED 2025-03.png');
const gedungUtama = resolveAssetUri('gedung.webp', 'gedung utama.png');
const ornamen = resolveAssetUri('ornamen.webp', 'ornamen.png');

const lightContent = `<script>
  const ASSETS = {
    logo: '${logo}',
    logoSosmed: '${logoSosmed}'
  };
</script>
`;

const heavyContent = JSON.stringify({ gedungUtama, ornamen });

console.log('Writing ClientAssets.html (critical) & ClientAssetsHeavy.html (lazy)...');
fs.writeFileSync(lightOutputPath, lightContent, 'utf8');
fs.writeFileSync(heavyOutputPath, heavyContent, 'utf8');
console.log(`Generated: ClientAssets.html=${Math.round(lightContent.length / 1024)}KB, ClientAssetsHeavy.html=${Math.round(heavyContent.length / 1024)}KB`);

const purify = fs.readFileSync(path.join(__dirname, '../node_modules/dompurify/dist/purify.min.js'), 'utf8');
fs.writeFileSync(path.join(__dirname, '../VendorPurify.html'), '<script>\n' + purify.split('//# sourceMappingURL=')[0] + '\n</script>\n');
