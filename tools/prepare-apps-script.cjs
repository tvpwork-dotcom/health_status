const { createHash } = require('node:crypto');
const { copyFileSync, mkdirSync, readFileSync, writeFileSync } = require('node:fs');
const { join, resolve } = require('node:path');

const root = resolve(__dirname, '..');
const vendorPath = process.argv[2] || require.resolve('xlsx/dist/xlsx.full.min.js');
const vendor = readFileSync(vendorPath);
const checksum = createHash('sha256').update(vendor).digest('hex');
if (checksum !== 'cc015130aa8521e7f088f88898eba949ccdcbfb38df0bd129b44b7273c3a6f41') {
  throw new Error('Use the official SheetJS 0.20.3 xlsx.full.min.js file');
}

const output = join(root, 'outputs', 'gas-deploy');
mkdirSync(output, { recursive: true });
for (const name of ['Code.gs', 'Auth.gs', 'Import.gs', 'Validation.gs', 'Backup.gs', 'Admin.html', 'appsscript.json']) {
  copyFileSync(join(root, 'apps-script', name), join(output, name));
}
copyFileSync(join(root, 'index.html'), join(output, 'Dashboard.html'));
writeFileSync(join(output, 'VendorSheetJS.gs'), vendor);
console.log(output);
