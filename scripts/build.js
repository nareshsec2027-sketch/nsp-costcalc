/**
 * Build Script for NSP CostCalc
 * Prepares the clean production dist directory for deployment.
 */

const fs = require('fs');
const path = require('path');

const rootDir = path.resolve(__dirname, '..');
const distDir = path.join(rootDir, 'dist');

console.log('--- BUILDING NSP COSTCALC PRODUCTION DISTRIBUTION ---');

// 1. Ensure dist structure
const dirs = [
    distDir,
    path.join(distDir, 'css'),
    path.join(distDir, 'js'),
    path.join(distDir, 'lib'),
    path.join(distDir, 'assets')
];

dirs.forEach(d => {
    if (!fs.existsSync(d)) {
        fs.mkdirSync(d, { recursive: true });
    }
});

// 2. Define production files to copy
const filesToCopy = [
    { src: 'index.html', dst: 'index.html' },
    { src: 'css/styles.css', dst: 'css/styles.css' },
    { src: 'js/calculator-core.js', dst: 'js/calculator-core.js' },
    { src: 'js/company-assets.js', dst: 'js/company-assets.js' },
    { src: 'js/excel-quotation.js', dst: 'js/excel-quotation.js' },
    { src: 'js/app.js', dst: 'js/app.js' },
    { src: 'lib/xlsx.full.min.js', dst: 'lib/xlsx.full.min.js' },
    { src: 'lib/exceljs.min.js', dst: 'lib/exceljs.min.js' },
    { src: 'assets/nsp-letterhead.png', dst: 'assets/nsp-letterhead.png' },
    { src: 'assets/nsp-footer.png', dst: 'assets/nsp-footer.png' },
    { src: 'vercel.json', dst: 'vercel.json' },
    { src: 'render.yaml', dst: 'render.yaml' }
];

let copiedCount = 0;
filesToCopy.forEach(f => {
    const srcPath = path.join(rootDir, f.src);
    const dstPath = path.join(distDir, f.dst);

    if (fs.existsSync(srcPath)) {
        fs.copyFileSync(srcPath, dstPath);
        const stats = fs.statSync(dstPath);
        console.log(`  [OK] Copied ${f.src} -> dist/${f.dst} (${stats.size} bytes)`);
        copiedCount++;
    } else {
        console.error(`  [ERROR] Source file not found: ${f.src}`);
        process.exit(1);
    }
});

// 3. Verify SheetJS version in dist
const distXlsx = require(path.join(distDir, 'lib', 'xlsx.full.min.js'));
console.log(`  [OK] Verified Bundled SheetJS in dist: v${distXlsx.version}`);

// 4. Verify no proprietary test files exist in dist
const forbiddenPatterns = ['Quotation.xlsx', 'test_calculator.js', '.png', '.pdf'];
const distContents = fs.readdirSync(distDir);
forbiddenPatterns.forEach(pattern => {
    if (distContents.includes(pattern)) {
        console.error(`  [SECURITY ERROR] Found forbidden file in dist: ${pattern}`);
        process.exit(1);
    }
});

console.log(`\n========================================`);
console.log(`BUILD SUCCESSFUL: ${copiedCount} files deployed to dist/`);
console.log(`========================================\n`);
