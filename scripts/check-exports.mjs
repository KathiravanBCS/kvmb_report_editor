// Fails when an entry of package.json "exports", "main", "module" or "types" points at a file the build did not make.
import { existsSync, readFileSync } from 'node:fs';

const pkg = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8'));
const targets = [pkg.main, pkg.module, pkg.types];
const walk = (value) => (typeof value === 'string' ? targets.push(value) : Object.values(value).forEach(walk));
walk(pkg.exports);

const missing = [...new Set(targets)].filter((file) => !existsSync(new URL(`../${file}`, import.meta.url)));
if (missing.length) {
    console.error(`Missing files for package.json entries:\n${missing.map((file) => `  ${file}`).join('\n')}`);
    process.exit(1);
}
console.log(`All ${new Set(targets).size} package.json entries point at built files.`);
