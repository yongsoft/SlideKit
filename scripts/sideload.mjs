/**
 * Sideloads (or removes) the add-in on macOS PowerPoint.
 *
 * PowerPoint on macOS watches this folder and picks up any manifest inside it:
 *   ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/
 *
 * Usage:
 *   npm run sideload      install the manifest
 *   npm run stop          remove it
 */
import { copyFileSync, mkdirSync, existsSync, rmSync } from 'node:fs';
import { homedir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const root = join(here, '..');
const manifest = join(root, 'manifest.xml');

const wefDir = join(
  homedir(),
  'Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef',
);
const target = join(wefDir, 'SlideKit.manifest.xml');

const remove = process.argv.includes('--remove');

if (remove) {
  if (existsSync(target)) {
    rmSync(target);
    console.log(`Removed: ${target}`);
  } else {
    console.log('No SlideKit manifest installed; nothing to remove.');
  }
  process.exit(0);
}

if (!existsSync(manifest)) {
  console.error('manifest.xml not found. Run npm run setup first.');
  process.exit(1);
}

mkdirSync(wefDir, { recursive: true });
copyFileSync(manifest, target);

console.log(`\n  Installed to: ${target}`);
console.log(`
  Next:
    1. Quit PowerPoint completely (Cmd+Q) and reopen it
    2. Create or open a presentation
    3. Home tab -> SlideKit -> Open SlideKit
    4. If it is missing: Insert > My Add-ins > Shared Folder

  The local server (./start.sh) must be running.
`);
