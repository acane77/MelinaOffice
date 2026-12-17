/** Rebuild the gitignored VB6 engine from third_party/VB6.
 *  make
 *  Writes public/ecrivaine/vendor/vb6/vb6-engine.js and the same file under public/oratrice/vendor/vb6/ and public/matheuse/vendor/vb6/ (global VB6Engine). */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { bundle } from '../../third_party/VB6/tools/bundle.mjs';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');

function writeBundle(dir, code) {
  fs.mkdirSync(dir, { recursive: true });
  const outFile = path.join(dir, 'vb6-engine.js');
  const tmp = outFile + '.' + process.pid + '.tmp';
  fs.writeFileSync(tmp, code);
  fs.renameSync(tmp, outFile);
  return outFile;
}

export function buildEngine() {
  const entry = path.join(root, 'tools/vb6/engine-entry.mjs');
  const styles = ['theme/palette.css','theme/common.css','controls/controls.css','controls/tabs.css','theme/bevels.css','theme/fidelity.css','theme/icon-packs.css','theme/application-palettes.css','theme/application-themes.css','theme/command-bevels.css','theme/details.css','theme/winui-controls.css','theme/macos26-controls.css','designer/designer.css'];
  const css = styles.map(file => fs.readFileSync(path.join(root,'third_party/VB6/src',file),'utf8')).join('\n').replace(/:root\b/g, ':scope');
  // Only the form surface receives VB6 styles; the Office page keeps its own
  // chrome, controls and palette. Generated alongside the lazy engine bundle.
  const code = '/* Headless VB6 engine. Built by tools/vb6/build-engine.mjs. Not ApplicationHost. */\n'
    + bundle(entry, 'VB6Engine') + '\nVB6Engine.portableControlCSS = '+JSON.stringify('@scope (.melina-vb-surface) {\n'+css+'\n}')+';\n';
  writeBundle(path.join(root, 'public/oratrice/vendor/vb6'), code);
  writeBundle(path.join(root, 'public/matheuse/vendor/vb6'), code);
  return writeBundle(path.join(root, 'public/ecrivaine/vendor/vb6'), code);
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const out = buildEngine();
  console.log(out + ' ' + fs.statSync(out).size);
}
