// Writes the filename patterns that turn Auto Save off for Word documents into package.json.
//
// Auto Save can be switched off per language ("[word-document]" in configurationDefaults).
// For custom editors VS Code looks the language up under an internal resource whose name is
// the base64 of the document's URI in UTF-16, so ".docx" has to be matched in its encoded form: one
// pattern per position of the ending within a base64 group. test/e2e checks it still works.
import { readFileSync, writeFileSync } from 'node:fs';

const file = new URL('../package.json', import.meta.url);
const pkg = JSON.parse(readFileSync(file, 'utf8'));
const patterns = new Set();
for (const e of ['docx', 'docm', 'dotx', 'dotm']) {
  for (const ext of [`.${e}`, `.${e.toUpperCase()}`, `.${e[0].toUpperCase()}${e.slice(1)}`]) {
    for (let pad = 0; pad < 3; pad++) {
      const b64 = Buffer.concat([Buffer.alloc(pad), Buffer.from(ext, 'utf16le')]).toString('base64');
      patterns.add(`*${b64.slice(Math.ceil((pad * 8) / 6))}`);
    }
  }
}
pkg.contributes.languages[0].filenamePatterns = [...patterns];
writeFileSync(file, JSON.stringify(pkg, null, 2) + '\n');
