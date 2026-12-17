// Embeds netlify/assets/quotation-template.docx into netlify/lib/quotation-template.mjs.
import { readFileSync, writeFileSync } from 'node:fs';
const b64 = readFileSync(new URL('../netlify/assets/quotation-template.docx', import.meta.url)).toString('base64');
writeFileSync(new URL('../netlify/lib/quotation-template.mjs', import.meta.url),
  '// Generated from netlify/assets/quotation-template.docx (embedded so the function bundle needs no extra files).\n' +
  '// Regenerate after editing the .docx: node scripts/embed-quotation-template.mjs\n' +
  `export default '${b64}';\n`);
