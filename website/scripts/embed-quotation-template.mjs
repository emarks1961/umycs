// Embeds the quotation templates (netlify/assets/quotation-template-eu.docx and -usa.docx)
// into netlify/lib/quotation-template.mjs, so the function bundle needs no extra files.
// Run after editing a template: node scripts/embed-quotation-template.mjs
import { readFileSync, writeFileSync } from 'node:fs';
const b64 = (n) => readFileSync(new URL(`../netlify/assets/quotation-template-${n}.docx`, import.meta.url)).toString('base64');
writeFileSync(new URL('../netlify/lib/quotation-template.mjs', import.meta.url),
  '// Generated from netlify/assets/quotation-template-eu.docx and -usa.docx; do not edit by hand.\n' +
  '// Regenerate after editing a template: node scripts/embed-quotation-template.mjs\n' +
  `export const EU = '${b64('eu')}';\nexport const USA = '${b64('usa')}';\n`);
