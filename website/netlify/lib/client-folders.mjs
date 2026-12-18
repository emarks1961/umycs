// Pure helpers for client folders and meeting-note filing. No network calls, so they can be tested locally.
import PizZip from 'pizzip';

// Folder layout for a customer, the same as the first four client folders in Umycs Clients > General.
export const SUBFOLDERS = ['01 Correspondence', '02 Meeting notes', '03 Quotes and contracts', '04 Technical documents'];

// CRM Type -> group folder under General. Every customer gets one; no or an unknown Type -> Other.
export const GROUPS = { Client: 'Clients', Prospect: 'Prospects', Supplier: 'Suppliers', Lab: 'Labs', Partner: 'Partners' };
export const groupFor = (type) => GROUPS[String(type ?? '').trim()] || 'Other';

// SharePoint does not allow " * : < > ? / \ | in names, nor a leading/trailing dot or space.
export function folderName(name) {
  return String(name ?? '')
    .replace(/["*:<>?/\\|#%]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^\.+|\.+$/g, '')
    .trim()
    .slice(0, 100);
}

// Plain text of a .docx (paragraphs separated by newlines).
export function docxText(buffer) {
  const xml = new PizZip(buffer).file('word/document.xml')?.asText() || '';
  return xml
    .replace(/<\/w:p>/g, '\n')
    .replace(/<w:tab\/>/g, ' ')
    .replace(/<[^>]+>/g, '')
    .replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/[ \t]+/g, ' ')
    .trim();
}

const esc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const mentions = (text, name) => new RegExp(`(^|[^\\p{L}\\p{N}])${esc(name)}($|[^\\p{L}\\p{N}])`, 'iu').test(text);

/**
 * Which customer is a meeting about?
 * customers: [{ key, Name }], contacts: [{ Name, customerKeys: [...] }]
 * Looks for customer names (min. 4 letters, not Umycs) and full contact names in the file name and the notes.
 * Returns the one customer key, or null when none or several match (then nothing is filed).
 */
export function meetingCustomer(fileName, text, customers, contacts) {
  const usable = (n) => n && n.trim().length >= 4 && !/^umycs/i.test(n.trim());
  const inTitle = new Set();
  const inText = new Set();
  for (const c of customers) {
    if (!usable(c.Name)) continue;
    if (mentions(fileName, c.Name.trim())) inTitle.add(c.key);
    else if (mentions(text, c.Name.trim())) inText.add(c.key);
  }
  for (const p of contacts) {
    const n = (p.Name || '').trim();
    if (!usable(n) || !n.includes(' ')) continue;
    if (mentions(text, n) || mentions(fileName, n)) for (const k of p.customerKeys || []) inText.add(k);
  }
  if (inTitle.size === 1) return [...inTitle][0];
  if (inTitle.size > 1) return null;
  return inText.size === 1 ? [...inText][0] : null;
}

// "2026-12-18 Weekly - meeting notes.docx" -> "2026-12-18 Weekly" (folder name for one meeting).
export function meetingFolderName(fileName) {
  return folderName(String(fileName).replace(/\.docx$/i, '').replace(/\s*-\s*meeting notes$/i, '')) || 'Meeting';
}
