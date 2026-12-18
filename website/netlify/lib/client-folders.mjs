// Folder layout for a client, the same as the first four client folders in Umycs Clients > General.
export const SUBFOLDERS = ['01 Correspondence', '02 Meeting notes', '03 Quotes and contracts', '04 Technical documents'];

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
