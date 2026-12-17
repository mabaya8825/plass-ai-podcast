// Paste into Extensions > Apps Script on StoryLines; run syncAvatarVideoIds.
// Existing videos are matched ONLY by exact folder path and filename.
function syncAvatarVideoIds() {
  const ss = SpreadsheetApp.openById('12-NVz0y_1fKkjO8V-Ma2js99ifJtUi47dRW96q1mcMg');
  const root = DriveApp.getFolderById('16g_M4OxvP1Eg_QXRJBgWBQpTJrkxifeq');
  const cats = ['World','Innovation','Culture','Life','Ideas'];
  const folders = {};
  let matched = 0, pending = 0, ambiguous = 0;
  for (const category of cats) {
    const sheet = ss.getSheetByName(category);
    if (!sheet || sheet.getLastRow() < 2) continue;
    const last = sheet.getLastRow();
    const rows = sheet.getRange(2,7,last-1,3).getDisplayValues();
    const ids = rows.map(([filename,path,previous]) => {
      if (!filename) return [previous];
      if (!/^avatar\/(World|Innovation|Culture|Life|Ideas)$/.test(path)) {pending++; return [previous];}
      if (!(path in folders)) {
        let folder = root;
        for (const part of path.split('/')) {
          const children = folder.getFoldersByName(part);
          if (!children.hasNext()) {folder = null; break;}
          const child = children.next();
          if (children.hasNext()) {folder = null; break;}
          folder = child;
        }
        const index = new Map();
        if (folder) {
          const files = folder.getFiles();
          while (files.hasNext()) {
            const file = files.next(), name = file.getName();
            if (!/\.mp4$/i.test(name)) continue;
            index.set(name, index.has(name) ? null : file.getId());
          }
        }
        folders[path] = index;
      }
      const name = filename.replace(/\.mp4$/i,'') + '.mp4';
      const index = folders[path];
      if (index.has(name) && index.get(name)) {matched++; return [index.get(name)];}
      if (index.has(name)) ambiguous++; else pending++;
      return [previous];
    });
    sheet.getRange(2,9,ids.length,1).setValues(ids);
  }
  console.log(JSON.stringify({matched,pending,ambiguous}));
}
