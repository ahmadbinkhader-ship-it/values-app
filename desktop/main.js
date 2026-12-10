// «بناء القيم والأخلاق العالية» — desktop shell for Microsoft Store
// إعداد م. أحمد خضر عريقات — صدقة جارية عن روح الحاجة سليمة محمود عريقات
const { app, BrowserWindow, shell } = require('electron');
const path = require('path');
const isExternal = (url) => /^https?:|^mailto:/i.test(url);
function create() {
  const win = new BrowserWindow({
    width: 1280, height: 860, minWidth: 380, minHeight: 520, backgroundColor: '#0f5a46',
    title: 'بناء القيم والأخلاق العالية', autoHideMenuBar: true,
    icon: path.join(__dirname, 'app', 'icon-512.png'),
    webPreferences: { contextIsolation: true, sandbox: true, nodeIntegration: false }
  });
  win.loadFile(path.join(__dirname, 'app', 'index.html'));
  // every external link (sources, Quran.com, Dorar…) opens in the user's browser
  win.webContents.setWindowOpenHandler(({ url }) => { if (isExternal(url)) shell.openExternal(url); return { action: 'deny' }; });
  win.webContents.on('will-navigate', (e, url) => { if (isExternal(url)) { e.preventDefault(); shell.openExternal(url); } });
}
if (!app.requestSingleInstanceLock()) app.quit();
else {
  app.on('second-instance', () => { const w = BrowserWindow.getAllWindows()[0]; if (w) { if (w.isMinimized()) w.restore(); w.focus(); } });
  app.whenReady().then(create);
  app.on('window-all-closed', () => app.quit());
}
