import { app, BrowserWindow, Menu, shell } from 'electron';
import type http from 'http';
import path from 'path';
import { startServer } from '../server.ts';

app.setAppUserModelId('com.gst.tally.reconciliation.ledger');

let mainWindow: BrowserWindow | null = null;
let serverInstance: http.Server | null = null;

function createApplicationMenu(win: BrowserWindow) {
  const template: Electron.MenuItemConstructorOptions[] = [
    {
      label: 'File',
      submenu: [
        {
          label: 'Reload Workspace',
          accelerator: 'CmdOrCtrl+R',
          click: () => win.reload(),
        },
        { type: 'separator' },
        {
          label: 'Exit',
          accelerator: 'Alt+F4',
          click: () => app.quit(),
        },
      ],
    },
    {
      label: 'Edit',
      submenu: [
        { role: 'undo' },
        { role: 'redo' },
        { type: 'separator' },
        { role: 'cut' },
        { role: 'copy' },
        { role: 'paste' },
        { role: 'selectAll' },
      ],
    },
    {
      label: 'View',
      submenu: [
        { role: 'resetZoom' },
        { role: 'zoomIn' },
        { role: 'zoomOut' },
        { type: 'separator' },
        { role: 'togglefullscreen' },
        { role: 'toggleDevTools' },
      ],
    },
  ];
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

async function createWindow() {
  const distDir = path.resolve(__dirname, '../dist');
  const configFilePath = path.join(app.getPath('userData'), 'gst-desktop-config.json');

  const { server, url } = await startServer({
    port: 0,
    host: '127.0.0.1',
    staticDistDir: distDir,
    configFilePath,
    isDesktop: true,
  });
  serverInstance = server;

  mainWindow = new BrowserWindow({
    width: 1380,
    height: 900,
    minWidth: 1024,
    minHeight: 700,
    title: 'GST & Tally Reconciliation Ledger',
    backgroundColor: '#f8fafc',
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.resolve(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
    },
  });

  createApplicationMenu(mainWindow);

  mainWindow.webContents.setWindowOpenHandler(({ url: targetUrl }) => {
    if (targetUrl.startsWith('http://') || targetUrl.startsWith('https://')) {
      shell.openExternal(targetUrl);
    }
    return { action: 'deny' };
  });

  mainWindow.webContents.session.on('will-download', (_event, item) => {
    const fileName = item.getFilename() || 'Comparision Sheet GST - Updated.xlsx';
    const ext = path.extname(fileName).replace('.', '').toLowerCase();
    const filters =
      ext === 'pdf'
        ? [{ name: 'PDF Document', extensions: ['pdf'] }]
        : [{ name: 'Excel Workbook', extensions: ['xlsx', 'xls'] }];

    item.setSaveDialogOptions({
      title: 'Save File',
      defaultPath: path.join(app.getPath('downloads'), fileName),
      filters: [...filters, { name: 'All Files', extensions: ['*'] }],
    });
  });

  await mainWindow.loadURL(url);

  mainWindow.on('closed', () => {
    mainWindow = null;
  });
}

app.whenReady().then(createWindow).catch((err) => {
  console.error('Failed to launch desktop app:', err);
  app.quit();
});

app.on('window-all-closed', () => {
  if (serverInstance) {
    serverInstance.close();
    serverInstance = null;
  }
  if (process.platform !== 'darwin') {
    app.quit();
  }
});
