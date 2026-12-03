const { app, BrowserWindow, dialog, ipcMain, shell } = require('electron');
const path = require('node:path');
const fs = require('node:fs');
const { spawnSync } = require('node:child_process');

const supportedExtensions = new Set(['pdf', 'docx', 'pptx', 'xlsx', 'csv', 'txt', 'md', 'markdown']);
let mainWindow;
let pendingFiles = [];
app.setPath('userData', path.join(app.getPath('appData'), 'still-reader'));

function supported(paths) {
  return paths.filter((file) => supportedExtensions.has(path.extname(file).slice(1).toLowerCase()));
}

function deliverFiles(paths) {
  const files = supported(paths);
  if (!files.length) return;
  if (mainWindow && !mainWindow.isDestroyed() && mainWindow.webContents && !mainWindow.webContents.isLoading()) {
    if (mainWindow.isMinimized()) mainWindow.restore();
    mainWindow.show();
    mainWindow.focus();
    mainWindow.webContents.send('still:files', files);
  } else pendingFiles.push(...files);
}

const hasLock = app.requestSingleInstanceLock();
if (!hasLock) app.quit();
else {
  app.on('second-instance', (_event, argv) => deliverFiles(argv.slice(1).filter((arg) => fs.existsSync(arg))));
  app.whenReady().then(() => {
    const launchFiles = process.argv.slice(1).filter((arg) => fs.existsSync(arg));
    createWindow();
    pendingFiles.push(...supported(launchFiles));
  });
  app.on('window-all-closed', () => app.quit());
}

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1360,
    height: 900,
    minWidth: 980,
    minHeight: 680,
    title: 'STILL',
    backgroundColor: '#f5f5f2',
    show: false,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true
    }
  });
  mainWindow.loadFile(path.join(__dirname, 'index.html'));
  mainWindow.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  mainWindow.once('ready-to-show', () => {
    mainWindow.show();
    if (pendingFiles.length) {
      mainWindow.webContents.send('still:files', pendingFiles);
      pendingFiles = [];
    }
  });
}

ipcMain.handle('still:open-files', async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    properties: ['openFile', 'multiSelections'],
    filters: [{ name: 'Documents', extensions: [...supportedExtensions] }, { name: 'All files', extensions: ['*'] }]
  });
  return result.canceled ? [] : supported(result.filePaths);
});

ipcMain.handle('still:read-file', async (_event, filePath) => fs.promises.readFile(filePath));
ipcMain.handle('still:open-url', async (_event, url) => {
  if (typeof url !== 'string' || !/^https?:\/\//i.test(url)) return 'Only web links can be opened.';
  return shell.openExternal(url);
});
const stateFile = () => path.join(app.getPath('userData'), 'still-state.json');
ipcMain.handle('still:load-state', async () => {
  try { return JSON.parse(await fs.promises.readFile(stateFile(), 'utf8')); }
  catch { return null; }
});
ipcMain.handle('still:save-state', async (_event, state) => {
  await fs.promises.mkdir(app.getPath('userData'), { recursive: true });
  await fs.promises.writeFile(stateFile(), JSON.stringify(state, null, 2), 'utf8');
  return true;
});

ipcMain.handle('still:open-external', async (_event, filePath) => {
  const ext = path.extname(filePath).slice(1).toLowerCase();
  const programs = ({ pdf: ['AcroRd32.EXE', 'msedge.exe'], docx: ['WINWORD.EXE'], xlsx: ['EXCEL.EXE'], csv: ['notepad.exe'], txt: ['notepad.exe'], md: ['notepad.exe'], markdown: ['notepad.exe'] })[ext];
  if (!programs) return 'There is no separate editor for this file type.';
  const roots = ['ProgramFiles', 'ProgramFiles(x86)'].flatMap((variable) => {
    const root = process.env[variable];
    return root ? [root] : [];
  });
  let executable;
  for (const program of programs) {
    const candidates = roots.flatMap((root) => {
      if (program.toLowerCase() === 'winword.exe' || program.toLowerCase() === 'excel.exe') return [
        path.join(root, 'Microsoft Office', 'root', 'Office16', program), path.join(root, 'Microsoft Office', 'Office16', program)
      ];
      if (program.toLowerCase() === 'acroRd32.exe'.toLowerCase()) return [path.join(root, 'Adobe', 'Acrobat DC', 'Acrobat', program)];
      if (program.toLowerCase() === 'msedge.exe') return [path.join(root, 'Microsoft', 'Edge', 'Application', program)];
      return [];
    });
    executable = candidates.find((candidate) => fs.existsSync(candidate));
    if (!executable) {
      const found = spawnSync('where.exe', [program], { encoding: 'utf8', windowsHide: true });
      executable = found.status === 0 ? found.stdout.split(/\r?\n/).find((line) => line.trim()) : null;
    }
    if (executable) break;
  }
  if (!executable && programs[0] === 'notepad.exe') executable = path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', programs[0]);
  if (!executable || !fs.existsSync(executable)) return `Could not find another app for ${ext.toUpperCase()}. Install one or change this file type's default app in Windows Settings.`;
  const { spawn } = require('node:child_process');
  const child = spawn(executable, [filePath], { detached: true, stdio: 'ignore', windowsHide: false }); child.unref();
  return '';
});
ipcMain.handle('still:open-powerpoint', async (_event, filePath) => {
  const candidates = [
    process.env['ProgramFiles'] && path.join(process.env['ProgramFiles'], 'Microsoft Office', 'root', 'Office16', 'POWERPNT.EXE'),
    process.env['ProgramFiles(x86)'] && path.join(process.env['ProgramFiles(x86)'], 'Microsoft Office', 'root', 'Office16', 'POWERPNT.EXE'),
    process.env['ProgramFiles'] && path.join(process.env['ProgramFiles'], 'Microsoft Office', 'Office16', 'POWERPNT.EXE')
  ].filter(Boolean);
  let executable = candidates.find((candidate) => fs.existsSync(candidate));
  if (!executable) {
    const found = spawnSync('where.exe', ['POWERPNT.EXE'], { encoding: 'utf8', windowsHide: true });
    executable = found.status === 0 ? found.stdout.split(/\r?\n/).find((line) => line.trim()) : null;
  }
  if (!executable) return 'Microsoft PowerPoint was not found. Install PowerPoint or open the file in another editor.';
  const { spawn } = require('node:child_process');
  const child = spawn(executable, [filePath], { detached: true, stdio: 'ignore', windowsHide: false });
  child.unref();
  return '';
});
