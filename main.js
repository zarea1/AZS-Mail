'use strict';
const path = require('path');
const { app, BrowserWindow, ipcMain, dialog, shell, safeStorage } = require('electron');
const { LockManager } = require('./lib/lock');
const { HistoryStore } = require('./lib/history');
const { MicrosoftManager } = require('./lib/microsoft');
const { OutlookComBridge } = require('./lib/outlook-com');
const { createHandlers } = require('./lib/ipc');

let mainWindow = null;
let lock = null;
let autoLockTimer = null;

function encryptorAdapter() {
  return {
    isAvailable: () => {
      try { return safeStorage.isEncryptionAvailable(); } catch { return false; }
    },
    encrypt: (plain) => safeStorage.encryptString(plain),
    decrypt: (buf) => safeStorage.decryptString(buf),
  };
}

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 840,
    minWidth: 980,
    minHeight: 640,
    title: 'AZS Mail',
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });
  mainWindow.loadFile(path.join(__dirname, 'renderer', 'index.html'));
  // Block in-app navigation to external sites; allowlisted links go through
  // the openExternal IPC instead.
  mainWindow.webContents.on('will-navigate', (event, url) => {
    if (!url.startsWith('file://')) event.preventDefault();
  });
  mainWindow.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  mainWindow.webContents.on('will-attach-webview', (event) => event.preventDefault());
  mainWindow.webContents.session.setPermissionRequestHandler((_wc, _permission, callback) => callback(false));
  mainWindow.on('closed', () => { mainWindow = null; });
}

function registerIpc() {
  const userDataDir = app.getPath('userData');
  const encryptor = encryptorAdapter();
  lock = new LockManager({
    file: path.join(userDataDir, 'lock.json'),
    encryptor,
  });
  const history = new HistoryStore(userDataDir, { encryptor });
  const savedSettings = history.getSettings();
  if (typeof savedSettings.autoLockMinutes === 'number') {
    lock.state.autoLockMinutes = savedSettings.autoLockMinutes;
  }
  const emit = (channel, data) => {
    if (mainWindow && !mainWindow.isDestroyed()) mainWindow.webContents.send(channel, data);
  };
  const microsoft = new MicrosoftManager({
    tokenFile: path.join(userDataDir, 'microsoft-session.json'),
    encryptor,
    openExternal: (url) => shell.openExternal(url),
    onDeviceEvent: (event) => emit('azs:msDevice', event),
  });
  const { handlers, dispatch } = createHandlers({
    lock, history, microsoft, outlookCom: new OutlookComBridge({ tempDir: path.join(userDataDir, 'outlook-bridge') }), userDataDir,
    dialog, shellOpenExternal: (url) => shell.openExternal(url), emit,
  });
  for (const name of Object.keys(handlers)) {
    ipcMain.handle(`azs:${name}`, async (event, payload) => {
      if (!mainWindow || event.sender !== mainWindow.webContents || event.senderFrame !== mainWindow.webContents.mainFrame) {
        throw new Error('IPC sender rejected.');
      }
      return dispatch(name, payload);
    });
  }
  // Auto-lock watcher: notify renderer so it returns to the lock screen.
  autoLockTimer = setInterval(() => {
    if (lock && lock.checkAutoLock()) emit('azs:locked', lock.status());
  }, 15000);
}

const gotSingleInstance = app.requestSingleInstanceLock();
if (!gotSingleInstance) {
  app.quit();
} else {
  app.on('second-instance', () => {
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
    }
  });
  app.whenReady().then(() => {
    registerIpc();
    createWindow();
    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) createWindow();
    });
  });
  app.on('window-all-closed', () => {
    if (autoLockTimer) clearInterval(autoLockTimer);
    if (process.platform !== 'darwin') app.quit();
  });
}
