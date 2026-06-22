const { app, BrowserWindow } = require('electron');
const path = require('path');

function createWindow() {
  const win = new BrowserWindow({
    width: 1300,
    height: 850,
    title: "SIBERIM AUTO | Bureau",
    icon: path.join(__dirname, 'IMG-20260508-WA0186.jpg'), // Votre logo
    webPreferences: {
      nodeIntegration: false, // Sécurité
      contextIsolation: true
    }
  });

  // Supprime la barre de menu par défaut (Fichier, Édition, etc.)
  win.setMenu(null);

  // Charge votre fichier HTML
  win.loadFile('index.html');
}

app.whenReady().then(() => {
  createWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});