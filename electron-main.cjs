const { app, BrowserWindow, shell } = require('electron');
const http = require('http');
const fs = require('fs');
const path = require('path');

let localServer;
const MIME = {'.html':'text/html; charset=utf-8','.js':'text/javascript; charset=utf-8','.css':'text/css; charset=utf-8','.json':'application/json; charset=utf-8','.webmanifest':'application/manifest+json','.png':'image/png','.svg':'image/svg+xml','.ico':'image/x-icon'};

function startLocalServer() {
  const root = path.join(__dirname, 'native-web');
  localServer = http.createServer((req, res) => {
    let pathname;
    try { pathname = decodeURIComponent(new URL(req.url, 'http://127.0.0.1').pathname); }
    catch { res.writeHead(400); return res.end('Bad request'); }
    const requested = pathname === '/' ? '/index.html' : pathname;
    const file = path.resolve(root, '.' + requested);
    if (!file.startsWith(root + path.sep) && file !== path.join(root, 'index.html')) { res.writeHead(403); return res.end('Forbidden'); }
    fs.readFile(file, (error, data) => {
      if (error) { res.writeHead(404); return res.end('Not found'); }
      res.writeHead(200, {'Content-Type': MIME[path.extname(file)] || 'application/octet-stream','Cache-Control':'no-store'});
      res.end(data);
    });
  });
  return new Promise(resolve => localServer.listen(0, '127.0.0.1', () => resolve(localServer.address().port)));
}
async function createWindow() {
  const port = await startLocalServer();
  const win = new BrowserWindow({width:1440,height:920,minWidth:980,minHeight:680,show:false,autoHideMenuBar:true,backgroundColor:'#edf2f8',title:'سامانه گزارش بازرسان ویژه',webPreferences:{nodeIntegration:false,contextIsolation:true,sandbox:true}});
  win.once('ready-to-show', () => win.show());
  win.webContents.setWindowOpenHandler(({url}) => { if (url.startsWith('https://')) shell.openExternal(url); return {action:'deny'}; });
  await win.loadURL('http://127.0.0.1:' + port + '/');
}
app.whenReady().then(createWindow);
app.on('window-all-closed', () => { if (localServer) localServer.close(); if (process.platform !== 'darwin') app.quit(); });
