/* OneDrive 片庫 web build: static files + Microsoft auth proxy.
   Microsoft device-code/token endpoints send no CORS headers, so a
   browser cannot call them directly. This server forwards ONLY the
   two auth POSTs; bodies are never logged or stored. Tokens live in
   the TV browser's localStorage, same as the TV apps. */
'use strict';
const http = require('http');
const fs = require('fs');
const path = require('path');
const https = require('https');

const PORT = process.env.PORT || 3000;
const FILES = {
  '/': ['index.html', 'text/html; charset=utf-8'],
  '/index.html': ['index.html', 'text/html; charset=utf-8'],
  '/app.js': ['app.js', 'text/javascript; charset=utf-8'],
  '/style.css': ['style.css', 'text/css; charset=utf-8']
};
const AUTH_PATHS = {
  '/auth/devicecode': '/common/oauth2/v2.0/devicecode',
  '/auth/token': '/common/oauth2/v2.0/token'
};

http.createServer((req, res) => {
  const url = (req.url || '/').split('?')[0];
  if (req.method === 'POST' && AUTH_PATHS[url]) {
    const chunks = [];
    let size = 0;
    req.on('data', c => { size += c.length; if (size > 65536) req.destroy(); else chunks.push(c); });
    req.on('end', () => {
      const body = Buffer.concat(chunks);
      const upstream = https.request({
        host: 'login.microsoftonline.com',
        path: AUTH_PATHS[url],
        method: 'POST',
        headers: {
          'Content-Type': 'application/x-www-form-urlencoded',
          'Content-Length': body.length
        }
      }, up => {
        res.writeHead(up.statusCode, {
          'Content-Type': up.headers['content-type'] || 'application/json',
          'Cache-Control': 'no-store'
        });
        up.pipe(res);
      });
      upstream.on('error', () => {
        res.writeHead(502, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ error: 'auth_proxy_failed' }));
      });
      upstream.end(body);
    });
    return;
  }
  const file = req.method === 'GET' && FILES[url];
  if (file) {
    fs.readFile(path.join(__dirname, file[0]), (err, data) => {
      if (err) { res.writeHead(500); res.end('error'); return; }
      res.writeHead(200, { 'Content-Type': file[1], 'Cache-Control': 'no-cache' });
      res.end(data);
    });
    return;
  }
  res.writeHead(404, { 'Content-Type': 'text/plain' });
  res.end('not found');
}).listen(PORT, () => console.log('listening on ' + PORT));
