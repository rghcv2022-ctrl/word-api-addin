const fs = require('fs');
const https = require('https');
const path = require('path');
const os = require('os');

const PORT = 3001;
const ROOT = __dirname;
const certDir = path.join(os.homedir(), '.office-addin-dev-certs');
const certPath = path.join(certDir, 'localhost.crt');
const keyPath = path.join(certDir, 'localhost.key');

function getContentType(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  const types = {
    '.html': 'text/html; charset=utf-8',
    '.js': 'application/javascript; charset=utf-8',
    '.css': 'text/css; charset=utf-8',
    '.json': 'application/json; charset=utf-8',
    '.png': 'image/png',
    '.jpg': 'image/jpeg',
    '.jpeg': 'image/jpeg',
    '.svg': 'image/svg+xml',
    '.ico': 'image/x-icon'
  };
  return types[ext] || 'application/octet-stream';
}

function send(res, code, body, type = 'text/plain; charset=utf-8', extraHeaders = {}) {
  res.writeHead(code, {
    'Content-Type': type,
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Headers': '*',
    'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
    ...extraHeaders
  });
  res.end(body);
}

function readRequestBody(req) {
  return new Promise((resolve, reject) => {
    let raw = '';
    req.on('data', (chunk) => {
      raw += chunk;
      if (raw.length > 10 * 1024 * 1024) {
        reject(new Error('Request body too large'));
        req.destroy();
      }
    });
    req.on('end', () => resolve(raw));
    req.on('error', reject);
  });
}

async function handleProxy(req, res) {
  try {
    const raw = await readRequestBody(req);
    const { endpoint, path: apiPath, apiKey, payload } = JSON.parse(raw || '{}');

    if (!endpoint || !apiPath) {
      return send(res, 400, JSON.stringify({ error: 'Missing endpoint or path' }), 'application/json; charset=utf-8');
    }

    if (!/^https?:\/\//i.test(endpoint)) {
      return send(res, 400, JSON.stringify({ error: 'Endpoint must start with http:// or https://' }), 'application/json; charset=utf-8');
    }

    if (!['/responses', '/chat/completions'].includes(apiPath)) {
      return send(res, 400, JSON.stringify({ error: `Unsupported API path: ${apiPath}` }), 'application/json; charset=utf-8');
    }

    const targetUrl = new URL(endpoint.replace(/\/$/, '') + apiPath);
    const upstream = await fetch(targetUrl, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        ...(apiKey ? { Authorization: `Bearer ${apiKey}` } : {})
      },
      body: JSON.stringify(payload ?? {})
    });

    const text = await upstream.text();
    return send(
      res,
      upstream.status,
      text,
      upstream.headers.get('content-type') || 'application/json; charset=utf-8'
    );
  } catch (error) {
    console.error('Proxy error:', error);
    return send(
      res,
      502,
      JSON.stringify({
        error: 'Proxy request failed',
        detail: error.message || String(error)
      }),
      'application/json; charset=utf-8'
    );
  }
}

if (!fs.existsSync(certPath) || !fs.existsSync(keyPath)) {
  console.error('Missing Office dev certificate. Run: npx office-addin-dev-certs install');
  process.exit(1);
}

const server = https.createServer(
  {
    cert: fs.readFileSync(certPath),
    key: fs.readFileSync(keyPath)
  },
  async (req, res) => {
    if (req.method === 'OPTIONS') {
      return send(res, 204, '');
    }

    const reqPath = req.url.split('?')[0];

    if (req.method === 'POST' && reqPath === '/api/proxy') {
      return handleProxy(req, res);
    }

    let staticPath = reqPath;
    if (staticPath === '/') staticPath = '/taskpane.html';
    const filePath = path.join(ROOT, staticPath.replace(/^\//, ''));

    if (!filePath.startsWith(ROOT)) {
      return send(res, 403, 'Forbidden');
    }

    fs.readFile(filePath, (err, data) => {
      if (err) {
        return send(res, 404, `Not found: ${staticPath}`);
      }
      send(res, 200, data, getContentType(filePath));
    });
  }
);

server.listen(PORT, 'localhost', () => {
  console.log(`Word API Add-in server: https://localhost:${PORT}/taskpane.html`);
  console.log(`Local proxy ready: https://localhost:${PORT}/api/proxy`);
});
