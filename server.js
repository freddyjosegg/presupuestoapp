const https = require('https');
const fs = require('fs');
const path = require('path');
const { execFileSync } = require('child_process');
const latestExcelHandler = require('./api/latest-excel');

const PORT = 3000;
const KEY_PATH = path.join(__dirname, 'key.pem');
const CERT_PATH = path.join(__dirname, 'cert.pem');

/**
 * Ensures self-signed TLS files exist for local HTTPS development/testing.
 */
function ensureTlsCertificates() {
    if (fs.existsSync(KEY_PATH) && fs.existsSync(CERT_PATH)) {
        return;
    }

    const candidates = ['openssl', 'C:\\Program Files\\Git\\usr\\bin\\openssl.exe'];
    let lastErr;
    for (const bin of candidates) {
        try {
            execFileSync(bin, [
                'req', '-x509', '-newkey', 'rsa:2048',
                '-keyout', KEY_PATH,
                '-out', CERT_PATH,
                '-days', '365', '-nodes',
                '-subj', '/CN=localhost'
            ], { stdio: 'ignore' });
            return;
        } catch (err) {
            lastErr = err;
        }
    }
    throw new Error(`No se pudieron generar key.pem/cert.pem automáticamente: ${lastErr?.message}`);
}

ensureTlsCertificates();

// HTTPS self-signed certificate options
const options = {
    key: fs.readFileSync(KEY_PATH),
    cert: fs.readFileSync(CERT_PATH)
};

const MIME_TYPES = {
    '.html': 'text/html',
    '.css': 'text/css',
    '.js': 'text/javascript',
    '.json': 'application/json',
    '.png': 'image/png',
    '.jpg': 'image/jpeg',
    '.gif': 'image/gif',
    '.svg': 'image/svg+xml',
    '.ico': 'image/x-icon',
    '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    '.xlsm': 'application/vnd.ms-excel.sheet.macroEnabled.12'
};

/**
 * Wraps Node's ServerResponse with Express-like helpers expected by Vercel handlers.
 */
function adaptVercelResponse(res) {
    res.status = (code) => {
        res.statusCode = code;
        return res;
    };
    res.json = (payload) => {
        if (!res.headersSent) {
            res.setHeader('Content-Type', 'application/json');
        }
        res.end(JSON.stringify(payload));
        return res;
    };
    return res;
}

const server = https.createServer(options, (req, res) => {
    console.log(`${req.method} ${req.url}`);

    // Parse URL path and decode URI components safely
    let cleanUrl;
    try {
        cleanUrl = decodeURIComponent(req.url.split('?')[0]);
    } catch {
        res.writeHead(400, { 'Content-Type': 'text/plain; charset=utf-8' });
        res.end('Solicitud inválida');
        return;
    }

    // Reuse serverless handler for /api/latest-excel
    if (cleanUrl === '/api/latest-excel') {
        latestExcelHandler(req, adaptVercelResponse(res));
        return;
    }

    let filePath = cleanUrl === '/' ? './index.html' : '.' + cleanUrl;
    filePath = path.resolve(__dirname, filePath);

    // Security check: ensure filePath stays strictly inside workspace and block sensitive/hidden files
    const workspacePrefix = __dirname.endsWith(path.sep) ? __dirname : __dirname + path.sep;
    if (filePath !== __dirname && !filePath.startsWith(workspacePrefix)) {
        res.statusCode = 403;
        res.end('Acceso denegado');
        return;
    }

    const relPath = path.relative(__dirname, filePath);
    const segments = relPath.split(path.sep);
    const blockedNames = new Set(['key.pem', 'cert.pem', 'node_modules', 'server.js', 'package.json', 'package-lock.json']);
    if (segments.some(seg => seg.startsWith('.') || blockedNames.has(seg))) {
        res.statusCode = 403;
        res.end('Acceso denegado');
        return;
    }

    const extname = String(path.extname(filePath)).toLowerCase();
    const contentType = MIME_TYPES[extname] || 'application/octet-stream';

    fs.stat(filePath, (statErr, stats) => {
        if (statErr || !stats.isFile()) {
            res.writeHead(404, { 'Content-Type': 'text/html' });
            res.end('<h1>404 Archivo no encontrado</h1>', 'utf-8');
            return;
        }
        fs.readFile(filePath, (error, content) => {
            if (error) {
                res.writeHead(500);
                res.end(`Error de servidor: ${error.code} ..\n`);
            } else {
                res.writeHead(200, { 'Content-Type': contentType });
                res.end(content);
            }
        });
    });
});

const HOST = process.env.HOST || '127.0.0.1';
server.listen(PORT, HOST, () => {
    console.log(`\n==================================================`);
    console.log(`PresupuestoApp (HTTPS) está corriendo en:`);
    console.log(`👉 https://localhost:${PORT}`);
    console.log(`==================================================\n`);
});
