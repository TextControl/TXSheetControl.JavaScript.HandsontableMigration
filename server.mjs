import http from 'node:http';
import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.dirname(fileURLToPath(import.meta.url));
const publicRoot = path.join(root, 'public');
const vendorRoot = path.resolve(process.env.SHEET_ASSETS || path.join(publicRoot, 'sheet'));
const licensePath = path.resolve(process.env.SHEET_LICENSE || path.join(root, 'tx-sheet-control.license'));
const port = Number(process.env.PORT || 5239);
const capture = process.env.CAPTURE_RESULTS === '1';
const mime = { '.html':'text/html', '.js':'text/javascript', '.css':'text/css', '.json':'application/json', '.ttf':'font/ttf', '.woff2':'font/woff2' };
const savedOrders = path.join(root, 'Data/orders.json');
const original = JSON.parse(await fs.readFile(path.join(publicRoot, 'orders.json'), 'utf8'));

async function body(req, limit = 2_000_000) {
    const chunks = []; let size = 0;
    for await (const part of req) {
        size += part.length;
        if (size > limit) throw new Error('Request exceeds the sample limit.');
        chunks.push(part);
    }
    return Buffer.concat(chunks);
}

function validateOrders(records) {
    if (!Array.isArray(records) || records.length !== original.length) throw new Error('Supply the six sample records.');
    const ids = new Set();
    return records.map(record => {
        const source = original.find(item => item.id === record.id);
        if (!source || ids.has(record.id)) throw new Error('Unknown or duplicate order ID.');
        ids.add(record.id);
        if (!Number.isInteger(record.quantity) || record.quantity < 1 || record.quantity > 500) throw new Error('Invalid quantity.');
        if (!Number.isFinite(record.unitPrice) || record.unitPrice < 0 || record.unitPrice > 10000) throw new Error('Invalid price.');
        if (!['Open','In progress','Completed'].includes(record.status) || typeof record.approved !== 'boolean') throw new Error('Invalid order status or approval.');
        const date = new Date(record.dueDate + 'T00:00:00Z');
        if (!/^\d{4}-\d{2}-\d{2}$/.test(record.dueDate) || !Number.isFinite(date.getTime()) || date.toISOString().slice(0,10) !== record.dueDate) throw new Error('Invalid due date.');
        return { id:source.id, product:source.product, quantity:record.quantity, unitPrice:record.unitPrice, status:record.status, dueDate:record.dueDate, approved:record.approved };
    });
}

http.createServer(async (req, res) => {
    try {
        const url = new URL(req.url, 'http://127.0.0.1:' + port);
        if (url.pathname === '/api/orders') {
            if (req.method === 'GET') {
                const bytes = await fs.readFile(savedOrders).catch(error => { if (error.code !== 'ENOENT') throw error; return JSON.stringify(original); });
                res.writeHead(200, {'Content-Type':'application/json','Cache-Control':'no-store'}).end(bytes); return;
            }
            if (req.method === 'POST') {
                let records;
                try { records = validateOrders(JSON.parse((await body(req)).toString())); }
                catch (error) { res.writeHead(400, {'Content-Type':'application/json'}).end(JSON.stringify({error:error.message})); return; }
                await fs.mkdir(path.dirname(savedOrders), {recursive:true});
                await fs.writeFile(savedOrders, JSON.stringify(records,null,2));
                res.writeHead(200, {'Content-Type':'application/json'}).end(JSON.stringify({saved:records.length})); return;
            }
        }
        if (req.method === 'POST' && capture && /^\/results\/(?:verification\.json|api-inventory\.json|orders\.(?:xlsx|txwb|json))$/.test(url.pathname)) {
            const bytes = await body(req, 5_000_000);
            await fs.mkdir(path.join(root,'results'), {recursive:true});
            await fs.writeFile(path.join(root,url.pathname.slice(1)),bytes);
            res.writeHead(200).end('Saved'); return;
        }
        if (req.method !== 'GET') { res.writeHead(405).end(); return; }
        if (url.pathname === '/license') { const bytes = await fs.readFile(licensePath); res.writeHead(200, {'Content-Type':'text/plain','Cache-Control':'no-store'}).end(bytes); return; }
        if (url.pathname === '/config') { res.writeHead(200, {'Content-Type':'application/json'}).end(JSON.stringify({capture})); return; }
        const vendor = url.pathname.startsWith('/sheet/');
        const base = vendor ? vendorRoot : publicRoot;
        const relative = vendor ? url.pathname.slice(7) : url.pathname === '/' ? 'index.html' : url.pathname.slice(1);
        const file = path.resolve(base,decodeURIComponent(relative));
        if (!file.startsWith(base+path.sep)) { res.writeHead(403).end(); return; }
        const bytes = await fs.readFile(file);
        res.writeHead(200, {'Content-Type':mime[path.extname(file)] || 'application/octet-stream','Cache-Control':'no-store'}).end(bytes);
    } catch (error) {
        res.writeHead(error.code === 'ENOENT' ? 404 : 500, {'Content-Type':'text/plain'}).end(error.code === 'ENOENT' ? 'Configure browser files and a signed license as described in README.md.' : error.message);
    }
}).listen(port,'127.0.0.1',() => console.log('Order entry sample: http://127.0.0.1:' + port));
