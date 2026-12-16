import express from 'express';
import axios from 'axios';
import cors from 'cors';
import path from 'path';
import fs from 'fs';
import { fileURLToPath } from 'url';
import { createServer as createViteServer } from 'vite';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const CACHE_FILE = path.join(process.cwd(), 'billing_cache.json');

function readCache() {
    try {
        if (fs.existsSync(CACHE_FILE)) {
            const content = fs.readFileSync(CACHE_FILE, 'utf-8');
            return JSON.parse(content);
        }
    } catch (e) {
        console.error('Error reading cache file:', e);
    }
    return {};
}

function writeCache(data: any) {
    try {
        fs.writeFileSync(CACHE_FILE, JSON.stringify(data, null, 2), 'utf-8');
    } catch (e) {
        console.error('Error writing cache file:', e);
    }
}

async function startServer() {
    const app = express();
    const PORT = 3000;

    // Middleware
    app.use(cors());
    app.use(express.json());

    // API Key (Hidden in backend)
    const PLN_API_KEY = process.env.PLN_API_KEY || 'dns18';

    // Endpoint: /api/cekpln?id=...
    app.get('/api/cekpln', async (req, res) => {
        const { id } = req.query;

        // 1. Validasi parameter id
        if (!id) {
            return res.status(400).json({
                success: false,
                status: false,
                message: 'ID Pelanggan tidak boleh kosong'
            });
        }

        console.log(`[Proxy] Requesting data for ID: ${id}`);

        try {
            // 2. Request ke API eksternal dengan timeout 12 detik
            const response = await axios.get(`https://anabot.my.id/api/tools/cekTagihan`, {
                params: {
                    noId: id,
                    type: 'pln',
                    apikey: 'freeApikey'
                },
                headers: {
                    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
                    'Accept': 'application/json, text/plain, */*',
                    'Accept-Language': 'id-ID,id;q=0.9,en-US;q=0.8,en;q=0.7',
                    'Cache-Control': 'no-cache',
                    'Pragma': 'no-cache',
                    'Referer': 'https://anabot.my.id/'
                },
                timeout: 12000,
                validateStatus: (status) => status >= 200 && status < 300
            });

            // 3. Pastikan respons adalah JSON
            let responseData = response.data;
            if (typeof responseData === 'string') {
                try {
                    responseData = JSON.parse(responseData);
                } catch {
                    const snippet = responseData.slice(0, 300);
                    return res.status(200).json({
                        success: false,
                        status: false,
                        httpStatus: response.status,
                        message: 'API eksternal mengembalikan respons non-JSON (Kemungkinan server maintenance)',
                        rawResponse: snippet,
                        data: null
                    });
                }
            }

            const result = responseData?.data?.result;
            if (result) {
                console.log(`[Proxy] Result: ${result.nama || id} - ${result.nominal || '0'} (done)`);
            } else {
                console.log(`[Proxy] Success fetching data for ID: ${id}`);
            }

            res.setHeader('Content-Type', 'application/json');
            return res.status(200).json(responseData);

        } catch (error: any) {
            // Log graceful notice instead of critical error
            const rawUpstream = error.response?.data;
            const safeRawResponse = typeof rawUpstream === 'string'
                ? rawUpstream.slice(0, 300)
                : (rawUpstream ?? null);
            console.warn(`[Proxy Notice] ID ${id}: ${error.message}`, safeRawResponse || '');

            let errorMessage = 'Layanan API PLN sedang tidak dapat diakses';

            if (error.code === 'ECONNABORTED' || error.message?.includes('timeout')) {
                errorMessage = 'Request ke API PLN timeout (server sibuk). Silakan coba lagi.';
            } else if (error.response?.status === 502 || error.message?.includes('502')) {
                errorMessage = 'Server penyedia API PLN sedang offline (502 Bad Gateway). Gunakan upload Excel atau coba lagi nanti.';
            } else if (error.response?.status === 503 || error.message?.includes('503')) {
                errorMessage = 'Server penyedia API PLN sedang dalam pemeliharaan (503 Service Unavailable).';
            } else if (error.response?.data?.message) {
                errorMessage = error.response.data.message;
            } else if (error.response) {
                errorMessage = `API eksternal merespons dengan status: ${error.response.status}`;
            } else if (error.request) {
                errorMessage = 'Tidak ada respons dari server API PLN.';
            } else {
                errorMessage = error.message;
            }

            // Always return HTTP 200 JSON to prevent Cloud Run/reverse proxy from replacing response with 502 HTML
            res.setHeader('Content-Type', 'application/json');
            return res.status(200).json({
                success: false,
                status: false,
                httpStatus: error.response?.status || null,
                message: errorMessage,
                rawResponse: safeRawResponse,
                data: null
            });
        }
    });

    // Endpoint: /api/cekpln-v2?id=... (BetaBotz API)
    app.get('/api/cekpln-v2', async (req, res) => {
        const { id } = req.query;

        if (!id) {
            return res.status(400).json({
                status: false,
                message: 'ID Pelanggan tidak boleh kosong'
            });
        }

        console.log(`[Proxy v2 - BetaBotz] Requesting data for ID: ${id}`);
        const apiKey = process.env.PLN_API_KEY || 'dns18';

        try {
            const response = await axios.get(`https://api.betabotz.eu.org/api/tools/cekbillpln`, {
                params: {
                    apikey: apiKey,
                    id: id
                },
                headers: {
                    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
                    'Accept': 'application/json, text/plain, */*'
                },
                timeout: 15000,
                validateStatus: (status) => status < 500
            });

            let responseData = response.data;
            if (typeof responseData === 'string') {
                try {
                    responseData = JSON.parse(responseData);
                } catch {
                    const snippet = responseData.slice(0, 300);
                    return res.status(200).json({
                        status: false,
                        httpStatus: response.status,
                        message: 'API BetaBotz mengembalikan respons non-JSON',
                        rawResponse: snippet,
                        result: null
                    });
                }
            }

            if (responseData.status) {
                console.log(`[Proxy v2 Result] ID: ${id} - ${responseData.result?.['Nama Pelanggan']} - ${responseData.result?.['Jumlah Tagihan']}`);
            } else {
                console.warn(`[Proxy v2 Notice] ID ${id}:`, JSON.stringify(responseData));
            }

            res.setHeader('Content-Type', 'application/json');
            return res.status(200).json(responseData);

        } catch (error: any) {
            const rawUpstream = error.response?.data;
            const safeRawResponse = typeof rawUpstream === 'string'
                ? rawUpstream.slice(0, 300)
                : (rawUpstream ?? null);
            console.warn(`[Proxy v2 Error] ID ${id}: ${error.message}`, safeRawResponse || '');

            let errorMessage = 'Gagal menghubungi server BetaBotz';
            if (error.code === 'ECONNABORTED' || error.message?.includes('timeout')) {
                errorMessage = 'Request ke API BetaBotz timeout (server sibuk). Silakan coba lagi.';
            } else if (error.response?.data?.message) {
                errorMessage = error.response.data.message;
            } else if (error.message) {
                errorMessage = error.message;
            }

            res.setHeader('Content-Type', 'application/json');
            return res.status(200).json({
                status: false,
                httpStatus: error.response?.status || null,
                message: errorMessage,
                rawResponse: safeRawResponse,
                result: null
            });
        }
    });

    // Endpoint: /api/my-ip to detect public device and server IP
    app.get('/api/my-ip', async (req, res) => {
        let serverIp = 'Tidak dapat mendeteksi';
        try {
            const ipRes = await axios.get('https://api64.ipify.org?format=json', { timeout: 4000 });
            serverIp = ipRes.data?.ip || serverIp;
        } catch {
            try {
                const ipRes2 = await axios.get('https://api.ipify.org?format=json', { timeout: 4000 });
                serverIp = ipRes2.data?.ip || serverIp;
            } catch (e: any) {
                console.warn('[My IP] Failed to fetch server IP:', e.message);
            }
        }

        const clientIp = (req.headers['x-forwarded-for'] as string)?.split(',')[0]?.trim() || req.socket.remoteAddress || 'N/A';

        res.setHeader('Content-Type', 'application/json');
        return res.json({
            status: true,
            serverIp,
            clientIp
        });
    });

    // Sync billing data endpoint
    app.post('/api/sync-billing-data', (req, res) => {
        const { billingData, year } = req.body || {};
        if (!year) {
            return res.status(400).json({ status: false, message: 'Year is required' });
        }
        
        const cache = readCache();
        cache[year] = billingData;
        writeCache(cache);
        
        return res.json({ status: true, message: 'Data synced successfully' });
    });

    // Get billing data endpoint
    app.get('/api/billing-data', (req, res) => {
        const { pin, year } = req.query || {};
        if (pin !== '181203') {
            return res.status(401).json({ status: false, message: 'Invalid PIN' });
        }
        if (!year) {
            return res.status(400).json({ status: false, message: 'Year is required' });
        }
        
        const cache = readCache();
        const data = cache[year as string] || {};
        return res.json({ status: true, data });
    });

    // Route /payment and /payment.html directly to payment.html
    const servePaymentPage = (req: any, res: any) => {
        res.sendFile(path.join(process.cwd(), 'payment.html'));
    };
    app.get('/payment', servePaymentPage);
    app.get('/payment.html', servePaymentPage);

    // Vite middleware for development
    if (process.env.NODE_ENV !== 'production') {
        const vite = await createViteServer({
            server: { middlewareMode: true },
            appType: 'spa',
        });
        app.use(vite.middlewares);
    } else {
        const distPath = path.join(process.cwd(), 'dist');
        app.use(express.static(distPath));
        app.get('*', (req, res) => {
            res.sendFile(path.join(distPath, 'index.html'));
        });
    }

    app.listen(PORT, '0.0.0.0', () => {
        console.log(`Server running on http://localhost:${PORT}`);
    });
}

startServer();
