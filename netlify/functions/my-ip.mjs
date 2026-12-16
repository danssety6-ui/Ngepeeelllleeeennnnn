export const handler = async (event) => {
    const headers = {
        'Content-Type': 'application/json',
        'Access-Control-Allow-Origin': '*',
        'Access-Control-Allow-Methods': 'GET, OPTIONS',
        'Access-Control-Allow-Headers': 'Content-Type',
    };

    if (event.httpMethod === 'OPTIONS') {
        return { statusCode: 204, headers, body: '' };
    }

    let serverIp = 'Tidak dapat mendeteksi';

    const fetchWithTimeout = async (url, ms) => {
        const controller = new AbortController();
        const timer = setTimeout(() => controller.abort(), ms);
        try {
            const res = await fetch(url, { signal: controller.signal });
            if (!res.ok) throw new Error(`HTTP ${res.status}`);
            return await res.json();
        } finally {
            clearTimeout(timer);
        }
    };

    try {
        const data = await fetchWithTimeout('https://api64.ipify.org?format=json', 4000);
        if (data?.ip) serverIp = data.ip;
    } catch {
        try {
            const data4 = await fetchWithTimeout('https://api.ipify.org?format=json', 4000);
            if (data4?.ip) serverIp = data4.ip;
        } catch {
            // Keep default message
        }
    }

    const reqHeaders = event.headers || {};
    const clientIp =
        reqHeaders['x-nf-client-connection-ip'] ||
        reqHeaders['x-forwarded-for']?.split(',')[0]?.trim() ||
        'N/A';

    return {
        statusCode: 200,
        headers,
        body: JSON.stringify({
            status: true,
            serverIp,
            clientIp,
        }),
    };
};
