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

    const id = event.queryStringParameters?.id;
    if (!id) {
        return {
            statusCode: 400,
            headers,
            body: JSON.stringify({
                status: false,
                message: 'ID Pelanggan tidak boleh kosong',
            }),
        };
    }

    const apiKey = process.env.PLN_API_KEY || 'dns18';
    const controller = new AbortController();
    const timeoutId = setTimeout(() => controller.abort(), 15000);

    try {
        const url = `https://api.betabotz.eu.org/api/tools/cekbillpln?apikey=${encodeURIComponent(apiKey)}&id=${encodeURIComponent(id)}`;
        const response = await fetch(url, {
            method: 'GET',
            headers: {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
                'Accept': 'application/json, text/plain, */*',
            },
            signal: controller.signal,
        });

        const rawText = await response.text();
        let responseData = null;
        try {
            responseData = rawText ? JSON.parse(rawText) : null;
        } catch {
            return {
                statusCode: 200,
                headers,
                body: JSON.stringify({
                    status: false,
                    httpStatus: response.status,
                    message: 'API BetaBotz mengembalikan respons non-JSON',
                    rawResponse: rawText.slice(0, 300),
                    result: null,
                }),
            };
        }

        if (response.status >= 500) {
            return {
                statusCode: 200,
                headers,
                body: JSON.stringify({
                    status: false,
                    httpStatus: response.status,
                    message: responseData?.message || `Server BetaBotz error (HTTP ${response.status})`,
                    rawResponse: responseData ?? rawText.slice(0, 300),
                    result: null,
                }),
            };
        }

        return {
            statusCode: 200,
            headers,
            body: JSON.stringify(responseData),
        };
    } catch (error) {
        const isTimeout = error?.name === 'AbortError';
        return {
            statusCode: 200,
            headers,
            body: JSON.stringify({
                status: false,
                httpStatus: null,
                message: isTimeout
                    ? 'Request ke API BetaBotz timeout (server sibuk). Silakan coba lagi.'
                    : (error?.message || 'Gagal menghubungi server BetaBotz'),
                rawResponse: String(error?.message || error),
                result: null,
            }),
        };
    } finally {
        clearTimeout(timeoutId);
    }
};
