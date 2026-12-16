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
                success: false,
                status: false,
                message: 'ID Pelanggan tidak boleh kosong',
            }),
        };
    }

    const controller = new AbortController();
    const timeoutId = setTimeout(() => controller.abort(), 12000);

    try {
        const url = `https://anabot.my.id/api/tools/cekTagihan?noId=${encodeURIComponent(id)}&type=pln&apikey=freeApikey`;
        const response = await fetch(url, {
            method: 'GET',
            headers: {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
                'Accept': 'application/json, text/plain, */*',
                'Accept-Language': 'id-ID,id;q=0.9,en-US;q=0.8,en;q=0.7',
                'Cache-Control': 'no-cache',
                'Pragma': 'no-cache',
                'Referer': 'https://anabot.my.id/',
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
                    success: false,
                    status: false,
                    httpStatus: response.status,
                    message: 'API eksternal mengembalikan respons non-JSON (Kemungkinan server maintenance)',
                    rawResponse: rawText.slice(0, 300),
                    data: null,
                }),
            };
        }

        if (!response.ok) {
            return {
                statusCode: 200,
                headers,
                body: JSON.stringify({
                    success: false,
                    status: false,
                    httpStatus: response.status,
                    message: responseData?.message || `API eksternal merespons dengan status: ${response.status}`,
                    rawResponse: responseData ?? rawText.slice(0, 300),
                    data: null,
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
                success: false,
                status: false,
                httpStatus: null,
                message: isTimeout
                    ? 'Request ke API PLN timeout (server sibuk). Silakan coba lagi.'
                    : (error?.message || 'Layanan API PLN sedang tidak dapat diakses'),
                rawResponse: String(error?.message || error),
                data: null,
            }),
        };
    } finally {
        clearTimeout(timeoutId);
    }
};
