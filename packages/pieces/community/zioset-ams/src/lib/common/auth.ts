import { PieceAuth, Property } from '@activepieces/pieces-framework';
import { HttpMethod, httpClient } from '@activepieces/pieces-common';

// Signin response: { token, user, refreshToken }  (there is no "success" field)
const SIGNIN_PATH = '/api/auth/signin';
const TOKEN_CACHE_MS = 50 * 60 * 1000; // the token lives 60 minutes, so reuse it for 50

const cleanUrl = (u: any) => String(u ?? '').trim().replace(/\/+$/, '');

// Takes the token from the response, whichever common name the server uses
function pickToken(body: any): string {
    let b = body;
    if (typeof b === 'string') {
        try {
            b = JSON.parse(b);
        } catch {
            return '';
        }
    }
    const t = b?.token ?? b?.accessToken ?? b?.access_token ?? b?.jwt ?? b?.data?.token ?? b?.data?.accessToken ?? '';
    return typeof t === 'string' ? t.trim() : '';
}

// Works whether the framework gives the connection values directly or inside "props"
const authValues = (auth: any) => {
    const p = auth?.props ?? auth ?? {};
    return {
        baseUrl: cleanUrl(p.baseUrl),
        username: String(p.username ?? '').trim(),
        password: String(p.password ?? ''),
    };
};

async function signin(baseUrl: string, username: string, password: string) {
    const response = await httpClient.sendRequest<any>({
        method: HttpMethod.POST,
        url: `${baseUrl}${SIGNIN_PATH}`,
        headers: { 'Content-Type': 'application/json' },
        body: { username, password },
        timeout: 60000,
    });
    return { status: response.status, token: pickToken(response.body), body: response.body };
}

const cache = new Map<string, { token: string; at: number }>();

// Logs in with the connection's username and password and returns a fresh token.
// Used by every AMS action, so the connection can never "expire".
export async function getAmsToken(auth: any): Promise<{ baseUrl: string; token: string }> {
    const { baseUrl, username, password } = authValues(auth);
    if (!baseUrl || !username || !password) {
        throw new Error('Connection is incomplete. Instance URL, username and password are required. Reconnect the AMS connection.');
    }
    const key = `${baseUrl}|${username}|${password.length}`;
    const hit = cache.get(key);
    if (hit && Date.now() - hit.at < TOKEN_CACHE_MS) return { baseUrl, token: hit.token };

    let r;
    try {
        r = await signin(baseUrl, username, password);
    } catch (e: any) {
        throw new Error(`AMS login failed for ${baseUrl}${SIGNIN_PATH}: ${e?.message ?? e}. Check Instance URL (is it reachable from the ActivePieces server?), username and password.`);
    }
    if (!r.token) {
        throw new Error(
            `AMS login failed: token not received (status ${r.status}). Response starts with: ${String(
                typeof r.body === 'string' ? r.body : JSON.stringify(r.body)
            ).slice(0, 200)}`
        );
    }
    cache.set(key, { token: r.token, at: Date.now() });
    return { baseUrl, token: r.token };
}

export const zioSetAmsAuth = PieceAuth.CustomAuth({
    displayName: 'zionit AMS Authantication',

    props: {
        baseUrl: Property.ShortText({
            displayName: 'Instance URL',
            description: 'Example: http://localhost:8085 (no slash at the end). It must be reachable from the ActivePieces server.',
            defaultValue: 'https://choosing-neutron-ascent.ngrok-free.dev',
            required: true,
        }),
        username: Property.ShortText({
            displayName: 'Username',
            required: true,
        }),
        password: PieceAuth.SecretText({
            displayName: 'Password',
            required: true,
        }),
    },

    // Only checks that login works when the connection is created. No token is stored.
    validate: async ({ auth }) => {
        try {
            const { baseUrl, username, password } = authValues(auth);
            const r = await signin(baseUrl, username, password);
            if (r.token) return { valid: true };
            return { valid: false, error: `Login failed: token not found in the response (status ${r.status}).` };
        } catch (error: any) {
            return { valid: false, error: `Invalid AMS credentials or URL: ${error?.message ?? error}` };
        }
    },

    required: true,
});