// import {
//   httpClient,
//   HttpMethod,
//   HttpMessageBody,
//   QueryParams,
// } from '@activepieces/pieces-common';

// export const SDP_API_VERSION = 'v3';
// const SDP_API_DOMAIN = 'https://sdpondemand.manageengine.in';
 
// interface ManageEngineOAuth {
//   access_token?: string;
//   refresh_token?: string;
//   props?: { portal?: string };
// }
 
// export function getManageEngineToken(auth: unknown): string {
//   const token = (auth as ManageEngineOAuth)?.access_token;
//   if (!token) {
//     throw new Error(
//       'ManageEngine: OAuth access token not found. Please reconnect your account.',
//     );
//   }
//   return token;
// }
 
// export function getManageEngineBaseUrl(auth: unknown): string {
//   // var portal = (auth as ManageEngineOAuth)?.props?.portal
//   //   ?.trim()
//   //   .replace(/^\/+|\/+$/g, '');
 
//   // if (!portal) {
//   //   // throw new Error(
//   //   //   'ManageEngine: portal name is missing from the connection. Reconnect and enter it (e.g. "itdesk").',
//   //   // );
//   //   portal = 'itdesk'; // Default portal name if not provided
//   // }
//   var portal = "itdesk"
 
//   return `${SDP_API_DOMAIN}/app/${portal}/api/${SDP_API_VERSION}`;
// }
 
// /** Shows only the first/last 4 chars so logs never expose a usable token. */
// function maskToken(token: string): string {
//   if (token.length <= 10) return '***';
//   return `${token.slice(0, 6)}...${token.slice(-4)}`;
// }
 
// export async function manageEngineApiCall<T extends HttpMessageBody = any>({
//   auth,
//   method,
//   path,
//   queryParams,
//   inputData,
// }: {
//   auth: unknown;
//   method: HttpMethod;
//   path: string;
//   queryParams?: QueryParams;
//   /** Sent as `input_data` query param for GET, or form-urlencoded body for POST/PUT/DELETE. */
//   inputData?: unknown;
// }) {
//   const token = getManageEngineToken(auth);
//   const normalizedPath = path.startsWith('/') ? path : `/${path}`;
//   const isGet = method === HttpMethod.GET;
//   const hasInputData = inputData !== undefined;
//   console.log("Token:\n", token);
//   const mergedQueryParams: QueryParams = {
//     ...(queryParams ?? {}),
//     ...(isGet && hasInputData ? { input_data: JSON.stringify(inputData) } : {}),
//   };
//  console.log('auth keys', Object.keys(auth as object), 'props', Object.keys((auth as any)?.props ?? {}));
//   const hasQueryParams = Object.keys(mergedQueryParams).length > 0;
//   const hasBody = !isGet && hasInputData;
//   const url = `${getManageEngineBaseUrl(auth)}${normalizedPath}`;
//   console.log("Url:\n", url);
 
//   // Safe to leave on in production: no token value, no PII, just
//   // enough to diagnose URL/portal/method issues like the 4007 "Invalid URL".
//   console.log('ManageEngine request', {
//     method,
//     url,
//     token: maskToken(token),
//     queryParams: mergedQueryParams,
//   });
 
//   try {
//     const res = await httpClient.sendRequest<T>({
//       method,
//       url,
//       headers: {
//         Authorization: `Zoho-oauthtoken ${token}`,
//         Accept: 'application/vnd.manageengine.sdp.v3+json',
//         ...(hasBody
//           ? { 'Content-Type': 'application/x-www-form-urlencoded' }
//           : {}),
//       },
//       queryParams: hasQueryParams ? mergedQueryParams : undefined,
//       body: hasBody
//         ? new URLSearchParams({
//             input_data: JSON.stringify(inputData),
//           }).toString()
//         : undefined,
//       timeout: 30000,
//     }); 
 
//     console.log('ManageEngine response', {
//       url,
//       status: res.status,
//     });
 
//     return res;
//   } catch (e: any) {
//     const status = e?.response?.status ?? 'unknown';
//     const body = e?.response?.body;
 
//     const messages = Array.isArray(body?.response_status?.messages)
//       ? body.response_status.messages
//           .map((m: any) => m.message ?? m.status_code)
//           .join('; ')
//       : undefined;
 
//     const fallbackDetail =
//       typeof body === 'string'
//         ? body.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim()
//         : body
//           ? JSON.stringify(body)
//           : e?.message;
 
//     console.log('[ManageEngine] error', {
//       url,
//       status,
//       detail: messages || fallbackDetail,
//     });
 
//     throw new Error(
//       `ManageEngine API error (${status}): ${messages || fallbackDetail}`,
//     );
//   }
// }




import {
  httpClient,
  HttpMethod,
  HttpMessageBody,
} from '@activepieces/pieces-common';

const SDP_DOMAIN = 'https://sdpondemand.manageengine.in';
const SDP_API_VERSION = 'v3';

interface SdpAuth {
  access_token?: string;
  props?: { portal?: string };
}

function getToken(auth: unknown): string {
  const token = (auth as SdpAuth)?.access_token;
  if (!token) {
    throw new Error(
      'ManageEngine: OAuth access token not found. Please reconnect your account.',
    );
  }
  return token;
}

function getBaseUrl(auth: unknown): string {
  const portal = (auth as SdpAuth)?.props?.portal
    ?.trim()
    .replace(/^\/+|\/+$/g, '');
  return portal
    ? `${SDP_DOMAIN}/app/${portal}/api/${SDP_API_VERSION}`
    : `${SDP_DOMAIN}/api/${SDP_API_VERSION}`;
}

function formatStatusMessages(rs: any): string {
  const msgs = Array.isArray(rs?.messages)
    ? rs.messages.map((m: any) => m.message ?? m.status_code).join('; ')
    : '';
  return msgs || rs?.status || 'unknown error';
}

/** SDP can return a 2xx with a failed response_status; surface it as an error. */
function assertSdpSuccess(body: any): void {
  const rs = body?.response_status;
  const first = Array.isArray(rs) ? rs[0] : rs;
  if (first?.status_code !== undefined && first.status_code !== 2000) {
    throw new Error(
      `ManageEngine API error (${first.status_code}): ${formatStatusMessages(first)}`,
    );
  }
}

function describeHttpError(e: any): string {
  const status = e?.response?.status ?? e?.status ?? 'unknown';
  const body = e?.response?.body ?? e?.responseBody;
  const rs = body?.response_status;
  const first = Array.isArray(rs) ? rs[0] : rs;
  const detail = first
    ? formatStatusMessages(first)
    : typeof body === 'string'
      ? body.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 300)
      : body
        ? JSON.stringify(body).slice(0, 300)
        : e?.message;
  return `ManageEngine API error (${status}): ${detail}`;
}

export async function sdpCall<T extends HttpMessageBody = any>({
  auth,
  method,
  path,
  inputData,
}: {
  auth: unknown;
  method: HttpMethod;
  path: string;
  /** GET: sent as `input_data` query param. POST/PUT/DELETE: form-urlencoded body. */
  inputData?: unknown;
}): Promise<T> {
  const token = getToken(auth);
  const isGet = method === HttpMethod.GET;
  const hasInput = inputData !== undefined;
  const url = `${getBaseUrl(auth)}${path.startsWith('/') ? path : `/${path}`}`;
  console.log('Url:\n', url);
  console.log('token:\n', token);

  let body: T;
  try {
    const res = await httpClient.sendRequest<T>({
      method,
      url,
      headers: {
        Authorization: `Zoho-oauthtoken ${token}`,
        Accept: 'application/vnd.manageengine.sdp.v3+json',
        ...(!isGet && hasInput
          ? { 'Content-Type': 'application/x-www-form-urlencoded' }
          : {}),
      },
      queryParams:
        isGet && hasInput
          ? { input_data: JSON.stringify(inputData) }
          : undefined,
      body:
        !isGet && hasInput
          ? new URLSearchParams({
              input_data: JSON.stringify(inputData),
            }).toString()
          : undefined,
      timeout: 30000,
    });
    body = res.body;
  } catch (e: any) {
    throw new Error(describeHttpError(e));
  }

  assertSdpSuccess(body);
  return body;
}

/** Pages through a list endpoint (100 rows per call) up to `maxRows`. */
export async function listAll<T = any>(
  auth: unknown,
  path: string,
  key: string,
  opts: { maxRows?: number; listInfo?: Record<string, unknown> } = {},
): Promise<T[]> {
  const maxRows = opts.maxRows ?? 500;
  const pageSize = Math.min(100, maxRows);
  const out: T[] = [];
  let start = 1;

  while (out.length < maxRows) {
    const body: any = await sdpCall({
      auth,
      method: HttpMethod.GET,
      path,
      inputData: {
        list_info: {
          start_index: start,
          row_count: pageSize,
          ...(opts.listInfo ?? {}),
        },
      },
    });
    const rows: T[] = body?.[key] ?? [];
    out.push(...rows);
    if (!body?.list_info?.has_more_rows || rows.length === 0) break;
    start += pageSize;
  }
  return out.slice(0, maxRows);
}
