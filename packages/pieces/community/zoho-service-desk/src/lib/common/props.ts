import { Property } from '@activepieces/pieces-framework';

export const requestIdProp = Property.ShortText({
  displayName: 'Request ID',
  description: 'Numeric ID of the request (e.g. 1234).',
  required: true,
});

export const pagingProps = {
  page: Property.Number({
    displayName: 'Page Number',
    required: true,
    defaultValue: 1,
  }),
  limit: Property.Number({
    displayName: 'Records Per Page',
    description: 'Maximum 100.',
    required: true,
    defaultValue: 25,
  }),
};

export function buildListInfo(
  page: number,
  limit: number,
  extra: Record<string, unknown> = {},
) {
  const rowCount = Math.min(Math.max(limit || 25, 1), 100);
  const p = Math.max(page || 1, 1);
  return { start_index: (p - 1) * rowCount + 1, row_count: rowCount, ...extra };
}

export function parseJsonProp(value: unknown): Record<string, unknown> {
  if (!value) return {};
  if (typeof value === 'string') {
    try {
      return JSON.parse(value);
    } catch {
      throw new Error('Additional Fields must be valid JSON.');
    }
  }
  return typeof value === 'object' ? (value as Record<string, unknown>) : {};
}

const named = (v?: string) => (v ? { name: v } : undefined);

/** Optional request fields shared by Create and Update. */
export const requestFieldProps = {
  subject: Property.ShortText({ displayName: 'Subject', required: false }),
  description: Property.LongText({ displayName: 'Description', required: false }),
  requesterName: Property.ShortText({ displayName: 'Requester Name', required: false }),
  requesterEmail: Property.ShortText({ displayName: 'Requester Email', required: false }),
  priority: Property.ShortText({
    displayName: 'Priority',
    description: 'Priority name as configured in your account, e.g. High.',
    required: false,
  }),
  status: Property.ShortText({
    displayName: 'Status',
    description: 'Status name, e.g. Open.',
    required: false,
  }),
  category: Property.ShortText({ displayName: 'Category', required: false }),
  subcategory: Property.ShortText({ displayName: 'Subcategory', required: false }),
  requestType: Property.ShortText({
    displayName: 'Request Type',
    description: 'e.g. Incident or Service Request.',
    required: false,
  }),
  mode: Property.ShortText({
    displayName: 'Mode',
    description: 'e.g. Web Form, E-Mail, Phone Call.',
    required: false,
  }),
  technicianName: Property.ShortText({ displayName: 'Technician Name', required: false }),
  groupName: Property.ShortText({ displayName: 'Group Name', required: false }),
  additionalFields: Property.Json({
    displayName: 'Additional Fields (JSON)',
    description:
      'Any other request fields, merged into the payload, e.g. {"impact":{"name":"High"},"udf_fields":{"udf_sline_1":"x"}}.',
    required: false,
  }),
};

export function buildRequestPayload(p: Record<string, any>) {
  const r: Record<string, unknown> = {};
  if (p['subject']) r['subject'] = p['subject'];
  if (p['description']) r['description'] = p['description'];
  if (p['requesterName'] || p['requesterEmail']) {
    r['requester'] = {
      ...(p['requesterName'] ? { name: p['requesterName'] } : {}),
      ...(p['requesterEmail'] ? { email_id: p['requesterEmail'] } : {}),
    };
  }
  const objs: Array<[string, string | undefined]> = [
    ['priority', p['priority']],
    ['status', p['status']],
    ['category', p['category']],
    ['subcategory', p['subcategory']],
    ['request_type', p['requestType']],
    ['mode', p['mode']],
    ['technician', p['technicianName']],
    ['group', p['groupName']],
  ];
  for (const [key, val] of objs) {
    const o = named(val);
    if (o) r[key] = o;
  }
  const additional = parseJsonProp(p['additionalFields']);
  // Object.assign(r, parseJsonProp(p['additionalFields']));
  return {
  ...additional,
  ...r,
};
}