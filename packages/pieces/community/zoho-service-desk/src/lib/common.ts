import { Property } from '@activepieces/pieces-framework';
import { listAll } from '../lib/common/client';
import { manageEngineAuth } from './common/auth';

type LookupRow = { id: string; name: string; deleted?: boolean; inactive?: boolean };

/** Dropdown filled live from a lookup endpoint (statuses, priorities, ...). */
export function lookupDropdown(opts: {
  displayName: string;
  path: string;
  key: string;
  valueKey?: 'id' | 'name';
  description?: string;
}) {
  const valueKey = opts.valueKey ?? 'id';
  return Property.Dropdown({
      auth: manageEngineAuth,
    displayName: opts.displayName,
    description: opts.description,
    required: false,
    refreshers: [],
    options: async ({ auth }) => {
      if (!auth) {
        return {
          disabled: true,
          options: [],
          placeholder: 'Connect your account first',
        };
      }
      try {
        const rows = await listAll<LookupRow>(auth, opts.path, opts.key, {
          maxRows: 500,
        });
        return {
          options: rows
            .filter((r) => !r.deleted && !r.inactive)
            .map((r) => ({ label: r.name, value: String(r[valueKey]) })),
        };
      } catch (e) {
        return {
          disabled: true,
          options: [],
          placeholder: `Could not load: ${(e as Error).message}`,
        };
      }
    },
  });
}

/** Fields shared by Create and Update. Dropdown values are IDs. */
export const requestFieldProps = () => ({
  description: Property.LongText({
    displayName: 'Description',
    required: false,
  }),
  requester: Property.ShortText({
    displayName: 'Requester',
    description: 'Email, numeric ID, or full name of the requester.',
    required: false,
  }),
  status: lookupDropdown({
    displayName: 'Status',
    path: '/statuses',
    key: 'statuses',
  }),
  priority: lookupDropdown({
    displayName: 'Priority',
    path: '/priorities',
    key: 'priorities',
  }),
  category: lookupDropdown({
    displayName: 'Category',
    path: '/categories',
    key: 'categories',
  }),
  request_type: lookupDropdown({
    displayName: 'Request type',
    path: '/request_types',
    key: 'request_types',
  }),
  impact: lookupDropdown({
    displayName: 'Impact',
    path: '/impacts',
    key: 'impacts',
  }),
  urgency: lookupDropdown({
    displayName: 'Urgency',
    path: '/urgencies',
    key: 'urgencies',
  }),
  group: lookupDropdown({
    displayName: 'Group',
    path: '/groups',
    key: 'groups',
  }),
  technician: lookupDropdown({
    displayName: 'Technician',
    path: '/technicians',
    key: 'technicians',
  }),
  due_by: Property.DateTime({
    displayName: 'Due by',
    required: false,
  }),
});

function requesterRef(value: string) {
  const v = value.trim();
  if (v.includes('@')) return { email_id: v };
  if (/^\d+$/.test(v)) return { id: v };
  return { name: v };
}

/** Maps action props to the SDP v3 `request` object. Empty values are skipped. */
export function buildRequestBody(p: Record<string, any>) {
  const body: Record<string, unknown> = {};
  if (p['subject']) body['subject'] = p['subject'];
  if (p['description']) body['description'] = p['description'];
  if (p['requester']) body['requester'] = requesterRef(p['requester']);
  for (const k of [
    'status',
    'priority',
    'category',
    'request_type',
    'impact',
    'urgency',
    'group',
    'technician',
  ]) {
    if (p[k]) body[k] = { id: p[k] };
  }
  if (p['due_by']) {
    body['due_by_time'] = { value: String(new Date(p['due_by']).getTime()) };
  }
  return body;
}

/** Flat, workflow-friendly view of a request. */
export function summarizeRequest(r: any) {
  return {
    id: r?.id,
    display_id: r?.display_id,
    subject: r?.subject,
    status: r?.status?.name,
    status_internal_name: r?.status?.internal_name,
    priority: r?.priority?.name,
    technician: r?.technician?.name ?? null,
    requester: r?.requester?.name ?? null,
    group: r?.group?.name ?? null,
    created_time: r?.created_time?.display_value,
    due_by_time: r?.due_by_time?.display_value ?? null,
    completed_time: r?.completed_time?.display_value ?? null,
  };
}
