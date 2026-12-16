import { createAction, Property } from '@activepieces/pieces-framework';
import { HttpMethod } from '@activepieces/pieces-common';
import { manageEngineAuth } from '../common/auth';
import { sdpCall } from '../common/client';
import { lookupDropdown, summarizeRequest } from '../common';

export const listRequests = createAction({
  auth: manageEngineAuth,
  name: 'list_requests',
  displayName: 'List Requests',
  description: 'List requests, newest first, with optional filters.',
  props: {
    status: lookupDropdown({
      displayName: 'Status',
      path: '/statuses',
      key: 'statuses',
      valueKey: 'name',
    }),
    priority: lookupDropdown({
      displayName: 'Priority',
      path: '/priorities',
      key: 'priorities',
      valueKey: 'name',
    }),
    technician: lookupDropdown({
      displayName: 'Technician',
      path: '/technicians',
      key: 'technicians',
      valueKey: 'name',
    }),
    group: lookupDropdown({
      displayName: 'Group',
      path: '/groups',
      key: 'groups',
      valueKey: 'name',
    }),
    subject_contains: Property.ShortText({
      displayName: 'Subject contains',
      required: false,
    }),
    limit: Property.Number({
      displayName: 'Max results',
      description: 'Between 1 and 100.',
      required: false,
      defaultValue: 25,
    }),
    page: Property.Number({
      displayName: 'Page',
      description: 'Page number, starting at 1.',
      required: false,
      defaultValue: 1,
    }),
  },
  async run({ auth, propsValue }) {
    const p = propsValue as Record<string, any>;
    const rowCount = Math.min(Math.max(Number(p['limit'] ?? 25), 1), 100);
    const page = Math.max(Number(p['page'] ?? 1), 1);

    const criteria: Record<string, unknown>[] = [];
    const add = (field: string, condition: string, value: unknown) => {
      criteria.push({
        field,
        condition,
        value,
        ...(criteria.length > 0 ? { logical_operator: 'and' } : {}),
      });
    };
    if (p['status']) add('status.name', 'is', p['status']);
    if (p['priority']) add('priority.name', 'is', p['priority']);
    if (p['technician']) add('technician.name', 'is', p['technician']);
    if (p['group']) add('group.name', 'is', p['group']);
    if (p['subject_contains']) add('subject', 'contains', p['subject_contains']);

    const res = await sdpCall({
      auth,
      method: HttpMethod.GET,
      path: '/requests',
      inputData: {
        list_info: {
          start_index: (page - 1) * rowCount + 1,
          row_count: rowCount,
          sort_field: 'created_time',
          sort_order: 'desc',
          get_total_count: true,
          ...(criteria.length ? { search_criteria: criteria } : {}),
        },
      },
    });

    const requests = (res.requests ?? []).map(summarizeRequest);
    return {
      count: requests.length,
      total_count: res.list_info?.total_count ?? null,
      has_more_rows: !!res.list_info?.has_more_rows,
      requests,
    };
  },
});
