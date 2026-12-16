import { createAction } from '@activepieces/pieces-framework';
import { HttpMethod } from '@activepieces/pieces-common';
import { manageEngineAuth } from '../common/auth';
import { sdpCall } from '../common/client';
import { pagingProps, buildListInfo } from '../common/props';

export const listRequesters = createAction({
  name: 'list_requesters',
  displayName: 'List Requesters',
  description: 'Retrieve requesters.',
  auth: manageEngineAuth,
  props: { ...pagingProps },
  async run({ auth, propsValue: p }) {
    const body = await sdpCall({
      auth,
      method: HttpMethod.GET,
      path: '/requesters',
      inputData: {
        list_info: { ...buildListInfo(p.page, p.limit), get_total_count: true },
      },
    });

    const requesters = body.requesters ?? [];
    console.log(`Retrieved ${requesters} requesters`);
    console.log(`Retrieved ${requesters.length} requesters, total_count: ${body.list_info?.total_count}, has_more_rows: ${body.list_info?.has_more_rows}`);
    // return {
    //   count: requesters.length,
    //   total_count: body.list_info?.total_count ?? null,
    //   has_more_rows: !!body.list_info?.has_more_rows,
    //   requesters,
    // };
    return {
      count: requesters.length,
      total_count: body.list_info?.total_count ?? null,
      has_more_rows: !!body.list_info?.has_more_rows,
      requesters: requesters.map((r: any) => ({
        id: r.id,
        name: r.name,
        email_id: r.email_id,
      })),
    };
  },
});