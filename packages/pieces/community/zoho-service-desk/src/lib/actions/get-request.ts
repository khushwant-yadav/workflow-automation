import { createAction, Property } from '@activepieces/pieces-framework';
import { HttpMethod } from '@activepieces/pieces-common';
import { manageEngineAuth } from '../common/auth';
import { sdpCall } from '../common/client';
import { summarizeRequest } from '../common';

export const getRequest = createAction({
  auth: manageEngineAuth,
  name: 'get_request',
  displayName: 'Get Request / Check Status',
  description: 'Fetch one request and return its current status and key fields.',
  props: {
    request_id: Property.ShortText({
      displayName: 'Request ID',
      description: 'The internal request id (not the display number).',
      required: true,
    }),
  },
  async run({ auth, propsValue }) {
    const res = await sdpCall({
      auth,
      method: HttpMethod.GET,
      path: `/requests/${encodeURIComponent(propsValue.request_id)}`,
    });
    return { ...summarizeRequest(res.request), request: res.request };
  },
});
