import { createAction, Property } from '@activepieces/pieces-framework';
import { HttpMethod } from '@activepieces/pieces-common';
import { manageEngineAuth } from '../common/auth';
import { sdpCall } from '../common/client';
import { buildRequestBody, requestFieldProps, summarizeRequest } from '../common';

export const createRequest = createAction({
  auth: manageEngineAuth,
  name: 'create_request',
  displayName: 'Create Request',
  description: 'Create a new request (ticket) in ServiceDesk Plus.',
  props: {
    subject: Property.ShortText({ displayName: 'Subject', required: true }),
    ...requestFieldProps(),
  },
  async run({ auth, propsValue }) {
    const res = await sdpCall({
      auth,
      method: HttpMethod.POST,
      path: '/requests',
      inputData: { request: buildRequestBody(propsValue) },
    });
    return { ...summarizeRequest(res.request), request: res.request };
  },
});
