import { createAction, Property } from '@activepieces/pieces-framework';
import { HttpMethod } from '@activepieces/pieces-common';
import { manageEngineAuth } from '../common/auth';
import { sdpCall } from '../common/client';
import { buildRequestBody, requestFieldProps, summarizeRequest } from '../common';

export const updateRequest = createAction({
  auth: manageEngineAuth,
  name: 'update_request',
  displayName: 'Update Request',
  description: 'Update fields of an existing request. Empty fields are left unchanged.',
  props: {
    request_id: Property.ShortText({
      displayName: 'Request ID',
      description: 'The internal request id (not the display number).',
      required: true,
    }),
    subject: Property.ShortText({ displayName: 'Subject', required: false }),
    ...requestFieldProps(),
  },
  async run({ auth, propsValue }) {
    const { request_id, ...fields } = propsValue as Record<string, any>;
    const body = buildRequestBody(fields);
    if (Object.keys(body).length === 0) {
      throw new Error('Update Request: set at least one field to change.');
    }
    const res = await sdpCall({
      auth,
      method: HttpMethod.PUT,
      path: `/requests/${encodeURIComponent(request_id)}`,
      inputData: { request: body },
    });
    return { ...summarizeRequest(res.request), request: res.request };
  },
});
