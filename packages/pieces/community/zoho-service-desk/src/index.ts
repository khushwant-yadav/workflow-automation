import { createPiece } from '@activepieces/pieces-framework';

import { manageEngineAuth } from './lib/common/auth';
import { listRequests } from './lib/actions/list-requests';
import { listRequesters } from './lib/actions/list-requester';
import { createRequest } from './lib/actions/create-request';
import { getRequest } from './lib/actions/get-request';
import { updateRequest } from './lib/actions/update-request';
import {
  listTechnicians,
  listStatuses,
  listPriorities,
  listCategories,
  listGroups,
  listRequestTypes,
} from './lib/actions/list-lookups';


export const manageEngineServiceDesk = createPiece({
  displayName: 'ManageEngine ServiceDesk Plus',
  description: 'Automate IT service management, requests and support tickets.',
  auth: manageEngineAuth,
  minimumSupportedRelease: '0.30.0',
  logoUrl: 'https://cdn.activepieces.com/pieces/manageengine.png',
  authors: [],
  actions: [
    listRequests,
    listRequesters,
    createRequest,
    getRequest,
    updateRequest,
    listTechnicians,
    listStatuses,
    listPriorities,
    listCategories,
    listGroups,
    listRequestTypes,
  ],
  triggers: [],
});