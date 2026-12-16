import { createAction, Property } from '@activepieces/pieces-framework';
import { manageEngineAuth } from '../common/auth';
import { listAll } from '../common/client';

function makeListAction(opts: {
  name: string;
  displayName: string;
  path: string;
  key: string;
}) {
  return createAction({
    auth: manageEngineAuth,
    name: opts.name,
    displayName: opts.displayName,
    description: `Returns all ${opts.displayName.replace('List ', '').toLowerCase()} (id and name) for use in later steps.`,
    props: {
      limit: Property.Number({
        displayName: 'Max results',
        required: false,
        defaultValue: 100,
      }),
    },
    async run({ auth, propsValue }) {
      return listAll(auth, opts.path, opts.key, {
        maxRows: Number(propsValue.limit ?? 100),
      });
    },
  });
}

export const listTechnicians = makeListAction({
  name: 'list_technicians',
  displayName: 'List Technicians',
  path: '/technicians',
  key: 'technicians',
});
export const listStatuses = makeListAction({
  name: 'list_statuses',
  displayName: 'List Statuses',
  path: '/statuses',
  key: 'statuses',
});
export const listPriorities = makeListAction({
  name: 'list_priorities',
  displayName: 'List Priorities',
  path: '/priorities',
  key: 'priorities',
});
export const listCategories = makeListAction({
  name: 'list_categories',
  displayName: 'List Categories',
  path: '/categories',
  key: 'categories',
});
export const listGroups = makeListAction({
  name: 'list_groups',
  displayName: 'List Groups',
  path: '/groups',
  key: 'groups',
});
export const listRequestTypes = makeListAction({
  name: 'list_request_types',
  displayName: 'List Request Types',
  path: '/request_types',
  key: 'request_types',
});
