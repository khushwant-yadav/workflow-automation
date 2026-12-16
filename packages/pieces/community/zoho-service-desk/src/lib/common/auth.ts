import { OAuth2AuthorizationMethod, OAuth2GrantType, PieceAuth, Property } from "@activepieces/pieces-framework";

export const manageEngineAuth = PieceAuth.OAuth2({
  displayName: 'ManageEngine ServiceDesk Plus OAuth2',
  description: 'Connect your ServiceDesk Plus Cloud (India) account.',
  required: true,
  grantType: OAuth2GrantType.AUTHORIZATION_CODE,
  authUrl: 'https://accounts.zoho.in/oauth/v2/auth',
  tokenUrl: 'https://accounts.zoho.in/oauth/v2/token',
  authorizationMethod: OAuth2AuthorizationMethod.BODY,
  scope: [
    'SDPOnDemand.requests.ALL',
    'SDPOnDemand.users.ALL',
    'SDPOnDemand.setup.READ',
    'SDPOnDemand.general.READ',
    'SDPOnDemand.assets.READ',
    'SDPOnDemand.problems.READ',
    'SDPOnDemand.changes.READ',
  ],
  extra: { access_type: 'offline', prompt: 'consent' },
  props: {
    portal: Property.ShortText({
      displayName: 'Portal Name',
      description: 'Your ServiceDesk Plus portal name, e.g. "itdesk".',
      required: true,
    }),
  },
});
 
export const serviceDeskAuth = manageEngineAuth;