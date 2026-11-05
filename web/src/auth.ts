import { PublicClientApplication, type Configuration } from '@azure/msal-browser';

export const tenantId = '5e9cb8ce-592e-44df-902b-c96aab7ec716';
export const spaClientId = '15f1ebb3-eb9c-40f9-b0ca-5c9bba3d4cff';
export const apiScope = 'api://36a56bc0-1dfe-4e3c-9212-a128e7d878bd/access_as_user';
const config: Configuration = {
  auth: { clientId: spaClientId, authority: `https://login.microsoftonline.com/${tenantId}`, redirectUri: window.location.origin + '/' },
  cache: { cacheLocation: 'sessionStorage' }
};
export const msal = new PublicClientApplication(config);
export const scopes = [apiScope];
