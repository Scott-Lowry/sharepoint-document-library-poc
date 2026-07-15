import type { Configuration } from '@azure/msal-browser';

export const msalConfig: Configuration = {
  auth: {
        // TODO: Replace with your Azure AD app registration client ID
        clientId: 'YOUR_CLIENT_ID_HERE',
        // TODO: Replace YOUR_TENANT_ID with your Azure AD tenant ID
        authority: 'https://login.microsoftonline.com/YOUR_TENANT_ID_HERE',
        redirectUri: 'http://localhost:52148',
        postLogoutRedirectUri: 'http://localhost:52148'
    },
    cache: {
        cacheLocation: 'localStorage'
    }
};

export const loginRequest = {
  scopes: ['Sites.Read.All', 'Files.Read.All']
};