import { Configuration, PopupRequest, RedirectRequest, LogLevel } from '@azure/msal-browser';

/**
 * MSAL Configuration for Microsoft Entra ID (Azure AD)
 * Milestone 3: Authentication & Identity
 */

const env = (import.meta as any).env || {};
const clientId = env.VITE_AZURE_CLIENT_ID || '00000000-0000-0000-0000-000000000000';
const tenantId = env.VITE_AZURE_TENANT_ID || 'common';

export const msalConfig: Configuration = {
  auth: {
    clientId: clientId,
    authority: `https://login.microsoftonline.com/${tenantId}`,
    redirectUri: typeof window !== 'undefined' ? window.location.origin : '/',
    postLogoutRedirectUri: typeof window !== 'undefined' ? window.location.origin : '/',
  },
  cache: {
    cacheLocation: 'sessionStorage', // Secure session storage prevents persistent local token vulnerability
  },
  system: {
    loggerOptions: {
      loggerCallback: (level, message, containsPii) => {
        if (containsPii) return;
        switch (level) {
          case LogLevel.Error:
            console.error('[MSAL]', message);
            return;
          case LogLevel.Info:
            console.info('[MSAL]', message);
            return;
          case LogLevel.Verbose:
            console.debug('[MSAL]', message);
            return;
          case LogLevel.Warning:
            console.warn('[MSAL]', message);
            return;
        }
      },
      logLevel: LogLevel.Warning,
    },
  },
};

/**
 * Scopes requested during initial login
 */
export const loginRequest: PopupRequest | RedirectRequest = {
  scopes: ['User.Read', 'Sites.ReadWrite.All'],
};

/**
 * Endpoints for Microsoft Graph API
 */
export const graphConfig = {
  graphMeEndpoint: 'https://graph.microsoft.com/v1.0/me',
  graphSitesEndpoint: 'https://graph.microsoft.com/v1.0/sites',
};
