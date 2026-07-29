import { IPublicClientApplication, InteractionRequiredAuthError, AccountInfo } from '@azure/msal-browser';
import { loginRequest } from './authConfig';

/**
 * Token Acquisition Utility
 * Milestone 3: Authentication & Identity
 *
 * Silently requests an access token for Microsoft Graph API.
 * Falls back to popup interaction if interaction is required or token expired.
 */
export async function getAccessToken(
  msalInstance: IPublicClientApplication,
  account?: AccountInfo | null
): Promise<string | null> {
  const currentAccount = account || msalInstance.getActiveAccount() || msalInstance.getAllAccounts()[0];

  if (!currentAccount) {
    console.warn('[tokenUtils] No active account found for token acquisition.');
    return null;
  }

  const request = {
    ...loginRequest,
    account: currentAccount,
  };

  try {
    // Attempt silent token acquisition first
    const response = await msalInstance.acquireTokenSilent(request);
    return response.accessToken;
  } catch (error) {
    if (error instanceof InteractionRequiredAuthError) {
      console.info('[tokenUtils] Interaction required for token acquisition. Triggering popup...');
      try {
        const popupResponse = await msalInstance.acquireTokenPopup(request);
        return popupResponse.accessToken;
      } catch (popupError) {
        console.error('[tokenUtils] Popup token acquisition failed:', popupError);
        return null;
      }
    } else {
      console.error('[tokenUtils] Silent token acquisition failed:', error);
      return null;
    }
  }
}
