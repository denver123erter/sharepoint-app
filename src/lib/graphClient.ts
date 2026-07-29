import { Client, Middleware, FetchOptions } from '@microsoft/microsoft-graph-client';
import { IPublicClientApplication } from '@azure/msal-browser';
import { getAccessToken } from './tokenUtils';

/**
 * Microsoft Graph SDK Client & Rate Limiting (Throttling) Middleware
 * Milestone 4: Microsoft Graph API Integration
 */

let globalMsalInstance: IPublicClientApplication | null = null;

export function setMsalInstance(instance: IPublicClientApplication) {
  globalMsalInstance = instance;
}

export function getMsalInstance(): IPublicClientApplication | null {
  return globalMsalInstance;
}

/**
 * Custom Error Class for Formatted Graph API Errors
 */
export class GraphServiceError extends Error {
  public statusCode: number;
  public originalError: any;

  constructor(message: string, statusCode: number, originalError?: any) {
    super(message);
    this.name = 'GraphServiceError';
    this.statusCode = statusCode;
    this.originalError = originalError;
  }
}

/**
 * Exponential backoff helper for HTTP 429 (Too Many Requests / Throttling)
 */
export async function executeWithRetry<T>(
  operation: () => Promise<T>,
  maxRetries: number = 3,
  baseDelayMs: number = 1000
): Promise<T> {
  let attempt = 0;
  while (true) {
    try {
      return await operation();
    } catch (error: any) {
      attempt++;
      const status = error?.statusCode || error?.status || error?.response?.status;
      
      // Check if throttled (429) or transient server error (503 / 504)
      if ((status === 429 || status === 503 || status === 504) && attempt <= maxRetries) {
        // Read Retry-After header if provided (seconds or HTTP date)
        const retryAfterHeader = error?.response?.headers?.get?.('Retry-After');
        let delayMs = baseDelayMs * Math.pow(2, attempt - 1);
        
        if (retryAfterHeader) {
          const seconds = parseInt(retryAfterHeader, 10);
          if (!isNaN(seconds)) {
            delayMs = seconds * 1000;
          }
        }

        console.warn(
          `[GraphClient] HTTP ${status} (Throttled/Unavailable). Retrying attempt ${attempt}/${maxRetries} after ${delayMs}ms...`
        );
        await new Promise((resolve) => setTimeout(resolve, delayMs));
      } else {
        // Format standard error responses
        throw formatGraphError(error);
      }
    }
  }
}

/**
 * Standardizes status codes into user-friendly error messages
 */
export function formatGraphError(error: any): GraphServiceError {
  const status = error?.statusCode || error?.status || error?.response?.status || 500;
  let message = error?.message || 'An unexpected Microsoft Graph API error occurred.';

  switch (status) {
    case 401:
      message = '401 Unauthorized: Your session has expired or authentication token is invalid. Please sign in again.';
      break;
    case 403:
      message = '403 Forbidden: You do not have sufficient SharePoint or Graph API permissions (e.g. Sites.ReadWrite.All).';
      break;
    case 404:
      message = '404 Not Found: The requested SharePoint Site, List, or Document Library was not found.';
      break;
    case 429:
      message = '429 Too Many Requests: Microsoft Graph API rate limits exceeded after multiple retries. Please wait a moment.';
      break;
    case 500:
    case 502:
    case 503:
      message = `HTTP ${status} Server Error: Microsoft Graph service experienced a temporary error. Please try again.`;
      break;
  }

  return new GraphServiceError(message, status, error);
}

/**
 * Creates an initialized Microsoft Graph Client instance with bearer token authentication
 */
export function createGraphClient(msalInstance?: IPublicClientApplication): Client {
  const instance = msalInstance || globalMsalInstance;

  return Client.init({
    authProvider: async (done) => {
      try {
        if (!instance) {
          done(new Error('MSAL instance is not initialized. Please sign in with Microsoft 365.'), null);
          return;
        }

        const token = await getAccessToken(instance);
        if (!token) {
          done(new Error('Failed to acquire Microsoft Graph access token.'), null);
          return;
        }

        done(null, token);
      } catch (err: any) {
        done(err, null);
      }
    },
  });
}
