# Microsoft Entra ID (Azure AD) Single-Page Application Setup Guide

This guide walks system administrators through registering the low-code management platform as a **Single-Page Application (SPA)** in Microsoft Entra ID (Azure Portal) using MSAL.js.

---

## Security Principles & Constraints
1. **OAuth 2.0 PKCE Flow:** Single-Page Applications MUST use Authorization Code Flow with PKCE.
2. **Zero Client Secrets:** NEVER create or embed client secrets in frontend SPA code.
3. **Least Privilege Access:** Grant only the exact delegated permissions required for application features.

---

## STEP 1: App Registration in Microsoft Entra ID

1. Sign in to the **[Azure Portal](https://portal.azure.com)** or **[Microsoft Entra Admin Center](https://entra.microsoft.com)**.
2. Navigate to **Microsoft Entra ID** -> **App registrations**.
3. Click **+ New registration**.
4. Configure the registration properties:
   - **Name:** `SharePoint Workspace Manager SPA`
   - **Supported account types:** Select *Accounts in this organizational directory only (Single tenant)* or *Accounts in any organizational directory (Multitenant)* depending on your scope.
   - **Redirect URI (optional during initial screen):** Select platform **Single-page application (SPA)** and enter your development redirect URL:
     - Development: `http://localhost:3000`
     - Production/Preview: `https://<your-app-domain>.run.app`
5. Click **Register**.

---

## STEP 2: Configure SPA Platform & Redirect URIs

1. Inside your newly created App Registration, go to **Authentication** in the left sidebar menu.
2. Under **Platform configurations**, ensure **Single-page application** is added (if not added during step 1, click **+ Add a platform** -> **Single-page application**).
3. Add all valid Redirect URIs:
   - `http://localhost:3000`
   - `https://<your-cloud-run-domain>.run.app`
4. Under **Implicit grant and hybrid flows**:
   - **Leave both checkboxes UNCHECKED** (Access tokens and ID tokens). MSAL.js v2/v3 uses Authorization Code Flow with PKCE and does not require implicit grants.
5. Click **Save**.

---

## STEP 3: Configure Delegated Microsoft Graph API Permissions

1. Go to **API permissions** in the left sidebar menu.
2. Click **+ Add a permission**.
3. Select **Microsoft Graph**.
4. Choose **Delegated permissions** (permissions that run under the signed-in user's context).
5. Search for and check the following permissions:
   - `User.Read` (Read user profile and display name)
   - `Sites.ReadWrite.All` (Read and write items in SharePoint lists and site collections)
6. Click **Add permissions**.
7. *(Recommended for Organizations)* Click **Grant admin consent for <Your Tenant Name>** so users are not individually prompted to consent upon first login.

### Why Delegated Permissions (Least Privilege)?
Delegated permissions ensure that the user can ONLY view or modify SharePoint lists that their own Microsoft 365 account already has authorization to access in SharePoint. The app cannot bypass SharePoint security controls.

---

## STEP 4: Retrieve Application Credentials & Configure Applet

1. Go to **Overview** in your App Registration page.
2. Copy the following values:
   - **Application (client) ID** (e.g. `a1b2c3d4-e5f6-7890-abcd-1234567890ab`)
   - **Directory (tenant) ID** (e.g. `f81d4fae-7dec-11d0-a765-00a0c91e6bf6` or `common`)
3. Open your application's environment configuration (`.env` or AI Studio Secrets panel) and set:
   ```env
   VITE_AZURE_CLIENT_ID="<Your-Application-Client-ID>"
   VITE_AZURE_TENANT_ID="<Your-Directory-Tenant-ID>"
   ```

---

## Verification & Testing
1. Launch the application.
2. Click **Sign in with Microsoft 365**.
3. Complete authentication in the Microsoft login popup.
4. Verify that your display name appears in the top navigation header and that user tokens are acquired silently via `getAccessToken()`.
