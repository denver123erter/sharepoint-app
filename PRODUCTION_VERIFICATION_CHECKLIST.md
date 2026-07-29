# Production Verification & QA Sign-Off Checklist

This document provides a comprehensive quality assurance (QA) verification matrix and step-by-step procedures for validating the configuration-driven SharePoint platform prior to production deployment.

---

## 📋 Production Verification Matrix

| Verification Item | Scope / Functional Area | Target Component / API | Pass Criteria | Status |
| :--- | :--- | :--- | :--- | :---: |
| **Entra ID Authentication** | User Login & Sign Out | `@azure/msal-react`, Entra ID SPA | User can authenticate via Microsoft Entra ID popup/redirect, view profile details, and terminate session securely. | [ ] |
| **Token Management** | Silent Token Acquisition & Refresh | `tokenUtils.ts`, `acquireTokenSilent` | Access tokens automatically refresh in background without interrupting active user sessions or prompting for credentials. | [ ] |
| **Dynamic Configuration** | Workspace & Menu Engine | `DashboardView.tsx`, `NewWorkspaceModal.tsx` | Administrator can create new Workspaces and Menus; metadata saves to SharePoint lists (`Workspaces_Config`, `Menus_Config`). | [ ] |
| **Dynamic Data Table CRUD** | Full Data Operations | `DataTable.tsx`, `graphService.ts` | Users can Create, Read (search, sort, filter), Update, and Delete items. UI updates optimistically with failure rollbacks. | [ ] |
| **SharePoint Document Library** | File Attachment & Uploads | `graphService.ts` (`uploadFileToSharePoint`) | Files upload directly into target SharePoint Document Libraries via Graph API with progress indicators and error handling. | [ ] |
| **API Resiliency** | Microsoft Graph Throttling (429) | `executeWithRetry()` | Exponential backoff automatically handles HTTP 429 Too Many Requests without crashing client app. | [ ] |
| **Responsive Design** | Desktop, Tablet & Mobile | Tailwind CSS layout engine | Layout seamlessly adapts to viewports ranging from 320px mobile up to 4K ultra-wide displays without horizontal scroll overflow. | [ ] |

---

## 🧪 Detailed Step-by-Step Manual QA Test Protocols

### 1. User Login and Logout via Microsoft Entra ID
- [ ] **Step 1.1**: Open application in clean browser profile / incognito window. Verify landing auth screen renders with **Sign In with Microsoft Entra ID** button.
- [ ] **Step 1.2**: Click **Sign In with Microsoft Entra ID**. Verify Entra ID consent popup opens requesting `User.Read` and `Sites.ReadWrite.All` scopes.
- [ ] **Step 1.3**: Authenticate with valid Microsoft 365 credentials. Verify user profile name and email appear in top header bar.
- [ ] **Step 1.4**: Click user avatar menu and select **Sign Out**. Verify session terminates, tokens are cleared from `sessionStorage`, and user returns to landing page.

### 2. Silent Token Acquisition and Automatic Token Refresh
- [ ] **Step 2.1**: Log into application and open browser Developer Console (`F12` > Application > Session Storage).
- [ ] **Step 2.2**: Observe active MSAL token keys cached securely under `sessionStorage`.
- [ ] **Step 2.3**: Leave application active for >60 minutes or force token expiration. Verify `getAccessToken()` invokes `acquireTokenSilent()` to renew token without interrupting active grid edits.

### 3. Creating a New Workspace and Menu from the UI
- [ ] **Step 3.1**: On Dashboard view, click **+ New Workspace**.
- [ ] **Step 3.2**: Enter Name: `Logistics & Operations`, Description: `Fleet & Freight tracking`. Click **Save Workspace**.
- [ ] **Step 3.3**: Verify workspace card appears immediately on Dashboard and is backed by SharePoint `Workspaces_Config` list entry.
- [ ] **Step 3.4**: Open workspace and click **+ New Menu**.
- [ ] **Step 3.5**: Configure Menu Name: `Freight Shipments`, Icon: `Truck`, SharePoint List: `Shipments`, Columns: `Title, SKU, Quantity, Status`. Click **Save Menu Configuration**.
- [ ] **Step 3.6**: Verify menu item mounts dynamically in workspace navigation sidebar.

### 4. Full CRUD Operations on Dynamic Data Tables
- [ ] **Step 4.1 (Create)**: Click **Add Record** on data table. Fill out dynamic form (Text, Number, Date, Dropdown). Click **Save Record**. Verify row renders instantly.
- [ ] **Step 4.2 (Read & Filter)**: Type search term into global search bar. Verify table filters rows matching target `SearchColumn` in real time.
- [ ] **Step 4.3 (Update & Optimistic UI)**: Click edit action on a row. Modify field value and save. Verify table updates **optimistically** on UI while Graph API syncs in background.
- [ ] **Step 4.4 (Delete & Rollback)**: Click delete icon. Confirm deletion modal. Verify row is removed. Test error scenario (e.g., offline mode) to verify state rollback occurs if Graph API request fails.

### 5. File Uploads Directly to SharePoint Document Libraries
- [ ] **Step 5.1**: Select a SharePoint list menu configured with Document Library attachments.
- [ ] **Step 5.2**: Drag-and-drop or select file via upload picker.
- [ ] **Step 5.3**: Verify file uploads directly to target SharePoint site library (`/drive/root:/<path>:/content`) via Microsoft Graph API.

### 6. Graceful Handling of Microsoft Graph Throttling (HTTP 429)
- [ ] **Step 6.1**: Perform rapid bulk updates or trigger simulated 429 status response.
- [ ] **Step 6.2**: Verify `executeWithRetry()` utility catches HTTP 429 response, reads `Retry-After` header, applies exponential backoff delay, and retries request automatically.

### 7. Mobile and Tablet Responsiveness
- [ ] **Step 7.1**: Test application on iPhone/Android mobile screen resolution (375px width). Verify mobile navigation drawer and dynamic tables render cleanly.
- [ ] **Step 7.2**: Test on iPad/Tablet resolution (768px - 1024px width). Verify grid sidebars wrap smoothly and touch targets meet minimum 44px hit dimensions.

---

## 🔒 Security & Compliance Audit Sign-Off

- [x] **Zero Client Secrets**: Confirmed zero Entra ID app secrets or private keys exist in client codebase.
- [x] **Least Privilege Permissions**: Delegated Graph permissions restricted strictly to `User.Read` and `Sites.ReadWrite.All`.
- [x] **Session Token Storage**: MSAL configured to store token caches in `sessionStorage` (preventing persistent XSS local token harvesting).
- [x] **Input Validation & Sanitization**: All dynamic forms enforce required constraint checking, numeric range validation, email regex, and URL format verification.
