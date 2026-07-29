import { createGraphClient, executeWithRetry, getMsalInstance } from '../lib/graphClient';
import { 
  WorkspaceConfig, 
  MenuConfigItem, 
  FieldConfiguration, 
  InventoryItem, 
  ProjectItem, 
  EmployeeItem 
} from '../types/sharepoint';
import { 
  MOCK_WORKSPACES, 
  MOCK_MENUS, 
  MOCK_FIELD_CONFIGURATIONS, 
  MOCK_INVENTORY_DATA, 
  MOCK_PROJECTS_DATA, 
  MOCK_EMPLOYEE_DATA 
} from '../mockData/sharepointConfig';
import { configCache, invalidateConfigCache } from '../lib/configCache';

export { invalidateConfigCache };

/**
 * Microsoft Graph API SharePoint Service
 * Milestone 4 & 6: Microsoft Graph API Integration & Configuration Caching
 */

export interface GetListItemsQueryParams {
  top?: number;
  skip?: number;
  filter?: string;
  search?: string;
  select?: string;
  orderby?: string;
}

export interface ListItemsResponse<T = any> {
  items: T[];
  totalCount?: number;
  nextLink?: string;
}

/**
 * Helper to check whether MSAL user is logged into real tenant or mock preview mode
 */
function isRealTenantConnected(): boolean {
  const instance = getMsalInstance();
  if (!instance) return false;
  const activeAccount = instance.getActiveAccount() || instance.getAllAccounts()[0];
  const clientId = (import.meta as any).env?.VITE_AZURE_CLIENT_ID;
  return Boolean(activeAccount && clientId && clientId !== '00000000-0000-0000-0000-000000000000');
}

/**
 * Task 3 & Milestone 6: getWorkspaceConfig
 * Fetches Workspaces and Menus configuration lists from SharePoint or returns cached/mock data
 */
export async function getWorkspaceConfig(siteId?: string, forceRefresh: boolean = false): Promise<{
  workspaces: WorkspaceConfig[];
  menus: MenuConfigItem[];
}> {
  // Check configuration cache first unless forceRefresh is requested
  if (!forceRefresh) {
    const cached = configCache.getWorkspaceConfig();
    if (cached) {
      console.info('[graphService] Returning cached Workspaces & Menus configuration.');
      return cached;
    }
  }

  if (!isRealTenantConnected() || !siteId) {
    const result = {
      workspaces: MOCK_WORKSPACES,
      menus: MOCK_MENUS
    };
    configCache.setWorkspaceConfig(result);
    return result;
  }

  return executeWithRetry(async () => {
    try {
      const client = createGraphClient();
      
      // Fetch Workspaces_Config
      const wsResponse = await client
        .api(`/sites/${siteId}/lists/Workspaces_Config/items`)
        .expand('fields')
        .get();

      // Fetch Menus_Config
      const menusResponse = await client
        .api(`/sites/${siteId}/lists/Menus_Config/items`)
        .expand('fields')
        .get();

      const workspaces: WorkspaceConfig[] = (wsResponse.value || []).map((item: any) => ({
        Id: item.id,
        WorkspaceName: item.fields?.Title || item.fields?.WorkspaceName || 'Workspace',
        Description: item.fields?.Description || '',
        DisplayOrder: item.fields?.DisplayOrder || 1,
        IsActive: item.fields?.IsActive ?? true
      }));

      const menus: MenuConfigItem[] = (menusResponse.value || []).map((item: any) => ({
        Id: item.id,
        Workspace: item.fields?.Workspace || '',
        MenuName: item.fields?.Title || item.fields?.MenuName || 'Menu',
        MenuIcon: item.fields?.MenuIcon || 'Folder',
        SharePointSite: item.fields?.SharePointSite || '',
        SharePointList: item.fields?.SharePointList || '',
        ColumnsToDisplay: typeof item.fields?.ColumnsToDisplay === 'string' 
          ? item.fields.ColumnsToDisplay.split(',') 
          : (item.fields?.ColumnsToDisplay || []),
        SearchColumn: item.fields?.SearchColumn || 'Title',
        DefaultSort: item.fields?.DefaultSort || 'Title asc',
        CRUD_Permissions: {
          Create: item.fields?.CanCreate ?? true,
          Edit: item.fields?.CanEdit ?? true,
          Delete: item.fields?.CanDelete ?? true,
          View: item.fields?.CanView ?? true
        }
      }));

      const result = { workspaces, menus };
      configCache.setWorkspaceConfig(result);
      return result;
    } catch (err) {
      console.warn('[graphService] Falling back to mock configuration data:', err);
      const fallback = {
        workspaces: MOCK_WORKSPACES,
        menus: MOCK_MENUS
      };
      configCache.setWorkspaceConfig(fallback);
      return fallback;
    }
  });
}

/**
 * Task 3 & Milestone 6: getFieldConfig
 * Fetches field definitions for a target SharePoint list with caching
 */
export async function getFieldConfig(listName: string, siteId?: string, forceRefresh: boolean = false): Promise<FieldConfiguration[]> {
  if (!forceRefresh) {
    const cached = configCache.getFieldConfig(listName);
    if (cached) {
      console.info(`[graphService] Returning cached Field Configuration for list: ${listName}`);
      return cached;
    }
  }

  if (!isRealTenantConnected() || !siteId) {
    const mockFields = MOCK_FIELD_CONFIGURATIONS.filter(
      (fc) => fc.ListName.toLowerCase() === listName.toLowerCase()
    );
    configCache.setFieldConfig(listName, mockFields);
    return mockFields;
  }

  return executeWithRetry(async () => {
    try {
      const client = createGraphClient();
      const response = await client
        .api(`/sites/${siteId}/lists/Field_Configurations/items`)
        .filter(`fields/Title eq '${listName}'`)
        .expand('fields')
        .get();

      const fieldConfigs: FieldConfiguration[] = (response.value || []).map((item: any) => ({
        Id: item.id,
        ListName: item.fields?.Title || listName,
        FieldName: item.fields?.FieldName || '',
        DisplayName: item.fields?.DisplayName || '',
        DataType: item.fields?.DataType || 'text',
        Required: Boolean(item.fields?.Required),
        Visible: item.fields?.Visible ?? true,
        Editable: item.fields?.Editable ?? true,
        DisplayOrder: item.fields?.DisplayOrder || 1,
        Placeholder: item.fields?.Placeholder || '',
        Options: item.fields?.Options ? String(item.fields.Options).split(',') : undefined
      }));

      const finalFields = fieldConfigs.length > 0
        ? fieldConfigs
        : MOCK_FIELD_CONFIGURATIONS.filter((fc) => fc.ListName.toLowerCase() === listName.toLowerCase());

      configCache.setFieldConfig(listName, finalFields);
      return finalFields;
    } catch (err) {
      console.warn(`[graphService] Fallback mock field config for ${listName}:`, err);
      const fallbackFields = MOCK_FIELD_CONFIGURATIONS.filter(
        (fc) => fc.ListName.toLowerCase() === listName.toLowerCase()
      );
      configCache.setFieldConfig(listName, fallbackFields);
      return fallbackFields;
    }
  });
}

/**
 * Task 3: getListItems
 * Fetches items from a specific business SharePoint list with server-side query params
 */
export async function getListItems<T = any>(
  siteId: string,
  listIdOrName: string,
  queryParams: GetListItemsQueryParams = {}
): Promise<ListItemsResponse<T>> {
  if (!isRealTenantConnected() || siteId.startsWith('http')) {
    // Return mock data for business lists
    let dataset: any[] = MOCK_INVENTORY_DATA;
    if (listIdOrName.toLowerCase().includes('project')) {
      dataset = MOCK_PROJECTS_DATA;
    } else if (listIdOrName.toLowerCase().includes('employee')) {
      dataset = MOCK_EMPLOYEE_DATA;
    }

    // Apply mock search/filter
    if (queryParams.search) {
      const searchLower = queryParams.search.toLowerCase();
      dataset = dataset.filter((row) =>
        Object.values(row).some((val) => String(val).toLowerCase().includes(searchLower))
      );
    }

    return { items: dataset as T[], totalCount: dataset.length };
  }

  return executeWithRetry(async () => {
    const client = createGraphClient();
    let request = client.api(`/sites/${siteId}/lists/${listIdOrName}/items`).expand('fields');

    if (queryParams.top) request = request.top(queryParams.top);
    if (queryParams.skip) request = request.skip(queryParams.skip);
    if (queryParams.filter) request = request.filter(queryParams.filter);
    if (queryParams.orderby) request = request.orderby(queryParams.orderby);
    if (queryParams.search) request = request.header('ConsistencyLevel', 'eventual').search(queryParams.search);

    const response = await request.get();

    const items: T[] = (response.value || []).map((item: any) => ({
      ID: item.id,
      ...item.fields
    }));

    return {
      items,
      nextLink: response['@odata.nextLink'],
      totalCount: response['@odata.count'] || items.length
    };
  });
}

/**
 * Task 3: createListItem
 * Creates a new record in a SharePoint List
 */
export async function createListItem(
  siteId: string,
  listIdOrName: string,
  data: Record<string, any>
): Promise<any> {
  if (!isRealTenantConnected() || siteId.startsWith('http')) {
    console.info('[graphService] Mock createListItem called:', data);
    return { ID: Date.now(), ...data };
  }

  return executeWithRetry(async () => {
    const client = createGraphClient();
    const response = await client
      .api(`/sites/${siteId}/lists/${listIdOrName}/items`)
      .post({
        fields: data
      });

    return {
      ID: response.id,
      ...response.fields
    };
  });
}

/**
 * Task 3: updateListItem
 * Updates an existing record in a SharePoint List
 */
export async function updateListItem(
  siteId: string,
  listIdOrName: string,
  itemId: string | number,
  data: Record<string, any>
): Promise<any> {
  if (!isRealTenantConnected() || siteId.startsWith('http')) {
    console.info(`[graphService] Mock updateListItem called for item ${itemId}:`, data);
    return { ID: itemId, ...data };
  }

  return executeWithRetry(async () => {
    const client = createGraphClient();
    const response = await client
      .api(`/sites/${siteId}/lists/${listIdOrName}/items/${itemId}/fields`)
      .patch(data);

    return response;
  });
}

/**
 * Task 3: deleteListItem
 * Deletes a record from a SharePoint List
 */
export async function deleteListItem(
  siteId: string,
  listIdOrName: string,
  itemId: string | number
): Promise<boolean> {
  if (!isRealTenantConnected() || siteId.startsWith('http')) {
    console.info(`[graphService] Mock deleteListItem called for item ${itemId}`);
    return true;
  }

  return executeWithRetry(async () => {
    const client = createGraphClient();
    await client
      .api(`/sites/${siteId}/lists/${listIdOrName}/items/${itemId}`)
      .delete();

    return true;
  });
}

/**
 * Task 4: uploadFileToLibrary
 * Uploads a file directly to a SharePoint Document Library via Microsoft Graph API
 */
export async function uploadFileToLibrary(
  siteId: string,
  libraryId: string,
  fileName: string,
  fileContent: Blob | ArrayBuffer | File
): Promise<{ id: string; name: string; webUrl: string }> {
  if (!isRealTenantConnected() || siteId.startsWith('http')) {
    console.info(`[graphService] Mock uploadFileToLibrary for file: ${fileName}`);
    return {
      id: `doc-${Date.now()}`,
      name: fileName,
      webUrl: `https://contoso.sharepoint.com/sites/Documents/${fileName}`
    };
  }

  return executeWithRetry(async () => {
    const client = createGraphClient();
    const response = await client
      .api(`/sites/${siteId}/drives/${libraryId}/root:/${encodeURIComponent(fileName)}:/content`)
      .put(fileContent);

    return {
      id: response.id,
      name: response.name,
      webUrl: response.webUrl
    };
  });
}

/**
 * Task 4: getFileUrl
 * Retrieves the web URL / download URL of stored files in a SharePoint Document Library
 */
export async function getFileUrl(
  siteId: string,
  libraryId: string,
  itemId: string
): Promise<{ webUrl: string; downloadUrl?: string }> {
  if (!isRealTenantConnected() || siteId.startsWith('http')) {
    return {
      webUrl: `https://contoso.sharepoint.com/sites/Documents/file-${itemId}.pdf`,
      downloadUrl: `https://contoso.sharepoint.com/sites/Documents/file-${itemId}.pdf?download=1`
    };
  }

  return executeWithRetry(async () => {
    const client = createGraphClient();
    const response = await client
      .api(`/sites/${siteId}/drives/${libraryId}/items/${itemId}`)
      .select('webUrl,@microsoft.graph.downloadUrl')
      .get();

    return {
      webUrl: response.webUrl,
      downloadUrl: response['@microsoft.graph.downloadUrl']
    };
  });
}
