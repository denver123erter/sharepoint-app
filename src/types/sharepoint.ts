/**
 * SharePoint Configuration List Schemas & Sample Business Schemas
 * Milestone 2: SharePoint Backend Setup
 */

// ==========================================
// TASK 2: CONFIGURATION LIST SCHEMAS
// ==========================================

export interface CRUD_Permissions {
  Create: boolean;
  Edit: boolean;
  Delete: boolean;
  View: boolean;
}

export interface WorkspaceConfig {
  Id?: string;
  WorkspaceName: string;
  Description?: string;
  DisplayOrder?: number;
  IsActive?: boolean;
}

export interface MenuConfigItem {
  Id?: string;
  Workspace: string; // Relation to WorkspaceName or Workspace ID
  MenuName: string;
  MenuIcon: string;
  SharePointSite: string; // URL or Site ID
  SharePointList: string; // Display Name or List GUID/Internal Name
  ColumnsToDisplay: string[]; // List of internal column names
  SearchColumn: string; // Primary column used for search indexing
  DefaultSort: string; // e.g. "Title asc" or "Created desc"
  CRUD_Permissions: CRUD_Permissions;
}

export type SharePointDataType = 
  | 'text'
  | 'note'
  | 'number'
  | 'currency'
  | 'dropdown'
  | 'date'
  | 'boolean'
  | 'person'
  | 'url';

export interface FieldConfiguration {
  Id?: string;
  ListName: string; // Target SharePoint List Name
  FieldName: string; // Internal Field Name
  DisplayName: string; // UI Label Name
  DataType: SharePointDataType;
  Required: boolean;
  Visible: boolean;
  Editable: boolean;
  DisplayOrder: number;
  Placeholder: string;
  Options?: string[]; // Dropdown / Choice field values
}

export interface SystemSettings {
  CompanyName: string;
  Theme: 'light' | 'dark' | 'system';
  Logo: string; // URL or Base64 logo path
  DefaultPage: string; // Home page view or initial workspace
}

export interface RoleConfig {
  Id?: string;
  RoleName: string;
  Permissions: string[]; // High-level privileges (e.g. ['AdminAccess', 'ExportCSV'])
  MenuAccess: string[]; // Array of MenuNames or Menu IDs granted to this role
}


// ==========================================
// TASK 3: SAMPLE BUSINESS LIST SCHEMAS
// ==========================================

export interface InventoryItem {
  ID: string | number;
  Item: string;
  Quantity: number;
  Price: number;
  Category?: string;
  SKU?: string;
  Location?: string;
  Status?: 'Available' | 'Low Stock' | 'Out of Stock' | 'Discontinued';
}

export interface ProjectItem {
  ID: string | number;
  ProjectName: string;
  Status: 'Planning' | 'In Progress' | 'On Hold' | 'Completed' | 'Cancelled';
  Manager: string;
  StartDate?: string;
  TargetDate?: string;
  Budget?: number;
  Priority?: 'High' | 'Medium' | 'Low';
}

export interface EmployeeItem {
  ID: string | number;
  EmployeeName: string;
  Department: string;
  JobTitle: string;
  Email: string;
  HireDate?: string;
  Status?: 'Active' | 'On Leave' | 'Terminated';
}
