import {
  WorkspaceConfig,
  MenuConfigItem,
  FieldConfiguration,
  SystemSettings,
  RoleConfig,
  InventoryItem,
  ProjectItem,
  EmployeeItem
} from '../types/sharepoint';

// ==========================================
// MOCK CONFIGURATION LIST DATA
// ==========================================

export const MOCK_WORKSPACES: WorkspaceConfig[] = [
  {
    Id: 'ws-1',
    WorkspaceName: 'Inventory',
    Description: 'Hardware assets, supply storage, and vendor list',
    DisplayOrder: 1,
    IsActive: true
  },
  {
    Id: 'ws-2',
    WorkspaceName: 'Projects',
    Description: 'Enterprise initiatives, software roadmaps, and sprint tasks',
    DisplayOrder: 2,
    IsActive: true
  },
  {
    Id: 'ws-3',
    WorkspaceName: 'Human Resources',
    Description: 'Employee directory, department rosters, and staffing records',
    DisplayOrder: 3,
    IsActive: true
  }
];

export const MOCK_MENUS: MenuConfigItem[] = [
  {
    Id: 'menu-1',
    Workspace: 'Inventory',
    MenuName: 'Hardware Assets',
    MenuIcon: 'Package',
    SharePointSite: 'https://contoso.sharepoint.com/sites/Operations',
    SharePointList: 'HardwareAssets_List',
    ColumnsToDisplay: ['Item', 'Quantity', 'Price', 'Category', 'SKU', 'Status'],
    SearchColumn: 'Item',
    DefaultSort: 'Item asc',
    CRUD_Permissions: {
      Create: true,
      Edit: true,
      Delete: true,
      View: true
    }
  },
  {
    Id: 'menu-2',
    Workspace: 'Projects',
    MenuName: 'Active Projects',
    MenuIcon: 'Briefcase',
    SharePointSite: 'https://contoso.sharepoint.com/sites/PMO',
    SharePointList: 'Projects_List',
    ColumnsToDisplay: ['ProjectName', 'Status', 'Manager', 'StartDate', 'TargetDate', 'Budget'],
    SearchColumn: 'ProjectName',
    DefaultSort: 'TargetDate asc',
    CRUD_Permissions: {
      Create: true,
      Edit: true,
      Delete: false,
      View: true
    }
  },
  {
    Id: 'menu-3',
    Workspace: 'Human Resources',
    MenuName: 'Staff Directory',
    MenuIcon: 'Users',
    SharePointSite: 'https://contoso.sharepoint.com/sites/HR',
    SharePointList: 'Employee_Records',
    ColumnsToDisplay: ['EmployeeName', 'Department', 'JobTitle', 'Email', 'HireDate', 'Status'],
    SearchColumn: 'EmployeeName',
    DefaultSort: 'EmployeeName asc',
    CRUD_Permissions: {
      Create: false,
      Edit: true,
      Delete: false,
      View: true
    }
  }
];

export const MOCK_FIELD_CONFIGURATIONS: FieldConfiguration[] = [
  // Hardware Assets fields
  {
    Id: 'fc-1',
    ListName: 'HardwareAssets_List',
    FieldName: 'Item',
    DisplayName: 'Item Name',
    DataType: 'text',
    Required: true,
    Visible: true,
    Editable: true,
    DisplayOrder: 1,
    Placeholder: 'e.g., MacBook Pro 16"'
  },
  {
    Id: 'fc-2',
    ListName: 'HardwareAssets_List',
    FieldName: 'Quantity',
    DisplayName: 'In Stock Quantity',
    DataType: 'number',
    Required: true,
    Visible: true,
    Editable: true,
    DisplayOrder: 2,
    Placeholder: 'e.g., 15'
  },
  {
    Id: 'fc-3',
    ListName: 'HardwareAssets_List',
    FieldName: 'Price',
    DisplayName: 'Unit Price ($)',
    DataType: 'currency',
    Required: true,
    Visible: true,
    Editable: true,
    DisplayOrder: 3,
    Placeholder: '2499.00'
  },
  {
    Id: 'fc-4',
    ListName: 'HardwareAssets_List',
    FieldName: 'Category',
    DisplayName: 'Asset Category',
    DataType: 'dropdown',
    Required: false,
    Visible: true,
    Editable: true,
    DisplayOrder: 4,
    Placeholder: 'Select category',
    Options: ['Hardware', 'Peripherals', 'Networking', 'Furniture']
  },

  // Projects fields
  {
    Id: 'fc-5',
    ListName: 'Projects_List',
    FieldName: 'ProjectName',
    DisplayName: 'Project Name',
    DataType: 'text',
    Required: true,
    Visible: true,
    Editable: true,
    DisplayOrder: 1,
    Placeholder: 'e.g. Migration to Cloud SQL'
  },
  {
    Id: 'fc-6',
    ListName: 'Projects_List',
    FieldName: 'Status',
    DisplayName: 'Current Status',
    DataType: 'dropdown',
    Required: true,
    Visible: true,
    Editable: true,
    DisplayOrder: 2,
    Placeholder: 'Select status',
    Options: ['Planning', 'In Progress', 'On Hold', 'Completed', 'Cancelled']
  },
  {
    Id: 'fc-7',
    ListName: 'Projects_List',
    FieldName: 'Manager',
    DisplayName: 'Project Lead / Manager',
    DataType: 'person',
    Required: true,
    Visible: true,
    Editable: true,
    DisplayOrder: 3,
    Placeholder: 'e.g., Alex Rivera'
  }
];

export const MOCK_SYSTEM_SETTINGS: SystemSettings = {
  CompanyName: 'Contoso Enterprise Systems',
  Theme: 'light',
  Logo: '/assets/contoso-logo.png',
  DefaultPage: 'Inventory'
};

export const MOCK_ROLES: RoleConfig[] = [
  {
    Id: 'role-1',
    RoleName: 'Administrator',
    Permissions: ['FullControl', 'ManageWorkspaces', 'ManageMenus', 'ManagePermissions'],
    MenuAccess: ['Hardware Assets', 'Active Projects', 'Staff Directory']
  },
  {
    Id: 'role-2',
    RoleName: 'Operations Lead',
    Permissions: ['ManageInventory', 'ViewReports'],
    MenuAccess: ['Hardware Assets', 'Active Projects']
  },
  {
    Id: 'role-3',
    RoleName: 'General Employee',
    Permissions: ['ViewDirectory'],
    MenuAccess: ['Staff Directory']
  }
];

// ==========================================
// MOCK SAMPLE BUSINESS LIST DATA
// ==========================================

export const MOCK_INVENTORY_DATA: InventoryItem[] = [
  { ID: 1, Item: 'MacBook Pro 16"', Quantity: 14, Price: 2499.00, Category: 'Hardware', SKU: 'LAP-1002', Location: 'Building A - Room 201', Status: 'Available' },
  { ID: 2, Item: 'Dell UltraSharp 27" Monitor', Quantity: 38, Price: 499.50, Category: 'Peripherals', SKU: 'MON-4410', Location: 'Building A - Storage B', Status: 'Available' },
  { ID: 3, Item: 'Ergonomic Desk Chair', Quantity: 9, Price: 350.00, Category: 'Furniture', SKU: 'FUR-0881', Location: 'Building B - Level 3', Status: 'Low Stock' },
  { ID: 4, Item: 'Cisco Catalyst Switch 48-Port', Quantity: 2, Price: 1890.00, Category: 'Networking', SKU: 'NET-9920', Location: 'Server Room 1', Status: 'Low Stock' },
  { ID: 5, Item: 'Logitech MX Master 3S Mouse', Quantity: 52, Price: 99.99, Category: 'Peripherals', SKU: 'ACC-3100', Location: 'Supply Closet C', Status: 'Available' }
];

export const MOCK_PROJECTS_DATA: ProjectItem[] = [
  { ID: 101, ProjectName: 'Migrate legacy SQL to Cloud SQL', Status: 'In Progress', Manager: 'Alex Rivera', StartDate: '2026-06-01', TargetDate: '2026-08-15', Budget: 45000, Priority: 'High' },
  { ID: 102, ProjectName: 'Design dark mode high contrast tokens', Status: 'Completed', Manager: 'Maya Patel', StartDate: '2026-05-10', TargetDate: '2026-07-20', Budget: 12000, Priority: 'Medium' },
  { ID: 103, ProjectName: 'Implement SharePoint CRUD connector', Status: 'In Progress', Manager: 'John Kim', StartDate: '2026-07-01', TargetDate: '2026-08-01', Budget: 28000, Priority: 'High' },
  { ID: 104, ProjectName: 'Audit role-based permissions matrix', Status: 'Planning', Manager: 'Lisa Wong', StartDate: '2026-08-01', TargetDate: '2026-08-28', Budget: 8500, Priority: 'Low' }
];

export const MOCK_EMPLOYEE_DATA: EmployeeItem[] = [
  { ID: 201, EmployeeName: 'Alexander Wright', Department: 'Engineering', JobTitle: 'Principal Architect', Email: 'awright@contoso.com', HireDate: '2021-03-15', Status: 'Active' },
  { ID: 202, EmployeeName: 'Jessica Taylor', Department: 'Product', JobTitle: 'Lead Product Manager', Email: 'jtaylor@contoso.com', HireDate: '2022-06-01', Status: 'Active' },
  { ID: 203, EmployeeName: 'Marcus Vance', Department: 'Design', JobTitle: 'Senior UX Designer', Email: 'mvance@contoso.com', HireDate: '2023-01-10', Status: 'Active' }
];
