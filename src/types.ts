export type IconName = 
  | 'Package' 
  | 'Folder' 
  | 'List' 
  | 'Users' 
  | 'Database' 
  | 'Layers' 
  | 'ShoppingBag' 
  | 'FileText' 
  | 'Calendar' 
  | 'CheckSquare' 
  | 'Tag'
  | 'Briefcase'
  | 'Shield'
  | 'BarChart';

export interface CrudPermissions {
  view: boolean;
  create: boolean;
  edit: boolean;
  delete: boolean;
}

export interface MenuConfig {
  id: string;
  name: string;
  icon: IconName;
  sharePointSiteId: string;
  sharePointListId: string;
  columns: string[]; // List of column keys to display
  permissions: CrudPermissions;
  createdAt: string;
}

export interface Workspace {
  id: string;
  name: string;
  description?: string;
  createdAt: string;
  menus: MenuConfig[];
}

export interface SharePointColumn {
  key: string;
  label: string;
  type: 'text' | 'number' | 'select' | 'date' | 'boolean';
  options?: string[]; // for select type
}

export interface SharePointList {
  id: string;
  name: string;
  description: string;
  columns: SharePointColumn[];
  sampleData: Record<string, any>[];
}

export interface SharePointSite {
  id: string;
  name: string;
  url: string;
  lists: SharePointList[];
}
