import { SharePointSite, Workspace } from '../types';

export const SHAREPOINT_SITES: SharePointSite[] = [
  {
    id: 'site-ops',
    name: 'Contoso Operations Hub',
    url: 'https://contoso.sharepoint.com/sites/ops',
    lists: [
      {
        id: 'list-assets',
        name: 'Inventory Assets',
        description: 'Tracking physical equipment, stock levels, and hardware',
        columns: [
          { key: 'title', label: 'Item Name', type: 'text' },
          { key: 'category', label: 'Category', type: 'select', options: ['Hardware', 'Peripherals', 'Furniture', 'Networking'] },
          { key: 'sku', label: 'SKU / Tag', type: 'text' },
          { key: 'quantity', label: 'In Stock', type: 'number' },
          { key: 'location', label: 'Storage Unit', type: 'text' },
          { key: 'status', label: 'Condition', type: 'select', options: ['Available', 'In Use', 'Maintenance', 'Depreciated'] },
          { key: 'lastInspected', label: 'Inspected Date', type: 'date' },
        ],
        sampleData: [
          { id: '1', title: 'MacBook Pro 16"', category: 'Hardware', sku: 'LAP-1002', quantity: 14, location: 'Building A - Room 201', status: 'Available', lastInspected: '2026-06-15' },
          { id: '2', title: 'Dell UltraSharp 27" Monitor', category: 'Peripherals', sku: 'MON-4410', quantity: 38, location: 'Building A - Storage B', status: 'Available', lastInspected: '2026-07-01' },
          { id: '3', title: 'Ergonomic Desk Chair', category: 'Furniture', sku: 'FUR-0881', quantity: 9, location: 'Building B - Level 3', status: 'In Use', lastInspected: '2026-05-20' },
          { id: '4', title: 'Cisco Catalyst Switch 48-Port', category: 'Networking', sku: 'NET-9920', quantity: 3, location: 'Server Room 1', status: 'Maintenance', lastInspected: '2026-07-18' },
          { id: '5', title: 'Logitech MX Master 3S Mouse', category: 'Peripherals', sku: 'ACC-3100', quantity: 52, location: 'Supply Closet C', status: 'Available', lastInspected: '2026-07-10' }
        ]
      },
      {
        id: 'list-suppliers',
        name: 'Vendor Directory',
        description: 'Approved vendor lists, contracts, and point of contacts',
        columns: [
          { key: 'title', label: 'Vendor Name', type: 'text' },
          { key: 'contactPerson', label: 'Contact Representative', type: 'text' },
          { key: 'email', label: 'Email Address', type: 'text' },
          { key: 'rating', label: 'SLA Score', type: 'select', options: ['Tier 1 - Preferred', 'Tier 2 - Approved', 'Under Review'] },
          { key: 'contractEndDate', label: 'Renewal Date', type: 'date' }
        ],
        sampleData: [
          { id: 'v1', title: 'TechGlobal Direct', contactPerson: 'Sarah Miller', email: 'smiller@techglobal.com', rating: 'Tier 1 - Preferred', contractEndDate: '2027-03-31' },
          { id: 'v2', title: 'Apex Office Supplies', contactPerson: 'David Chen', email: 'dchen@apexoffice.io', rating: 'Tier 1 - Preferred', contractEndDate: '2026-12-15' },
          { id: 'v3', title: 'NetCore Logistics', contactPerson: 'Elena Rostova', email: 'support@netcorelog.com', rating: 'Tier 2 - Approved', contractEndDate: '2026-09-01' }
        ]
      }
    ]
  },
  {
    id: 'site-pm',
    name: 'Enterprise Projects Portal',
    url: 'https://contoso.sharepoint.com/sites/projects',
    lists: [
      {
        id: 'list-tasks',
        name: 'Q3 Product Roadmap Tasks',
        description: 'Sprint planning and milestone tracking',
        columns: [
          { key: 'title', label: 'Task Summary', type: 'text' },
          { key: 'assignedTo', label: 'Assignee', type: 'text' },
          { key: 'priority', label: 'Priority', type: 'select', options: ['Critical', 'High', 'Medium', 'Low'] },
          { key: 'status', label: 'Progress', type: 'select', options: ['Backlog', 'In Progress', 'In Review', 'Completed'] },
          { key: 'dueDate', label: 'Target Date', type: 'date' },
          { key: 'estimatedHours', label: 'Est. Hours', type: 'number' }
        ],
        sampleData: [
          { id: 't1', title: 'Migrate legacy SQL to Cloud SQL', assignedTo: 'Alex Rivera', priority: 'Critical', status: 'In Progress', dueDate: '2026-08-15', estimatedHours: 40 },
          { id: 't2', title: 'Design dark mode high contrast tokens', assignedTo: 'Maya Patel', priority: 'High', status: 'Completed', dueDate: '2026-07-20', estimatedHours: 16 },
          { id: 't3', title: 'Implement SharePoint CRUD connector', assignedTo: 'John Kim', priority: 'Critical', status: 'In Review', dueDate: '2026-08-01', estimatedHours: 32 },
          { id: 't4', title: 'Audit role-based permissions matrix', assignedTo: 'Lisa Wong', priority: 'Medium', status: 'Backlog', dueDate: '2026-08-28', estimatedHours: 12 }
        ]
      }
    ]
  },
  {
    id: 'site-hr',
    name: 'Human Resources Portal',
    url: 'https://contoso.sharepoint.com/sites/hr',
    lists: [
      {
        id: 'list-employees',
        name: 'Employee Records',
        description: 'Staff directory, departments, and onboarding status',
        columns: [
          { key: 'title', label: 'Full Name', type: 'text' },
          { key: 'department', label: 'Department', type: 'select', options: ['Engineering', 'Product', 'Design', 'Human Resources', 'Sales', 'Finance'] },
          { key: 'role', label: 'Job Title', type: 'text' },
          { key: 'email', label: 'Work Email', type: 'text' },
          { key: 'startDate', label: 'Hire Date', type: 'date' },
          { key: 'employmentType', label: 'Status', type: 'select', options: ['Full-Time', 'Contractor', 'On Leave'] }
        ],
        sampleData: [
          { id: 'e1', title: 'Alexander Wright', department: 'Engineering', role: 'Principal Architect', email: 'awright@contoso.com', startDate: '2021-03-15', employmentType: 'Full-Time' },
          { id: 'e2', title: 'Jessica Taylor', department: 'Product', role: 'Lead Product Manager', email: 'jtaylor@contoso.com', startDate: '2022-06-01', employmentType: 'Full-Time' },
          { id: 'e3', title: 'Marcus Vance', department: 'Design', role: 'Senior UX Designer', email: 'mvance@contoso.com', startDate: '2023-01-10', employmentType: 'Full-Time' }
        ]
      }
    ]
  }
];

export const INITIAL_WORKSPACES: Workspace[] = [
  {
    id: 'ws-inventory',
    name: 'Inventory',
    description: 'Hardware, office assets, and vendor directory',
    createdAt: '2026-07-01',
    menus: [
      {
        id: 'menu-assets',
        name: 'Hardware Assets',
        icon: 'Package',
        sharePointSiteId: 'site-ops',
        sharePointListId: 'list-assets',
        columns: ['title', 'category', 'sku', 'quantity', 'status', 'location'],
        permissions: {
          view: true,
          create: true,
          edit: true,
          delete: true
        },
        createdAt: '2026-07-02'
      },
      {
        id: 'menu-vendors',
        name: 'Approved Vendors',
        icon: 'ShoppingBag',
        sharePointSiteId: 'site-ops',
        sharePointListId: 'list-suppliers',
        columns: ['title', 'contactPerson', 'email', 'rating', 'contractEndDate'],
        permissions: {
          view: true,
          create: true,
          edit: true,
          delete: false
        },
        createdAt: '2026-07-03'
      }
    ]
  },
  {
    id: 'ws-projects',
    name: 'Projects',
    description: 'Active enterprise deliverables and technical tasks',
    createdAt: '2026-07-05',
    menus: [
      {
        id: 'menu-tasks',
        name: 'Q3 Engineering Sprint',
        icon: 'CheckSquare',
        sharePointSiteId: 'site-pm',
        sharePointListId: 'list-tasks',
        columns: ['title', 'assignedTo', 'priority', 'status', 'dueDate'],
        permissions: {
          view: true,
          create: true,
          edit: true,
          delete: true
        },
        createdAt: '2026-07-06'
      }
    ]
  },
  {
    id: 'ws-hr',
    name: 'HR & People',
    description: 'Organizational charts and employee directory',
    createdAt: '2026-07-10',
    menus: [
      {
        id: 'menu-emp',
        name: 'Staff Directory',
        icon: 'Users',
        sharePointSiteId: 'site-hr',
        sharePointListId: 'list-employees',
        columns: ['title', 'department', 'role', 'email', 'startDate'],
        permissions: {
          view: true,
          create: false,
          edit: true,
          delete: false
        },
        createdAt: '2026-07-11'
      }
    ]
  }
];
