# Microsoft 365 SharePoint Backend Provisioning Guide

This administrator guide provides step-by-step instructions for creating the required **Configuration Lists** and **Sample Business Lists** in Microsoft 365 SharePoint to back our configuration-driven low-code application.

---

## Prerequisites
- Microsoft 365 Tenant Administrator or SharePoint Site Owner credentials.
- Access to the target SharePoint Online Site Collection (e.g., `https://<tenant>.sharepoint.com/sites/<SiteName>`).

---

## SECTION 1: Creating Configuration Lists

These 5 lists store the platform's metadata, enabling dynamic UI rendering, menu hierarchy, field definitions, system branding, and access controls.

### 1. Workspaces List (`Workspaces_Config`)
Stores top-level organizational folder names.

- **List Name:** `Workspaces_Config`
- **Columns:**
  | Column Name | Type | Settings | Description |
  | :--- | :--- | :--- | :--- |
  | `Title` (Default) | Single line of text | Required | Workspace Name (e.g., "Inventory", "Projects") |
  | `Description` | Multiple lines of text | Optional | Brief summary of workspace scope |
  | `DisplayOrder` | Number | Optional | Integer value for ordering cards |
  | `IsActive` | Yes/No (Boolean) | Default: Yes | Toggle workspace visibility |

---

### 2. Menus List (`Menus_Config`)
Defines navigation menus, SharePoint list connections, display columns, and CRUD access flags.

- **List Name:** `Menus_Config`
- **Columns:**
  | Column Name | Type | Settings | Description |
  | :--- | :--- | :--- | :--- |
  | `Title` (Default) | Single line of text | Required | Menu Display Name (e.g., "Hardware Assets") |
  | `Workspace` | Single line of text | Required | Name of parent Workspace |
  | `MenuIcon` | Single line of text | Default: `Folder` | Lucide Icon name (e.g. `Package`, `Briefcase`, `Users`) |
  | `SharePointSite` | Single line of text | Required | Full URL to target SharePoint site |
  | `SharePointList` | Single line of text | Required | Target SharePoint List Name or GUID |
  | `ColumnsToDisplay` | Multiple lines of text | JSON / Comma-separated | Columns shown in data table (e.g. `Item,Quantity,Price`) |
  | `SearchColumn` | Single line of text | Required | Primary column indexed for quick search |
  | `DefaultSort` | Single line of text | Default: `Title asc` | Column and direction for default sorting |
  | `CanCreate` | Yes/No (Boolean) | Default: Yes | Allow user to add new records |
  | `CanEdit` | Yes/No (Boolean) | Default: Yes | Allow user to modify existing rows |
  | `CanDelete` | Yes/No (Boolean) | Default: Yes | Allow user to delete rows |
  | `CanView` | Yes/No (Boolean) | Default: Yes | Allow user to read table data |

---

### 3. Field Configuration List (`Field_Configurations`)
Customizes labels, input controls, display ordering, and visibility per field.

- **List Name:** `Field_Configurations`
- **Columns:**
  | Column Name | Type | Settings | Description |
  | :--- | :--- | :--- | :--- |
  | `Title` (Default) | Single line of text | Required | Target SharePoint List Name |
  | `FieldName` | Single line of text | Required | Internal schema name of column |
  | `DisplayName` | Single line of text | Required | User-facing UI field label |
  | `DataType` | Choice | Options: `text`, `note`, `number`, `currency`, `dropdown`, `date`, `boolean`, `person`, `url` | Form field control type |
  | `Required` | Yes/No (Boolean) | Default: No | Enforce mandatory input |
  | `Visible` | Yes/No (Boolean) | Default: Yes | Show in table and modal forms |
  | `Editable` | Yes/No (Boolean) | Default: Yes | Allow modification in edit modal |
  | `DisplayOrder` | Number | Default: 1 | Ordering index in form layout |
  | `Placeholder` | Single line of text | Optional | Text input placeholder prompt |

---

### 4. Settings List (`System_Settings`)
Stores application branding and theme configurations.

- **List Name:** `System_Settings`
- **Columns:**
  | Column Name | Type | Settings | Description |
  | :--- | :--- | :--- | :--- |
  | `Title` (Default) | Single line of text | Required | Set to `"SystemConfig"` |
  | `CompanyName` | Single line of text | Required | Header brand display title |
  | `Theme` | Choice | Options: `light`, `dark`, `system` | Default theme palette |
  | `Logo` | Single line of text | Optional | URL path to company logo asset |
  | `DefaultPage` | Single line of text | Optional | Default landing workspace or view |

---

### 5. Roles List (`Roles_Config`)
Stores role-based permissions and menu accessibility.

- **List Name:** `Roles_Config`
- **Columns:**
  | Column Name | Type | Settings | Description |
  | :--- | :--- | :--- | :--- |
  | `Title` (Default) | Single line of text | Required | Role Name (e.g., "Administrator", "Operations Lead") |
  | `Permissions` | Multiple lines of text | JSON array | List of granted feature flags |
  | `MenuAccess` | Multiple lines of text | JSON array | List of allowed Menu names |

---

## SECTION 2: Creating Sample Business Lists

These standard SharePoint lists store the operational business data connected to the platform.

### 1. Inventory Assets List (`HardwareAssets_List`)
- **List Name:** `HardwareAssets_List`
- **Columns:**
  - `Title` (Rename display to `Item Name`) - Single line of text (Required)
  - `Quantity` - Number (Required)
  - `Price` - Currency (Required)
  - `Category` - Choice (`Hardware`, `Peripherals`, `Networking`, `Furniture`)
  - `SKU` - Single line of text
  - `Location` - Single line of text
  - `Status` - Choice (`Available`, `In Use`, `Maintenance`, `Depreciated`)

---

### 2. Projects List (`Projects_List`)
- **List Name:** `Projects_List`
- **Columns:**
  - `Title` (Rename display to `Project Name`) - Single line of text (Required)
  - `Status` - Choice (`Planning`, `In Progress`, `On Hold`, `Completed`, `Cancelled`)
  - `Manager` - Person or Group (Required)
  - `StartDate` - Date and Time (Date only)
  - `TargetDate` - Date and Time (Date only)
  - `Budget` - Currency
  - `Priority` - Choice (`High`, `Medium`, `Low`)

---

### 3. Employee Records List (`Employee_Records`)
- **List Name:** `Employee_Records`
- **Columns:**
  - `Title` (Rename display to `Employee Name`) - Single line of text (Required)
  - `Department` - Choice (`Engineering`, `Product`, `Design`, `Human Resources`, `Sales`, `Finance`)
  - `JobTitle` - Single line of text
  - `Email` - Single line of text
  - `HireDate` - Date and Time (Date only)
  - `Status` - Choice (`Active`, `On Leave`, `Terminated`)

---

## SECTION 3: Document Libraries for File Storage

If uploading attachments or documentation:
1. In SharePoint site left navigation, click **New** -> **Document Library**.
2. Name the library `Workspace_Documents`.
3. Enable **Major Versioning** under Library Settings -> Versioning Settings.

---

## SECTION 4: Verification Checklist

1. Verify list permissions are set so authorized application users have Read/Write access.
2. Ensure column internal names match the exact casing specified in `src/types/sharepoint.ts`.
3. Confirm API connections via Microsoft Graph or SharePoint REST API endpoints (`/_api/web/lists/getbytitle('<ListName>')/items`).
