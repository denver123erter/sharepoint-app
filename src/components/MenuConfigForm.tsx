import React, { useState } from 'react';
import { MenuConfigItem, CRUD_Permissions } from '../types/sharepoint';
import { SHAREPOINT_SITES } from '../data/mockSharePoint';
import { ICON_OPTIONS, DynamicIcon } from './IconHelper';
import { ArrowLeft, Save, Sliders, ShieldCheck, Database, Search } from 'lucide-react';

interface MenuConfigFormProps {
  workspaceName: string;
  initialConfig?: MenuConfigItem | null;
  onSave: (config: Omit<MenuConfigItem, 'Id'>) => Promise<void>;
  onCancel: () => void;
  isSubmitting?: boolean;
}

export const MenuConfigForm: React.FC<MenuConfigFormProps> = ({
  workspaceName,
  initialConfig,
  onSave,
  onCancel,
  isSubmitting = false,
}) => {
  const [menuName, setMenuName] = useState(initialConfig?.MenuName || '');
  const [menuIcon, setMenuIcon] = useState(initialConfig?.MenuIcon || 'List');
  const [spSite, setSpSite] = useState(
    initialConfig?.SharePointSite || 'https://contoso.sharepoint.com/sites/Operations'
  );
  const [spList, setSpList] = useState(initialConfig?.SharePointList || 'Inventory');
  const [searchColumn, setSearchColumn] = useState(initialConfig?.SearchColumn || 'Title');
  const [defaultSort, setDefaultSort] = useState(initialConfig?.DefaultSort || 'Title asc');

  const [columnsToDisplay, setColumnsToDisplay] = useState<string[]>(
    initialConfig?.ColumnsToDisplay || ['Title', 'Quantity', 'Price', 'Status']
  );

  const [permissions, setPermissions] = useState<CRUD_Permissions>(
    initialConfig?.CRUD_Permissions || {
      View: true,
      Create: true,
      Edit: true,
      Delete: true,
    }
  );

  const availableColumns = [
    'Title', 'Item', 'Quantity', 'Price', 'Category', 'SKU', 'Location', 'Status',
    'ProjectName', 'Manager', 'StartDate', 'TargetDate', 'Budget', 'Priority',
    'EmployeeName', 'Department', 'JobTitle', 'Email', 'HireDate'
  ];

  const handleToggleColumn = (col: string) => {
    if (columnsToDisplay.includes(col)) {
      if (columnsToDisplay.length === 1) return;
      setColumnsToDisplay(columnsToDisplay.filter((c) => c !== col));
    } else {
      setColumnsToDisplay([...columnsToDisplay, col]);
    }
  };

  const handleTogglePermission = (permKey: keyof CRUD_Permissions) => {
    setPermissions((prev) => ({
      ...prev,
      [permKey]: !prev[permKey],
    }));
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!menuName.trim()) return;

    await onSave({
      Workspace: workspaceName,
      MenuName: menuName.trim(),
      MenuIcon: menuIcon,
      SharePointSite: spSite,
      SharePointList: spList,
      ColumnsToDisplay: columnsToDisplay,
      SearchColumn: searchColumn,
      DefaultSort: defaultSort,
      CRUD_Permissions: permissions,
    });
  };

  return (
    <div className="max-w-3xl mx-auto px-4 py-8 animate-in fade-in duration-200">
      {/* Form Header */}
      <div className="flex items-center justify-between mb-6 pb-4 border-b border-slate-200 dark:border-slate-800">
        <div className="flex items-center space-x-3">
          <button
            onClick={onCancel}
            disabled={isSubmitting}
            className="p-2 rounded-lg border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors text-slate-600 dark:text-slate-300"
            title="Back"
          >
            <ArrowLeft className="w-4 h-4" />
          </button>
          <div>
            <h1 className="text-xl font-bold text-slate-900 dark:text-white">
              {initialConfig ? 'Edit Menu Configuration' : 'Configure New Menu'}
            </h1>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              Workspace: <span className="font-semibold text-teal-600">{workspaceName}</span> • Connect SharePoint List & Permissions
            </p>
          </div>
        </div>
      </div>

      <form onSubmit={handleSubmit} className="space-y-6">
        {/* Basic Menu Details */}
        <div className="bg-white dark:bg-slate-900 p-6 rounded-2xl border border-slate-200 dark:border-slate-800 space-y-5 shadow-2xs">
          <h2 className="text-sm font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400 flex items-center gap-2">
            <Sliders className="w-4 h-4 text-teal-600" />
            <span>Menu Metadata</span>
          </h2>

          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
            <div className="sm:col-span-2">
              <label htmlFor="menuName" className="block text-xs font-semibold text-slate-700 dark:text-slate-300 mb-1.5">
                Menu Display Name <span className="text-rose-500">*</span>
              </label>
              <input
                id="menuName"
                type="text"
                required
                placeholder="e.g. Inventory Assets, Active Projects"
                value={menuName}
                onChange={(e) => setMenuName(e.target.value)}
                className="w-full px-3.5 py-2.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500"
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 dark:text-slate-300 mb-1.5">
                Menu Icon
              </label>
              <div className="relative">
                <select
                  value={menuIcon}
                  onChange={(e) => setMenuIcon(e.target.value)}
                  className="w-full pl-10 pr-4 py-2.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500 appearance-none"
                >
                  {ICON_OPTIONS.map((opt) => (
                    <option key={opt.name} value={opt.name}>
                      {opt.label}
                    </option>
                  ))}
                </select>
                <div className="absolute left-3 top-2.5 text-teal-600 dark:text-teal-400 pointer-events-none">
                  <DynamicIcon name={menuIcon} className="w-4 h-4" />
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* SharePoint Site & List Connection */}
        <div className="bg-white dark:bg-slate-900 p-6 rounded-2xl border border-slate-200 dark:border-slate-800 space-y-5 shadow-2xs">
          <h2 className="text-sm font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400 flex items-center gap-2">
            <Database className="w-4 h-4 text-teal-600" />
            <span>SharePoint Source Configuration</span>
          </h2>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div>
              <label className="block text-xs font-semibold text-slate-700 dark:text-slate-300 mb-1.5">
                SharePoint Site (URL or ID)
              </label>
              <input
                type="text"
                required
                value={spSite}
                onChange={(e) => setSpSite(e.target.value)}
                placeholder="https://contoso.sharepoint.com/sites/Operations"
                className="w-full px-3.5 py-2.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500"
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 dark:text-slate-300 mb-1.5">
                SharePoint List Name / GUID
              </label>
              <input
                type="text"
                required
                value={spList}
                onChange={(e) => setSpList(e.target.value)}
                placeholder="Inventory, Projects, Employees"
                className="w-full px-3.5 py-2.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500"
              />
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div>
              <label className="block text-xs font-semibold text-slate-700 dark:text-slate-300 mb-1.5">
                Primary Search Column
              </label>
              <input
                type="text"
                value={searchColumn}
                onChange={(e) => setSearchColumn(e.target.value)}
                placeholder="Title, Item, ProjectName"
                className="w-full px-3.5 py-2.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500"
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 dark:text-slate-300 mb-1.5">
                Default Sort Expression
              </label>
              <input
                type="text"
                value={defaultSort}
                onChange={(e) => setDefaultSort(e.target.value)}
                placeholder="Title asc, Created desc"
                className="w-full px-3.5 py-2.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500"
              />
            </div>
          </div>
        </div>

        {/* Columns to Display Checklist */}
        <div className="bg-white dark:bg-slate-900 p-6 rounded-2xl border border-slate-200 dark:border-slate-800 space-y-4 shadow-2xs">
          <div>
            <h2 className="text-sm font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400">
              Columns to Display
            </h2>
            <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
              Select list column attributes to include in dynamic table rendering
            </p>
          </div>

          <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5 pt-2">
            {availableColumns.map((col) => {
              const isChecked = columnsToDisplay.includes(col);
              return (
                <label
                  key={col}
                  className={`flex items-center space-x-2 p-2.5 rounded-xl border cursor-pointer transition-all ${
                    isChecked
                      ? 'border-teal-500 bg-teal-50/50 dark:bg-teal-950/30 text-slate-900 dark:text-white font-semibold'
                      : 'border-slate-200 dark:border-slate-800 text-slate-500 dark:text-slate-400 hover:border-slate-300'
                  }`}
                >
                  <input
                    type="checkbox"
                    checked={isChecked}
                    onChange={() => handleToggleColumn(col)}
                    className="w-4 h-4 rounded text-teal-600 focus:ring-teal-500 border-slate-300 dark:border-slate-700"
                  />
                  <span className="text-xs truncate">{col}</span>
                </label>
              );
            })}
          </div>
        </div>

        {/* CRUD Permissions */}
        <div className="bg-white dark:bg-slate-900 p-6 rounded-2xl border border-slate-200 dark:border-slate-800 space-y-4 shadow-2xs">
          <div className="flex items-center space-x-2">
            <ShieldCheck className="w-4 h-4 text-teal-600" />
            <h2 className="text-sm font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400">
              CRUD Permissions Configuration
            </h2>
          </div>

          <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
            {(
              [
                { key: 'View', label: 'View Records', desc: 'Read table items' },
                { key: 'Create', label: 'Create Records', desc: 'Add new items' },
                { key: 'Edit', label: 'Edit Records', desc: 'Update existing rows' },
                { key: 'Delete', label: 'Delete Records', desc: 'Remove row items' },
              ] as const
            ).map((p) => {
              const isChecked = permissions[p.key];
              return (
                <label
                  key={p.key}
                  className={`flex flex-col p-3 rounded-xl border cursor-pointer transition-all ${
                    isChecked
                      ? 'border-teal-500 bg-teal-50/50 dark:bg-teal-950/30 text-slate-900 dark:text-white'
                      : 'border-slate-200 dark:border-slate-800 text-slate-400 dark:text-slate-500 hover:border-slate-300'
                  }`}
                >
                  <div className="flex items-center justify-between mb-1">
                    <span className="text-xs font-semibold capitalize">{p.label}</span>
                    <input
                      type="checkbox"
                      checked={isChecked}
                      onChange={() => handleTogglePermission(p.key)}
                      className="w-4 h-4 rounded text-teal-600 focus:ring-teal-500 border-slate-300 dark:border-slate-700"
                    />
                  </div>
                  <span className="text-[11px] text-slate-500 dark:text-slate-400">{p.desc}</span>
                </label>
              );
            })}
          </div>
        </div>

        {/* Footer Actions */}
        <div className="flex items-center justify-end space-x-3 pt-2">
          <button
            type="button"
            onClick={onCancel}
            disabled={isSubmitting}
            className="px-5 py-2.5 rounded-xl text-xs font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
          >
            Cancel
          </button>
          <button
            type="submit"
            disabled={!menuName.trim() || isSubmitting}
            className="inline-flex items-center space-x-2 px-6 py-2.5 rounded-xl text-xs font-semibold bg-teal-600 hover:bg-teal-700 text-white disabled:opacity-50 transition-colors shadow-sm"
          >
            <Save className="w-4 h-4" />
            <span>Save Menu Configuration</span>
          </button>
        </div>
      </form>
    </div>
  );
};
