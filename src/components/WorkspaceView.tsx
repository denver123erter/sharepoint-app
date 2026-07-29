import React, { useState } from 'react';
import { WorkspaceConfig, MenuConfigItem } from '../types/sharepoint';
import { 
  Plus, 
  Folder, 
  LayoutList, 
  Trash2, 
  Settings, 
  ArrowLeft 
} from 'lucide-react';
import { DynamicIcon } from './IconHelper';
import { DataTable } from './DataTable';
import { MenuConfigForm } from './MenuConfigForm';

interface WorkspaceViewProps {
  workspace: WorkspaceConfig;
  workspaceMenus: MenuConfigItem[];
  onNavigateHome: () => void;
  onSaveMenuConfig: (menuData: Omit<MenuConfigItem, 'Id'>) => Promise<void>;
  onDeleteMenuConfig: (menuName: string, menuId?: string) => Promise<void>;
}

export const WorkspaceView: React.FC<WorkspaceViewProps> = ({
  workspace,
  workspaceMenus,
  onNavigateHome,
  onSaveMenuConfig,
  onDeleteMenuConfig,
}) => {
  const [selectedMenuName, setSelectedMenuName] = useState<string | null>(
    workspaceMenus.length > 0 ? workspaceMenus[0].MenuName : null
  );

  const [isConfiguring, setIsConfiguring] = useState(false);
  const [editingMenu, setEditingMenu] = useState<MenuConfigItem | null>(null);

  const activeMenu = workspaceMenus.find((m) => m.MenuName === selectedMenuName) || workspaceMenus[0] || null;

  const handleSaveMenu = async (configData: Omit<MenuConfigItem, 'Id'>) => {
    await onSaveMenuConfig(configData);
    setIsConfiguring(false);
    setEditingMenu(null);
    setSelectedMenuName(configData.MenuName);
  };

  const handleDeleteMenu = async (menuName: string, menuId?: string, e?: React.MouseEvent) => {
    if (e) e.stopPropagation();
    if (window.confirm(`Delete configuration for menu "${menuName}"?`)) {
      await onDeleteMenuConfig(menuName, menuId);
      if (selectedMenuName === menuName) {
        const remaining = workspaceMenus.filter((m) => m.MenuName !== menuName);
        setSelectedMenuName(remaining.length > 0 ? remaining[0].MenuName : null);
      }
    }
  };

  // Render Configure / Edit Form Mode
  if (isConfiguring || editingMenu) {
    return (
      <MenuConfigForm
        workspaceName={workspace.WorkspaceName}
        initialConfig={editingMenu}
        onSave={handleSaveMenu}
        onCancel={() => {
          setIsConfiguring(false);
          setEditingMenu(null);
        }}
      />
    );
  }

  return (
    <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-6 animate-in fade-in duration-200">
      {/* Workspace Header Bar */}
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 mb-6 pb-4 border-b border-slate-200 dark:border-slate-800">
        <div className="flex items-center space-x-3">
          <button
            onClick={onNavigateHome}
            className="p-2 rounded-xl border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors text-slate-500"
            title="Back to Workspaces Dashboard"
          >
            <ArrowLeft className="w-4 h-4" />
          </button>
          <div>
            <div className="flex items-center space-x-2">
              <Folder className="w-5 h-5 text-teal-600" />
              <h1 className="text-xl font-bold text-slate-900 dark:text-white">
                {workspace.WorkspaceName}
              </h1>
            </div>
            <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
              Workspace Folder • {workspaceMenus.length} connected SharePoint menu{workspaceMenus.length !== 1 ? 's' : ''}
            </p>
          </div>
        </div>

        {/* Action Button */}
        <button
          onClick={() => {
            setEditingMenu(null);
            setIsConfiguring(true);
          }}
          className="inline-flex items-center justify-center space-x-2 px-4 py-2 rounded-xl bg-teal-600 hover:bg-teal-700 text-white text-xs font-semibold shadow-xs transition-colors"
        >
          <Plus className="w-4 h-4" />
          <span>+ New Menu</span>
        </button>
      </div>

      {/* Main Workspace Layout (Dynamic Sidebar + Table View) */}
      {workspaceMenus.length === 0 ? (
        <div className="text-center py-20 bg-white dark:bg-slate-900 rounded-2xl border border-dashed border-slate-300 dark:border-slate-800 p-8 my-4">
          <div className="w-12 h-12 mx-auto mb-4 rounded-2xl bg-teal-50 dark:bg-teal-950/60 text-teal-600 dark:text-teal-400 flex items-center justify-center">
            <LayoutList className="w-6 h-6" />
          </div>
          <h3 className="text-base font-bold text-slate-900 dark:text-white">
            Workspace is Empty
          </h3>
          <p className="text-xs text-slate-500 dark:text-slate-400 max-w-sm mx-auto mt-1 mb-6">
            There are no menus configured in <span className="font-semibold text-slate-700 dark:text-slate-300">{workspace.WorkspaceName}</span>. Connect a SharePoint list menu.
          </p>
          <button
            onClick={() => {
              setEditingMenu(null);
              setIsConfiguring(true);
            }}
            className="inline-flex items-center space-x-2 px-4 py-2.5 rounded-xl bg-teal-600 text-white text-xs font-semibold hover:bg-teal-700 transition-colors shadow-xs"
          >
            <Plus className="w-4 h-4" />
            <span>+ New Menu</span>
          </button>
        </div>
      ) : (
        <div className="grid grid-cols-1 lg:grid-cols-4 gap-6 items-start">
          {/* Dynamic Navigation Sidebar */}
          <div className="lg:col-span-1 bg-white dark:bg-slate-900 rounded-2xl border border-slate-200 dark:border-slate-800 p-3 space-y-1 shadow-2xs">
            <div className="px-3 py-2 text-[11px] font-semibold text-slate-400 uppercase tracking-wider flex items-center justify-between">
              <span>Workspace Menus</span>
              <span className="text-[10px] font-bold bg-slate-100 dark:bg-slate-800 px-2 py-0.5 rounded text-slate-500">
                {workspaceMenus.length}
              </span>
            </div>

            {workspaceMenus.map((menu) => {
              const isSelected = menu.MenuName === activeMenu?.MenuName;
              return (
                <div
                  key={menu.Id || menu.MenuName}
                  onClick={() => setSelectedMenuName(menu.MenuName)}
                  className={`group flex items-center justify-between px-3 py-2.5 rounded-xl text-xs font-medium cursor-pointer transition-all ${
                    isSelected
                      ? 'bg-teal-50 dark:bg-teal-950/60 text-teal-700 dark:text-teal-300 border-l-2 border-teal-600 font-semibold'
                      : 'text-slate-600 dark:text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-slate-900 dark:hover:text-slate-100'
                  }`}
                >
                  <div className="flex items-center space-x-2.5 truncate">
                    <DynamicIcon
                      name={menu.MenuIcon}
                      className={`w-4 h-4 shrink-0 ${isSelected ? 'text-teal-600 dark:text-teal-400' : 'text-slate-400'}`}
                    />
                    <span className="truncate">{menu.MenuName}</span>
                  </div>

                  {/* Menu row hover tools */}
                  <div className="flex items-center space-x-1 opacity-0 group-hover:opacity-100 transition-opacity">
                    <button
                      onClick={(e) => {
                        e.stopPropagation();
                        setEditingMenu(menu);
                      }}
                      className="p-1 rounded text-slate-400 hover:text-amber-600 dark:hover:text-amber-400"
                      title="Configure Menu"
                    >
                      <Settings className="w-3.5 h-3.5" />
                    </button>
                    <button
                      onClick={(e) => handleDeleteMenu(menu.MenuName, menu.Id, e)}
                      className="p-1 rounded text-slate-400 hover:text-rose-600 dark:hover:text-rose-400"
                      title="Delete Menu"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>
              );
            })}

            <div className="pt-2 border-t border-slate-100 dark:border-slate-800">
              <button
                onClick={() => {
                  setEditingMenu(null);
                  setIsConfiguring(true);
                }}
                className="w-full flex items-center justify-center space-x-1.5 py-2 px-3 rounded-xl border border-dashed border-slate-300 dark:border-slate-700 text-xs text-slate-500 dark:text-slate-400 hover:text-teal-600 dark:hover:text-teal-400 hover:border-teal-500 transition-colors"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Add Another Menu</span>
              </button>
            </div>
          </div>

          {/* Dynamic Table Display for Selected Menu */}
          <div className="lg:col-span-3">
            {activeMenu ? (
              <DataTable
                key={activeMenu.MenuName}
                menu={activeMenu}
                onEditMenuConfig={() => setEditingMenu(activeMenu)}
                onDeleteMenuConfig={() => handleDeleteMenu(activeMenu.MenuName, activeMenu.Id)}
              />
            ) : (
              <div className="p-8 text-center text-slate-400">
                Select a menu from the navigation sidebar to view records.
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
};
