import React from 'react';
import { Plus, Folder, ArrowRight, Calendar, Trash2, Layers, Database } from 'lucide-react';
import { WorkspaceConfig, MenuConfigItem } from '../types/sharepoint';
import { DynamicIcon } from './IconHelper';

interface DashboardViewProps {
  workspaces: WorkspaceConfig[];
  menus: MenuConfigItem[];
  onSelectWorkspace: (workspace: WorkspaceConfig) => void;
  onOpenNewWorkspaceModal: () => void;
  onDeleteWorkspace?: (workspaceName: string, e: React.MouseEvent) => void;
  isLoading?: boolean;
}

export const DashboardView: React.FC<DashboardViewProps> = ({
  workspaces,
  menus,
  onSelectWorkspace,
  onOpenNewWorkspaceModal,
  onDeleteWorkspace,
  isLoading = false,
}) => {
  return (
    <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8 animate-in fade-in duration-200">
      {/* Top Banner Section */}
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 mb-8">
        <div>
          <h1 className="text-2xl sm:text-3xl font-bold tracking-tight text-slate-900 dark:text-white">
            SharePoint Workspaces
          </h1>
          <p className="text-sm text-slate-500 dark:text-slate-400 mt-1">
            Dynamic configuration-driven workspace engines connected to your SharePoint lists
          </p>
        </div>

        <button
          onClick={onOpenNewWorkspaceModal}
          className="inline-flex items-center justify-center space-x-2 px-4 py-2.5 rounded-xl bg-teal-600 hover:bg-teal-700 text-white text-xs font-semibold shadow-sm hover:shadow-md transition-all focus:outline-none focus:ring-2 focus:ring-teal-500 focus:ring-offset-2 dark:focus:ring-offset-slate-900"
        >
          <Plus className="w-4 h-4" />
          <span>+ New Workspace</span>
        </button>
      </div>

      {/* Loading Skeletons */}
      {isLoading ? (
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-6">
          {[1, 2, 3].map((i) => (
            <div key={i} className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200 dark:border-slate-800 p-6 animate-pulse space-y-4">
              <div className="w-10 h-10 bg-slate-200 dark:bg-slate-800 rounded-xl"></div>
              <div className="h-5 bg-slate-200 dark:bg-slate-800 rounded w-1/2"></div>
              <div className="h-3 bg-slate-200 dark:bg-slate-800 rounded w-3/4"></div>
              <div className="h-12 bg-slate-100 dark:bg-slate-800/60 rounded-xl"></div>
            </div>
          ))}
        </div>
      ) : workspaces.length === 0 ? (
        <div className="text-center py-16 bg-white dark:bg-slate-900 rounded-2xl border border-dashed border-slate-300 dark:border-slate-800 p-8">
          <div className="w-12 h-12 mx-auto mb-4 rounded-2xl bg-teal-50 dark:bg-teal-950/60 text-teal-600 dark:text-teal-400 flex items-center justify-center">
            <Folder className="w-6 h-6" />
          </div>
          <h3 className="text-base font-semibold text-slate-900 dark:text-white">No Workspaces Found</h3>
          <p className="text-sm text-slate-500 dark:text-slate-400 max-w-sm mx-auto mt-1 mb-6">
            Get started by creating your first workspace to organize SharePoint lists.
          </p>
          <button
            onClick={onOpenNewWorkspaceModal}
            className="inline-flex items-center space-x-2 px-4 py-2 rounded-xl bg-teal-600 text-white text-xs font-semibold hover:bg-teal-700 transition-colors shadow-sm"
          >
            <Plus className="w-4 h-4" />
            <span>Create Workspace</span>
          </button>
        </div>
      ) : (
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-6">
          {workspaces.map((ws) => {
            const wsMenus = menus.filter(
              (m) => m.Workspace.toLowerCase() === ws.WorkspaceName.toLowerCase() || m.Workspace === ws.Id
            );

            return (
              <div
                key={ws.Id || ws.WorkspaceName}
                onClick={() => onSelectWorkspace(ws)}
                className="group relative bg-white dark:bg-slate-900 rounded-2xl border border-slate-200 dark:border-slate-800 p-6 hover:border-teal-500 dark:hover:border-teal-500/80 shadow-2xs hover:shadow-lg transition-all duration-200 cursor-pointer flex flex-col justify-between"
              >
                <div>
                  {/* Workspace Card Header */}
                  <div className="flex items-start justify-between gap-2 mb-4">
                    <div className="p-3 rounded-2xl bg-teal-50 dark:bg-teal-950/60 text-teal-600 dark:text-teal-400 group-hover:bg-teal-600 group-hover:text-white transition-colors">
                      <Folder className="w-6 h-6" />
                    </div>

                    {onDeleteWorkspace && (
                      <button
                        onClick={(e) => onDeleteWorkspace(ws.WorkspaceName, e)}
                        className="opacity-0 group-hover:opacity-100 p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-slate-100 dark:hover:bg-slate-800 transition-all"
                        title="Delete Workspace Configuration"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    )}
                  </div>

                  <h2 className="text-lg font-bold text-slate-900 dark:text-white group-hover:text-teal-600 dark:group-hover:text-teal-400 transition-colors mb-1">
                    {ws.WorkspaceName}
                  </h2>
                  
                  {ws.Description && (
                    <p className="text-xs text-slate-500 dark:text-slate-400 line-clamp-2 mb-4">
                      {ws.Description}
                    </p>
                  )}

                  {/* Connected Menus list preview */}
                  <div className="mt-4 pt-3 border-t border-slate-100 dark:border-slate-800/80 space-y-2">
                    <div className="flex items-center justify-between text-[11px] font-semibold text-slate-400 dark:text-slate-500 uppercase tracking-wider">
                      <span>Configured Menus</span>
                      <span className="font-bold text-teal-600 dark:text-teal-400">{wsMenus.length}</span>
                    </div>

                    {wsMenus.length === 0 ? (
                      <span className="text-xs italic text-slate-400 dark:text-slate-500">No menus linked</span>
                    ) : (
                      wsMenus.slice(0, 3).map((menu) => (
                        <div key={menu.Id || menu.MenuName} className="flex items-center space-x-2 text-xs text-slate-600 dark:text-slate-300">
                          <DynamicIcon name={menu.MenuIcon} className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                          <span className="truncate font-medium">{menu.MenuName}</span>
                          <span className="text-[10px] text-slate-400 truncate ml-auto">({menu.SharePointList})</span>
                        </div>
                      ))
                    )}
                    {wsMenus.length > 3 && (
                      <span className="text-[11px] text-teal-600 dark:text-teal-400 font-semibold block pt-1">
                        +{wsMenus.length - 3} additional menu{wsMenus.length - 3 > 1 ? 's' : ''}
                      </span>
                    )}
                  </div>
                </div>

                {/* Card Footer */}
                <div className="mt-6 pt-4 border-t border-slate-100 dark:border-slate-800 flex items-center justify-between text-xs text-slate-500 dark:text-slate-400">
                  <span className="flex items-center space-x-1 font-mono text-[11px]">
                    <Database className="w-3.5 h-3.5 text-teal-600" />
                    <span>SharePoint List Engine</span>
                  </span>

                  <span className="inline-flex items-center text-xs font-semibold text-teal-600 dark:text-teal-400 group-hover:translate-x-1 transition-transform">
                    <span>Explore Workspace</span>
                    <ArrowRight className="w-3.5 h-3.5 ml-1" />
                  </span>
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};
