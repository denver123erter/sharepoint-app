import React from 'react';
import { Sun, Moon, LayoutGrid, ChevronRight, Share2 } from 'lucide-react';
import { WorkspaceConfig, MenuConfigItem } from '../types/sharepoint';
import { UserAccountMenu, LoginButton, MOCK_DEV_USER } from './auth/AuthComponents';

interface HeaderProps {
  darkMode: boolean;
  onToggleDarkMode: () => void;
  currentWorkspace: WorkspaceConfig | null;
  currentMenu: MenuConfigItem | null;
  onNavigateHome: () => void;
  onNavigateWorkspace?: (ws: WorkspaceConfig) => void;
  isConfiguringMenu?: boolean;
  isAuthenticated: boolean;
  devUser?: typeof MOCK_DEV_USER | null;
  onDevLogin?: () => void;
  onDevLogout?: () => void;
}

export const Header: React.FC<HeaderProps> = ({
  darkMode,
  onToggleDarkMode,
  currentWorkspace,
  currentMenu,
  onNavigateHome,
  onNavigateWorkspace,
  isConfiguringMenu,
  isAuthenticated,
  devUser,
  onDevLogin,
  onDevLogout
}) => {
  return (
    <header className="sticky top-0 z-30 w-full border-b border-slate-200 dark:border-slate-800 bg-white/90 dark:bg-slate-900/90 backdrop-blur-md transition-colors duration-200">
      <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
        {/* Left: Brand & Breadcrumbs */}
        <div className="flex items-center space-x-3 text-slate-800 dark:text-slate-100">
          <button 
            onClick={onNavigateHome}
            className="flex items-center space-x-2 text-left font-semibold hover:opacity-80 transition-opacity focus:outline-none rounded-lg p-1"
            title="Return to Dashboard"
          >
            <div className="w-8 h-8 rounded-xl bg-teal-600 text-white flex items-center justify-center font-bold text-sm shadow-sm">
              <Share2 className="w-4 h-4" />
            </div>
            <span className="hidden sm:inline font-bold tracking-tight text-slate-900 dark:text-white text-base">
              SharePoint Platform
            </span>
          </button>

          {isAuthenticated && currentWorkspace && (
            <div className="flex items-center space-x-2 text-xs text-slate-500 dark:text-slate-400">
              <ChevronRight className="w-4 h-4 text-slate-400" />
              <button
                onClick={() => {
                  if (onNavigateWorkspace) onNavigateWorkspace(currentWorkspace);
                }}
                className={`font-medium hover:text-teal-600 dark:hover:text-teal-400 transition-colors ${
                  !currentMenu && !isConfiguringMenu ? 'text-slate-900 dark:text-slate-100 font-semibold' : ''
                }`}
              >
                {currentWorkspace.WorkspaceName}
              </button>
            </div>
          )}

          {isAuthenticated && isConfiguringMenu && (
            <div className="flex items-center space-x-2 text-xs text-slate-500 dark:text-slate-400">
              <ChevronRight className="w-4 h-4 text-slate-400" />
              <span className="font-semibold text-slate-900 dark:text-slate-100">
                Configure Menu
              </span>
            </div>
          )}

          {isAuthenticated && !isConfiguringMenu && currentMenu && (
            <div className="flex items-center space-x-2 text-xs text-slate-500 dark:text-slate-400">
              <ChevronRight className="w-4 h-4 text-slate-400" />
              <span className="font-semibold text-slate-900 dark:text-slate-100">
                {currentMenu.MenuName}
              </span>
            </div>
          )}
        </div>

        {/* Right: User Menu, Actions & Theme Toggle */}
        <div className="flex items-center space-x-3">
          {isAuthenticated && currentWorkspace && (
            <button
              onClick={onNavigateHome}
              className="hidden md:flex items-center space-x-1.5 text-xs font-semibold px-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
            >
              <LayoutGrid className="w-3.5 h-3.5" />
              <span>All Workspaces</span>
            </button>
          )}

          {/* Light/Dark Toggle */}
          <button
            onClick={onToggleDarkMode}
            className="p-2 rounded-xl border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors focus:outline-none"
            aria-label="Toggle theme"
            title={darkMode ? "Switch to Light Mode" : "Switch to Dark Mode"}
          >
            {darkMode ? (
              <Sun className="w-4 h-4 text-amber-400" />
            ) : (
              <Moon className="w-4 h-4 text-slate-600" />
            )}
          </button>

          {/* User Account / Auth Button */}
          {isAuthenticated ? (
            <UserAccountMenu devUser={devUser} onDevLogout={onDevLogout} />
          ) : (
            <LoginButton onDevLogin={onDevLogin} />
          )}
        </div>
      </div>
    </header>
  );
};
