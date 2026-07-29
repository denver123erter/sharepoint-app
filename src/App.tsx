import React, { useState, useEffect, useCallback } from 'react';
import { useIsAuthenticated, useMsal } from '@azure/msal-react';
import { WorkspaceConfig, MenuConfigItem } from './types/sharepoint';
import { 
  getWorkspaceConfig, 
  createListItem, 
  deleteListItem,
  invalidateConfigCache 
} from './services/graphService';
import { Header } from './components/Header';
import { DashboardView } from './components/DashboardView';
import { WorkspaceView } from './components/WorkspaceView';
import { NewWorkspaceModal } from './components/NewWorkspaceModal';
import { LandingAuthView, MOCK_DEV_USER } from './components/auth/AuthComponents';
import { ToastProvider, useToast } from './components/Toast';

function AppContent() {
  const msalIsAuthenticated = useIsAuthenticated();
  const { accounts } = useMsal();
  const { showToast } = useToast();

  // Dev mock authentication state
  const [devAuthenticated, setDevAuthenticated] = useState<boolean>(() => {
    return localStorage.getItem('sp_dev_auth') === 'true';
  });

  const isAuthenticated = msalIsAuthenticated || devAuthenticated || accounts.length > 0;

  // Dark mode state
  const [darkMode, setDarkMode] = useState<boolean>(() => {
    const saved = localStorage.getItem('sp_theme');
    if (saved) return saved === 'dark';
    return window.matchMedia('(prefers-color-scheme: dark)').matches;
  });

  useEffect(() => {
    if (darkMode) {
      document.documentElement.classList.add('dark');
      localStorage.setItem('sp_theme', 'dark');
    } else {
      document.documentElement.classList.remove('dark');
      localStorage.setItem('sp_theme', 'light');
    }
  }, [darkMode]);

  // Workspaces & Menus Configuration State (Fetched from SharePoint via Graph API or Mock fallback)
  const [workspaces, setWorkspaces] = useState<WorkspaceConfig[]>([]);
  const [menus, setMenus] = useState<MenuConfigItem[]>([]);
  const [isLoadingConfig, setIsLoadingConfig] = useState<boolean>(false);

  // Active workspace navigation
  const [activeWorkspaceName, setActiveWorkspaceName] = useState<string | null>(null);
  const [isNewWorkspaceModalOpen, setIsNewWorkspaceModalOpen] = useState(false);
  const [isSubmitting, setIsSubmitting] = useState(false);

  // Task 2: Startup flow - fetch Workspaces and Menus configuration on login
  const loadConfiguration = useCallback(async () => {
    if (!isAuthenticated) return;
    setIsLoadingConfig(true);
    try {
      const config = await getWorkspaceConfig('root');
      setWorkspaces(config.workspaces);
      setMenus(config.menus);
    } catch (err: any) {
      console.error('[App] Failed to load workspace configuration:', err);
      showToast('error', 'Configuration Load Error', 'Could not load SharePoint workspaces and menus.');
    } finally {
      setIsLoadingConfig(false);
    }
  }, [isAuthenticated, showToast]);

  useEffect(() => {
    if (isAuthenticated) {
      loadConfiguration();
    }
  }, [isAuthenticated, loadConfiguration]);

  const activeWorkspace = workspaces.find((w) => w.WorkspaceName === activeWorkspaceName) || null;
  const activeWorkspaceMenus = menus.filter(
    (m) => m.Workspace.toLowerCase() === (activeWorkspaceName || '').toLowerCase() || m.Workspace === activeWorkspace?.Id
  );

  // Dev Login / Logout Handlers
  const handleDevLogin = () => {
    setDevAuthenticated(true);
    localStorage.setItem('sp_dev_auth', 'true');
    showToast('success', 'Logged In', 'Connected in preview mode.');
  };

  const handleDevLogout = () => {
    setDevAuthenticated(false);
    localStorage.removeItem('sp_dev_auth');
    setActiveWorkspaceName(null);
    showToast('info', 'Logged Out', 'Successfully signed out.');
  };

  // Task 2: Create new workspace handler
  const handleSaveNewWorkspace = async (name: string, description?: string) => {
    setIsSubmitting(true);
    try {
      const newWs: WorkspaceConfig = {
        Id: `ws-${Date.now()}`,
        WorkspaceName: name,
        Description: description || 'Folder workspace connected to SharePoint list engine',
        DisplayOrder: workspaces.length + 1,
        IsActive: true,
      };

      // Create entry in SharePoint list
      await createListItem('root', 'Workspaces_Config', {
        Title: name,
        WorkspaceName: name,
        Description: description || '',
        DisplayOrder: newWs.DisplayOrder,
        IsActive: true,
      });

      setWorkspaces((prev) => [...prev, newWs]);
      invalidateConfigCache('workspaces');
      showToast('success', 'Workspace Created', `Workspace "${name}" was created successfully.`);
      setActiveWorkspaceName(name);
    } catch (err: any) {
      showToast('error', 'Failed to Create Workspace', err.message || 'Error writing to SharePoint list.');
    } finally {
      setIsSubmitting(false);
      setIsNewWorkspaceModalOpen(false);
    }
  };

  // Delete Workspace configuration
  const handleDeleteWorkspace = async (workspaceName: string, e: React.MouseEvent) => {
    e.stopPropagation();
    if (window.confirm(`Delete configuration for workspace "${workspaceName}"?`)) {
      try {
        const ws = workspaces.find((w) => w.WorkspaceName === workspaceName);
        if (ws && ws.Id) {
          await deleteListItem('root', 'Workspaces_Config', ws.Id);
        }
        setWorkspaces((prev) => prev.filter((w) => w.WorkspaceName !== workspaceName));
        setMenus((prev) => prev.filter((m) => m.Workspace !== workspaceName));
        invalidateConfigCache('workspaces');
        if (activeWorkspaceName === workspaceName) {
          setActiveWorkspaceName(null);
        }
        showToast('success', 'Workspace Removed', `Deleted "${workspaceName}" configuration.`);
      } catch (err: any) {
        showToast('error', 'Delete Failed', err.message || 'Error deleting workspace.');
      }
    }
  };

  // Save or Update Menu configuration
  const handleSaveMenuConfig = async (menuData: Omit<MenuConfigItem, 'Id'>) => {
    try {
      const newMenu: MenuConfigItem = {
        Id: `menu-${Date.now()}`,
        ...menuData,
      };

      await createListItem('root', 'Menus_Config', {
        Title: menuData.MenuName,
        Workspace: menuData.Workspace,
        MenuIcon: menuData.MenuIcon,
        SharePointSite: menuData.SharePointSite,
        SharePointList: menuData.SharePointList,
        ColumnsToDisplay: menuData.ColumnsToDisplay.join(','),
        SearchColumn: menuData.SearchColumn,
        DefaultSort: menuData.DefaultSort,
        CanCreate: menuData.CRUD_Permissions.Create,
        CanEdit: menuData.CRUD_Permissions.Edit,
        CanDelete: menuData.CRUD_Permissions.Delete,
        CanView: menuData.CRUD_Permissions.View,
      });

      setMenus((prev) => {
        const existingIdx = prev.findIndex((m) => m.MenuName === menuData.MenuName && m.Workspace === menuData.Workspace);
        if (existingIdx >= 0) {
          const updated = [...prev];
          updated[existingIdx] = newMenu;
          return updated;
        }
        return [...prev, newMenu];
      });

      invalidateConfigCache('menus');
      showToast('success', 'Menu Saved', `Menu configuration for "${menuData.MenuName}" updated.`);
    } catch (err: any) {
      showToast('error', 'Failed to Save Menu', err.message || 'Error saving menu configuration.');
    }
  };

  // Delete Menu configuration
  const handleDeleteMenuConfig = async (menuName: string, menuId?: string) => {
    try {
      if (menuId) {
        await deleteListItem('root', 'Menus_Config', menuId);
      }
      setMenus((prev) => prev.filter((m) => m.MenuName !== menuName));
      invalidateConfigCache('menus');
      showToast('success', 'Menu Deleted', `Removed menu "${menuName}".`);
    } catch (err: any) {
      showToast('error', 'Delete Failed', err.message || 'Could not delete menu configuration.');
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100 font-sans antialiased transition-colors duration-200 flex flex-col">
      {/* Header */}
      <Header
        darkMode={darkMode}
        onToggleDarkMode={() => setDarkMode(!darkMode)}
        currentWorkspace={activeWorkspace}
        currentMenu={null}
        onNavigateHome={() => setActiveWorkspaceName(null)}
        onNavigateWorkspace={(ws) => setActiveWorkspaceName(ws.WorkspaceName)}
        isAuthenticated={isAuthenticated}
        devUser={devAuthenticated ? MOCK_DEV_USER : null}
        onDevLogin={handleDevLogin}
        onDevLogout={handleDevLogout}
      />

      {/* Main Content Area */}
      <main className="flex-1">
        {!isAuthenticated ? (
          <LandingAuthView onDevLogin={handleDevLogin} />
        ) : activeWorkspace ? (
          <WorkspaceView
            key={activeWorkspace.WorkspaceName}
            workspace={activeWorkspace}
            workspaceMenus={activeWorkspaceMenus}
            onNavigateHome={() => setActiveWorkspaceName(null)}
            onSaveMenuConfig={handleSaveMenuConfig}
            onDeleteMenuConfig={handleDeleteMenuConfig}
          />
        ) : (
          <DashboardView
            workspaces={workspaces}
            menus={menus}
            isLoading={isLoadingConfig}
            onSelectWorkspace={(ws) => setActiveWorkspaceName(ws.WorkspaceName)}
            onOpenNewWorkspaceModal={() => setIsNewWorkspaceModalOpen(true)}
            onDeleteWorkspace={handleDeleteWorkspace}
          />
        )}
      </main>

      {/* New Workspace Action Modal */}
      <NewWorkspaceModal
        isOpen={isNewWorkspaceModalOpen}
        onClose={() => setIsNewWorkspaceModalOpen(false)}
        onSave={handleSaveNewWorkspace}
        isSubmitting={isSubmitting}
      />
    </div>
  );
}

export default function App() {
  return (
    <ToastProvider>
      <AppContent />
    </ToastProvider>
  );
}
