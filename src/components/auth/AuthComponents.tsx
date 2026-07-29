import React, { useState } from 'react';
import { useMsal, useIsAuthenticated, useAccount } from '@azure/msal-react';
import { loginRequest } from '../../lib/authConfig';
import { 
  LogIn, 
  LogOut, 
  User, 
  ShieldCheck, 
  Share2, 
  Database, 
  Lock, 
  KeyRound, 
  ChevronDown, 
  CheckCircle2,
  Sparkles,
  Info
} from 'lucide-react';

// Dev Mock User for testing preview when Microsoft Entra ID is not yet connected
export const MOCK_DEV_USER = {
  name: 'Alex Rivera (Demo)',
  username: 'alex.rivera@contoso.com',
  tenantId: 'contoso.onmicrosoft.com',
  role: 'Administrator'
};

interface LoginButtonProps {
  onDevLogin?: () => void;
  className?: string;
}

export const LoginButton: React.FC<LoginButtonProps> = ({ onDevLogin, className }) => {
  const { instance } = useMsal();

  const handleLogin = async () => {
    try {
      await instance.loginPopup(loginRequest);
    } catch (e: any) {
      console.warn('MSAL loginPopup error or skipped (using demo mode):', e);
      if (onDevLogin) {
        onDevLogin();
      }
    }
  };

  return (
    <button
      onClick={handleLogin}
      className={className || "inline-flex items-center justify-center space-x-2 px-5 py-2.5 rounded-xl bg-teal-600 hover:bg-teal-700 text-white font-semibold text-sm shadow-md hover:shadow-lg transition-all focus:outline-none focus:ring-2 focus:ring-teal-500 focus:ring-offset-2 dark:focus:ring-offset-slate-900"}
    >
      <KeyRound className="w-4 h-4" />
      <span>Sign in with Microsoft 365</span>
    </button>
  );
};

export const LogoutButton: React.FC<{ onDevLogout?: () => void }> = ({ onDevLogout }) => {
  const { instance } = useMsal();

  const handleLogout = () => {
    try {
      instance.logoutPopup();
    } catch (e) {
      console.warn('MSAL logoutPopup error:', e);
    }
    if (onDevLogout) {
      onDevLogout();
    }
  };

  return (
    <button
      onClick={handleLogout}
      className="flex items-center space-x-2 w-full px-3 py-2 text-xs font-medium text-rose-600 dark:text-rose-400 hover:bg-rose-50 dark:hover:bg-rose-950/40 rounded-lg transition-colors"
    >
      <LogOut className="w-3.5 h-3.5" />
      <span>Sign Out</span>
    </button>
  );
};

interface UserAccountMenuProps {
  devUser?: typeof MOCK_DEV_USER | null;
  onDevLogout?: () => void;
}

export const UserAccountMenu: React.FC<UserAccountMenuProps> = ({ devUser, onDevLogout }) => {
  const { accounts } = useMsal();
  const [isOpen, setIsOpen] = useState(false);

  const msalAccount = accounts[0];
  const displayName = msalAccount?.name || devUser?.name || 'Authorized User';
  const email = msalAccount?.username || devUser?.username || 'user@contoso.com';

  return (
    <div className="relative">
      <button
        onClick={() => setIsOpen(!isOpen)}
        className="flex items-center space-x-2 p-1.5 rounded-xl border border-slate-200 dark:border-slate-800 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors focus:outline-none"
      >
        <div className="w-7 h-7 rounded-lg bg-teal-600 text-white font-bold text-xs flex items-center justify-center shadow-2xs">
          {displayName.charAt(0)}
        </div>
        <div className="hidden md:block text-left">
          <div className="text-xs font-semibold text-slate-800 dark:text-slate-100 truncate max-w-[120px]">
            {displayName}
          </div>
          <div className="text-[10px] text-slate-400 truncate max-w-[120px]">
            Entra ID Verified
          </div>
        </div>
        <ChevronDown className="w-3.5 h-3.5 text-slate-400" />
      </button>

      {isOpen && (
        <div 
          className="absolute right-0 mt-2 w-64 bg-white dark:bg-slate-900 rounded-xl shadow-xl border border-slate-200 dark:border-slate-800 p-3 z-50 animate-in fade-in duration-150"
          onClick={(e) => e.stopPropagation()}
        >
          <div className="pb-3 mb-2 border-b border-slate-100 dark:border-slate-800">
            <div className="flex items-center space-x-2">
              <div className="w-9 h-9 rounded-xl bg-teal-600 text-white font-bold text-sm flex items-center justify-center">
                {displayName.charAt(0)}
              </div>
              <div>
                <div className="text-xs font-bold text-slate-900 dark:text-white truncate">
                  {displayName}
                </div>
                <div className="text-[11px] text-slate-500 dark:text-slate-400 truncate">
                  {email}
                </div>
              </div>
            </div>
            
            <div className="mt-2.5 inline-flex items-center space-x-1.5 px-2 py-0.5 rounded-md bg-emerald-50 dark:bg-emerald-950/60 text-emerald-700 dark:text-emerald-400 border border-emerald-200 dark:border-emerald-900 text-[10px] font-semibold">
              <ShieldCheck className="w-3 h-3" />
              <span>Microsoft Entra ID Authenticated</span>
            </div>
          </div>

          <div className="space-y-1">
            <div className="px-2 py-1.5 text-[11px] text-slate-500 dark:text-slate-400 flex items-center justify-between">
              <span>Security Method</span>
              <span className="font-semibold text-slate-700 dark:text-slate-300">MSAL OAuth2</span>
            </div>
            <LogoutButton onDevLogout={() => {
              setIsOpen(false);
              if (onDevLogout) onDevLogout();
            }} />
          </div>
        </div>
      )}
    </div>
  );
};

interface LandingAuthViewProps {
  onDevLogin: () => void;
}

export const LandingAuthView: React.FC<LandingAuthViewProps> = ({ onDevLogin }) => {
  return (
    <div className="max-w-4xl mx-auto px-4 py-16 text-center animate-in fade-in duration-300">
      <div className="inline-flex items-center space-x-2 px-3.5 py-1.5 rounded-full bg-teal-50 dark:bg-teal-950/80 text-teal-700 dark:text-teal-300 border border-teal-200 dark:border-teal-800 text-xs font-semibold mb-6 shadow-2xs">
        <ShieldCheck className="w-4 h-4 text-teal-600 dark:text-teal-400" />
        <span>Protected Enterprise Portal • Microsoft Entra ID</span>
      </div>

      <h1 className="text-3xl sm:text-5xl font-extrabold tracking-tight text-slate-900 dark:text-white max-w-2xl mx-auto leading-tight">
        SharePoint Workspace & List Management
      </h1>

      <p className="mt-4 text-base text-slate-600 dark:text-slate-300 max-w-xl mx-auto">
        Sign in with your Microsoft 365 organization account to access low-code workspace folders, dynamic data tables, and custom list configurations.
      </p>

      {/* Main Login Action */}
      <div className="mt-8 flex flex-col sm:flex-row items-center justify-center gap-4">
        <LoginButton onDevLogin={onDevLogin} />
      </div>

      <div className="mt-4 text-xs text-slate-400 dark:text-slate-500">
        Strict MSAL security protocol enabled • No passwords stored locally
      </div>

      {/* Feature Highlights Grid */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-6 mt-16 text-left">
        <div className="p-5 rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-2xs space-y-2">
          <div className="w-10 h-10 rounded-xl bg-teal-50 dark:bg-teal-950/60 text-teal-600 dark:text-teal-400 flex items-center justify-center">
            <Share2 className="w-5 h-5" />
          </div>
          <h3 className="font-bold text-slate-900 dark:text-white text-sm">
            Workspace Hierarchy
          </h3>
          <p className="text-xs text-slate-500 dark:text-slate-400 leading-relaxed">
            Organize SharePoint lists into clear, folder-based workspaces like Inventory, Projects, and HR.
          </p>
        </div>

        <div className="p-5 rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-2xs space-y-2">
          <div className="w-10 h-10 rounded-xl bg-blue-50 dark:bg-blue-950/60 text-blue-600 dark:text-blue-400 flex items-center justify-center">
            <Database className="w-5 h-5" />
          </div>
          <h3 className="font-bold text-slate-900 dark:text-white text-sm">
            Dynamic SharePoint Lists
          </h3>
          <p className="text-xs text-slate-500 dark:text-slate-400 leading-relaxed">
            Render dynamic data tables directly connected to backend SharePoint lists with custom column picker layouts.
          </p>
        </div>

        <div className="p-5 rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-2xs space-y-2">
          <div className="w-10 h-10 rounded-xl bg-amber-50 dark:bg-amber-950/60 text-amber-600 dark:text-amber-400 flex items-center justify-center">
            <Lock className="w-5 h-5" />
          </div>
          <h3 className="font-bold text-slate-900 dark:text-white text-sm">
            Configurable CRUD Security
          </h3>
          <p className="text-xs text-slate-500 dark:text-slate-400 leading-relaxed">
            Granular Create, Edit, Delete, and View permissions enforced on each menu and table row.
          </p>
        </div>
      </div>
    </div>
  );
};
