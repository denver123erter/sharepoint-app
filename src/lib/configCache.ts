import { WorkspaceConfig, MenuConfigItem, FieldConfiguration } from '../types/sharepoint';

/**
 * Milestone 6: In-Memory Configuration Cache Layer
 * Caches static metadata/configuration lists (Workspaces, Menus, Field Configurations)
 * to reduce redundant Microsoft Graph API requests while ensuring business list data
 * is always fetched live.
 */

interface WorkspaceConfigCache {
  data: {
    workspaces: WorkspaceConfig[];
    menus: MenuConfigItem[];
  };
  timestamp: number;
}

interface FieldConfigCache {
  data: FieldConfiguration[];
  timestamp: number;
}

// 10 minute TTL for metadata configuration
const CONFIG_CACHE_TTL_MS = 10 * 60 * 1000;

class ConfigurationCacheManager {
  private workspaceCache: WorkspaceConfigCache | null = null;
  private fieldCache = new Map<string, FieldConfigCache>();

  /**
   * Get cached Workspace & Menu configuration if valid
   */
  getWorkspaceConfig(): { workspaces: WorkspaceConfig[]; menus: MenuConfigItem[] } | null {
    if (!this.workspaceCache) return null;
    const isExpired = Date.now() - this.workspaceCache.timestamp > CONFIG_CACHE_TTL_MS;
    if (isExpired) {
      this.workspaceCache = null;
      return null;
    }
    return this.workspaceCache.data;
  }

  /**
   * Set cached Workspace & Menu configuration
   */
  setWorkspaceConfig(data: { workspaces: WorkspaceConfig[]; menus: MenuConfigItem[] }): void {
    this.workspaceCache = {
      data,
      timestamp: Date.now(),
    };
  }

  /**
   * Get cached Field Configuration for a specific SharePoint List
   */
  getFieldConfig(listName: string): FieldConfiguration[] | null {
    const key = listName.toLowerCase();
    const entry = this.fieldCache.get(key);
    if (!entry) return null;
    const isExpired = Date.now() - entry.timestamp > CONFIG_CACHE_TTL_MS;
    if (isExpired) {
      this.fieldCache.delete(key);
      return null;
    }
    return entry.data;
  }

  /**
   * Set cached Field Configuration for a specific SharePoint List
   */
  setFieldConfig(listName: string, data: FieldConfiguration[]): void {
    const key = listName.toLowerCase();
    this.fieldCache.set(key, {
      data,
      timestamp: Date.now(),
    });
  }

  /**
   * Explicit Cache Invalidation function
   * Called when an administrator creates or updates Workspaces, Menus, or Field Configurations.
   */
  invalidate(type?: 'workspaces' | 'menus' | 'fields' | 'all' | string): void {
    if (!type || type === 'all') {
      this.workspaceCache = null;
      this.fieldCache.clear();
      console.info('[ConfigCache] Invalidated all configuration caches.');
      return;
    }

    if (type === 'workspaces' || type === 'menus') {
      this.workspaceCache = null;
      console.info(`[ConfigCache] Invalidated ${type} cache.`);
      return;
    }

    if (type === 'fields') {
      this.fieldCache.clear();
      console.info('[ConfigCache] Invalidated all field configuration caches.');
      return;
    }

    // Specific list name field cache invalidation
    const key = type.toLowerCase();
    if (this.fieldCache.has(key)) {
      this.fieldCache.delete(key);
      console.info(`[ConfigCache] Invalidated field cache for list: ${type}`);
    }
  }
}

export const configCache = new ConfigurationCacheManager();

export function invalidateConfigCache(type?: 'workspaces' | 'menus' | 'fields' | 'all' | string): void {
  configCache.invalidate(type);
}
