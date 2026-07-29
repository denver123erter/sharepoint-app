import React, { useState, useEffect, useCallback } from 'react';
import { MenuConfigItem, FieldConfiguration } from '../types/sharepoint';
import { 
  getFieldConfig, 
  getListItems, 
  createListItem, 
  updateListItem, 
  deleteListItem 
} from '../services/graphService';
import { DynamicFormEngine } from './DynamicFormEngine';
import { useToast } from './Toast';
import { 
  Plus, 
  Pencil, 
  Trash2, 
  Search, 
  Database, 
  Lock, 
  Eye, 
  ChevronLeft, 
  ChevronRight, 
  ArrowUpDown, 
  Loader2, 
  RefreshCw,
  AlertTriangle,
  X
} from 'lucide-react';
import { DynamicIcon } from './IconHelper';

interface DataTableProps {
  menu: MenuConfigItem;
  onEditMenuConfig?: () => void;
  onDeleteMenuConfig?: () => void;
}

export const DataTable: React.FC<DataTableProps> = ({
  menu,
  onEditMenuConfig,
  onDeleteMenuConfig,
}) => {
  const { showToast } = useToast();

  // Field schema configuration state
  const [fieldConfigs, setFieldConfigs] = useState<FieldConfiguration[]>([]);
  const [isLoadingFields, setIsLoadingFields] = useState<boolean>(true);

  // Table items state
  const [items, setItems] = useState<Record<string, any>[]>([]);
  const [isLoadingData, setIsLoadingData] = useState<boolean>(true);
  const [totalCount, setTotalCount] = useState<number>(0);

  // Query & Pagination state
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [sortField, setSortField] = useState<string>('ID');
  const [sortDirection, setSortDirection] = useState<'asc' | 'desc'>('asc');
  const [currentPage, setCurrentPage] = useState<number>(1);
  const pageSize = 5;

  // Modals state
  const [isFormOpen, setIsFormOpen] = useState<boolean>(false);
  const [formMode, setFormMode] = useState<'create' | 'edit'>('create');
  const [selectedItem, setSelectedItem] = useState<Record<string, any> | null>(null);
  const [viewingItem, setViewingItem] = useState<Record<string, any> | null>(null);
  const [deletingItemId, setDeletingItemId] = useState<string | number | null>(null);
  const [isSubmitting, setIsSubmitting] = useState<boolean>(false);

  // Load field configuration schema
  const loadSchema = useCallback(async () => {
    setIsLoadingFields(true);
    try {
      const configs = await getFieldConfig(menu.SharePointList, menu.SharePointSite);
      setFieldConfigs(configs);
    } catch (err: any) {
      console.error('[DataTable] Error fetching field schema:', err);
      showToast('error', 'Schema Error', 'Failed to load field configurations.');
    } finally {
      setIsLoadingFields(false);
    }
  }, [menu, showToast]);

  // Load list items from Graph API / Mock
  const loadData = useCallback(async () => {
    setIsLoadingData(true);
    try {
      const queryParams = {
        top: pageSize,
        skip: (currentPage - 1) * pageSize,
        search: searchQuery ? searchQuery : undefined,
        orderby: `${sortField} ${sortDirection}`
      };

      const res = await getListItems(menu.SharePointSite, menu.SharePointList, queryParams);
      setItems(res.items);
      setTotalCount(res.totalCount || res.items.length);
    } catch (err: any) {
      console.error('[DataTable] Error fetching list items:', err);
      showToast('error', 'Data Fetch Failed', err.message || 'Unable to retrieve list records.');
    } finally {
      setIsLoadingData(false);
    }
  }, [menu, currentPage, pageSize, searchQuery, sortField, sortDirection, showToast]);

  useEffect(() => {
    loadSchema();
  }, [loadSchema]);

  useEffect(() => {
    loadData();
  }, [loadData]);

  // Visible columns sorted by DisplayOrder
  const visibleFields = fieldConfigs
    .filter((f) => f.Visible && (menu.ColumnsToDisplay.length === 0 || menu.ColumnsToDisplay.includes(f.FieldName)))
    .sort((a, b) => a.DisplayOrder - b.DisplayOrder);

  // Fallback visible fields if schema loading or default menu columns
  const effectiveVisibleFields = visibleFields.length > 0
    ? visibleFields
    : [
        { FieldName: 'Item', DisplayName: 'Item Name', DataType: 'text', Visible: true, Required: true, Editable: true, DisplayOrder: 1, Placeholder: '' },
        { FieldName: 'Quantity', DisplayName: 'Quantity', DataType: 'number', Visible: true, Required: true, Editable: true, DisplayOrder: 2, Placeholder: '' },
        { FieldName: 'Price', DisplayName: 'Price ($)', DataType: 'currency', Visible: true, Required: true, Editable: true, DisplayOrder: 3, Placeholder: '' }
      ] as FieldConfiguration[];

  // Sorting Handler
  const handleSort = (fieldName: string) => {
    if (sortField === fieldName) {
      setSortDirection(sortDirection === 'asc' ? 'desc' : 'asc');
    } else {
      setSortField(fieldName);
      setSortDirection('asc');
    }
  };

  // Create Item Handler
  const handleCreateSubmit = async (formData: Record<string, any>) => {
    setIsSubmitting(true);
    try {
      await createListItem(menu.SharePointSite, menu.SharePointList, formData);
      showToast('success', 'Record Created', `Successfully added new record to ${menu.MenuName}.`);
      setIsFormOpen(false);
      loadData();
    } catch (err: any) {
      showToast('error', 'Creation Failed', err.message || 'Could not save new record.');
    } finally {
      setIsSubmitting(false);
    }
  };

  // Milestone 6 Task 5: Update Item Handler with Optimistic Updates & Error Rollbacks
  const handleUpdateSubmit = async (formData: Record<string, any>) => {
    if (!selectedItem) return;
    const itemId = selectedItem.ID || selectedItem.id;
    const previousItems = [...items]; // Snapshot for rollback

    // 1. Optimistic Update: Update table UI immediately
    setItems((currentItems) =>
      currentItems.map((item) => {
        const currentId = item.ID || item.id;
        return currentId === itemId ? { ...item, ...formData } : item;
      })
    );

    setIsFormOpen(false);
    setSelectedItem(null);
    setIsSubmitting(true);

    try {
      // 2. Perform background Graph API request
      await updateListItem(menu.SharePointSite, menu.SharePointList, itemId, formData);
      showToast('success', 'Record Updated', `Row #${itemId} saved successfully.`);
      // Reload business list silently to synchronize server timestamps
      loadData();
    } catch (err: any) {
      // 3. Rollback logic if Microsoft Graph returns an error
      console.error('[DataTable] Graph API Update error. Executing state rollback:', err);
      setItems(previousItems);
      showToast(
        'error',
        'Update Failed',
        err.message || 'Unable to save item to SharePoint. Reverted changes.'
      );
    } finally {
      setIsSubmitting(false);
    }
  };

  // Milestone 6 Task 5: Delete Item Handler with Optimistic Updates & Error Rollbacks
  const handleConfirmDelete = async () => {
    if (!deletingItemId) return;
    const targetId = deletingItemId;
    const previousItems = [...items]; // Snapshot for rollback

    // 1. Optimistic Delete: Remove from UI immediately
    setItems((currentItems) =>
      currentItems.filter((item) => (item.ID || item.id) !== targetId)
    );
    setDeletingItemId(null);
    setIsSubmitting(true);

    try {
      // 2. Perform background Graph API request
      await deleteListItem(menu.SharePointSite, menu.SharePointList, targetId);
      showToast('success', 'Record Deleted', `Item #${targetId} was removed.`);
      loadData();
    } catch (err: any) {
      // 3. Rollback logic if Graph API call fails
      console.error('[DataTable] Delete failed. Executing state rollback:', err);
      setItems(previousItems);
      showToast(
        'error',
        'Delete Failed',
        err.message || 'Could not delete item from SharePoint. Reverted changes.'
      );
    } finally {
      setIsSubmitting(false);
    }
  };

  const totalPages = Math.ceil(totalCount / pageSize) || 1;
  const permissions = menu.CRUD_Permissions;

  return (
    <div className="space-y-6 animate-in fade-in duration-200">
      {/* Header Info Bar */}
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 pb-4 border-b border-slate-200 dark:border-slate-800">
        <div>
          <div className="flex items-center space-x-2">
            <div className="p-2 rounded-xl bg-teal-50 dark:bg-teal-950/60 text-teal-600 dark:text-teal-400">
              <DynamicIcon name={menu.MenuIcon} className="w-5 h-5" />
            </div>
            <h1 className="text-xl font-bold text-slate-900 dark:text-white">
              {menu.MenuName}
            </h1>
          </div>

          <div className="flex flex-wrap items-center gap-2 mt-2 text-xs text-slate-500 dark:text-slate-400">
            <span className="flex items-center space-x-1 font-medium text-slate-700 dark:text-slate-300">
              <Database className="w-3.5 h-3.5 text-teal-600" />
              <span className="truncate max-w-[200px]">{menu.SharePointSite}</span>
            </span>
            <span>•</span>
            <span className="bg-slate-100 dark:bg-slate-800 px-2 py-0.5 rounded text-slate-600 dark:text-slate-300">
              List: {menu.SharePointList}
            </span>

            {/* Permissions Status Pill */}
            <div className="flex items-center space-x-1.5 ml-2 pl-2 border-l border-slate-200 dark:border-slate-800">
              <span className="text-[11px] font-semibold text-slate-400 uppercase tracking-wider">
                CRUD:
              </span>
              <span className={`px-1.5 py-0.5 rounded text-[10px] font-bold uppercase ${permissions.View ? 'bg-emerald-100 dark:bg-emerald-950/60 text-emerald-700 dark:text-emerald-400' : 'bg-slate-100 dark:bg-slate-800 text-slate-400'}`}>
                View
              </span>
              <span className={`px-1.5 py-0.5 rounded text-[10px] font-bold uppercase ${permissions.Create ? 'bg-blue-100 dark:bg-blue-950/60 text-blue-700 dark:text-blue-400' : 'bg-slate-100 dark:bg-slate-800 text-slate-400 line-through opacity-60'}`}>
                Create
              </span>
              <span className={`px-1.5 py-0.5 rounded text-[10px] font-bold uppercase ${permissions.Edit ? 'bg-amber-100 dark:bg-amber-950/60 text-amber-700 dark:text-amber-400' : 'bg-slate-100 dark:bg-slate-800 text-slate-400 line-through opacity-60'}`}>
                Edit
              </span>
              <span className={`px-1.5 py-0.5 rounded text-[10px] font-bold uppercase ${permissions.Delete ? 'bg-rose-100 dark:bg-rose-950/60 text-rose-700 dark:text-rose-400' : 'bg-slate-100 dark:bg-slate-800 text-slate-400 line-through opacity-60'}`}>
                Delete
              </span>
            </div>
          </div>
        </div>

        {/* Action Controls */}
        <div className="flex items-center space-x-2">
          <button
            onClick={() => {
              loadSchema();
              loadData();
            }}
            className="p-2 rounded-lg border border-slate-200 dark:border-slate-700 text-slate-500 hover:text-slate-700 dark:hover:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
            title="Reload Data"
          >
            <RefreshCw className="w-4 h-4" />
          </button>

          {onEditMenuConfig && (
            <button
              onClick={onEditMenuConfig}
              className="px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
            >
              Configure Menu
            </button>
          )}

          {permissions.Create && (
            <button
              onClick={() => {
                setFormMode('create');
                setSelectedItem(null);
                setIsFormOpen(true);
              }}
              className="inline-flex items-center space-x-1.5 px-3.5 py-2 rounded-lg bg-teal-600 hover:bg-teal-700 text-white text-xs font-semibold shadow-xs transition-colors"
            >
              <Plus className="w-4 h-4" />
              <span>Add Record</span>
            </button>
          )}
        </div>
      </div>

      {/* Permission View Check */}
      {!permissions.View ? (
        <div className="p-8 text-center bg-amber-50 dark:bg-amber-950/30 rounded-xl border border-amber-200 dark:border-amber-900 text-amber-800 dark:text-amber-300 space-y-2">
          <Lock className="w-8 h-8 mx-auto text-amber-500" />
          <h3 className="font-semibold text-sm">View Access Restricted</h3>
          <p className="text-xs max-w-md mx-auto text-amber-700 dark:text-amber-400">
            View permission is disabled in this menu's SharePoint configuration list.
          </p>
        </div>
      ) : (
        <>
          {/* Search & Filter Bar */}
          <div className="flex flex-col sm:flex-row items-center justify-between gap-4">
            <div className="relative w-full sm:w-72">
              <Search className="w-4 h-4 absolute left-3 top-2.5 text-slate-400" />
              <input
                type="text"
                placeholder={`Search by ${menu.SearchColumn || 'Title'}...`}
                value={searchQuery}
                onChange={(e) => {
                  setSearchQuery(e.target.value);
                  setCurrentPage(1);
                }}
                className="w-full pl-9 pr-3.5 py-2 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500"
              />
            </div>

            <div className="text-xs text-slate-500 dark:text-slate-400 font-medium self-end sm:self-auto">
              Total records: <span className="font-bold text-slate-800 dark:text-slate-200">{totalCount}</span>
            </div>
          </div>

          {/* Table Container */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200 dark:border-slate-800 overflow-hidden shadow-2xs">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-slate-50 dark:bg-slate-800/60 border-b border-slate-200 dark:border-slate-800 text-slate-500 dark:text-slate-400 font-semibold uppercase tracking-wider text-[11px]">
                    {effectiveVisibleFields.map((field) => (
                      <th
                        key={field.FieldName}
                        onClick={() => handleSort(field.FieldName)}
                        className="px-4 py-3 cursor-pointer hover:text-slate-900 dark:hover:text-slate-200 transition-colors select-none"
                      >
                        <div className="flex items-center space-x-1">
                          <span>{field.DisplayName}</span>
                          <ArrowUpDown className="w-3 h-3 text-slate-400" />
                        </div>
                      </th>
                    ))}
                    <th className="px-4 py-3 text-right">Actions</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800/80">
                  {isLoadingData || isLoadingFields ? (
                    /* Loading Skeleton */
                    Array.from({ length: 4 }).map((_, idx) => (
                      <tr key={idx} className="animate-pulse">
                        {effectiveVisibleFields.map((f, i) => (
                          <td key={i} className="px-4 py-3.5">
                            <div className="h-4 bg-slate-200 dark:bg-slate-800 rounded w-24"></div>
                          </td>
                        ))}
                        <td className="px-4 py-3.5 text-right">
                          <div className="h-4 bg-slate-200 dark:bg-slate-800 rounded w-16 ml-auto"></div>
                        </td>
                      </tr>
                    ))
                  ) : items.length === 0 ? (
                    <tr>
                      <td
                        colSpan={effectiveVisibleFields.length + 1}
                        className="px-4 py-16 text-center text-slate-400 dark:text-slate-500"
                      >
                        <div className="max-w-sm mx-auto space-y-3">
                          <div className="w-12 h-12 mx-auto rounded-2xl bg-teal-50 dark:bg-teal-950/60 text-teal-600 dark:text-teal-400 flex items-center justify-center">
                            <Database className="w-6 h-6" />
                          </div>
                          <h3 className="text-sm font-bold text-slate-900 dark:text-white">
                            No Records Found
                          </h3>
                          <p className="text-xs text-slate-500 dark:text-slate-400">
                            {searchQuery
                              ? `No records found matching search query "${searchQuery}".`
                              : `No records exist in SharePoint list "${menu.SharePointList}". Click Add Record to create your first item.`}
                          </p>
                          {permissions.Create && !searchQuery && (
                            <div className="pt-2">
                              <button
                                onClick={() => {
                                  setFormMode('create');
                                  setSelectedItem(null);
                                  setIsFormOpen(true);
                                }}
                                className="inline-flex items-center space-x-1.5 px-3.5 py-2 rounded-xl bg-teal-600 hover:bg-teal-700 text-white text-xs font-semibold shadow-xs transition-colors"
                              >
                                <Plus className="w-4 h-4" />
                                <span>Add Record</span>
                              </button>
                            </div>
                          )}
                        </div>
                      </td>
                    </tr>
                  ) : (
                    items.map((item, idx) => {
                      const itemId = item.ID || item.id || idx;
                      return (
                        <tr
                          key={itemId}
                          className="hover:bg-slate-50/80 dark:hover:bg-slate-800/40 transition-colors"
                        >
                          {effectiveVisibleFields.map((field) => {
                            const val = item[field.FieldName] ?? item[field.DisplayName];
                            return (
                              <td key={field.FieldName} className="px-4 py-3 text-slate-700 dark:text-slate-200">
                                {field.DataType === 'dropdown' ? (
                                  <span className="inline-block px-2 py-0.5 rounded-full text-[11px] font-medium bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-300">
                                    {val || '-'}
                                  </span>
                                ) : field.DataType === 'currency' ? (
                                  <span className="font-semibold text-teal-700 dark:text-teal-400">
                                    ${typeof val === 'number' ? val.toFixed(2) : val || '0.00'}
                                  </span>
                                ) : (
                                  <span>{val !== undefined && val !== null ? String(val) : '-'}</span>
                                )}
                              </td>
                            );
                          })}

                          {/* Action Buttons */}
                          <td className="px-4 py-3 text-right space-x-1 whitespace-nowrap">
                            <button
                              onClick={() => setViewingItem(item)}
                              className="p-1.5 rounded-md text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
                              title="View Details"
                            >
                              <Eye className="w-3.5 h-3.5" />
                            </button>

                            {permissions.Edit ? (
                              <button
                                onClick={() => {
                                  setFormMode('edit');
                                  setSelectedItem(item);
                                  setIsFormOpen(true);
                                }}
                                className="p-1.5 rounded-md text-amber-600 hover:text-amber-700 hover:bg-amber-50 dark:hover:bg-amber-950/50 transition-colors"
                                title="Edit Record"
                              >
                                <Pencil className="w-3.5 h-3.5" />
                              </button>
                            ) : (
                              <button
                                disabled
                                className="p-1.5 text-slate-300 dark:text-slate-700 cursor-not-allowed"
                                title="Edit permission disabled"
                              >
                                <Pencil className="w-3.5 h-3.5" />
                              </button>
                            )}

                            {permissions.Delete ? (
                              <button
                                onClick={() => setDeletingItemId(itemId)}
                                className="p-1.5 rounded-md text-rose-600 hover:text-rose-700 hover:bg-rose-50 dark:hover:bg-rose-950/50 transition-colors"
                                title="Delete Record"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            ) : (
                              <button
                                disabled
                                className="p-1.5 text-slate-300 dark:text-slate-700 cursor-not-allowed"
                                title="Delete permission disabled"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            )}
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>

            {/* Pagination Controls */}
            <div className="px-4 py-3 border-t border-slate-100 dark:border-slate-800 flex items-center justify-between text-xs text-slate-500 dark:text-slate-400">
              <div>
                Page <span className="font-bold text-slate-800 dark:text-slate-200">{currentPage}</span> of{' '}
                <span className="font-bold text-slate-800 dark:text-slate-200">{totalPages}</span>
              </div>

              <div className="flex items-center space-x-2">
                <button
                  onClick={() => setCurrentPage((prev) => Math.max(prev - 1, 1))}
                  disabled={currentPage === 1}
                  className="p-1.5 rounded-lg border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-40 transition-colors"
                >
                  <ChevronLeft className="w-4 h-4" />
                </button>
                <button
                  onClick={() => setCurrentPage((prev) => Math.min(prev + 1, totalPages))}
                  disabled={currentPage >= totalPages}
                  className="p-1.5 rounded-lg border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-40 transition-colors"
                >
                  <ChevronRight className="w-4 h-4" />
                </button>
              </div>
            </div>
          </div>
        </>
      )}

      {/* Dynamic Form Engine Modal (Create & Edit) */}
      {isFormOpen && (
        <DynamicFormEngine
          title={formMode === 'create' ? `Add Record to ${menu.MenuName}` : `Edit Record #${selectedItem?.ID || selectedItem?.id}`}
          fieldConfigurations={effectiveVisibleFields}
          initialData={selectedItem}
          mode={formMode}
          onSubmit={formMode === 'create' ? handleCreateSubmit : handleUpdateSubmit}
          onClose={() => {
            setIsFormOpen(false);
            setSelectedItem(null);
          }}
          isSubmitting={isSubmitting}
        />
      )}

      {/* Delete Confirmation Modal */}
      {deletingItemId !== null && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-xs animate-in fade-in duration-150">
          <div className="w-full max-w-sm bg-white dark:bg-slate-900 rounded-2xl shadow-2xl border border-slate-200 dark:border-slate-800 p-6 relative space-y-4">
            <div className="w-12 h-12 rounded-xl bg-rose-50 dark:bg-rose-950/60 text-rose-600 dark:text-rose-400 flex items-center justify-center mx-auto">
              <AlertTriangle className="w-6 h-6" />
            </div>

            <div className="text-center">
              <h3 className="text-base font-bold text-slate-900 dark:text-white">
                Delete Record #{deletingItemId}?
              </h3>
              <p className="text-xs text-slate-500 dark:text-slate-400 mt-1">
                This will permanently remove the item from the SharePoint list. This action cannot be undone.
              </p>
            </div>

            <div className="flex items-center justify-end space-x-2 pt-2 border-t border-slate-100 dark:border-slate-800">
              <button
                onClick={() => setDeletingItemId(null)}
                disabled={isSubmitting}
                className="px-4 py-2 rounded-xl text-xs font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
              >
                Cancel
              </button>
              <button
                onClick={handleConfirmDelete}
                disabled={isSubmitting}
                className="inline-flex items-center space-x-1.5 px-4 py-2 rounded-xl text-xs font-semibold bg-rose-600 hover:bg-rose-700 text-white shadow-sm transition-all disabled:opacity-60"
              >
                {isSubmitting ? (
                  <>
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                    <span>Deleting...</span>
                  </>
                ) : (
                  <>
                    <Trash2 className="w-3.5 h-3.5" />
                    <span>Delete Record</span>
                  </>
                )}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* View Item Details Modal */}
      {viewingItem && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-xs animate-in fade-in duration-150">
          <div className="w-full max-w-md bg-white dark:bg-slate-900 rounded-2xl shadow-2xl border border-slate-200 dark:border-slate-800 p-6 relative">
            <button
              onClick={() => setViewingItem(null)}
              className="absolute top-4 right-4 p-1 rounded-lg text-slate-400 hover:text-slate-600 dark:hover:text-slate-200"
            >
              <X className="w-5 h-5" />
            </button>

            <h3 className="text-base font-bold text-slate-900 dark:text-white mb-4">
              SharePoint Record Details
            </h3>

            <div className="space-y-3 text-xs">
              {effectiveVisibleFields.map((field) => (
                <div key={field.FieldName} className="pb-2 border-b border-slate-100 dark:border-slate-800">
                  <span className="block text-[11px] font-semibold text-slate-400 uppercase tracking-wider mb-0.5">
                    {field.DisplayName}
                  </span>
                  <span className="text-slate-800 dark:text-slate-200 font-medium">
                    {viewingItem[field.FieldName] !== undefined && viewingItem[field.FieldName] !== null
                      ? String(viewingItem[field.FieldName])
                      : '-'}
                  </span>
                </div>
              ))}
            </div>

            <div className="flex justify-end pt-4">
              <button
                onClick={() => setViewingItem(null)}
                className="px-4 py-2 rounded-xl text-xs font-semibold bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 hover:bg-slate-200 transition-colors"
              >
                Close
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
