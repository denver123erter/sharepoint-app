import React, { useState, useEffect } from 'react';
import { FieldConfiguration, SharePointDataType } from '../types/sharepoint';
import { X, Save, AlertCircle, Loader2 } from 'lucide-react';

interface DynamicFormEngineProps {
  title: string;
  fieldConfigurations: FieldConfiguration[];
  initialData?: Record<string, any> | null;
  mode: 'create' | 'edit';
  onSubmit: (formData: Record<string, any>) => Promise<void>;
  onClose: () => void;
  isSubmitting?: boolean;
}

export const DynamicFormEngine: React.FC<DynamicFormEngineProps> = ({
  title,
  fieldConfigurations,
  initialData,
  mode,
  onSubmit,
  onClose,
  isSubmitting = false,
}) => {
  const [formData, setFormData] = useState<Record<string, any>>({});
  const [errors, setErrors] = useState<Record<string, string>>({});

  // Sort fields by DisplayOrder
  const sortedFields = [...fieldConfigurations].sort((a, b) => a.DisplayOrder - b.DisplayOrder);

  // Initialize form state
  useEffect(() => {
    const initialValues: Record<string, any> = {};
    sortedFields.forEach((field) => {
      const fieldKey = field.FieldName;
      if (initialData && initialData[fieldKey] !== undefined) {
        initialValues[fieldKey] = initialData[fieldKey];
      } else {
        // Default values per type
        switch (field.DataType) {
          case 'number':
          case 'currency':
            initialValues[fieldKey] = 0;
            break;
          case 'boolean':
            initialValues[fieldKey] = false;
            break;
          case 'dropdown':
            initialValues[fieldKey] = field.Options && field.Options.length > 0 ? field.Options[0] : '';
            break;
          case 'date':
            initialValues[fieldKey] = new Date().toISOString().split('T')[0];
            break;
          default:
            initialValues[fieldKey] = '';
            break;
        }
      }
    });
    setFormData(initialValues);
  }, [fieldConfigurations, initialData]);

  const handleChange = (fieldName: string, value: any) => {
    setFormData((prev) => ({ ...prev, [fieldName]: value }));
    if (errors[fieldName]) {
      setErrors((prev) => {
        const next = { ...prev };
        delete next[fieldName];
        return next;
      });
    }
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const newErrors: Record<string, string> = {};

    // Validate required fields and formats
    sortedFields.forEach((field) => {
      if (!field.Visible) return;
      const val = formData[field.FieldName];

      // Required check
      if (field.Required) {
        if (val === undefined || val === null || val === '') {
          newErrors[field.FieldName] = `${field.DisplayName} is required.`;
          return;
        }
      }

      // Email format validation
      if (val && typeof val === 'string' && (field.FieldName.toLowerCase().includes('email') || field.DisplayName.toLowerCase().includes('email'))) {
        const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
        if (!emailRegex.test(val.trim())) {
          newErrors[field.FieldName] = `Please enter a valid email address.`;
          return;
        }
      }

      // URL format validation
      if (val && typeof val === 'string' && field.DataType === 'url') {
        const urlRegex = /^(https?:\/\/)?([\da-z.-]+)\.([a-z.]{2,6})([/\w .-]*)*\/?$/;
        if (!urlRegex.test(val.trim())) {
          newErrors[field.FieldName] = `Please enter a valid URL (e.g. https://example.com).`;
          return;
        }
      }

      // Number range / sanity check
      if (val !== undefined && (field.DataType === 'number' || field.DataType === 'currency')) {
        const numVal = Number(val);
        if (isNaN(numVal)) {
          newErrors[field.FieldName] = `${field.DisplayName} must be a valid number.`;
          return;
        }
        if (numVal < 0 && !field.FieldName.toLowerCase().includes('delta')) {
          newErrors[field.FieldName] = `${field.DisplayName} cannot be negative.`;
          return;
        }
      }
    });

    if (Object.keys(newErrors).length > 0) {
      setErrors(newErrors);
      return;
    }

    await onSubmit(formData);
  };

  const renderFieldControl = (field: FieldConfiguration) => {
    const fieldKey = field.FieldName;
    const value = formData[fieldKey] ?? '';
    const isReadOnly = mode === 'edit' && !field.Editable;

    switch (field.DataType) {
      case 'note':
        return (
          <textarea
            value={value}
            disabled={isReadOnly}
            onChange={(e) => handleChange(fieldKey, e.target.value)}
            placeholder={field.Placeholder || `Enter ${field.DisplayName}`}
            rows={3}
            className="w-full px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500 disabled:opacity-60 disabled:bg-slate-100 dark:disabled:bg-slate-900"
          />
        );

      case 'number':
        return (
          <input
            type="number"
            value={value}
            disabled={isReadOnly}
            onChange={(e) => handleChange(fieldKey, parseFloat(e.target.value) || 0)}
            placeholder={field.Placeholder || '0'}
            className="w-full px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500 disabled:opacity-60 disabled:bg-slate-100 dark:disabled:bg-slate-900"
          />
        );

      case 'currency':
        return (
          <div className="relative">
            <span className="absolute left-3 top-2.5 text-xs text-slate-400 font-bold">$</span>
            <input
              type="number"
              step="0.01"
              value={value}
              disabled={isReadOnly}
              onChange={(e) => handleChange(fieldKey, parseFloat(e.target.value) || 0)}
              placeholder={field.Placeholder || '0.00'}
              className="w-full pl-7 pr-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500 disabled:opacity-60 disabled:bg-slate-100 dark:disabled:bg-slate-900"
            />
          </div>
        );

      case 'dropdown':
        const options = field.Options || ['Default'];
        return (
          <select
            value={value}
            disabled={isReadOnly}
            onChange={(e) => handleChange(fieldKey, e.target.value)}
            className="w-full px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500 disabled:opacity-60 disabled:bg-slate-100 dark:disabled:bg-slate-900"
          >
            {options.map((opt) => (
              <option key={opt} value={opt}>
                {opt}
              </option>
            ))}
          </select>
        );

      case 'date':
        return (
          <input
            type="date"
            value={value}
            disabled={isReadOnly}
            onChange={(e) => handleChange(fieldKey, e.target.value)}
            className="w-full px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500 disabled:opacity-60 disabled:bg-slate-100 dark:disabled:bg-slate-900"
          />
        );

      case 'boolean':
        return (
          <label className="inline-flex items-center space-x-2 cursor-pointer mt-1">
            <input
              type="checkbox"
              checked={Boolean(value)}
              disabled={isReadOnly}
              onChange={(e) => handleChange(fieldKey, e.target.checked)}
              className="w-4 h-4 text-teal-600 rounded focus:ring-teal-500 border-slate-300 dark:border-slate-700"
            />
            <span className="text-xs text-slate-700 dark:text-slate-300">
              {field.DisplayName} (Active / Enabled)
            </span>
          </label>
        );

      case 'person':
        return (
          <input
            type="text"
            value={value}
            disabled={isReadOnly}
            onChange={(e) => handleChange(fieldKey, e.target.value)}
            placeholder={field.Placeholder || 'e.g. Alex Rivera'}
            className="w-full px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500 disabled:opacity-60 disabled:bg-slate-100 dark:disabled:bg-slate-900"
          />
        );

      case 'url':
        return (
          <input
            type="url"
            value={value}
            disabled={isReadOnly}
            onChange={(e) => handleChange(fieldKey, e.target.value)}
            placeholder={field.Placeholder || 'https://'}
            className="w-full px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500 disabled:opacity-60 disabled:bg-slate-100 dark:disabled:bg-slate-900"
          />
        );

      case 'text':
      default:
        return (
          <input
            type="text"
            value={value}
            disabled={isReadOnly}
            onChange={(e) => handleChange(fieldKey, e.target.value)}
            placeholder={field.Placeholder || `Enter ${field.DisplayName}`}
            className="w-full px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-900 dark:text-white text-xs focus:outline-none focus:ring-2 focus:ring-teal-500 disabled:opacity-60 disabled:bg-slate-100 dark:disabled:bg-slate-900"
          />
        );
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-xs animate-in fade-in duration-150">
      <div className="w-full max-w-lg bg-white dark:bg-slate-900 rounded-2xl shadow-2xl border border-slate-200 dark:border-slate-800 p-6 relative">
        {/* Modal Header */}
        <div className="flex items-center justify-between pb-4 mb-4 border-b border-slate-100 dark:border-slate-800">
          <div>
            <h3 className="text-base font-bold text-slate-900 dark:text-white">
              {title}
            </h3>
            <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
              {mode === 'create' ? 'Add new entry using field schema' : 'Update record details'}
            </p>
          </div>

          <button
            onClick={onClose}
            disabled={isSubmitting}
            className="p-1 rounded-lg text-slate-400 hover:text-slate-600 dark:hover:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Dynamic Form Body */}
        <form onSubmit={handleSubmit} className="space-y-4">
          <div className="max-h-[60vh] overflow-y-auto space-y-3.5 pr-1.5">
            {sortedFields.map((field) => {
              if (!field.Visible) return null;
              const hasError = Boolean(errors[field.FieldName]);

              return (
                <div key={field.FieldName} className="space-y-1">
                  <div className="flex items-center justify-between">
                    <label className="block text-xs font-semibold text-slate-700 dark:text-slate-300">
                      {field.DisplayName}
                      {field.Required && <span className="text-rose-500 ml-1">*</span>}
                    </label>
                    <span className="text-[10px] text-slate-400 font-mono">
                      [{field.DataType}]
                    </span>
                  </div>

                  {renderFieldControl(field)}

                  {hasError && (
                    <div className="flex items-center space-x-1 text-[11px] text-rose-500 mt-1">
                      <AlertCircle className="w-3.5 h-3.5" />
                      <span>{errors[field.FieldName]}</span>
                    </div>
                  )}
                </div>
              );
            })}
          </div>

          {/* Form Actions Footer */}
          <div className="flex items-center justify-end space-x-2 pt-4 border-t border-slate-100 dark:border-slate-800">
            <button
              type="button"
              onClick={onClose}
              disabled={isSubmitting}
              className="px-4 py-2 rounded-xl text-xs font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
            >
              Cancel
            </button>
            <button
              type="submit"
              disabled={isSubmitting}
              className="inline-flex items-center space-x-1.5 px-4 py-2 rounded-xl text-xs font-semibold bg-teal-600 hover:bg-teal-700 text-white shadow-sm transition-all disabled:opacity-60"
            >
              {isSubmitting ? (
                <>
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  <span>Saving...</span>
                </>
              ) : (
                <>
                  <Save className="w-3.5 h-3.5" />
                  <span>{mode === 'create' ? 'Create Record' : 'Save Changes'}</span>
                </>
              )}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
