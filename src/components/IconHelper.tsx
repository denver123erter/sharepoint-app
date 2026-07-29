import React from 'react';
import { 
  Package, 
  Folder, 
  List, 
  Users, 
  Database, 
  Layers, 
  ShoppingBag, 
  FileText, 
  Calendar, 
  CheckSquare, 
  Tag, 
  Briefcase, 
  Shield, 
  BarChart,
  LucideProps
} from 'lucide-react';
import { IconName } from '../types';

export const ICON_OPTIONS: { name: IconName; label: string }[] = [
  { name: 'Package', label: 'Package / Inventory' },
  { name: 'Folder', label: 'Folder' },
  { name: 'List', label: 'List' },
  { name: 'Users', label: 'People / Users' },
  { name: 'Database', label: 'Database' },
  { name: 'Layers', label: 'Layers' },
  { name: 'ShoppingBag', label: 'Vendor / Orders' },
  { name: 'FileText', label: 'Document' },
  { name: 'Calendar', label: 'Schedule' },
  { name: 'CheckSquare', label: 'Tasks' },
  { name: 'Tag', label: 'Tag' },
  { name: 'Briefcase', label: 'Projects' },
  { name: 'Shield', label: 'Security' },
  { name: 'BarChart', label: 'Analytics' },
];

interface DynamicIconProps extends LucideProps {
  name: IconName;
}

export const DynamicIcon: React.FC<DynamicIconProps> = ({ name, ...props }) => {
  switch (name) {
    case 'Package': return <Package {...props} />;
    case 'Folder': return <Folder {...props} />;
    case 'List': return <List {...props} />;
    case 'Users': return <Users {...props} />;
    case 'Database': return <Database {...props} />;
    case 'Layers': return <Layers {...props} />;
    case 'ShoppingBag': return <ShoppingBag {...props} />;
    case 'FileText': return <FileText {...props} />;
    case 'Calendar': return <Calendar {...props} />;
    case 'CheckSquare': return <CheckSquare {...props} />;
    case 'Tag': return <Tag {...props} />;
    case 'Briefcase': return <Briefcase {...props} />;
    case 'Shield': return <Shield {...props} />;
    case 'BarChart': return <BarChart {...props} />;
    default: return <Folder {...props} />;
  }
};
