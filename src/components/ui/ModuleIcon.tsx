import {
  LayoutDashboard,
  Sparkles,
  ClipboardList,
  RefreshCw,
  GitCompareArrows,
  Languages,
  Wifi,
  DraftingCompass,
  HardDrive,
  CheckSquare,
  Table2,
  CalendarCheck2,
  Calculator,
  BookUser,
  Settings,
} from 'lucide-react';
import type { ModuleConfig } from '../../data/modules';

export function ModuleIcon({
  name,
  className = 'w-5 h-5',
}: {
  name: ModuleConfig['iconName'];
  className?: string;
}) {
  switch (name) {
    case 'LayoutDashboard':
      return <LayoutDashboard className={className} />;
    case 'Sparkles':
      return <Sparkles className={className} />;
    case 'ClipboardList':
      return <ClipboardList className={className} />;
    case 'RefreshCw':
      return <RefreshCw className={className} />;
    case 'GitCompareArrows':
      return <GitCompareArrows className={className} />;
    case 'Languages':
      return <Languages className={className} />;
    case 'Wifi':
      return <Wifi className={className} />;
    case 'DraftingCompass':
      return <DraftingCompass className={className} />;
    case 'HardDrive':
      return <HardDrive className={className} />;
    case 'CheckSquare':
      return <CheckSquare className={className} />;
    case 'Table2':
      return <Table2 className={className} />;
    case 'CalendarCheck2':
      return <CalendarCheck2 className={className} />;
    case 'Calculator':
      return <Calculator className={className} />;
    case 'BookUser':
      return <BookUser className={className} />;
    case 'Settings':
      return <Settings className={className} />;
  }
}
