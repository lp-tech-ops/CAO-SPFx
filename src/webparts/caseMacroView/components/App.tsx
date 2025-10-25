import * as React from 'react';
import { LeftTree } from './LeftTree/LeftTree';
import { CenterGrid } from './CenterGrid/CenterGrid';
import { DetailsPane } from './RightPane/DetailsPane';
import { initializeFileTypeIcons } from '@fluentui/react-file-type-icons';
import { LoadingProvider } from './Loading/LoadingContext';
import { LoadingOverlay } from './Loading/LoadingOverlay';
import { installDebugControls } from '../utils/debugControls';
import { DebugDownload } from './Debug/DebugDownload';

export type SelectedContainer = {
  listId: string;
  name: string;
  serverRelativeUrl: string; // folder or document set URL
};

export const App: React.FC<{ context: any }> = ({ context }) => {
  const [selected, setSelected] = React.useState<SelectedContainer | null>(null);

  // Initialize Fluent UI file-type icons once
  React.useEffect(() => { initializeFileTypeIcons(undefined); }, []);

  // Install URL-flag diagnostics (no UI unless ?caseDebug=on)
  React.useEffect(() => { installDebugControls(); }, []);

  return (
    <LoadingProvider>
      <div
        style={{
          position: 'relative',
          height: '72vh',
          minHeight: 480,
          display: 'grid',
          gridTemplateColumns: '300px 1fr 420px',
          gap: 12,
          overflow: 'hidden',
          borderRadius: 6,
        }}
      >
        {/* Global loading overlay shared across left/middle actions */}
        <LoadingOverlay />

        {/* Left: libraries + person filter + tree */}
        <div style={{ minHeight: 0, overflow: 'hidden', display: 'flex', flexDirection: 'column' }}>
          <LeftTree
            context={context}
            onOpen={(container: SelectedContainer) => setSelected(container)}
          />
        </div>

        {/* Middle: items for the selected folder/doc set with view dropdown */}
        <div style={{ minHeight: 0, overflow: 'auto' }}>
          <CenterGrid
            context={context}
            container={selected}
            onClear={() => setSelected(null)}
          />
        </div>

        {/* Right: details panel (keep your existing implementation) */}
        <div style={{ minHeight: 0, overflow: 'auto' }}>
          <DetailsPane context={context} />
        </div>

        {/* Appears only when ?caseDebug=on (or session enabled) */}
        <DebugDownload />
      </div>
    </LoadingProvider>
  );
};