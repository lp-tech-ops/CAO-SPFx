import * as React from 'react';
import { PrimaryButton } from '@fluentui/react';
import {
  PeoplePicker,
  PrincipalType,
  IPeoplePickerUserItem,
} from '@pnp/spfx-controls-react/lib/PeoplePicker';

import { TreeService, LibraryNode, ChildNode } from '../../services/TreeService';
import { getSP } from '../../utils/spfx';
import { FileGlyph, FolderIcon, DocSetIcon } from '../Icons/FileIcons';
import { useLoading } from '../Loading/LoadingContext';
import type { SelectedContainer } from '../App';

type Props = {
  context: any;
  onOpen?: (target: SelectedContainer) => void;
};

const MANAGED_BY_DISPLAY = 'Assignment Managed By';
const MANAGED_BY_INTERNAL = 'mvManagedBy';
const MANAGED_BY_ID = `${MANAGED_BY_INTERNAL}Id`;

export const LeftTree: React.FC<Props> = ({ context, onOpen }) => {
  const { start: showBusy, stop: hideBusy } = useLoading();

  const [libs, setLibs] = React.useState<LibraryNode[]>([]);
  const [filteredLibs, setFilteredLibs] = React.useState<LibraryNode[]>([]);
  const [expanded, setExpanded] = React.useState<Record<string, boolean>>({});
  const [childrenByList, setChildrenByList] = React.useState<Record<string, ChildNode[]>>({});
  const [loadingList, setLoadingList] = React.useState<string | null>(null);

  const [selectedUserId, setSelectedUserId] = React.useState<number | null>(null);
  const [filtering, setFiltering] = React.useState(false);
  const [error, setError] = React.useState<string | null>(null);

  React.useEffect(() => {
    (async () => {
      try {
        setError(null);
        showBusy('Loading libraries…');
        const found = await TreeService.getLibraries();
        setLibs(found);
        setFilteredLibs(found);
      } catch (e: any) {
        setError(e?.message || String(e));
      } finally {
        hideBusy();
      }
    })();
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  const onPersonChange = async (items: IPeoplePickerUserItem[]) => {
    try {
      if (!items || items.length === 0) { clearFilter(); return; }
      const picked = items[0];
      const login =
        picked.loginName ||
        (typeof picked.id === 'string' ? picked.id : undefined) ||
        picked.secondaryText || picked.text;
      if (!login) { clearFilter(); return; }
      const sp = getSP();
      const ensured: any = await (sp.web as any).ensureUser(login);
      const userId: number = ensured?.data?.Id;
      if (!userId) { setError('Could not resolve user.'); return; }
      setSelectedUserId(userId);
    } catch (e: any) {
      setError(`Failed to resolve user: ${e?.message || e}`);
    }
  };

  React.useEffect(() => {
    (async () => {
      if (selectedUserId == null) { setFilteredLibs(libs); return; }
      setFiltering(true);
      setExpanded({});
      setChildrenByList({});
      showBusy('Filtering by person…');
      try {
        const out: LibraryNode[] = [];
        for (const lib of libs) {
          if (await TreeService.hasAnyMatchAtRoot(lib, selectedUserId)) out.push(lib);
        }
        setFilteredLibs(out);
      } catch (e: any) {
        setError(e?.message || String(e));
      } finally {
        setFiltering(false);
        hideBusy();
      }
    })();
  }, [selectedUserId, libs]); // eslint-disable-line react-hooks/exhaustive-deps

  const toggle = async (lib: LibraryNode) => {
    const isOpen = !!expanded[lib.listId];
    if (isOpen) { setExpanded(prev => ({ ...prev, [lib.listId]: false })); return; }
    setExpanded(prev => ({ ...prev, [lib.listId]: true }));
    const key = lib.listId;
    if (!childrenByList[key]) {
      setLoadingList(key);
      try {
        const kids = selectedUserId == null
          ? await TreeService.getChildren(lib)
          : await TreeService.getChildrenFiltered(lib, selectedUserId);
        setChildrenByList(prev => ({ ...prev, [key]: kids }));
      } catch (e: any) {
        setError(e?.message || String(e));
      } finally {
        setLoadingList(null);
      }
    }
  };

  const clearFilter = () => {
    setSelectedUserId(null);
    setFilteredLibs(libs);
    setChildrenByList({});
    setExpanded({});
  };

  // NEW: click handler to open a container in the center grid
  const openChild = (lib: LibraryNode, child: ChildNode) => {
    if (!onOpen) return;
    if (child.kind === 'file') return; // only folders/doc sets are openable as containers
    onOpen({
      listId: lib.listId,
      name: child.name,
      serverRelativeUrl: child.serverRelativeUrl,
    });
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', minHeight: 0 }}>
      <h3 style={{ margin: 0, paddingBottom: 6 }}>Libraries</h3>

      <div style={{ marginBottom: 8 }}>
        <PeoplePicker
          context={context}
          webAbsoluteUrl={context?.pageContext?.web?.absoluteUrl}
          titleText={`Filter by “${MANAGED_BY_DISPLAY}”`}
          placeholder="Type a name or email…"
          personSelectionLimit={1}
          principalTypes={[PrincipalType.User]}
          ensureUser={true}
          onChange={onPersonChange}
          resolveDelay={200}
          required={false}
          showHiddenInUI={false}
        />
        {selectedUserId != null && (
          <div style={{ fontSize: 12, opacity: 0.7, marginTop: 4 }}>
            Showing items where <code>{MANAGED_BY_INTERNAL}</code> (<code>{MANAGED_BY_ID}</code>) matches the selected user.
            &nbsp; <a href="#" onClick={(e) => { e.preventDefault(); clearFilter(); }}>Clear</a>
          </div>
        )}
      </div>

      {error && <div style={{ color: 'crimson', marginBottom: 8 }}>Error: {error}</div>}

      <div style={{ flex: '1 1 auto', minHeight: 0, overflowY: 'auto', paddingRight: 4 }}>
        {filtering && <div>Applying filter…</div>}
        {filteredLibs.length === 0 && !filtering && <div>No libraries match the selected user.</div>}

        <ul style={{ listStyle: 'none', paddingLeft: 0, margin: 0 }}>
          {filteredLibs.map(lib => {
            const isOpen = !!expanded[lib.listId];
            const isLoading = loadingList === lib.listId;
            const children = childrenByList[lib.listId] || [];

            return (
              <li key={lib.listId} style={{ marginBottom: 6 }}>
                <div
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    gap: 6,
                    whiteSpace: 'nowrap',
                    overflow: 'hidden',
                    textOverflow: 'ellipsis'
                  }}
                  title={lib.serverRelativeUrl}
                >
                  <button onClick={() => toggle(lib)} aria-expanded={isOpen} style={{ cursor: 'pointer' }} title={isOpen ? 'Collapse' : 'Expand'}>
                    {isOpen ? '▾' : '▸'}
                  </button>
                  <span style={{ fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis' }}>
                    {lib.title}
                  </span>
                </div>

                {isOpen && (
                  <div style={{ marginLeft: 18, marginTop: 4 }}>
                    {isLoading && <div>Loading items…</div>}
                    {!isLoading && children.length === 0 && (
                      <div style={{ opacity: 0.7 }}>
                        {selectedUserId == null ? 'No items at root.' : 'No items at root for the selected user.'}
                      </div>
                    )}
                    {!isLoading && children.length > 0 && (
                      <ul style={{ listStyle: 'none', paddingLeft: 0 }}>
                        {children.map(child => (
                          <li key={child.id} style={{ marginBottom: 4, display: 'flex', alignItems: 'center', gap: 8 }}>
                            {child.kind === 'docset' && <DocSetIcon />}
                            {child.kind === 'folder' && <FolderIcon />}
                            {child.kind === 'file'   && <FileGlyph name={child.name} />}
                            <span
                              title={child.serverRelativeUrl}
                              style={{ whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis', display: 'inline-block', maxWidth: '100%', cursor: (child.kind === 'file' ? 'default' : 'pointer') }}
                              onClick={() => (child.kind === 'file' ? undefined : openChild(lib, child))}
                            >
                              {child.name}
                            </span>
                          </li>
                        ))}
                      </ul>
                    )}
                  </div>
                )}
              </li>
            );
          })}
        </ul>
      </div>

      <div style={{ marginTop: 8, display: 'flex', gap: 8 }}>
        <PrimaryButton
          text="Refresh"
          onClick={async () => {
            setError(null);
            setExpanded({});
            setChildrenByList({});
            try {
              showBusy('Refreshing…');
              const found = await TreeService.getLibraries();
              setLibs(found);
              if (selectedUserId == null) setFilteredLibs(found);
              else {
                const out: LibraryNode[] = [];
                for (const lib of found) {
                  if (await TreeService.hasAnyMatchAtRoot(lib, selectedUserId)) out.push(lib);
                }
                setFilteredLibs(out);
              }
            } catch (e: any) {
              setError(e?.message || String(e));
            } finally {
              hideBusy();
            }
          }}
        />
      </div>
    </div>
  );
};
