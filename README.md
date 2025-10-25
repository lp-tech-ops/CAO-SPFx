# CAO Case Management – MacroView Replacement (SPFx WebPart)

This package contains a ready-to-drop-in **SPFx 1.18.2 + React 17** source bundle with:
- MacroView-like tri-pane shell (left tree, item grid, right details)
- **Create Assignment** (Document Set) + **Case Numbering** (`CAODOC-<group>-<seq>`) + **Folder Templates**
- Config seeded from your CSV annexes

## Quick start
1. Create an SPFx 1.18 project (React). Then copy this `src/` and root files over your scaffold.
2. Ensure Node 18 LTS (e.g., 18.17–18.20). Avoid Node 20+.
3. Run:
   ```bash
   npm install
   gulp serve
   ```

## Notable files
- `src/WebPart.tsx` – web part entry (calls `setupSP`)
- `src/services/*` – PnP v3-compatible services
- `src/config/*` – libraries/columns/numbering/templates

If your Document Libraries use non-default Doc Set CT, adapt `LibraryService.createDocumentSet` to specify the CT explicitly.
