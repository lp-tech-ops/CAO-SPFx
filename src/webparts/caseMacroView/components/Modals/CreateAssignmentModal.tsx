import * as React from 'react';
import { Dialog, DialogType, DialogFooter, PrimaryButton, DefaultButton, TextField, Dropdown, IDropdownOption } from '@fluentui/react';
import { LibraryService } from '../../services/LibraryService';
import { NumberingService } from '../../services/NumberingService';
import { FolderTemplateService } from '../../services/FolderTemplateService';
import { LIBRARIES } from '../../config/libraries.config';
import { AssignmentType } from '../../config/folderTemplates.config';

export const CreateAssignmentModal: React.FC<{ isOpen:boolean; onDismiss:() => void; context:any }> = ({ isOpen, onDismiss, context }) => {
  const [name, setName] = React.useState('');
  const [type, setType] = React.useState<AssignmentType>('Litigation');
  const [libKey, setLibKey] = React.useState<string>(LIBRARIES[0]?.serverRelativeUrl || '');
  const [busy, setBusy] = React.useState(false);
  const libraryOptions: IDropdownOption[] = LIBRARIES.map(l => ({ key: l.serverRelativeUrl, text: l.name }));

  const create = async () => {
    setBusy(true);
    try {
      const lib = LIBRARIES.find(l => l.serverRelativeUrl === libKey)!;
      const docSet = await LibraryService.createDocumentSet(lib, name);
      const num = await NumberingService.assign(docSet);
      await FolderTemplateService.applyTemplate(docSet, type);
      alert(`Assignment created: ${num}`);
      onDismiss();
    } catch (e:any) {
      alert(`Failed: ${e?.message || e}`);
    } finally {
      setBusy(false);
    }
  };

  return (
    <Dialog hidden={!isOpen} onDismiss={onDismiss} dialogContentProps={{type:DialogType.largeHeader,title:'New Assignment'}} minWidth={600}>
      <TextField label="Assignment Name" required value={name} onChange={(_,v)=>setName(v||'')} />
      <Dropdown label="Library" options={libraryOptions} selectedKey={libKey} onChange={(_,o)=>setLibKey(String(o?.key))} />
      <Dropdown label="Assignment Type" options={[
        {key:'Litigation', text:'Litigation'},
        {key:'Non-Litigation', text:'Non-Litigation'},
        {key:'Board Report', text:'Board Report'}
      ]} selectedKey={type} onChange={(_,o)=>setType(o?.key as any)} />
      <DialogFooter>
        <PrimaryButton text={busy?'Creating...':'Create'} onClick={create} disabled={!name || busy} />
        <DefaultButton text="Cancel" onClick={onDismiss} disabled={busy} />
      </DialogFooter>
    </Dialog>
  );
};
