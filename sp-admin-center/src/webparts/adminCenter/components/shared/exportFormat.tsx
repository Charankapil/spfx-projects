import * as React from 'react';
import { Dropdown } from '@fluentui/react';
import { FileFormat } from '../../services/exportTable';
import { PeopleFormat } from '../../services/siteGroupsExport';

const KEY = 'spAdminCenter.exportFormat.v1';

function load(): { file: FileFormat; people: PeopleFormat } {
  try {
    const v = JSON.parse(window.localStorage.getItem(KEY) || '{}');
    return { file: v.file === 'xlsx' ? 'xlsx' : 'csv', people: v.people === 'name' ? 'name' : 'email' };
  } catch {
    return { file: 'csv', people: 'email' };
  }
}

/** File type and how people are written, remembered in this browser. */
export function useExportFormat(): { file: FileFormat; people: PeopleFormat; render: (disabled: boolean) => React.ReactElement } {
  const [f, setF] = React.useState(load);
  const update = (v: Partial<{ file: FileFormat; people: PeopleFormat }>): void => {
    const next = { ...f, ...v };
    setF(next);
    try {
      window.localStorage.setItem(KEY, JSON.stringify(next));
    } catch {
      /* not remembered */
    }
  };
  const render = (disabled: boolean): React.ReactElement => (
    <>
      <Dropdown
        label="File"
        selectedKey={f.file}
        onChange={(_, o) => o && update({ file: o.key as FileFormat })}
        options={[
          { key: 'csv', text: 'CSV (.csv)' },
          { key: 'xlsx', text: 'Excel workbook (.xlsx)' }
        ]}
        disabled={disabled}
        styles={{ root: { width: 190 } }}
      />
      <Dropdown
        label="Owners and members as"
        selectedKey={f.people}
        onChange={(_, o) => o && update({ people: o.key as PeopleFormat })}
        options={[
          { key: 'email', text: 'E-mail addresses only (a@x.com; b@x.com)' },
          { key: 'name', text: 'Name and e-mail (Ann <a@x.com>; …)' }
        ]}
        disabled={disabled}
        styles={{ root: { width: 300 } }}
      />
    </>
  );
  return { file: f.file, people: f.people, render };
}
