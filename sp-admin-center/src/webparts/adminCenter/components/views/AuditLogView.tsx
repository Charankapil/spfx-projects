import * as React from 'react';
import { AUDIT_SCOPE } from '../../services/PurviewAudit';
import styles from '../AdminCenter.module.scss';
import { AuditPanel } from '../shared/AuditPanel';
import { GraphGate } from '../shared/graph';
import { ViewHeader } from '../shared/ui';

/** SharePoint activity from the Microsoft Purview audit log. */
export const AuditLogView: React.FC = () => (
  <div className={styles.view}>
    <ViewHeader
      title="Audit log (SharePoint)"
      hint="Who viewed, downloaded, changed, deleted or shared what, from the Microsoft Purview audit log. Needs the AuditLogsQuery-SharePoint.Read.All permission and a Purview audit role (View-Only Audit Logs)."
    />
    <GraphGate scopes={[AUDIT_SCOPE]} feature="The audit log">
      <AuditPanel panel="log" presets={['files', 'sharing', 'external', 'permissions', 'all']} defaultPreset="files" />
    </GraphGate>
  </div>
);
