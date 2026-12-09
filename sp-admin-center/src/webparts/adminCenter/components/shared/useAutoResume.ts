import * as React from 'react';
import { SPClient } from '../../core/SPClient';
import { later } from '../../core/timer';
import { renewSilently, sessionOk } from '../../services/session';

const CHECK_EVERY_MS = 60000;

/**
 * While `waiting` is true (a scan was paused by a lost sign-in or connection, or was interrupted
 * by leaving the page), checks SharePoint every minute, tries to renew the sign-in silently, and
 * calls `resume` once SharePoint answers again.
 */
export function useAutoResume(client: SPClient, homeWebUrl: string, waiting: boolean, resume: () => void): void {
  const resumeRef = React.useRef(resume);
  resumeRef.current = resume;
  React.useEffect(() => {
    if (!waiting) {
      return undefined;
    }
    let alive = true;
    let cancel: (() => void) | undefined;
    const check = async (): Promise<void> => {
      try {
        let ok = await sessionOk(client, homeWebUrl);
        if (!ok && alive) {
          await renewSilently(homeWebUrl);
          ok = alive && (await sessionOk(client, homeWebUrl));
        }
        if (ok && alive) {
          resumeRef.current();
          return;
        }
      } catch {
        /* try again next minute */
      }
      if (alive) {
        cancel = later(() => {
          void check();
        }, CHECK_EVERY_MS);
      }
    };
    void check();
    return () => {
      alive = false;
      if (cancel) {
        cancel();
      }
    };
  }, [waiting, client, homeWebUrl]);
}
