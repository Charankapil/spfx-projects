import { CancelledError, HttpError, SPClient, trimSlash } from '../core/SPClient';
import { sleep } from '../core/timer';

/**
 * Telling "you cannot open this site" from "your sign-in expired / the connection dropped":
 * both can look the same on one site, so the home site (always open to you) is asked.
 */
export async function sessionOk(client: SPClient, homeWebUrl: string): Promise<boolean> {
  try {
    await client.get(`${trimSlash(homeWebUrl)}/_api/web/currentuser?$select=Id`, { cacheTtlMs: 0 });
    return true;
  } catch (e) {
    if (e instanceof CancelledError) {
      throw e;
    }
    return false;
  }
}

/** Errors that may mean the sign-in expired or the connection is down (not a problem of that one site). */
export function maybeSessionError(e: unknown): boolean {
  if (e instanceof HttpError) {
    return e.status === 401 || e.status === 403;
  }
  // A login redirect fails as a network error (TypeError) or returns a sign-in page instead of JSON (SyntaxError).
  return !(e instanceof CancelledError);
}

/** true when the error is a lost sign-in or connection: the site should stay to do, not count as failed. */
export async function lostSession(client: SPClient, homeWebUrl: string, e: unknown): Promise<boolean> {
  return maybeSessionError(e) && !(await sessionOk(client, homeWebUrl));
}

/**
 * Tries to renew the SharePoint sign-in without any prompt: loads a SharePoint page in a hidden
 * frame, which renews the cookie when your Microsoft 365 sign-in is still valid (single sign-on).
 * Does nothing harmful when it cannot (the frame just fails to load).
 */
export async function renewSilently(homeWebUrl: string, timeoutMs = 30000): Promise<void> {
  if (typeof document === 'undefined') {
    return;
  }
  await new Promise<void>((resolve) => {
    const f = document.createElement('iframe');
    f.style.display = 'none';
    f.setAttribute('aria-hidden', 'true');
    f.src = `${trimSlash(homeWebUrl)}/_layouts/15/blank.htm?renew=${Date.now()}`;
    let finished = false;
    const done = (): void => {
      if (!finished) {
        finished = true;
        setTimeout(() => f.remove(), 1000);
        resolve();
      }
    };
    f.onload = done;
    f.onerror = done;
    document.body.appendChild(f);
    sleep(timeoutMs).then(done);
  });
}

export const SESSION_PAUSE =
  'Paused: SharePoint stopped answering (your sign-in expired or the connection dropped). Nothing is lost, and the site in progress will be done again. This page checks every minute and carries on by itself as soon as SharePoint answers; if it does not, sign in to SharePoint again (in this or another tab).';
