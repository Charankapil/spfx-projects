/** The site collection ReInherit is working on - any site in the tenant, not only the one hosting the page. */
export interface ITargetSite {
  /** Absolute URL of the site collection's root web. */
  url: string;
  serverRelativeUrl: string;
  title: string;
  /** Manage Permissions on the root web, or site collection admin. Restoring needs this. */
  canManage: boolean;
  isSiteAdmin: boolean;
}

/** A search hit or remembered site in the site switcher. */
export interface ISiteSuggestion {
  url: string;
  title: string;
}
