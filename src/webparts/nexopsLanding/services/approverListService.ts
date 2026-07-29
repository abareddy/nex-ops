import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

// Lives on the webpart's own host site (NOT the LISTSHUB site used for Data Center Portfolio) —
// ApproverList maps each Data Center Code (e.g. "AUH01") to its Process Owner and Functional Head.
const LIST_TITLE = 'ApproverList';

export interface IDcApproverInfo {
  manager: string;
  functionalHead: string;
  /** ApproverList's "DO_Designation" column — the Manager (Process Owner)'s designation, shown
   * in brackets next to their name. */
  managerDesignation: string;
  /** Functional Head's job title, looked up live from the SharePoint User Profile service
   * (Azure AD-synced) by email — unlike Manager's designation, there's no static list column
   * for this, so it's fetched on demand instead. */
  functionalHeadDesignation: string;
}

type SpListItem = Record<string, unknown>;
type SpPerson = { Title?: string; EMail?: string };

const fetchJson = async (context: WebPartContext, url: string): Promise<unknown> => {
  const res: SPHttpClientResponse = await context.spHttpClient.get(
    url,
    SPHttpClient.configurations.v1,
    { headers: { Accept: 'application/json;odata=nometadata' } }
  );
  if (!res.ok) throw new Error(`SP fetch failed: ${res.status} ${url}`);
  return res.json();
};

const namesFromPeopleField = (raw: unknown): string => {
  const arr = Array.isArray(raw) ? (raw as SpPerson[]) : (raw ? [raw as SpPerson] : []);
  const names = arr.map((p) => (p && (p.Title || p.EMail)) || '').filter(Boolean);
  return names.join(', ');
};

/** First person's email in a (possibly multi-value) People field — designation lookup only
 * needs one, matching how this field is used in practice (a single Functional Head). */
const firstEmailFromPeopleField = (raw: unknown): string => {
  const arr = Array.isArray(raw) ? (raw as SpPerson[]) : (raw ? [raw as SpPerson] : []);
  return (arr[0]?.EMail || '').trim();
};

/** Job Title from the SharePoint User Profile service (synced from Azure AD) for a given email.
 * Tries the standard AAD claims login format first (works for regular member accounts on this
 * tenant); falls back to resolving the login via the site's user list if that fails (e.g. guest
 * accounts on a different claims provider). Returns '' rather than throwing on any failure —
 * this is a "nice to have" label, not something that should ever break the approver display —
 * but logs why, since a silent '' here is otherwise impossible to debug from the UI alone. */
const fetchJobTitleByEmail = async (context: WebPartContext, baseUrl: string, email: string): Promise<string> => {
  if (!email) return '';

  // No $select here — GetPropertiesFor has been unreliable with $select on some tenants
  // (silently 400s), so the full PersonProperties object is fetched and Title picked off it.
  const tryAccountName = async (accountName: string): Promise<string> => {
    const url = `${baseUrl}/_api/SP.UserProfiles.PeopleManager/GetPropertiesFor(accountName=@v)?@v='${encodeURIComponent(accountName)}'`;
    const data = await fetchJson(context, url) as { Title?: string };
    return (data?.Title || '').trim();
  };

  try {
    const title = await tryAccountName(`i:0#.f|membership|${email.toLowerCase()}`);
    if (title) return title;
  } catch (err) {
    console.warn('Functional Head job title lookup (claims login) failed:', email, err);
  }

  try {
    const usersUrl = `${baseUrl}/_api/web/siteusers?$select=LoginName&$top=1&$filter=Email eq '${email.replace(/'/g, "''")}'`;
    const usersData = await fetchJson(context, usersUrl) as { value?: { LoginName?: string }[] };
    const loginName = usersData?.value?.[0]?.LoginName;
    if (loginName) return await tryAccountName(loginName);
    console.warn('Functional Head job title lookup: no site user found for email', email);
  } catch (err) {
    console.warn('Functional Head job title lookup (siteusers fallback) failed:', email, err);
  }

  return '';
};

const EMPTY_INFO: IDcApproverInfo = { manager: '', functionalHead: '', managerDesignation: '', functionalHeadDesignation: '' };

/** Looks up the ApproverList row for a Data Center code (e.g. "AUH01") and returns its Process
 * Owner (shown to users as "Manager") and Functional Head for display on the landing page. */
export const fetchDcApproverInfo = async (
  context: WebPartContext,
  siteUrlOverride: string | undefined,
  dataCenterCode: string
): Promise<IDcApproverInfo> => {
  if (!dataCenterCode) return EMPTY_INFO;

  const baseUrl = ((siteUrlOverride && siteUrlOverride.trim()) || context.pageContext.web.absoluteUrl).replace(/\/$/, '');
  let listPath = `/Lists/${LIST_TITLE}`;
  try {
    const pathname = new URL(baseUrl).pathname.replace(/\/$/, '');
    listPath = `${pathname}/Lists/${LIST_TITLE}`;
  } catch { /* use default */ }
  const encodedPath = encodeURIComponent(listPath);
  const select =
    '$select=DataCenterCode,DO_Designation,ProcessOwner/Title,ProcessOwner/EMail,FunctionalHead/Title,FunctionalHead/EMail' +
    '&$expand=ProcessOwner,FunctionalHead&$top=5000';

  const itemUrls = [
    `${baseUrl}/_api/web/lists/getbytitle('${LIST_TITLE}')/items?${select}`,
    `${baseUrl}/_api/web/getList('${encodedPath}')/items?${select}`,
  ];

  const targetCode = dataCenterCode.trim().toLowerCase();

  for (const url of itemUrls) {
    try {
      const data = await fetchJson(context, url) as { value?: SpListItem[] };
      const items = data.value || [];
      if (items.length === 0) continue;

      const match = items.filter(
        (it) => String(it.DataCenterCode || '').trim().toLowerCase() === targetCode
      )[0];
      if (!match) return EMPTY_INFO;

      const functionalHeadEmail = firstEmailFromPeopleField(match.FunctionalHead);
      if (!functionalHeadEmail) {
        console.warn('Functional Head job title lookup skipped — no EMail on the FunctionalHead person field for', dataCenterCode, match.FunctionalHead);
      }
      const functionalHeadDesignation = await fetchJobTitleByEmail(context, baseUrl, functionalHeadEmail);

      return {
        manager: namesFromPeopleField(match.ProcessOwner),
        functionalHead: namesFromPeopleField(match.FunctionalHead),
        managerDesignation: String(match.DO_Designation || '').trim(),
        functionalHeadDesignation,
      };
    } catch (err) {
      console.warn('ApproverList fetch failed:', url, err);
    }
  }

  return EMPTY_INFO;
};
