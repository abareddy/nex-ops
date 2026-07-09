import { WebPartContext } from "@microsoft/sp-webpart-base";
import { SPHttpClient, SPHttpClientResponse } from "@microsoft/sp-http";

export interface IApproverScope {
  fu: string;
  dcCode: string;
}

export interface IUserApproverContext {
  allRoles: string[];
  scopes: IApproverScope[];
  isApprover: boolean;
  directReports: string[];
}

export interface ILibraryConfig {
  name: string;
  url: string;
}

// ── Small REST helper — now takes the TARGET site's absolute URL explicitly,
// instead of always using context.pageContext.web.absoluteUrl (the current page's site).
// This is what lets us call Corporate-Dev's lists/libraries from a web part sitting on NexOpsDev.
const spGet = async (context: WebPartContext, siteAbsoluteUrl: string, relativeApiUrl: string): Promise<any> => {
  const url = `${siteAbsoluteUrl}/_api/${relativeApiUrl}`;
  const res: SPHttpClientResponse = await context.spHttpClient.get(url, SPHttpClient.configurations.v1, {
    headers: { Accept: "application/json;odata=nometadata" },
  });
  if (!res.ok) {
    throw new Error(`REST call failed (${res.status}): ${url}`);
  }
  return res.json();
};

// ── Display helpers (mirrors Dms.tsx) ──────────────────────────────────────────
export const getDisplayName = (value: string): string => {
  if (!value) return value;
  const match = value.match(/^(.+?)\[.+?\]$/);
  return match ? match[1].trim() : value;
};

export const getCode = (value: string): string => {
  if (!value) return value;
  const match = value.match(/\[(.+?)\]$/);
  return match ? match[1].trim() : value;
};

// ── Direct reports — User Profile Service is tenant-wide, not site-scoped,
// so this one still safely uses context.pageContext.web.absoluteUrl. Left unchanged.
export const getDirectReports = async (context: WebPartContext): Promise<string[]> => {
  try {
    const myPropsUrl = `${context.pageContext.web.absoluteUrl}/_api/SP.UserProfiles.PeopleManager/GetMyProperties`;
    const res = await fetch(myPropsUrl, {
      method: "GET",
      headers: {
        Accept: "application/json;odata=verbose",
        "Content-Type": "application/json;odata=verbose",
      },
    });
    if (!res.ok) return [];

    const data = await res.json();
    const props = data?.d?.UserProfileProperties?.results || [];
    let directReportsRaw = "";
    for (const p of props) {
      if (p.Key === "DirectReports") {
        directReportsRaw = p.Value;
        break;
      }
    }
    if (!directReportsRaw) return [];

    const accountNames: string[] = directReportsRaw.split(";").filter((r: string) => r.trim());
    const names: string[] = [];

    for (const accountName of accountNames) {
      try {
        const encoded = encodeURIComponent(accountName);
        const url = `${context.pageContext.web.absoluteUrl}/_api/SP.UserProfiles.PeopleManager/GetPropertiesFor(accountName=@v)?@v='${encoded}'`;
        const r = await fetch(url, {
          method: "GET",
          headers: {
            Accept: "application/json;odata=verbose",
            "Content-Type": "application/json;odata=verbose",
          },
        });
        if (r.ok) {
          const d = await r.json();
          const displayName = d?.d?.DisplayName || "";
          if (displayName) names.push(displayName);
        }
      } catch (err) {
        console.warn(`⚠️ Could not fetch info for direct report: ${accountName}`, err);
      }
    }
    return names;
  } catch (err) {
    console.error("❌ Error fetching direct reports:", err);
    return [];
  }
};

// ── Role + scope detection — now targets siteUrl (where ApproverList actually lives) ──
export const fetchUserApproverContext = async (
  context: WebPartContext,
  siteUrl: string,
  currentUserLogin: string
): Promise<IUserApproverContext> => {
  try {
    const data = await spGet(
      context,
      siteUrl,
      "web/lists/getbytitle('ApproverList')/items?" +
        "$select=Id,Department,DataCenterCode,ProcessOwner/EMail,DocumentController/EMail,FunctionalManager/EMail,FunctionalHead/EMail" +
        "&$expand=ProcessOwner,DocumentController,FunctionalManager,FunctionalHead" +
        "&$top=5000"
    );
    const approverItems: any[] = data?.value || [];

    const scopes: IApproverScope[] = [];
    const detectedRoles: string[] = [];
    let isGlobalDC = false;

    approverItems.forEach((item: any) => {
      const processOwners = item.ProcessOwner || [];
      const docControllers = item.DocumentController || [];
      const functionalManagers = item.FunctionalManager || [];
      const fhRaw = item.FunctionalHead || [];
      const functionalHeads = Array.isArray(fhRaw) ? fhRaw : [fhRaw];

      const isPO = processOwners.some((u: any) => u.EMail?.toLowerCase() === currentUserLogin.toLowerCase());
      const isDC = docControllers.some((u: any) => u.EMail?.toLowerCase() === currentUserLogin.toLowerCase());
      const isFMCol = functionalManagers.some((u: any) => u.EMail?.toLowerCase() === currentUserLogin.toLowerCase());
      const isFH = functionalHeads.some((u: any) => u && u.EMail?.toLowerCase() === currentUserLogin.toLowerCase());
      const isFM = isFMCol || isFH;

      if (isDC) isGlobalDC = true;

      if (isPO || isDC || isFM || isFH) {
        const rowFUs = Array.isArray(item.Department) ? item.Department : [item.Department];
        const rowDcCode = (item.DataCenterCode || "").trim();
        rowFUs.forEach((f: string) => {
          if (f) scopes.push({ fu: f, dcCode: rowDcCode });
        });

        if (isFH && detectedRoles.indexOf("FunctionalHead") === -1) detectedRoles.push("FunctionalHead");
        if (isFM && detectedRoles.indexOf("FunctionalManager") === -1) detectedRoles.push("FunctionalManager");
        if (isDC && detectedRoles.indexOf("DocumentController") === -1) detectedRoles.push("DocumentController");
        if (isPO && detectedRoles.indexOf("ProcessOwner") === -1) detectedRoles.push("ProcessOwner");
      }
    });

    if (isGlobalDC) {
      approverItems.forEach((item: any) => {
        const rowFUs = Array.isArray(item.Department) ? item.Department : [item.Department];
        const rowDcCode = (item.DataCenterCode || "").trim();
        rowFUs.forEach((f: string) => {
          if (f && !scopes.some((sc) => sc.fu === f && sc.dcCode === rowDcCode)) {
            scopes.push({ fu: f, dcCode: rowDcCode });
          }
        });
      });
    }

    const directReports = await getDirectReports(context);
    if (directReports.length > 0 && detectedRoles.indexOf("FunctionalManager") === -1) {
      detectedRoles.push("FunctionalManager");
    }

    return {
      allRoles: detectedRoles,
      scopes,
      isApprover: scopes.length > 0 || directReports.length > 0,
      directReports,
    };
  } catch (err) {
    console.error("❌ Error fetching user approver context:", err);
    return { allRoles: [], scopes: [], isApprover: false, directReports: [] };
  }
};

// ── Pending-with stage label (unchanged, pure logic) ───────────────────────────
export const determinePendingWith = (item: any, functionalManagerName: string): string => {
  const fmReplace = !!item.FunctionalReplace;
  const dcReplace = !!item.DocumentControllerReplace;
  const fm1 = !!item.FunctionalManager;
  const po1 = !!item.ProcessOwner;
  const fm2 = !!item.FunctionalManager2;
  const stakeholder = !!item.StakeholderAcknowledgement;
  const dc1 = !!item.DocumentController;
  const dc2 = !!item.DocumentController2;
  const po2 = !!item.ProcessOwner2;
  const fm3 = !!item.FunctionalManager3;

  if (!fm1) return functionalManagerName;
  if (fm1 && !po1) return "Document Owner (Notification)";
  if (fm1 && po1 && !fm2) return `${functionalManagerName} (Notification)`;

  const hasStakeholder = !!item.SelectedStakeholder && item.SelectedStakeholder.trim() !== "";
  if (fm1 && po1 && fm2 && hasStakeholder && !stakeholder) return "Stakeholder Verification Required";

  const stakeholderClear = !hasStakeholder || stakeholder;

  if (fm1 && po1 && fm2 && stakeholderClear && !dc1) return "Document Controller (Serial Code)";
  if (fm1 && po1 && fm2 && stakeholderClear && dc1 && !dc2) return "Requester (Upload Document)";
  if (fm1 && po1 && fm2 && stakeholderClear && dc1 && dc2 && !po2) return "Document Owner";
  if (fm1 && po1 && fm2 && stakeholderClear && dc1 && dc2 && po2 && !fm3) return "Functional Head";

  if (item.Status === "Pending" && item.FunctionalManager3) {
    if (!fmReplace) return "Functional Manager (Replace/Withdraw)";
    if (fmReplace && !dcReplace) return "Document Controller (Replace/Withdraw)";
  }

  return "Completed";
};

// ── Pending requests scoped/filtered for current user — now targets siteUrl ──
export const fetchMyPendingApprovals = async (
  context: WebPartContext,
  siteUrl: string,
  approverCtx: IUserApproverContext,
  functionalManagerName: string
): Promise<any[]> => {
  if (!approverCtx.isApprover) return [];

  try {
    const isInScope = (item: any): boolean => {
      const reqFU = getDisplayName(item.FU || "");
      const reqCode = (item.DataCenterCode ? item.DataCenterCode.split("-")[0] : "").trim();
      return approverCtx.scopes.some((sc) => sc.fu === reqFU && sc.dcCode === reqCode);
    };

    const selectCols =
      "Id,Title,Requestor,Status,Created,FU,DataCenterCode,GUID0,SerialCode," +
      "FunctionalManager,DocumentController,ProcessOwner,FunctionalManager2,DocumentController2,ProcessOwner2,FunctionalManager3," +
      "SelectedStakeholder,StakeholderAcknowledgement,FunctionalReplace,DocumentControllerReplace,DocumentFunction";

    let items: any[] = [];

    if (approverCtx.allRoles.indexOf("DocumentController") > -1) {
      const data = await spGet(
        context,
        siteUrl,
        `web/lists/getbytitle('RequestList')/items?$filter=Status eq 'Pending'&$select=${selectCols}&$top=5000`
      );
      items = data?.value || [];
    } else {
      const fuScopes = approverCtx.scopes
  .map((s) => s.fu)
  .filter((value, index, self) => self.indexOf(value) === index);
      const reportees = approverCtx.directReports;
      const filters: string[] = [];
      if (fuScopes.length > 0) {
        filters.push(`(${fuScopes.map((fu) => `substringof('${fu}', FU)`).join(" or ")})`);
      }
      if (reportees.length > 0) {
        filters.push(`(${reportees.map((r) => `Requestor eq '${r}'`).join(" or ")})`);
      }
      if (filters.length === 0) return [];

      const filterQuery = encodeURIComponent(`Status eq 'Pending' and (${filters.join(" or ")})`);
      const data = await spGet(
        context,
        siteUrl,
        `web/lists/getbytitle('RequestList')/items?$filter=${filterQuery}&$select=${selectCols}&$top=5000`
      );
      items = data?.value || [];
    }

    return items
      .filter((item) => {
        const isReportee = approverCtx.directReports.some((r) => r === item.Requestor);
        const rolesToCheck = approverCtx.allRoles;

        for (const role of rolesToCheck) {
          if (role === "DocumentController") {
            if (
              item.FunctionalManager && item.ProcessOwner && item.FunctionalManager2 &&
              (!item.SelectedStakeholder || item.SelectedStakeholder.trim() === "" || item.StakeholderAcknowledgement === true) &&
              !item.DocumentController
            ) return true;

            if (
              item.FunctionalManager && item.DocumentController && item.ProcessOwner && item.FunctionalManager2 &&
              (!item.SelectedStakeholder || item.SelectedStakeholder.trim() === "" || item.StakeholderAcknowledgement === true) &&
              !item.DocumentController2
            ) return true;

            if (item.FunctionalManager3 && item.FunctionalReplace && !item.DocumentControllerReplace) return true;

            continue;
          }

          if (!isInScope(item) && !isReportee) continue;

          if (role === "FunctionalManager") {
            if (!item.FunctionalManager) return true;
            if (item.FunctionalManager3 && !item.FunctionalReplace) return true;
          }
          if (role === "ProcessOwner") {
            if (
              item.FunctionalManager && item.DocumentController && item.ProcessOwner &&
              item.FunctionalManager2 && item.DocumentController2 && !item.ProcessOwner2
            ) return true;
          }
          if (role === "FunctionalHead") {
            if (
              item.FunctionalManager && item.DocumentController && item.ProcessOwner &&
              item.FunctionalManager2 && item.DocumentController2 && item.ProcessOwner2 &&
              !item.FunctionalManager3 && item.DocumentFunction === "Country Specific"
            ) return true;
          }
        }
        return false;
      })
      .map((item) => ({ ...item, pendingWithLabel: determinePendingWith(item, functionalManagerName) }));
  } catch (err) {
    console.error("❌ Error fetching pending approvals:", err);
    return [];
  }
};

// ── Library stats — now targets siteUrl instead of the current page's site ────
export const getLibraryStats = async (context: WebPartContext, siteUrl: string, libraries: ILibraryConfig[]) => {
  let totalDocs = 0;
  let totalFolders = 0;
  let totalBytes = 0;

  await Promise.all(
    libraries.map(async (lib) => {
      if (!lib.url) return;
      try {
        const encodedUrl = encodeURIComponent(lib.url);
        const [filesData, foldersData] = await Promise.all([
          spGet(context, siteUrl, `web/GetFolderByServerRelativePath(decodedurl='${encodedUrl}')/Files?$select=Length`),
          spGet(context, siteUrl, `web/GetFolderByServerRelativePath(decodedurl='${encodedUrl}')/Folders?$select=Id`),
        ]);
        const files = filesData?.value || [];
        const subfolders = foldersData?.value || [];
        totalDocs += files.length;
        totalFolders += subfolders.length;
        totalBytes += files.reduce((sum: number, f: any) => sum + (parseInt(f.Length, 10) || 0), 0);
      } catch (err) {
        console.warn(`⚠️ Could not read library ${lib.name} at ${lib.url}`, err);
      }
    })
  );

  return { totalDocs, totalFolders, totalBytes, totalLibraries: libraries.length };
};

export const getRecentDocuments = async (context: WebPartContext, siteUrl: string, libraries: ILibraryConfig[], top = 5) => {
  const allItems: any[] = [];

  await Promise.all(
    libraries.map(async (lib) => {
      if (!lib.url) return;
      try {
        const encodedUrl = encodeURIComponent(lib.url);
        const data = await spGet(
          context,
          siteUrl,
          `web/GetFolderByServerRelativePath(decodedurl='${encodedUrl}')/Files?` +
            `$select=Name,ServerRelativeUrl,TimeCreated,Length,ListItemAllFields/BU,ListItemAllFields/FU,ListItemAllFields/DocumentType,ListItemAllFields/GUID0` +
            `&$expand=ListItemAllFields`
        );
        const files = data?.value || [];
        files.forEach((f: any) => allItems.push({ ...f, libraryName: lib.name }));
      } catch (err) {
        console.warn(`⚠️ Could not read recent docs from ${lib.name}`, err);
      }
    })
  );

  return allItems
    .sort((a, b) => new Date(b.TimeCreated).getTime() - new Date(a.TimeCreated).getTime())
    .slice(0, top);
};

export const getLibraryHierarchy = async (context: WebPartContext, siteUrl: string, libraryUrl: string) => {
  const encodedUrl = encodeURIComponent(libraryUrl);
  const [foldersData, filesData] = await Promise.all([
    spGet(context, siteUrl, `web/GetFolderByServerRelativePath(decodedurl='${encodedUrl}')/Folders?$select=Name,ServerRelativeUrl,ItemCount`),
    spGet(
      context,
      siteUrl,
      `web/GetFolderByServerRelativePath(decodedurl='${encodedUrl}')/Files?` +
        `$select=Name,ServerRelativeUrl,Length,TimeLastModified,ListItemAllFields/BU,ListItemAllFields/FU,ListItemAllFields/GUID0` +
        `&$expand=ListItemAllFields`
    ),
  ]);
  return { folders: foldersData?.value || [], files: filesData?.value || [] };
};

// ── Favorites — now targets siteUrl ────────────────────────────────────────────
// Columns: Title (single line), DocumentUrl (single line), DocumentId (single line),
//          FavoritedByLogin (single line text), LibraryName (single line)
export const getMyFavoritesCount = async (context: WebPartContext, siteUrl: string, currentUserLogin: string): Promise<number> => {
  try {
    const filterQuery = encodeURIComponent(`FavoritedByLogin eq '${currentUserLogin}'`);
    const data = await spGet(
      context,
      siteUrl,
      `web/lists/getbytitle('DMSFavorites')/items?$filter=${filterQuery}&$select=Id&$top=5000`
    );
    return (data?.value || []).length;
  } catch (err) {
    console.warn("⚠️ DMSFavorites list not found or inaccessible — has it been created yet?", err);
    return 0;
  }
};

// ── Recently accessed via Graph Insights — /me/ is always tenant/user-scoped,
// not site-scoped, so this one is unaffected by the siteUrl issue. Unchanged.
export const getRecentlyAccessed = async (context: WebPartContext, top = 5) => {
  try {
    const client = await context.msGraphClientFactory.getClient("3");
    const res = await client.api("/me/insights/used").top(top).get();
    return res.value || [];
  } catch (err) {
    console.warn("⚠️ Graph insights unavailable — check Sites.Read.All permission is approved", err);
    return [];
  }
};