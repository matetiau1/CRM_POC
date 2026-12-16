// src/taskpane/authConfig.ts
import { Configuration } from "@azure/msal-browser";

// Rejestracja aplikacji i authority podawane przy buildzie (webpack DefinePlugin, zmienne CRM_CLIENT_ID
// i CRM_AUTHORITY). Wersja multi-tenant: rejestracja w tenancie dostawcy z "Accounts in any organizational
// directory" i authority .../organizations. Bez zmiennych build zachowuje sie jak dotad (aplikacja MESco).
declare const process: { env: Record<string, string | undefined> };

const CLIENT_ID = process.env.CRM_CLIENT_ID || "7277cae3-d05a-4a6f-8afe-2edb6b9b6365";
const AUTHORITY =
  process.env.CRM_AUTHORITY || "https://login.microsoftonline.com/4ad84be0-f918-4dfa-8006-a408554ec666";

export const msalConfig: Configuration = {
  auth: {
    clientId: CLIENT_ID,
    authority: AUTHORITY,
    redirectUri: `${window.location.origin}${window.location.pathname}`,
  },
  cache: {
    cacheLocation: "localStorage",
  },
};

export const graphScopes = ["User.Read", "Sites.ReadWrite.All"];

/** Zakres tokenu do Power Automate. Podwojny ukosnik jest celowy:
 *  identyfikator zasobu konczy sie ukosnikiem, pojedynczy daje blad uprawnien. */
export const flowScopes = ["https://service.flow.microsoft.com//User"];

/** Zakres SharePoint REST (zalaczniki) dla danego hosta - zalezy od organizacji. */
export const zakresSharePoint = (host: string) => `https://${host}/AllSites.Write`;
/** Czy zakres to AllSites.Write jakiegos hosta SharePoint (okno logowania przyjmuje tylko takie). */
export const czyZakresSharePoint = (s: string) => /^https:\/\/[a-z0-9-]+\.sharepoint\.com\/AllSites\.Write$/i.test(s);

// Adresy witryny, list, skrzynki supportu, Power Apps i przeplywow sa per organizacja - patrz tenant.ts.
