// src/taskpane/tenant.ts
// Konfiguracja organizacji (tenanta), w ktorej dziala dodatek.
//
// Skad sie bierze (graphService.zaladujTenanta):
//  1. tid z tokenu zalogowanego uzytkownika
//  2. opcjonalny wpis w rejestrze na hostingu: /tenants/<tid>.json - tylko adres witryny
//     (bez danych osobowych - ten plik jest publiczny)
//  3. crm-config.json w bibliotece Dokumenty witryny CRM klienta - role, domeny, przeplywy.
//     Plik lezy u klienta, jego admin moze go zmieniac bez nowego wdrozenia dodatku.
// Brakujace pola biora wartosci domyslne.

export type AdminDemo = { krotko: string; nazwa: string; mail: string };

export type KonfiguracjaTenanta = {
  /** Nazwa organizacji - do komunikatow i logow. */
  nazwa: string;
  /** Host SharePoint, np. contoso.sharepoint.com */
  spHost: string;
  /** Sciezka witryny CRM, np. /sites/CRM */
  sitePath: string;
  /** Mapa nazw logicznych list na nazwy u klienta, np. { Staff: "MEScoStaff" }. */
  listy: Record<string, string>;
  /** Skrzynka wspoldzielona supportu ("" = brak). */
  skrzynkaSupportu: string;
  /** Domeny wlasnej organizacji - adresy z tych domen nie sa traktowane jak klient. */
  domenyWewnetrzne: string[];
  /** Prefiks numeru zgloszenia w temacie maila: [<prefiks>-1234] */
  prefiksZgloszenia: string;
  /** Kto moze usuwac kontakty i edytowac cudze zgloszenia. */
  adminKontaktow: string[];
  /** Administracja HR (wnioski, kartoteki). */
  adminHR: string[];
  /** Szybki wybor administratora kodow demo. */
  adminDemo: AdminDemo[];
  /** Pelna aplikacja Power Apps (przycisk "CRM"); brak = przycisk ukryty. */
  powerAppsUrl?: string;
  /** Wyzwalacz HTTP przeplywu zakladania zgloszen. */
  przeplywZgloszen?: string;
  /** Wyzwalacze generatorow ofert, klucz = TypBiznesu szansy albo "TECS". */
  przeplywyOfert: Record<string, string>;
};

/** Domyslna sciezka witryny, gdy rejestr jej nie podaje. */
export const DOMYSLNA_WITRYNA = "/sites/CRM";
/** Plik konfiguracji w bibliotece Dokumenty witryny CRM. */
export const PLIK_KONFIGURACJI = "crm-config.json";

let biezaca: KonfiguracjaTenanta | null = null;

const malymi = (a: unknown): string[] =>
  Array.isArray(a) ? a.map((x) => String(x).trim().toLowerCase()).filter(Boolean) : [];

/** Sklada konfiguracje z wartosci domyslnych i tego, co przyszlo z rejestru i od klienta. */
export function zlozKonfiguracje(
  baza: { spHost: string; sitePath: string; domenaUzytkownika: string },
  zKlienta: Partial<KonfiguracjaTenanta>
): KonfiguracjaTenanta {
  const domeny = malymi(zKlienta.domenyWewnetrzne);
  return {
    nazwa: zKlienta.nazwa || baza.spHost.split(".")[0],
    spHost: baza.spHost,
    sitePath: baza.sitePath,
    listy: { ...(zKlienta.listy ?? {}) },
    skrzynkaSupportu: (zKlienta.skrzynkaSupportu ?? "").trim().toLowerCase(),
    domenyWewnetrzne: domeny.length ? domeny : [baza.domenaUzytkownika].filter(Boolean),
    prefiksZgloszenia: zKlienta.prefiksZgloszenia || "CRM-ID",
    adminKontaktow: malymi(zKlienta.adminKontaktow),
    adminHR: malymi(zKlienta.adminHR),
    adminDemo: Array.isArray(zKlienta.adminDemo) ? zKlienta.adminDemo : [],
    powerAppsUrl: zKlienta.powerAppsUrl || undefined,
    przeplywZgloszen: zKlienta.przeplywZgloszen || undefined,
    przeplywyOfert: { ...(zKlienta.przeplywyOfert ?? {}) },
  };
}

export function ustawKonfiguracje(k: KonfiguracjaTenanta): void {
  biezaca = k;
}

/** Biezaca konfiguracja. Wolac dopiero po zaladowaniu (start() w outlook.ts). */
export function cfg(): KonfiguracjaTenanta {
  if (!biezaca) throw new Error("Konfiguracja organizacji nie jest jeszcze wczytana");
  return biezaca;
}

/** Rzeczywista nazwa listy u klienta dla nazwy logicznej. */
export function L(nazwa: string): string {
  return biezaca?.listy[nazwa] ?? nazwa;
}

/** Czy adres nalezy do wlasnej organizacji (a nie do klienta). */
export function wewnetrzny(adres: string): boolean {
  const a = (adres || "").toLowerCase();
  return !!biezaca && biezaca.domenyWewnetrzne.some((d) => a.endsWith("@" + d));
}

const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

/** Numer do wyswietlenia: MESco-ID-1234 */
export const nrZgloszenia = (id: number | string) => `${cfg().prefiksZgloszenia}-${id}`;

/** Numer zgloszenia z tematu wiadomosci: [<prefiks>-14487] */
export function ticketIdZTematu(subject: string): number | null {
  if (!biezaca) return null;
  const m = new RegExp(`\\[${esc(biezaca.prefiksZgloszenia)}-(\\d+)\\]`, "i").exec(subject || "");
  return m ? Number(m[1]) : null;
}
