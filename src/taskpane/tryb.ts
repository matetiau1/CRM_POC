// src/taskpane/tryb.ts
// Tryb pisania: w nim wlasciwosci wiadomosci to obiekty z getAsync, nie wartosci.
/* global Office, console */

export type TrybMaila = "odczyt" | "pisanie" | "brak";

export function trybMaila(): TrybMaila {
  const item = Office.context.mailbox?.item as any;
  if (!item) return "brak";
  return typeof item.subject === "string" ? "odczyt" : "pisanie";
}

function adresaci(pole: any): Promise<string[]> {
  return new Promise((resolve) => {
    try {
      pole.getAsync((r: any) => {
        const lista: any[] = r.status === "succeeded" ? (r.value ?? []) : [];
        // adresat w trakcie wpisywania bywa bez emailAddress
        resolve(lista.map((a) => (a.emailAddress ?? "").toLowerCase()).filter(Boolean));
      });
    } catch (e) {
      console.error("[CRM-MESco] getAsync adresatow:", e);
      resolve([]);
    }
  });
}

/** Adresaci pisanej wiadomosci: najpierw Do, potem DW (kolejnosc = priorytet klienta). */
export async function adresyPisania(): Promise<string[]> {
  const item = Office.context.mailbox.item as any;
  if (!item) return [];
  const [doKogo, dw] = await Promise.all([adresaci(item.to), adresaci(item.cc)]);
  return [...new Set([...doKogo, ...dw])];
}

let obserwowany: unknown = null;

/** Wola `poZmianie` przy zmianie adresatow. Handler wisi na itemie, wiec po ItemChanged wola sie ponownie. */
export function obserwujAdresatow(poZmianie: () => void): void {
  const item = Office.context.mailbox.item as any;
  if (!item || obserwowany === item) return;
  obserwowany = item;
  if (!Office.context.requirements.isSetSupported("Mailbox", "1.7")) {
    console.warn("[CRM-MESco] brak Mailbox 1.7 - panel nie odswiezy sie po zmianie adresata");
    return;
  }
  item.addHandlerAsync(Office.EventType.RecipientsChanged, poZmianie, (r: any) => {
    if (r.status !== "succeeded") console.error("[CRM-MESco] RecipientsChanged:", r.error?.message);
  });
}
