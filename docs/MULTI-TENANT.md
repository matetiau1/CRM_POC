# Migracja na multi-tenant i hosting Azure

Stan na 16.12.2026. Gałąź `multi-tenant` (od `main` @ f663548). Ten plik opisuje, co i dlaczego
zmieniło się w kodzie oraz co jest ustawione poza repo (Azure, Entra, GitHub).

## DECYZJA 16.12 (później tego dnia): aplikacja per klient

Model zmieniony z "jedna aplikacja multi-tenant dla wszystkich" na "osobna aplikacja na klienta"
(rozwiązania szyte na miarę, modyfikacje płatne per klient).

- To repo = aplikacja MESco. Static Web App `calm-dune-07b399d10.8.azurestaticapps.net` = hosting MESco.
- Logowanie: istniejąca rejestracja MESco `SharePoint-List-AddIn-POC`
  (`7277cae3-d05a-4a6f-8afe-2edb6b9b6365`, single-tenant, tenant MESco `4ad84be0-…`).
  Dodane do niej redirecty SPA: `taskpane.html`, `dialog.html` i `brk-multihub://` dla adresu Azure
  (stare redirecty GitHub Pages zostają, bo obecny dodatek nadal z nich korzysta).
- Zmienne repo GitHub: `CRM_CLIENT_ID` = aplikacja MESco, `CRM_AUTHORITY` = tenant MESco,
  `CRM_URL_PROD` = adres Azure.
- Rejestracja multi-tenant "CRM dla Outlooka" (`e50e3638-…`, tenant powerapp) zostaje jako demo.
- Konfiguracja przez `cfg()` / `crm-config.json` zostaje - rdzeń nie wie, dla kogo działa.
- Plan: z rdzenia (logowanie, Graph, UI, `cfg()`) powstanie repo-szablon `crm-szablon`;
  nowy klient = nowe repo z szablonu + własna Static Web App + rejestracja single-tenant
  w jego tenancie + własny manifest.

Poniższe sekcje opisują stan sprzed tej decyzji (kod jest nadal aktualny).

## Cel

Jeden dodatek CRM do Outlooka, hostowany na Azure Mateusza, obsługujący wiele organizacji (tenantów).
Dane każdego klienta zostają w jego własnym SharePoincie - hosting serwuje tylko pliki statyczne.
MESco jest pierwszym klientem.

## Ważne: nie scalać do `main`, dopóki MESco jest na GitHub Pages

- `main` nadal serwuje obecny dodatek MESco przez GitHub Pages (Deploy from branch: `main`, `/ (root)`).
- W `multi-tenant` zbudowane pliki zostały zdjęte z korzenia repo. Merge do `main` wyłączyłby dodatek MESco.
- Kolejność: testy nowej wersji → MESco przechodzi na manifest z Azure → 1-2 dni propagacji →
  dopiero wtedy merge do `main`, wyłączenie Pages i repo na prywatne.

## Commity na gałęzi

1. `52b92e2` - zbudowane pliki (`*.css`, `taskpane.js` itd.) poza gitem, dopisane do `.gitignore`.
2. `89c2f96` - multi-tenant: konfiguracja per organizacja, MSAL `organizations`, hosting Azure.
3. `eb3b12a` - CI wdraża na Azure także z gałęzi `multi-tenant`.
4. `3a6dbdf` - workflow przeniesiony do `.github/workflows/`.

## Jak działa konfiguracja organizacji

Nowy moduł `src/taskpane/tenant.ts` (typ `KonfiguracjaTenanta`, `cfg()`, `L()`, `wewnetrzny()`,
`nrZgloszenia()`, `ticketIdZTematu()`). Ładowanie: `zaladujTenanta()` w `graphService.ts`,
wołane raz w `outlook.ts` (`uruchom()`), zanim panel podepnie przyciski i wywoła `start()`.

Kolejność ustalania konfiguracji:

1. `tid` z tokenu zalogowanego użytkownika (dekodowanie JWT - działa dla NAA, MSAL i okna logowania).
2. Opcjonalny rejestr na hostingu: `tenants/<tid>.json` z `spHost` i `sitePath`.
   Bez wpisu: host z Graph `/sites/root`, witryna `/sites/CRM`.
   Pliki rejestru są PUBLICZNE - tylko adres witryny, nigdy e-maile ani adresy przepływów.
3. `crm-config.json` w bibliotece Dokumenty witryny CRM klienta (Graph `drive/root:/crm-config.json`):
   role, domeny, skrzynka supportu, prefiks zgłoszeń, przepływy, link Power Apps.
   Wzór: `konfiguracja/przyklad.crm-config.json`. Brak pliku = wartości domyślne.
   Admin klienta zmienia go bez nowego wdrożenia.

Pola `crm-config.json`: `nazwa`, `listy` (mapa nazw logicznych, np. `{ "Staff": "MEScoStaff" }`),
`skrzynkaSupportu`, `domenyWewnetrzne` (domyślnie domena zalogowanego), `prefiksZgloszenia`
(domyślnie `CRM-ID`), `adminKontaktow`, `adminHR`, `adminDemo`, `powerAppsUrl`, `przeplywZgloszen`,
`przeplywyOfert`.

## Co zastąpiono w kodzie

| Było (na sztywno, MESco) | Jest |
|---|---|
| `SP_HOST`, `SP_SITE_PATH` w `authConfig.ts` | `cfg().spHost`, `cfg().sitePath` |
| `SUPPORT_MAILBOX` | `cfg().skrzynkaSupportu`; brak = funkcja skrzynki supportu wyłączona |
| domena z `SUPPORT_MAILBOX` (`zMESco`) | `wewnetrzny(adres)` wg `cfg().domenyWewnetrzne` |
| `POWERAPPS_URL` | `cfg().powerAppsUrl`; brak = przycisk `nav-crm` ukryty |
| `FLOW_URL`, `OFERTA_URL` | `cfg().przeplywZgloszen`, `cfg().przeplywyOfert` |
| lista `"MEScoStaff"` | nazwa logiczna `"Staff"`, mapowana w `getListId()` przez `L()` |
| `MESco-ID-…` w UI i regex w `crm.ts` | `nrZgloszenia()` / `ticketIdZTematu()` w `tenant.ts` |
| `ADMIN_KONTAKTOW`, `ADMINI_DEMO`, `HR_ADMIN` | `cfg().adminKontaktow`, `adminiDemo()`, `hrAdmin()` |
| link do Shared Documents na mescocompl | budowany z `cfg()` |
| `czyPracownikMESco()` | `czyPracownik()` |
| zakres `https://mescocompl.sharepoint.com/AllSites.Write` | `zakresSharePoint(cfg().spHost)`; `dialog.ts` przyjmuje `*.sharepoint.com` wzorcem |

Pozostałe nazwy list (`Support`, `Companies`, `Contacts`, `HRMain` itd.) traktujemy jako schemat
produktu - u nowego klienta zakłada się te same listy.

## Logowanie (authConfig.ts)

- `clientId` i `authority` z build-time env (`CRM_CLIENT_ID`, `CRM_AUTHORITY`) przez webpack `DefinePlugin`.
- Bez zmiennych build działa jak dotąd: stara aplikacja MESco, single-tenant (bezpieczny fallback).

## Build i hosting

- `webpack.config.js`: `urlProd` z `CRM_URL_PROD`; podmiana localhost w manifeście także dla
  `AppDomain` bez ukośnika; kopiowanie `tenants/*.json` i `staticwebapp.config.json` do `dist`.
- `manifest.xml`: usunięty `AppDomain` mescocompl.sharepoint.com (niepotrzebny).
- `staticwebapp.config.json`: nagłówki, `no-cache` dla html, manifestu i rejestru.
- `.github/workflows/azure-static-web-apps.yml`: `npm ci` + `npm run build` ze zmiennymi repo,
  wdrożenie `dist` przez `Azure/static-web-apps-deploy@v1`. Push do `main` lub `multi-tenant` =
  produkcja; PR do `main` = środowisko podglądu (inny adres - logowanie tam nie zadziała bez
  dodania redirectu).
- Sprawdzone lokalnie: `tsc` bez błędów (z `--module esnext --moduleResolution bundler --skipLibCheck`;
  `tsconfig.json` ma stare błędy typu `mocha`, niezwiązane), `webpack --mode production` OK,
  w buildzie brak danych MESco.

## Ustawione poza repo

**Entra, tenant powerapp (powerapp.com.pl)** - rejestracja "CRM dla Outlooka", multi-tenant:
- Client ID: `e50e3638-dc80-478a-bae2-d3112970b597`
- Uprawnienia delegowane: Graph `User.Read`, `Sites.ReadWrite.All`, `Contacts.ReadWrite`;
  SharePoint `AllSites.Write`; Power Automate `User`.
- Redirect SPA: `https://calm-dune-07b399d10.8.azurestaticapps.net/taskpane.html`, `.../dialog.html`,
  `brk-multihub://calm-dune-07b399d10.8.azurestaticapps.net` oraz to samo dla `localhost:3000`.

**Azure** - Static Web App `crm-dla-outlooka` (Free), grupa `rg-crm-dla-outlooka`,
adres `https://calm-dune-07b399d10.8.azurestaticapps.net`.

**GitHub (repo CRM_POC)** - zmienne `CRM_CLIENT_ID`, `CRM_AUTHORITY`, `CRM_URL_PROD`,
sekret `AZURE_STATIC_WEB_APPS_API_TOKEN`.

## Do zrobienia

- [ ] Push `multi-tenant`, sprawdzić workflow i czy `taskpane.html` / `manifest.xml` odpowiadają na Azure.
- [x] ~~Zgoda admina w MESco~~ - nieaktualne: MESco loguje się własną rejestracją single-tenant.
- [x] `crm-config.json` MESco wgrany 16.12 do `/sites/CRMSystemPOC/Shared Documents/crm-config.json`
      (zweryfikowany SHA-256 z `konfiguracja/mesco.crm-config.json`). Do zrobienia: ograniczyć edycję pliku
      do administratora (reszta tylko odczyt) - plik decyduje, kto jest adminem w dodatku.
- [ ] Manifest testowy z innym `<Id>` i nazwą, żeby zainstalować obok obecnej wersji MESco.
- [ ] Branding produktu: `DisplayName`/`ProviderName`/etykiety w manifeście, logo z siatką MES
      (`siatka.ts`), prefiks logów `[CRM-MESco]` w `tryb.ts`.
- [ ] Weryfikacja wydawcy (Microsoft AI Cloud Partner Program), żeby zniknęło "niezweryfikowany".
- [ ] Repo przenieść poza iCloud Drive (iCloud psuje `.git`; przy commicie jeden plik był niedostępny).
- [ ] Prawa do kodu względem MESco - uregulować przed sprzedażą innym klientom.
