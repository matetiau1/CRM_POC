# Rejestr organizacji

Plik `<tenant-id>.json` jest potrzebny tylko wtedy, gdy witryna CRM klienta NIE jest
`<główny host SharePoint>/sites/CRM`. Zawiera wyłącznie adres witryny:

```json
{ "spHost": "contoso.sharepoint.com", "sitePath": "/sites/CRM" }
```

Pliki są publiczne (serwuje je hosting) - nie wpisuj tu adresów e-mail ani adresów przepływów.
Resztę konfiguracji klient trzyma u siebie: `crm-config.json` w bibliotece Dokumenty witryny CRM
(wzór: `konfiguracja/przyklad.crm-config.json`).
