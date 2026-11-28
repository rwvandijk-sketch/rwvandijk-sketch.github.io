// Configuratie CME PRJ-add-in. Geen geheimen: clientId en tenantId zijn openbare identifiers.
self.PRJ_CONFIG = {
  clientId: "__CLIENT_ID__",
  authority: "https://login.microsoftonline.com/a625b3ce-fa60-4369-8537-0a2a335f676e",
  scopes: ["https://graph.microsoft.com/Mail.ReadBasic"],
  // Mailadressen met deze domeinen gelden als intern (geen waarschuwing bij verzenden).
  internalDomains: ["cm-engineering.net"],
  // Waarschuwing (Smart Alert, 'toch verzenden' mogelijk) bij externe mail zonder [PRJxxx] in onderwerp.
  warnOnSend: true,
  // Max. wachttijd (ms) voor opzoeken map tijdens verzenden.
  sendLookupTimeoutMs: 8000
};
