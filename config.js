/* ============================================================
   CONFIGURATION — à remplir une seule fois
   ============================================================
   1. CLIENT_ID  : « ID d'application (client) » de l'app créée
                   dans Microsoft Entra (README, étape 2)
   2. TENANT_ID  : « ID d'annuaire (locataire) », même page
   3. AI_ENDPOINT : à laisser vide pour l'instant. C'est l'adresse
                   du futur relais qui gardera la clé Anthropic côté
                   serveur et activera résumés et brouillons.
   CLIENT_ID et TENANT_ID ne sont pas des secrets : dans une app de
   type SPA ils sont publics par conception, la sécurité repose sur
   le PKCE et la liste blanche des URL de redirection.
   ============================================================ */

window.CFG = {
  CLIENT_ID: "980c8f22-0538-4dda-bda6-95a1c6d7007a",
  TENANT_ID: "1b451fa2-611d-4a41-9c2a-a5a434017fdf",

  AI_ENDPOINT: "",

  MAIL_COUNT: 100,
  SYNC_FILE: "pilotage-clerymmo.json"
};
