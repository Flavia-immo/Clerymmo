/* ============================================================
   CONFIGURATION — à remplir une seule fois
   ============================================================
   1. CLIENT_ID  : "Application (client) ID" de l'app créée dans
                   Microsoft Entra (voir README.md, étape 1)
   2. TENANT_ID  : "Directory (tenant) ID" de la même page
   Rien d'autre à modifier.
   Ces deux valeurs ne sont PAS des secrets : dans une app de type
   SPA elles sont publiques par conception (la sécurité repose sur
   le PKCE + la liste blanche des URL de redirection).
   ============================================================ */

window.CFG = {
  CLIENT_ID: "REMPLACER_PAR_VOTRE_CLIENT_ID",
  TENANT_ID: "REMPLACER_PAR_VOTRE_TENANT_ID",

  // Nombre d'emails analysés à chaque chargement (50 ou 100 conseillé)
  MAIL_COUNT: 100,

  // Fichier de synchronisation créé dans ton OneDrive
  // (dossier applicatif isolé : Applications/Pilotage CLERYMMO)
  SYNC_FILE: "pilotage-clerymmo.json"
};
