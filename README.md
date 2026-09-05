# Pilotage CLERYMMO — version web

Version autonome du tableau de bord, hébergée sur GitHub Pages et accessible depuis
le Mac et l'iPhone. Adresse : **https://flavia-immo.github.io/Clerymmo/**

## Ce que contient cette version

Tout ce que tu as dans Cowork, sauf la rédaction automatique :

- **Tableau de bord** : derniers emails triés par priorité, notes rapides, suivi client
  après visite avec relances à J+1 et J+2, compteurs leads et dossiers
- **Leads** vente et location, parcours RDV estimation → Estimation → Mandat
- **Ventes et locations en cours**, avec les étapes cochables et l'agent responsable
- **Tous les emails**, avec lecture du message complet et compteurs par catégorie
- **Synchronisation Mac ↔ iPhone** par un fichier dans ton OneDrive

**Pas encore disponible :** les résumés d'une ligne et les brouillons de réponse.
Ils nécessitent un relais qui garde la clé côté serveur, prévu dans un second temps
(voir la dernière section). En attendant, ces deux fonctions restent dans Cowork sur
le Mac. Le champ `AI_ENDPOINT` de `config.js` est déjà prêt à les recevoir.

---

## Où sont les données

Aucun email n'est copié sur GitHub. Le dépôt ne contient que du code : le site se
connecte à Outlook depuis ton navigateur, avec ton compte, en **lecture seule**.

Seuls tes réglages, les priorités ajustées, statuts, notes, leads, dossiers et suivis,
sont enregistrés dans un fichier `pilotage-clerymmo.json` placé dans un dossier
applicatif isolé de ton OneDrive. C'est lui qui synchronise le Mac et l'iPhone.

---

## Installation

### Étape 1 — Remplacer les fichiers sur GitHub

Le dépôt contient l'ancienne version. Sur https://github.com/Flavia-immo/Clerymmo :
**Add file → Upload files**, dépose les fichiers de ce dossier, puis **Commit changes**.
GitHub écrase les fichiers de même nom.

Supprime ensuite les deux fichiers devenus inutiles, `app.js` et `styles.css` : ouvre-les,
puis menu **⋯ → Delete file**. Tout est désormais dans `index.html`.

### Étape 2 — Enregistrer l'application chez Microsoft

À faire une seule fois, sur [entra.microsoft.com](https://entra.microsoft.com), connectée
avec info@clerymmo.com.

1. **Applications → Inscriptions d'applications → Nouvelle inscription**
2. Nom : `Pilotage CLERYMMO`.
   Types de comptes : *Comptes dans cet annuaire d'organisation uniquement*.
   URI de redirection : plateforme **Application monopage (SPA)**, valeur exacte :

   ```
   https://flavia-immo.github.io/Clerymmo/
   ```

   Le `/` final compte. Puis **Inscrire**.
3. Copie l'**ID d'application (client)** affiché sur la page.
4. **Autorisations d'API → Ajouter → Microsoft Graph → Autorisations déléguées**, coche :
   - `Mail.Read` — lire les emails
   - `Files.ReadWrite.AppFolder` — le fichier de synchronisation dans OneDrive
   - `User.Read` — ton nom et ton adresse

   Ces trois autorisations sont normalement consenties par toi-même, sans administrateur.

### Étape 3 — Renseigner l'identifiant

Ouvre `config.js` sur GitHub, clique le crayon ✏️, remplace `REMPLACER_PAR_VOTRE_CLIENT_ID`
par l'identifiant copié, puis **Commit changes**. `TENANT_ID` est déjà rempli.

Une minute plus tard, ouvre l'adresse du site et clique **Se connecter avec Microsoft**.

### Étape 4 — L'icône sur l'iPhone

Ouvre l'adresse dans **Safari** (l'ajout à l'écran d'accueil n'existe que là sur iOS) →
bouton **Partager** ⬆️ → **Sur l'écran d'accueil**. L'app s'ouvre alors en plein écran.

---

## Si ça bloque

| Message | Cause |
|---|---|
| « Approbation administrateur requise » | Le consentement utilisateur est désactivé sur le tenant. Il faut alors passer par un administrateur général, même demande que pour le connecteur Claude. |
| Impossible de créer l'inscription d'application | Le réglage « Les utilisateurs peuvent inscrire des applications » est sur Non dans le tenant. À faire activer, ou à faire faire par l'administrateur. |
| `AADSTS50011` URL de redirection | L'adresse dans Entra doit être identique à celle du navigateur, `/` final compris. |
| « Configuration requise » | `config.js` contient encore la valeur à remplacer. |
| « sync indisponible » | OneDrive n'est pas activé, ou `Files.ReadWrite.AppFolder` manque. Le site reste utilisable, mais chaque appareil garde ses réglages. |
| Page blanche après mise à jour | Cache du service worker. Recharge de force (Cmd+Maj+R). Sur iPhone : supprimer l'icône et la réajouter. |

---

## Plus tard : le relais pour les résumés et brouillons

Le principe : une petite fonction hébergée gratuitement, par exemple un Cloudflare Worker,
qui détient la clé Anthropic et sert d'intermédiaire. Le site lui envoie le texte à
résumer, elle interroge l'API et renvoie la réponse. La clé n'apparaît jamais dans le
navigateur ni dans le dépôt.

Il attend une requête `POST` en JSON `{prompt, data}` et répond `{text}`. Une fois en
place, il suffira de coller son adresse dans `AI_ENDPOINT` de `config.js` pour que les
résumés et les brouillons s'activent, sans autre modification.

À prévoir : un compte Cloudflare gratuit et une clé API Anthropic, facturée à l'usage.

---

## Structure

```
index.html            toute l'application (interface, logique, styles)
config.js             ← les identifiants à renseigner
manifest.webmanifest  déclaration PWA
sw.js                 cache hors-ligne de la coquille
icon-*.png            icônes d'écran d'accueil
```
