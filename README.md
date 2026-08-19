# Pilotage CLERYMMO

Dashboard de pilotage des emails, tâches et actions prioritaires pour **info@clerymmo.com**.
Site statique hébergeable sur GitHub Pages, accessible depuis Mac et iPhone.

- Lit les 100 derniers emails de la boîte de réception Outlook, en direct
- Priorité automatique (haute / moyenne / basse) **modifiable à la main**
- Classement par catégorie métier : leads, dossiers & contrats, admin, visites, RH, newsletters
- Statuts : à traiter / en cours / traité
- Liste de tâches personnelles avec priorité et échéance
- **Synchronisation Mac ↔ iPhone** via un fichier dans ton OneDrive
- Installable sur l'écran d'accueil de l'iPhone (PWA)

---

## Où sont les données ?

Aucun email n'est copié, exporté ni stocké sur GitHub. Le site est du code pur : il se
connecte à Outlook depuis ton navigateur avec ton propre compte, et affiche le résultat.

Seuls tes **réglages** (priorités ajustées, statuts, tâches) sont enregistrés — dans un
fichier `pilotage-clerymmo.json` placé dans un dossier applicatif isolé de ton OneDrive.
C'est ce fichier qui permet à ton Mac et ton iPhone d'être d'accord.

Le dépôt GitHub peut donc être public sans risque. En privé, c'est bien aussi.

---

## Installation — 3 étapes, environ 15 minutes

### Étape 1 — Publier le site sur GitHub Pages

1. Sur [github.com](https://github.com) → **New repository**
   Nom : `clerymmo-pilotage` — puis **Create repository**.
2. Envoie les fichiers de ce dossier à la racine du dépôt (glisser-déposer via
   *Add file → Upload files* fonctionne très bien).
3. Onglet **Settings → Pages** → *Build and deployment* → Source : **Deploy from a branch**,
   Branch : `main` / `/ (root)` → **Save**.
4. Après une minute, GitHub affiche ton adresse. Elle ressemble à :

   ```
   https://TON-COMPTE.github.io/clerymmo-pilotage/
   ```

   **Note-la, l'étape 2 en a besoin.** Le `/` final est important.

### Étape 2 — Autoriser l'application chez Microsoft

C'est ce qui permet au site de lire ta boîte mail. Gratuit, et à faire une seule fois.

1. Va sur [entra.microsoft.com](https://entra.microsoft.com) et connecte-toi avec
   **info@clerymmo.com**.
2. Menu **Applications → Inscriptions d'applications** (*App registrations*) →
   **Nouvelle inscription**.
3. Remplis :
   - **Nom** : `Pilotage CLERYMMO`
   - **Types de comptes pris en charge** : *Comptes dans cet annuaire d'organisation
     uniquement* (mono-locataire)
   - **URI de redirection** : choisis la plateforme **Application monopage (SPA)** et colle
     l'adresse de l'étape 1, `/` final compris :
     `https://TON-COMPTE.github.io/clerymmo-pilotage/`
   - **Inscrire**
4. Sur la page qui s'ouvre, copie les deux identifiants affichés :
   - **ID d'application (client)**
   - **ID d'annuaire (locataire)**
5. Menu de gauche **Autorisations d'API** → **Ajouter une autorisation** →
   **Microsoft Graph** → **Autorisations déléguées**, puis coche :
   - `Mail.Read` — lire les emails
   - `Files.ReadWrite.AppFolder` — le fichier de synchro dans OneDrive
   - `User.Read` — ton nom et ton adresse

   → **Ajouter les autorisations**, puis **Accorder le consentement administrateur**
   (bouton en haut de la liste). La colonne *Statut* doit passer au vert.

> Ces autorisations sont en **lecture seule sur les emails** : le dashboard ne peut ni
> envoyer, ni supprimer, ni modifier quoi que ce soit dans ta boîte.

### Étape 3 — Renseigner les deux identifiants

Ouvre `config.js` dans le dépôt (bouton crayon ✏️ sur GitHub), remplace les deux valeurs
par celles copiées à l'étape 2, puis **Commit changes** :

```js
window.CFG = {
  CLIENT_ID: "00000000-1111-2222-3333-444444444444",
  TENANT_ID: "55555555-6666-7777-8888-999999999999",
  ...
};
```

Une minute plus tard, ouvre ton adresse GitHub Pages et clique **Se connecter avec
Microsoft**. C'est prêt.

---

## Ajouter l'icône sur l'iPhone

Ouvre l'adresse dans **Safari** (pas Chrome — l'ajout à l'écran d'accueil n'existe que
dans Safari sur iOS) → bouton **Partager** ⬆️ → **Sur l'écran d'accueil**.

L'app s'ouvre alors en plein écran, sans barre d'adresse, comme une application native.

---

## Utilisation

| Action | Comment |
|---|---|
| Changer une priorité | Menu déroulant sur la ligne de l'email. Le badge « priorité ajustée » apparaît, et ton choix remplace définitivement l'automatique. |
| Marquer une action | **En cours** pour ce que tu as commencé, **Traiter** quand c'est réglé. |
| Ouvrir l'email | Clique sur l'objet : il s'ouvre dans Outlook. |
| Ajouter une tâche | Onglet **Mes tâches**, avec priorité et date d'échéance. Les retards se colorent en rouge. |
| Rafraîchir | Bouton ↻ en haut à droite. |

La synchro se fait automatiquement quelques secondes après chaque modification, et à
chaque fois que tu reviens sur l'onglet. En cas de modification simultanée sur deux
appareils, c'est la plus récente qui gagne, ligne par ligne.

---

## Comment la priorité est calculée

Le score combine plusieurs signaux, puis bascule en haute (≥5), moyenne (2–4) ou basse.

**Font monter :** mots-clés sensibles (compromis, notaire, acte, signature, mise en
demeure, échéance, relance, impayé, litige, sinistre, urgent…), indicateur d'importance
Outlook, email non lu, catégorie *Dossiers & Contrats*, ancienneté (un message qui traîne
depuis plus de 3 jours remonte).

**Font descendre :** expéditeur robot (`noreply`, `notification@`, newsletters), accusés
de réception automatiques, candidatures spontanées.

**Deux garde-fous :** un message écrit par une personne réelle ou un lead entrant
(Immoweb, Whise, formulaire du site) ne tombe jamais en priorité basse — même sans
mot-clé. À l'inverse, une newsletter ne peut jamais atteindre la priorité haute.

Pour ajuster ces règles, tout est dans `app.js`, sections `KW_HI`, `KW_MID`,
`categorize()` et `autoPriority()` — les commentaires indiquent quoi toucher.

---

## Tester en local avant de publier

```bash
cd clerymmo-pilotage
python3 -m http.server 8080
```

Puis ouvre `http://localhost:8080/`. Pense à ajouter `http://localhost:8080/` comme
seconde URI de redirection SPA dans Entra (étape 2), sinon la connexion sera refusée.

---

## En cas de souci

| Message | Cause probable |
|---|---|
| `AADSTS50011` : URL de redirection ne correspond pas | L'adresse dans Entra doit être **identique** à celle du navigateur, `/` final compris. |
| `AADSTS65001` : consentement requis | Le consentement administrateur de l'étape 2.5 n'a pas été accordé. |
| « Configuration requise » | `config.js` contient encore les valeurs à remplacer. |
| « sync indisponible (OneDrive) » | OneDrive n'est pas activé sur le compte, ou `Files.ReadWrite.AppFolder` manque. Le dashboard reste utilisable, mais chaque appareil garde ses réglages. |
| Page blanche après mise à jour | Le cache du service worker. Recharge de force (Cmd+Maj+R), ou sur iPhone : supprimer l'icône et la réajouter. |

---

## Structure

```
index.html            interface
app.js                authentification, Graph, classification, rendu
styles.css            mise en forme (responsive Mac / iPhone)
config.js             ← les deux seuls identifiants à renseigner
manifest.webmanifest  déclaration PWA
sw.js                 cache hors-ligne de la coquille
icon-*.png            icônes d'écran d'accueil
```
