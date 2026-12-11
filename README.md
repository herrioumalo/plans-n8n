# Service plans

Service web (FastAPI, Python) qui annote les plans de construction municipaux en PDF et prépare le classeur « BILAN services ».

## Utilisation

Ouvrez **https://plans-n8n.onrender.com/** :

1. Saisissez le nom du projet. Il sert à nommer le classeur et l'archive.
2. Déposez les plans PDF dans la zone « Plans PDF ». Vous pouvez glisser un dossier entier ; un fichier dont le nom contient « DTSI » est rangé automatiquement dans la zone DTSI-V.
3. Déposez le DTSI-V, en une ou plusieurs parties. Le service lit la partie qui contient les annexes « Liste des rues ».
4. Cliquez sur « Lancer le traitement ». La page affiche l'avancement plan par plan.
5. À la fin, téléchargez l'archive `.zip`. Elle contient chaque plan annoté et le classeur BILAN.

Quelques précautions :
- **Le service peut être en veille.** Après 15 minutes sans visite, il s'endort ; la première ouverture de la page peut alors prendre environ une minute.
- **Gardez la page ouverte pendant le traitement.** On peut la recharger, elle reprend le suivi en cours.
- **Récupérez les résultats rapidement.** Ils sont conservés 6 heures, et sont perdus plus tôt si le service redémarre (mise en veille ou mise à jour).
- **La page n'a pas de mot de passe.** Toute personne qui connaît l'adresse peut l'utiliser.

## Déroulement

```
Page web (web.py)  ──► dépôt des plans et du DTSI-V ──► file d'attente (un traitement à la fois)
                                                          │
pipeline.py, pour chaque plan :                           ▼
   core.make_tiles   lecture du plan (texte du PDF, sinon tuiles d'image)
   Gemini            seulement pour les plans sans texte, ou si le texte de l'encadré TECHNIQUE ne suffit pas
   core.annotate     cercles + légende, décompte par type
puis :
   core.dtsi_rows    lecture des annexes du DTSI-V (sans IA)
   workbook_payload  une ligne par numéro de plan (feuillets F1, F2… fusionnés), données du DTSI-V
   xlsx_build        classeur BILAN
   archive .zip      plans annotés + classeur
```

Jusqu'en décembre 2026, ces étapes étaient enchaînées par deux workflows n8n. `pipeline.py` reprend exactement la même logique : consignes données à Gemini, règles de lecture, fusion des feuillets, notes de l'onglet VÉRIFIER.

### Lecture d'un plan (`core.make_tiles`)

1. **Mesure du plan sur ses traits.** Sur un rendu à 50 dpi, le service repère la zone de dessin (à gauche du cartouche, au-dessus de la bande de légende) et l'encadré « Technique(s) » (case de texte à droite de la colonne du titre vertical).
2. **Plans au format récent (avec du texte) :**
   - Les étiquettes des services sont lues directement dans le texte du PDF : un identifiant (`R04`, `P01`, `BV07`…) avec son code d'action (`CTR`, `AJ`, `CGR`…) écrit à côté ou dessous.
   - Le contenu de l'encadré TECHNIQUE est lu de la même façon : planage, couches d'enrobé, GBR.
   - Aucun appel à l'IA n'est nécessaire.
3. **Plans sans texte (dessin vectorisé) :** les zones de rue sont repérées par leur couleur de remplissage, puis découpées en tuiles de 2400 × 1600 px à 150 dpi, qui se chevauchent. Gemini lit ces tuiles (voir `pipeline.py`).
4. **Images de secours :** l'image de l'encadré TECHNIQUE est toujours fournie ; Gemini la lit seulement si le texte n'a pas suffi. Celle du cartouche n'est fournie que si le numéro de plan est introuvable.

### Annotation (`core.annotate`)

1. **Classement :** chaque étiquette reçoit un type (préfixe + code, par exemple `R_CTR`, `P_AJ`, `HQ_CONT`) et la couleur de la légende.
2. **Doublons :** un même identifiant lu deux fois (tuiles qui se chevauchent) n'est compté qu'une fois.
3. **Accrochage des cercles :** chaque cercle est placé sur le symbole du service.
   - Méthode vectorielle d'abord : cercles et grilles de puisard dessinés dans le PDF, reliés à leur étiquette par affectation optimale (algorithme hongrois).
   - Analyse d'image ensuite, pour ce qui reste.
4. **Dessin :** cercles semi-transparents et légende avec décompte, superposés à la page d'origine sans la modifier.
5. **Doutes :** toute ligne douteuse (confiance faible, symbole non retrouvé, nomenclature inconnue, identifiant en double) part dans l'onglet VÉRIFIER du classeur.

### DTSI-V (`core.dtsi_rows`)

- **Pages lues :** les annexes dont le titre annonce une liste de rues (« V1 – Liste des rues (PCPR) », « V2 – Tableau PCPR + ») sont repérées dans le texte du devis.
- **Lecture des tableaux :** chaque tableau est lu à partir de ses mots et de ses traits. Le service en tire, pour chaque plan, l'arrondissement, la rue, De, À, le VTM requis, la limite de GBR et le type d'intervention.
- **Programme de travaux :** le type d'intervention est traduit en programme (PCPR, PCPR+…) grâce à l'article 7.1 du devis (« Intervention de type 4 PCPR+ »).

### Classeur (`xlsx_build.build_xlsx`)

Les feuilles sont PLANAGE, PAVAGE, AJUSTEMENT, Délai, Min. planage, Signalisation et VÉRIFIER.

- **Présentation :** elle est recopiée de `modele.xlsx` (polices, bordures, largeurs, fusions).
- **Calculs :** ce sont des formules Excel.
- **Comparaison au bordereau :** une paire de lignes « plan / Bordereau » par programme de travaux du DTSI-V.
- **Onglet VÉRIFIER :** il contient une case à cocher par ligne ; la ligne passe en vert une fois vérifiée.

## Fichiers

| Fichier | Contenu |
|---|---|
| `app.py` | Application web : routes API (avec clé) et installation de l'interface |
| `web.py` | Interface : page de dépôt, suivi, téléchargement |
| `static/index.html` | Page web de dépôt et de suivi |
| `pipeline.py` | Enchaînement complet d'un traitement (remplace n8n), appels à Gemini, file d'attente |
| `core.py` | Lecture des plans, annotation, lecture du DTSI-V |
| `xlsx_build.py` | Construction du classeur Excel |
| `modele.xlsx` | Gabarit de présentation du classeur (relevé PA26-096) |
| `Dockerfile` | Image Python 3.11 + poppler (`pdftoppm`, `pdftotext`) |
| `requirements.txt` | Dépendances Python |

## Routes

Routes de l'interface, sans mot de passe :

| Route | Rôle |
|---|---|
| `GET /` | Page de dépôt et de suivi |
| `GET /api/info` | Clé Gemini présente ou non, travaux en attente |
| `POST /api/jobs` | Dépôt : `project`, fichiers `plans` (plusieurs) et `dtsi` (plusieurs) |
| `GET /api/jobs/{id}` | Avancement du traitement |
| `GET /api/jobs/{id}/download` | Archive `.zip` des résultats |

Routes techniques, pour les scripts ou l'ancien workflow n8n : elles exigent l'en-tête `X-API-Key`, égal à la variable d'environnement `API_KEY`.

| Route | Entrée | Sortie |
|---|---|---|
| `GET /health` | — | `{"ok": true}` (sert aussi à réveiller le service) |
| `POST /tiles` | `file` : plan PDF | étiquettes lues dans le texte, tuiles pour Gemini, encadré TECHNIQUE, numéro de plan |
| `POST /annotate` | `file` : plan PDF ; `detections` : liste JSON ; `diameter` (pt, 28 par défaut) | PDF annoté (base64), décompte par type, lignes à vérifier |
| `POST /dtsi` | `file` : DTSI-V | lignes des annexes, programmes de travaux |
| `POST /xlsx` | `data` : JSON de tous les plans du dossier | fichier `.xlsx` |

## Hébergement et réglages

- **Hébergement :** le service tourne sur Render (offre gratuite, 512 Mo de mémoire). C'est pourquoi les plans sont traités un par un et les images rendues par morceaux.
- **Mise à jour :** chaque envoi sur la branche `main` de ce dépôt redéploie automatiquement le service, en 1 à 2 minutes.
- **Variables d'environnement**, à régler dans Render, onglet *Environment* :
  - `GEMINI_API_KEY` : clé de l'API Gemini (Google AI Studio). Sans elle, les plans récents (avec texte) sont traités normalement, mais les anciens plans sans texte ne sont pas lus.
  - `GEMINI_MODEL` (facultatif) : modèle Gemini, `gemini-3.5-flash-lite` par défaut.
  - `API_KEY` : clé des routes techniques.
- **Limite Gemini :** jamais plus de 14 requêtes par minute. En cas d'erreur 429 ou 5xx, une requête est retentée après 5 s, 5 s, 30 s puis 60 s.

## Gabarits de plans pris en charge

| Devis | Particularités |
|---|---|
| 532904 | Plan sans texte, chaussée bleu-gris : lecture par Gemini |
| 532804 | Texte réel, chaussée grise, encadré TECHNIQUE plus bas, certaines pages pivotées |
| 530805 | Texte réel, puisards dessinés en grille hachurée, petites vannes, codes composés (`AJ+REP`), feuillets F1/F2, DTSI-V en deux fichiers |
