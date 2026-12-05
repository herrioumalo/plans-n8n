# Service plans

Service web (FastAPI, Python) qui fait le traitement lourd des plans de construction municipaux en PDF pour le workflow n8n « Plans - annoter un dossier n8n ».

Pour chaque dossier déposé dans Google Drive, le workflow produit deux résultats dans un sous-dossier `RÉSULTATS` :

- chaque plan annoté : un cercle de couleur sur chaque service à ajuster, remplacer ou contourner, et une légende avec les décomptes ;
- un classeur Excel « BILAN services », sur le modèle `modele.xlsx`.

## Déroulement

```
Google Drive (nouveau dossier « ... n8n »)
   │
   ▼
n8n : workflow principal ──► pour chaque plan PDF : sous-workflow « traiter un PDF »
   │                              │
   │                              ├─ POST /tiles      lecture du plan (texte du PDF, sinon tuiles pour Gemini)
   │                              ├─ Gemini            seulement pour les plans sans texte (étiquettes, encadré TECHNIQUE)
   │                              ├─ POST /annotate   cercles + légende, décompte par type
   │                              └─ dépôt du PDF annoté dans RÉSULTATS
   │
   ├─ POST /dtsi       lecture des annexes « Liste des rues » du DTSI-V (sans IA)
   ├─ POST /xlsx       classeur BILAN services
   └─ dépôt du classeur dans RÉSULTATS
```

### Lecture d'un plan (`core.make_tiles`)

1. **Mesure du plan sur ses traits.** Sur un rendu à 50 dpi, le service repère la zone de dessin (à gauche du cartouche, au-dessus de la bande de légende) et l'encadré « Technique(s) » (case de texte à droite de la colonne du titre vertical).
2. **Plans au format récent (avec du texte) :**
   - Les étiquettes des services sont lues directement dans le texte du PDF : un identifiant (`R04`, `P01`, `BV07`…) avec son code d'action (`CTR`, `AJ`, `CGR`…) écrit à côté ou dessous.
   - Le contenu de l'encadré TECHNIQUE est lu de la même façon : planage, couches d'enrobé, GBR.
   - Aucun appel à l'IA n'est nécessaire.
3. **Plans sans texte (dessin vectorisé) :** les zones de rue sont repérées par leur couleur de remplissage, puis découpées en tuiles de 2400 × 1600 px à 150 dpi, qui se chevauchent. Gemini lit ces tuiles dans n8n.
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
| `app.py` | Routes web et contrôle de la clé d'accès |
| `core.py` | Lecture des plans, annotation, lecture du DTSI-V |
| `xlsx_build.py` | Construction du classeur Excel |
| `modele.xlsx` | Gabarit de présentation du classeur (relevé PA26-096) |
| `Dockerfile` | Image Python 3.11 + poppler (`pdftoppm`, `pdftotext`) |
| `requirements.txt` | Dépendances Python |

## Routes

Toutes les routes POST exigent l'en-tête `X-API-Key`, égal à la variable d'environnement `API_KEY`.

| Route | Entrée | Sortie |
|---|---|---|
| `GET /health` | — | `{"ok": true}` (sert aussi à réveiller le service) |
| `POST /tiles` | `file` : plan PDF | étiquettes lues dans le texte, tuiles pour Gemini, encadré TECHNIQUE, numéro de plan |
| `POST /annotate` | `file` : plan PDF ; `detections` : liste JSON ; `diameter` (pt, 28 par défaut) | PDF annoté (base64), décompte par type, lignes à vérifier |
| `POST /dtsi` | `file` : DTSI-V | lignes des annexes, programmes de travaux |
| `POST /xlsx` | `data` : JSON de tous les plans du dossier | fichier `.xlsx` |

## Hébergement et mise à jour

- **Hébergement :** le service tourne sur Render (offre gratuite, 512 Mo de mémoire). C'est pourquoi les images sont rendues par morceaux.
- **Mise en veille :** le service s'endort après 15 minutes d'inactivité. n8n appelle `/health` avant chaque étape pour le réveiller.
- **Mise à jour :** chaque envoi sur la branche `main` de ce dépôt redéploie automatiquement le service, en 1 à 2 minutes.
- **Clé d'accès :** la variable d'environnement `API_KEY` se règle dans Render. La même clé doit être enregistrée dans n8n, dans l'identifiant « Header Auth account ».

## Gabarits de plans pris en charge

| Devis | Particularités |
|---|---|
| 532904 | Plan sans texte, chaussée bleu-gris : lecture par Gemini |
| 532804 | Texte réel, chaussée grise, encadré TECHNIQUE plus bas, certaines pages pivotées |
| 530805 | Texte réel, puisards dessinés en grille hachurée, petites vannes, codes composés (`AJ+REP`), feuillets F1/F2, DTSI-V en deux fichiers |
