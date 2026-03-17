# XERFI PPT Rebranding App — Plan d'implémentation

## Stack technique
- **Backend** : Python 3.11 + FastAPI + python-pptx
- **Frontend** : HTML/CSS/JS vanilla (zéro build tooling)
- **Serveur** : Uvicorn (local, `http://127.0.0.1:8000`)
- **Dépendances** : fastapi, uvicorn[standard], python-pptx, python-multipart

## Structure du projet
```
xerfi/
├── app.py                   # FastAPI : 3 routes (GET /, POST /rebrand, GET /masterdeck)
├── rebrand/
│   ├── __init__.py
│   ├── brand.py             # Constantes XERFI (couleurs, polices, dimensions)
│   ├── analyzer.py          # Détection du type de slide
│   ├── rebrander.py         # Moteur de rebranding strict
│   └── masterdeck.py        # Générateur du masterdeck vierge (9 slides)
├── frontend/
│   ├── index.html
│   ├── style.css            # UI thème dark navy XERFI
│   └── app.js
└── requirements.txt
```

---

## Palette XERFI (`brand.py`)

| Nom | Hex | Rôle |
|---|---|---|
| Bleu profond | #19256f | Fond sombre, titres dark |
| Bleu vif | #0157bd | Fond panneau, séries chart 1 |
| Turquoise clair | #40d3e2 | Accent principal, logo FG |
| Vert-bleu doux | #43d1a1 | Accent 2, titres d'étapes |
| Vert menthe | #80ED99 | Accent 3 |
| Jaune | #f8b700 | CTA, numéros d'étapes |
| Orange | #ff6e26 | Accent highlight |
| Bleu lagon | #6efced | Accent digital foncé |
| Blanc | #ffffff | Fonds clairs, texte sur foncé |
| Noir | #000000 | Logo BG |

**Ordre séquentiel graphiques** : #0157bd → #40d3e2 → #43d1a1 → #80ED99 → #f8b700 → #ff6e26 → #19256f → #6efced

**Polices** : `Red Hat Display` Bold (titres, 50pt) · `Inter` (corps, 18-22pt)

---

## Règles de rebranding strict

### Couleurs de formes (fills)
Remplacement inconditionnel par règles HLS :
- Luminosité > 0.85 → `#ffffff`
- Luminosité < 0.15 + saturation < 0.15 → `#000000` (logo BG)
- Luminosité < 0.35 → `#19256f`
- Teinte bleu (200°–260°) → `#0157bd`
- Teinte cyan/teal (170°–200°) → `#40d3e2`
- Teinte vert (130°–170°) → `#43d1a1`
- Teinte jaune (40°–70°) → `#f8b700`
- Teinte orange (15°–40°) → `#ff6e26`
- Fallback → distance euclidienne RGB vers la couleur XERFI la plus proche

### Couleurs de texte
- Luminosité > 0.7 → `#ffffff` (texte blanc reste blanc)
- Luminosité < 0.4 → `#19256f` (texte sombre → bleu profond)
- Sinon → `#40d3e2` (texte coloré → turquoise)

### Polices
- Placeholder TITLE / CENTER_TITLE → `Red Hat Display Bold`
- Tout le reste → `Inter`

### Graphiques
Manipulation XML directe sur `series._element` (spPr → solidFill) car l'API haut niveau python-pptx n'expose pas les couleurs de séries.

### Logo
Dessiné programmatiquement sur chaque slide (rectangle noir + texte "XERFI" turquoise), bas gauche, nommé "XERFI_LOGO" pour déduplication.

---

## Les 9 slides du masterdeck

### 1. Titre
- Photo placeholder full-bleed (rectangle gris commenté)
- Overlay rectangle navy semi-transparent
- Logo XERFI centré en haut
- Zone titre : Red Hat Display Bold 50, blanc
- Date : Inter 18, blanc
- Bloc présentateur : ligne turquoise gauche + nom gras + rôle Inter 18

### 2. Section divider
- Moitié droite : photo placeholder
- Moitié gauche : blanc
- Panneau navy centré (60% largeur) : grand numéro turquoise à gauche + titre section blanc à droite
- Logo XERFI bas gauche

### 3. Sommaire
- Fond `#19256f`
- Titre "SOMMAIRE" : Red Hat Display Bold 50, `#40d3e2`
- 5 items numérotés : Inter 22, blanc
- Ligne décorative turquoise droite

### 4. Texte simple
- Fond blanc
- Titre : Red Hat Display Bold 50, `#19256f`
- Ligne horizontale turquoise sous titre (2pt)
- Corps : Inter 20, `#19256f`
- Logo XERFI bas gauche

### 5. Split A — Contenu + panneau bleu droit
- Gauche (65%) : blanc, titre + sous-titre + corps
- Droite (35%) : rectangle `#0157bd` + texte blanc
- "Logo client" cercle placeholder haut droite
- Logo XERFI bas gauche

### 6. Split B — Panneau bleu gauche + étapes droite
- Gauche (45%) : fond `#0157bd`, titre blanc + corps blanc + photo placeholder
- Droite (55%) : blanc, numéros d'étapes en jaune `#f8b700` (très grand), titres étapes `#43d1a1`, corps `#19256f`
- "Logo client" cercle placeholder haut droite
- Logo XERFI bas gauche

### 7. Cards 2×2
- Fond blanc
- Titre très grand : Red Hat Display Bold, `#19256f`
- 4 cartes : zone icône (`#40d3e2` clair) + titre (fond noir, texte `#40d3e2`) + corps blanc
- Décoration organique subtile bas droite (ondulation)
- Logo XERFI bas gauche

### 8. Data / Chart
- Fond blanc
- Titre : Red Hat Display Bold 50, `#19256f`
- BarChart python-pptx avec 3 séries, couleurs XERFI séquentielles
- Logo XERFI bas gauche

### 9. Contact / Closing
- Gauche (45%) : blanc — titre, photo placeholder avec bordure gauche `#0157bd`, nom en `#40d3e2`, poste gras, email
- Droite (55%) : gradient bleu `#0157bd` + logo XERFI grand centré + tagline "Where insight drives action"

---

## API FastAPI

| Méthode | Route | Description |
|---|---|---|
| GET | `/` | Sert `frontend/index.html` |
| POST | `/rebrand` | Upload .pptx → retourne .pptx rebrandé |
| GET | `/masterdeck` | Génère et retourne le masterdeck vierge |

Réponses binaires via `StreamingResponse` + `io.BytesIO` (pas de fichiers temp sur disque).

## Frontend

Interface dark navy en 2 cartes côte à côte :
- **Rebrand un PPT** : drag & drop, upload, barre de progression (XHR pour progress events), téléchargement
- **Masterdeck vierge** : bouton "Générer", spinner, téléchargement

## Lancer l'app

```bash
pip install -r requirements.txt
uvicorn app:app --reload --host 127.0.0.1 --port 8000
```

Ouvrir `http://127.0.0.1:8000`

## Points techniques délicats

1. **Couleurs de thème** (MSO_COLOR_TYPE.THEME) : résoudre via `fore_color.theme_color` puis réécrire en RGB explicite
2. **Gradient stops** : API python-pptx limitée → fallback manipulation XML directe via lxml si nécessaire
3. **Fills hérités des layouts** : forcer via `<p:spPr><a:solidFill>` directement dans le XML du shape
4. **Charts** : seule la manipulation XML (`c:spPr`) est viable pour les couleurs de séries
