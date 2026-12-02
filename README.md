# Service plans

Service de découpage en tuiles et d'annotation de plans PDF, appelé par un workflow n8n.

- `GET /health` : vérification (sans clé)
- `POST /tiles` : PDF en entrée, tuiles des zones de rue en sortie
- `POST /annotate` : PDF + détections en entrée, PDF annoté et décompte en sortie

Les routes `/tiles` et `/annotate` exigent l'en-tête `X-API-Key`, qui doit correspondre à la variable d'environnement `API_KEY`.
