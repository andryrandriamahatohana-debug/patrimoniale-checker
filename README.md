# 🤖 B2B Checker — v2.0

Outil professionnel de vérification automatique de fiches d'entreprises.

## Fonctionnalités

- Vérification HTTP des sites web (UP / DOWN)
- Extraction et comparaison des domaines email / site
- Résultat final : **VALID** ou **SUSPECT**
- Traitement concurrent (10 workers par défaut)
- Barre de progression en temps réel
- Export Excel coloré professionnel
- Logging complet (console + fichier)

## Installation

```bash
pip install -r requirements.txt
```

## Utilisation

```bash
# Créer un fichier de démonstration
python main.py --demo

# Lancer la vérification
python main.py input.xlsx output.xlsx

# Avec un fichier de config personnalisé
python main.py input.xlsx output.xlsx --config config.json
```

## Format du fichier d'entrée

| Colonne  | Description              | Exemple                    |
|----------|--------------------------|----------------------------|
| nom      | Nom de la société        | La Patrimoniale            |
| siret    | Numéro SIRET             | 12345678900001             |
| adresse  | Adresse complète         | 12 rue de la Paix, Paris   |
| site_web | URL du site              | https://patrimoniale.fr    |
| email    | Email public             | contact@patrimoniale.fr    |

## Configuration (config.json)

| Clé                        | Valeur par défaut | Description                    |
|----------------------------|-------------------|--------------------------------|
| http.timeout               | 8                 | Timeout HTTP en secondes       |
| http.max_redirects         | 5                 | Redirections max autorisées    |
| concurrency.max_workers    | 10                | Workers parallèles             |
| logging.level              | INFO              | Niveau de log                  |

## Résultats générés

| Colonne          | Valeurs possibles             |
|------------------|-------------------------------|
| statut_site      | UP / DOWN                     |
| code_http        | 200, 404, TIMEOUT, DNS_ERROR… |
| domaine_site     | ex: patrimoniale.fr           |
| domaine_email    | ex: patrimoniale.fr           |
| coherence_email  | MATCH / MISMATCH / INCONNU    |
| resultat_final   | **VALID** / **SUSPECT**       |

## Logique métier

```
VALID   = site UP  + domaine email == domaine site
SUSPECT = site DOWN OU domaine email != domaine site
```

## Déploiement

### Render.com
```
Build Command : pip install -r requirements.txt
```

### Docker
```bash
docker build -t b2b-checker .
docker run -v $(pwd):/app b2b-checker python main.py input.xlsx output.xlsx
```
