"""
checker.py — Moteur de vérification B2B
Vérification HTTP des sites, logique métier, traitement concurrent.
"""

import logging
import requests
from concurrent.futures import ThreadPoolExecutor, as_completed
from tqdm import tqdm

from utils import (
    extract_domain_from_url,
    extract_domain_from_email,
    clean_value,
)

logger = logging.getLogger("b2b_checker")


# ──────────────────────────────────────────
# VÉRIFICATION HTTP D'UN SITE
# ──────────────────────────────────────────

def check_website(url: str, timeout: int, user_agent: str, max_redirects: int) -> dict:
    """
    Vérifie si un site web est accessible via une requête HTTP GET.

    Retourne un dict avec :
        - statut_site   : "UP" | "DOWN"
        - code_http     : code de statut (int) ou message d'erreur (str)
        - url_finale    : URL après redirections éventuelles
    """
    result = {"statut_site": "DOWN", "code_http": None, "url_finale": None}

    if not url:
        result["code_http"] = "URL_MANQUANTE"
        return result

    raw = url.strip().lower()
    if not raw.startswith("http"):
        url = "https://" + url.strip()

    headers = {"User-Agent": user_agent}

    try:
        session = requests.Session()
        session.max_redirects = max_redirects
        resp = session.get(
            url,
            headers=headers,
            timeout=timeout,
            allow_redirects=True,
        )
        result["code_http"]   = resp.status_code
        result["url_finale"]  = resp.url
        result["statut_site"] = "UP" if resp.status_code < 400 else "DOWN"

    except requests.exceptions.ConnectionError:
        result["code_http"] = "DNS_ERROR"
    except requests.exceptions.Timeout:
        result["code_http"] = "TIMEOUT"
    except requests.exceptions.TooManyRedirects:
        result["code_http"] = "TOO_MANY_REDIRECTS"
    except requests.exceptions.SSLError:
        result["code_http"] = "SSL_ERROR"
    except requests.exceptions.RequestException as e:
        result["code_http"] = f"REQUEST_ERROR"
        logger.debug(f"Erreur requête [{url}] : {e}")

    return result


# ──────────────────────────────────────────
# LOGIQUE MÉTIER PAR LIGNE
# ──────────────────────────────────────────

def process_row(row: dict, http_cfg: dict) -> dict:
    """
    Traite une ligne complète du fichier Excel.

    Effectue :
        1. Extraction et nettoyage des champs
        2. Vérification HTTP du site
        3. Extraction des domaines (site + email)
        4. Comparaison domaines
        5. Calcul du résultat final (VALID / SUSPECT)

    Retourne un dict enrichi avec tous les champs de résultat.
    """
    nom     = clean_value(row.get("nom"))
    siret   = clean_value(row.get("siret"))
    adresse = clean_value(row.get("adresse"))
    site    = clean_value(row.get("site_web"))
    email   = clean_value(row.get("email"))

    logger.debug(f"Traitement : {nom} | {site}")

    # ── Vérification HTTP ──────────────────
    http_result = check_website(
        url=site or "",
        timeout=http_cfg["timeout"],
        user_agent=http_cfg["user_agent"],
        max_redirects=http_cfg["max_redirects"],
    )

    # ── Extraction des domaines ────────────
    domaine_site  = extract_domain_from_url(site)   if site  else None
    domaine_email = extract_domain_from_email(email) if email else None

    # ── Comparaison des domaines ───────────
    if domaine_site and domaine_email:
        coherence = "MATCH" if domaine_site == domaine_email else "MISMATCH"
    else:
        coherence = "INCONNU"

    # ── Résultat final (logique métier) ────
    # VALID  : site UP  ET domaines identiques
    # SUSPECT: site DOWN OU domaines différents
    if http_result["statut_site"] == "UP" and coherence == "MATCH":
        resultat_final = "VALID"
    else:
        resultat_final = "SUSPECT"

    logger.info(
        f"{nom or 'N/A':30} | "
        f"Site:{http_result['statut_site']:4} | "
        f"Email:{coherence:8} | "
        f"→ {resultat_final}"
    )

    return {
        # Données source
        "nom":     nom     or "",
        "siret":   siret   or "",
        "adresse": adresse or "",
        "site_web": site   or "",
        "email":   email   or "",
        # Résultats de vérification
        "statut_site":     http_result["statut_site"],
        "code_http":       str(http_result["code_http"] or ""),
        "url_finale":      http_result["url_finale"] or "",
        "domaine_site":    domaine_site  or "",
        "domaine_email":   domaine_email or "",
        "coherence_email": coherence,
        "resultat_final":  resultat_final,
    }


# ──────────────────────────────────────────
# TRAITEMENT CONCURRENT AVEC BARRE DE PROGRESSION
# ──────────────────────────────────────────

def run_checks(rows: list[dict], config: dict) -> list[dict]:
    """
    Lance les vérifications en parallèle via ThreadPoolExecutor.
    Affiche une barre de progression tqdm dans le terminal.

    Paramètres :
        rows   : liste de dicts (une ligne Excel = un dict)
        config : configuration complète chargée depuis config.json

    Retourne une liste de résultats dans l'ordre original.
    """
    http_cfg     = config["http"]
    max_workers  = config["concurrency"]["max_workers"]
    total        = len(rows)
    results      = [None] * total

    logger.info(f"Démarrage vérification — {total} entrée(s) | {max_workers} workers parallèles")

    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        # Soumettre toutes les tâches
        futures = {
            executor.submit(process_row, row, http_cfg): idx
            for idx, row in enumerate(rows)
        }

        # Collecter les résultats au fur et à mesure
        with tqdm(
            total=total,
            desc="  Vérification",
            unit="entrée",
            bar_format="{l_bar}{bar}| {n_fmt}/{total_fmt} [{elapsed}<{remaining}]",
            colour="yellow",
        ) as pbar:
            for future in as_completed(futures):
                idx = futures[future]
                try:
                    results[idx] = future.result()
                except Exception as e:
                    logger.error(f"Erreur inattendue ligne {idx} : {e}")
                    results[idx] = {"resultat_final": "ERREUR", "nom": str(e)}
                finally:
                    pbar.update(1)

    logger.info("Vérification terminée.")
    return results
