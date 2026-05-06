"""
utils.py — Utilitaires partagés
Chargement de la configuration, setup du logger, extraction de domaines.
"""

import json
import logging
import sys
from pathlib import Path
from urllib.parse import urlparse


# ──────────────────────────────────────────
# CONFIGURATION
# ──────────────────────────────────────────

def load_config(path: str = "config.json") -> dict:
    """
    Charge la configuration depuis un fichier JSON.
    Lève une exception claire si le fichier est introuvable ou invalide.
    """
    config_path = Path(path)
    if not config_path.exists():
        raise FileNotFoundError(f"Fichier de configuration introuvable : {path}")
    try:
        with open(config_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except json.JSONDecodeError as e:
        raise ValueError(f"config.json invalide : {e}")


# ──────────────────────────────────────────
# LOGGER
# ──────────────────────────────────────────

def setup_logger(config: dict) -> logging.Logger:
    """
    Configure et retourne un logger avec handlers console et fichier.
    Niveau, fichier de sortie et activation console configurables via config.json.
    """
    log_cfg = config.get("logging", {})
    level   = getattr(logging, log_cfg.get("level", "INFO").upper(), logging.INFO)
    logfile = log_cfg.get("file", "b2b_checker.log")
    console = log_cfg.get("console", True)

    logger = logging.getLogger("b2b_checker")
    logger.setLevel(level)
    logger.handlers.clear()

    formatter = logging.Formatter(
        fmt="%(asctime)s  [%(levelname)-8s]  %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S"
    )

    # Handler fichier
    fh = logging.FileHandler(logfile, encoding="utf-8")
    fh.setFormatter(formatter)
    logger.addHandler(fh)

    # Handler console (optionnel)
    if console:
        ch = logging.StreamHandler(sys.stdout)
        ch.setFormatter(formatter)
        logger.addHandler(ch)

    return logger


# ──────────────────────────────────────────
# EXTRACTION DE DOMAINE
# ──────────────────────────────────────────

def extract_domain_from_url(url: str) -> str | None:
    """
    Extrait le domaine propre depuis une URL.
    Exemples :
        https://www.patrimoniale.fr/contact  →  patrimoniale.fr
        patrimoniale.fr                      →  patrimoniale.fr
    Retourne None si l'extraction échoue.
    """
    if not url or not isinstance(url, str):
        return None

    url = url.strip().lower()
    if not url.startswith("http"):
        url = "https://" + url

    try:
        netloc = urlparse(url).netloc
        # Supprimer le préfixe www. et sous-domaines inutiles
        domain = netloc.replace("www.", "").strip()
        return domain if domain else None
    except Exception:
        return None


def extract_domain_from_email(email: str) -> str | None:
    """
    Extrait le domaine depuis une adresse email.
    Exemple : contact@patrimoniale.fr  →  patrimoniale.fr
    Retourne None si l'email est invalide.
    """
    if not email or not isinstance(email, str):
        return None

    email = email.strip().lower()
    if "@" not in email:
        return None

    parts = email.split("@")
    domain = parts[-1].strip()
    return domain if "." in domain else None


# ──────────────────────────────────────────
# NETTOYAGE DE VALEURS EXCEL
# ──────────────────────────────────────────

def clean_value(value) -> str | None:
    """
    Nettoie une valeur lue depuis pandas (gère NaN, None, espaces).
    Retourne None si la valeur est vide.
    """
    import math
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    cleaned = str(value).strip()
    return cleaned if cleaned else None
