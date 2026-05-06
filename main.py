"""
main.py — Point d'entrée CLI
B2B Checker : vérification automatique de fiches d'entreprises.

Usage :
    python main.py input.xlsx output.xlsx
    python main.py input.xlsx output.xlsx --config config.json
"""

import sys
import argparse
import logging
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment

from utils import load_config, setup_logger
from checker import run_checks


# ──────────────────────────────────────────
# LECTURE DU FICHIER EXCEL
# ──────────────────────────────────────────

def read_input(path: str, required_cols: list[str], sheet_index: int) -> list[dict]:
    """
    Lit le fichier Excel d'entrée et valide les colonnes requises.
    Retourne une liste de dicts (une ligne = un dict).
    Lève ValueError si colonnes manquantes ou fichier vide.
    """
    file_path = Path(path)
    if not file_path.exists():
        raise FileNotFoundError(f"Fichier introuvable : {path}")
    if file_path.suffix.lower() not in (".xlsx", ".xls"):
        raise ValueError(f"Format non supporté : {file_path.suffix} (attendu : .xlsx ou .xls)")

    df = pd.read_excel(path, sheet_name=sheet_index)

    # Normaliser les noms de colonnes
    df.columns = [str(c).strip().lower().replace(" ", "_") for c in df.columns]

    # Vérifier les colonnes requises
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(
            f"Colonnes manquantes dans le fichier : {missing}\n"
            f"Colonnes détectées : {list(df.columns)}"
        )

    if df.empty:
        raise ValueError("Le fichier Excel est vide.")

    return df.to_dict(orient="records")


# ──────────────────────────────────────────
# EXPORT DU RAPPORT EXCEL
# ──────────────────────────────────────────

def write_output(results: list[dict], path: str) -> None:
    """
    Exporte les résultats dans un fichier Excel mis en forme.
    Applique des couleurs selon le résultat final (VALID / SUSPECT).
    """
    df = pd.DataFrame(results)

    # Ordre et renommage des colonnes pour la lisibilité
    col_order = [
        "nom", "siret", "adresse", "site_web", "email",
        "statut_site", "code_http", "url_finale",
        "domaine_site", "domaine_email", "coherence_email", "resultat_final"
    ]
    col_labels = {
        "nom":             "Société",
        "siret":           "SIRET",
        "adresse":         "Adresse",
        "site_web":        "Site Web",
        "email":           "Email",
        "statut_site":     "Statut Site",
        "code_http":       "Code HTTP",
        "url_finale":      "URL Finale",
        "domaine_site":    "Domaine Site",
        "domaine_email":   "Domaine Email",
        "coherence_email": "Cohérence Email",
        "resultat_final":  "Résultat Final",
    }

    existing = [c for c in col_order if c in df.columns]
    df = df[existing].rename(columns=col_labels)
    df.to_excel(path, index=False)

    # ── Mise en forme ─────────────────────
    wb = load_workbook(path)
    ws = wb.active

    FILLS = {
        "VALID":    PatternFill("solid", fgColor="C6EFCE"),
        "SUSPECT":  PatternFill("solid", fgColor="FFC7CE"),
        "UP":       PatternFill("solid", fgColor="E2EFDA"),
        "DOWN":     PatternFill("solid", fgColor="FFE0E0"),
        "MATCH":    PatternFill("solid", fgColor="DDEEFF"),
        "MISMATCH": PatternFill("solid", fgColor="FFEB9C"),
        "HEADER":   PatternFill("solid", fgColor="1E293B"),
    }

    # En-tête
    for cell in ws[1]:
        cell.fill      = FILLS["HEADER"]
        cell.font      = Font(bold=True, color="FFFFFF", size=11)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # Lignes de données
    col_idx = {cell.value: cell.column for cell in ws[1]}

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            val = str(cell.value or "")
            for key, fill in FILLS.items():
                if key in val and key != "HEADER":
                    cell.fill = fill
                    if key in ("VALID", "SUSPECT"):
                        cell.font = Font(bold=True)
                    break

    # Ajustement des largeurs
    for col in ws.columns:
        max_len = max(
            (len(str(c.value or "")) for c in col),
            default=10
        )
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 50)

    # Freeze la première ligne
    ws.freeze_panes = "A2"

    wb.save(path)


# ──────────────────────────────────────────
# RAPPORT RÉSUMÉ TERMINAL
# ──────────────────────────────────────────

def print_summary(results: list[dict], elapsed: float) -> None:
    """Affiche un rapport résumé dans le terminal après traitement."""
    total   = len(results)
    valid   = sum(1 for r in results if r.get("resultat_final") == "VALID")
    suspect = sum(1 for r in results if r.get("resultat_final") == "SUSPECT")
    pct     = round(valid / total * 100) if total > 0 else 0

    print("\n" + "═" * 55)
    print("  📊  RAPPORT DE VÉRIFICATION B2B")
    print("═" * 55)
    print(f"  Total analysé    : {total:>4} entrées")
    print(f"  ✅ VALID          : {valid:>4}  ({pct}%)")
    print(f"  ⚠️  SUSPECT        : {suspect:>4}  ({100 - pct}%)")
    print(f"  ⏱️  Durée totale   : {elapsed:.1f}s")
    print("═" * 55 + "\n")


# ──────────────────────────────────────────
# DÉMONSTRATION : CRÉER UN FICHIER INPUT TEST
# ──────────────────────────────────────────

def create_demo_input(path: str) -> None:
    """Génère un fichier Excel de démonstration."""
    data = {
        "nom":      ["La Patrimoniale", "TechVision SARL", "Agence Dupont", "FinanceExpert", "Startup Innov"],
        "siret":    ["12345678900001", "98765432100002", "11122233300003", "44455566600004", "77788899900005"],
        "adresse":  ["12 rue de la Paix, Paris", "45 av. Victor Hugo, Lyon", "8 bd Haussmann, Paris", "23 rue du Commerce, Bordeaux", "5 allée des Startups, Nantes"],
        "site_web": ["https://example.com", "https://httpbin.org", "https://agence-dupont.fr", "https://finance-expert.fr", "https://startup-innov.io"],
        "email":    ["contact@example.com", "info@httpbin.org", "contact@gmail.com", "expert@finance-expert.fr", "hello@startup-innov.io"],
    }
    pd.DataFrame(data).to_excel(path, index=False)
    print(f"✅ Fichier de démo créé : {path}")


# ──────────────────────────────────────────
# CLI
# ──────────────────────────────────────────

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="B2B Checker — Vérification automatique de fiches d'entreprises",
        formatter_class=argparse.RawTextHelpFormatter,
        epilog=(
            "Exemples :\n"
            "  python main.py input.xlsx output.xlsx\n"
            "  python main.py input.xlsx output.xlsx --config config.json\n"
            "  python main.py --demo\n"
        )
    )
    parser.add_argument("input",   nargs="?",           help="Fichier Excel d'entrée (.xlsx)")
    parser.add_argument("output",  nargs="?",           help="Fichier Excel de sortie (.xlsx)")
    parser.add_argument("--config",default="config.json", help="Chemin vers config.json (défaut : config.json)")
    parser.add_argument("--demo",  action="store_true", help="Créer un fichier input.xlsx de démonstration")
    return parser.parse_args()


def main() -> None:
    args   = parse_args()
    config = load_config(args.config)
    logger = setup_logger(config)

    # ── Mode démo ─────────────────────────
    if args.demo:
        create_demo_input("input.xlsx")
        print("Lancez ensuite : python main.py input.xlsx output.xlsx")
        sys.exit(0)

    # ── Validation des arguments ──────────
    if not args.input or not args.output:
        print("Usage : python main.py input.xlsx output.xlsx")
        print("Aide  : python main.py --help")
        sys.exit(1)

    print("\n╔══════════════════════════════════════════════════════╗")
    print("║         B2B CHECKER — v2.0 Production               ║")
    print("║         Vérification automatique de fiches B2B      ║")
    print("╚══════════════════════════════════════════════════════╝\n")

    start = datetime.now()

    # ── Lecture ───────────────────────────
    logger.info(f"Lecture du fichier : {args.input}")
    rows = read_input(
        path=args.input,
        required_cols=config["excel"]["required_columns"],
        sheet_index=config["excel"]["sheet_index"],
    )
    logger.info(f"{len(rows)} entrée(s) chargée(s)")

    # ── Vérification ──────────────────────
    results = run_checks(rows, config)

    # ── Export ────────────────────────────
    logger.info(f"Export du rapport : {args.output}")
    write_output(results, args.output)
    logger.info(f"Rapport sauvegardé : {args.output}")

    # ── Résumé terminal ───────────────────
    elapsed = (datetime.now() - start).total_seconds()
    print_summary(results, elapsed)

    print(f"  📁 Rapport Excel : {args.output}")
    print(f"  📋 Log détaillé  : {config['logging']['file']}\n")


if __name__ == "__main__":
    main()
