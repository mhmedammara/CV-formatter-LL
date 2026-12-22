"""Lots de CV du service web : fichiers déposés, état du traitement, résultats.

Tout est stocké sous forme de fichiers dans DONNEES (sur Cloud Run : un bucket Cloud Storage monté comme
dossier, partagé par le service web et le job de traitement ; en local : un dossier du projet) :

    lots/<id>/lot.json        qui, quand, options, fichiers déposés          (écrit par le service web)
    lots/<id>/entree/…        CV déposés
    lots/<id>/statut.json     avancement du traitement                        (écrit par le job)
    lots/<id>/sortie/…        nominatif/ et anonyme/ : PPTX, PDF, rapport.md, rapport.json, photos/
    lots/<id>/sortie/resultats.zip
    auteurs/<empreinte>.json  lots lancés par un utilisateur, du plus récent au plus ancien (historique
                              sans parcourir les lots de tout le monde)
    cache/<sha256>.json       extractions et contre-vérifications, partagées entre lots (un CV déjà
                              traité n'est pas renvoyé à OpenAI)

Le bucket supprime tout automatiquement au bout de RETENTION_JOURS (règle de cycle de vie, cf. deploiement/).
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
import re
import unicodedata
import uuid
from collections import OrderedDict
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from ..config import PROJECT_ROOT

DONNEES = Path(os.environ.get("CV_FORMATTER_DONNEES") or PROJECT_ROOT / "donnees-web")
RETENTION_JOURS = int(os.environ.get("CV_FORMATTER_RETENTION_JOURS", "30"))
MAX_FICHIERS = int(os.environ.get("CV_FORMATTER_MAX_FICHIERS", "50"))
MAX_TAILLE = 30 * 1024 * 1024  # Cloud Run refuse les requêtes de plus de 32 Mio
EXTENSIONS = {".pdf", ".docx", ".doc", ".odt", ".rtf", ".pptx", ".ppt", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".zip"}
VERSIONS = {"nominatif": "CV nominatifs", "anonyme": "CV anonymes"}
_ID = re.compile(r"^[0-9a-f]{32}$")


class LotIntrouvable(LookupError):
    pass


@dataclass
class Options:
    versions: list[str] = field(default_factory=lambda: ["nominatif"])  # « nominatif » et/ou « anonyme »
    sans_coordonnees: bool = False

    @classmethod
    def lire(cls, data: dict[str, Any] | None) -> Options:
        data = data or {}
        versions = [v for v in data.get("versions", ["nominatif"]) if v in VERSIONS] or ["nominatif"]
        return cls(sorted(set(versions), key=list(VERSIONS).index), bool(data.get("sans_coordonnees")))


@dataclass
class Lot:
    id: str
    auteur: str
    cree_le: str
    options: Options
    fichiers: list[dict[str, Any]] = field(default_factory=list[dict[str, Any]])  # nom, taille
    lance_le: str | None = None

    @property
    def dossier(self) -> Path:
        return dossier_lot(self.id)

    def enregistrer(self) -> None:
        self.dossier.mkdir(parents=True, exist_ok=True)
        ecrire_json(self.dossier / "lot.json", asdict(self))


def maintenant() -> str:
    return dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds")


def ecrire_json(path: Path, data: dict[str, Any]) -> None:
    """Écriture d'un seul tenant : sur le bucket monté, le fichier n'est publié qu'à la fermeture."""
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")


def lire_json(path: Path) -> dict[str, Any] | None:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def dossier_lot(lot_id: str) -> Path:
    if not _ID.match(lot_id):
        raise LotIntrouvable(lot_id)
    return DONNEES / "lots" / lot_id


def creer(auteur: str, options: Options) -> Lot:
    lot = Lot(uuid.uuid4().hex, auteur, maintenant(), options)
    lot.enregistrer()
    return lot


def charger(lot_id: str) -> Lot:
    data = lire_json(dossier_lot(lot_id) / "lot.json")
    if data is None:
        raise LotIntrouvable(lot_id)
    return Lot(data["id"], data.get("auteur", ""), data.get("cree_le", ""), Options.lire(data.get("options")),
               data.get("fichiers", []), data.get("lance_le"))


# Lots terminés (ou en échec) : plus rien n'y change, on les garde en mémoire pour ne pas relire le bucket
# (≈ 50 à 100 ms par fichier lu). Les lots en cours sont toujours relus : l'avancement reste à jour.
FIGES = ("termine", "echec")
_memoire: OrderedDict[str, tuple[Lot, dict[str, Any]]] = OrderedDict()
MEMOIRE_MAX = 500


def charger_avec_statut(lot_id: str) -> tuple[Lot, dict[str, Any]]:
    if lot_id in _memoire:
        _memoire.move_to_end(lot_id)
        return _memoire[lot_id]
    lot = charger(lot_id)
    etat = statut(lot)
    if etat.get("etat") in FIGES:
        _memoire[lot_id] = (lot, etat)
        while len(_memoire) > MEMOIRE_MAX:
            _memoire.popitem(last=False)
    return lot, etat


def statut(lot: Lot) -> dict[str, Any]:
    if lot.lance_le is None:
        return {"etat": "brouillon"}
    return lire_json(lot.dossier / "statut.json") or {"etat": "en_attente", "maj": lot.lance_le}


def ecrire_statut(lot_id: str, etat: str, **details: Any) -> None:
    ecrire_json(dossier_lot(lot_id) / "statut.json", {"etat": etat, "maj": maintenant(), **details})


def nom_de_fichier(nom: str, existants: set[str]) -> str:
    """Nom sûr (ni dossier, ni caractère de contrôle), unique dans le lot, extension conservée."""
    nom = unicodedata.normalize("NFC", nom).replace("\\", "/").split("/")[-1]
    nom = re.sub(r'[\x00-\x1f<>:"|?*]', "", nom).strip().lstrip(".") or "cv"
    racine, extension = os.path.splitext(nom)
    racine, extension = racine[:120].strip() or "cv", extension.lower()
    candidat, n = f"{racine}{extension}", 2
    # Noms distincts sans tenir compte de la casse ni de l'extension (« CV.pdf » et « cv.docx »).
    pris = {os.path.splitext(e)[0].lower() for e in existants}
    while os.path.splitext(candidat)[0].lower() in pris:
        candidat, n = f"{racine} ({n}){extension}", n + 1
    return candidat


def _index(auteur: str) -> Path:
    return DONNEES / "auteurs" / f"{hashlib.sha256(auteur.encode()).hexdigest()[:32]}.json"


def _ids_de(auteur: str) -> list[str]:
    """Identifiants des lots lancés par l'utilisateur, du plus récent au plus ancien. Sans index (lots lancés
    avant son introduction), il est construit une fois en parcourant tous les lots."""
    data = lire_json(_index(auteur))
    if data is not None:
        return list(data.get("lots", []))
    trouves: list[tuple[str, str]] = []
    racine = DONNEES / "lots"
    for dossier in racine.iterdir() if racine.is_dir() else []:
        lot = lire_json(dossier / "lot.json")
        if lot and lot.get("auteur") == auteur and lot.get("lance_le"):
            trouves.append((lot.get("cree_le", ""), lot["id"]))
    ids = [i for _, i in sorted(trouves, reverse=True)]
    ecrire_json(_index(auteur), {"lots": ids})
    return ids


def indexer(lot: Lot) -> None:
    """Ajoute un lot lancé en tête de l'historique de son auteur."""
    ids = _ids_de(lot.auteur)
    ecrire_json(_index(lot.auteur), {"lots": [lot.id] + [i for i in ids if i != lot.id]})


def consultants(lot: Lot) -> list[str]:
    """Consultants du lot, pour l'historique : vrais noms notés par le traitement (consultants.json, hors des
    livrables : un CV anonyme ne porte que des initiales) ; lots plus anciens : nom affiché sur le CV nominatif,
    sinon nom du fichier déposé (toujours « Prénom Nom »). Avant traitement : noms des fichiers."""
    sortie = lot.dossier / "sortie"
    notes = lire_json(lot.dossier / "consultants.json")
    nominatif = lire_json(sortie / "nominatif" / "rapport.json")
    anonyme = lire_json(sortie / "anonyme" / "rapport.json")
    if notes is None and nominatif is None and anonyme is not None:
        notes = _noms_depuis_le_cache(lot, anonyme)  # lot anonyme traité avant consultants.json
    rapport = notes or nominatif or anonyme
    if rapport is None:
        return [_nom_de_fichier(f["nom"]) for f in lot.fichiers if not f["nom"].lower().endswith(".zip")]
    vrais = rapport is notes or rapport is nominatif
    # « Consultant » : CV sans nom (déjà anonymisé à la source), le nom du fichier en dit plus.
    return [(cv.get("nom") if vrais and cv.get("nom") != "Consultant" else None) or _nom_de_fichier(cv.get("source", ""))
            for cv in rapport.get("cv", [])]


def _noms_depuis_le_cache(lot: Lot, rapport: dict[str, Any]) -> dict[str, Any] | None:
    """Vrais noms d'un lot anonyme traité avant l'écriture de consultants.json : lus dans l'extraction en cache
    (empreinte du CV d'origine), puis notés dans consultants.json pour les affichages suivants."""
    from ..contenu import name_order_from_filename
    from ..render_pptx import display_name
    from ..schema import CV

    entrees: list[dict[str, Any]] = []
    for cv in rapport.get("cv", []):
        nom = None
        original = lot.dossier / "sortie" / "anonyme" / cv["original"] if cv.get("original") else None
        if original is not None and original.is_file():
            cache = lire_json(DONNEES / "cache" / f"{hashlib.sha256(original.read_bytes()).hexdigest()}.json")
            try:
                extrait = CV.model_validate((cache or {})["cv"])
            except Exception:
                extrait = None
            if extrait is not None and (extrait.prenom or extrait.nom):
                name_order_from_filename(extrait, cv.get("source", ""), "")
                nom = display_name(extrait)
        entrees.append({"source": cv.get("source", ""), "nom": nom})
    notes = {"cv": entrees}
    try:
        ecrire_json(lot.dossier / "consultants.json", notes)
    except OSError:
        pass
    return notes


def _nom_de_fichier(nom: str) -> str:
    """« 2026_CV_Dispo_M._Jade_HANNON (1).pdf » -> « Jade HANNON »."""
    texte = re.sub(r"\(\d+\)", " ", Path(nom).stem).replace("_", " ")
    texte = re.sub(r"(?i)\b(\d{4}(-\d{2}){0,2}|cv|dispo|m|mme|mr|mlle)\b\.?", " ", texte)
    return " ".join(texte.split()).strip(" -–") or Path(nom).stem


def _sans_accents(texte: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", texte.lower()) if not unicodedata.combining(c))


# Lignes d'historique des lots terminés, par utilisateur : en mémoire, et dans auteurs/<empreinte>.resumes.json
# pour survivre à l'arrêt de l'instance. Une page ou une recherche coûte ainsi une lecture au lieu de deux ou
# trois par lot (≈ 50 à 100 ms chacune sur le bucket).
_resumes_memoire: dict[str, dict[str, dict[str, Any]]] = {}


def _resumes(auteur: str) -> dict[str, dict[str, Any]]:
    if auteur not in _resumes_memoire:
        _resumes_memoire[auteur] = lire_json(_index(auteur).with_suffix(".resumes.json")) or {}
    return _resumes_memoire[auteur]


def _expire(cree_le: str) -> bool:
    """Lot effacé par la règle de cycle de vie du bucket (âge compté depuis sa création)."""
    if not RETENTION_JOURS or not cree_le:
        return False
    return dt.datetime.now(dt.timezone.utc) - dt.datetime.fromisoformat(cree_le) > dt.timedelta(days=RETENTION_JOURS)


def lots_de(auteur: str, page: int = 1, par_page: int = 20, recherche: str = "") -> dict[str, Any]:
    """Une page de l'historique d'un utilisateur ; seuls les lots de la page sont lus. Avec `recherche`
    (prénom, nom, ou les deux dans n'importe quel ordre), tous ses lots sont parcourus et filtrés."""
    ids = _ids_de(auteur)
    mots = _sans_accents(recherche).split()
    trouves: list[dict[str, Any]] = []
    disparus: list[str] = []

    resumes = _resumes(auteur)
    nouveaux = False

    def vue(lot_id: str) -> dict[str, Any] | None:
        nonlocal nouveaux
        ligne = resumes.get(lot_id)
        if ligne is not None and _expire(ligne["cree_le"]):  # supprimé par la règle de conservation
            disparus.append(lot_id)
            return None
        if ligne is None:
            try:
                lot, etat = charger_avec_statut(lot_id)
            except LotIntrouvable:  # supprimé par la règle de conservation
                disparus.append(lot_id)
                return None
            ligne = {"id": lot.id, "cree_le": lot.cree_le, "fichiers": len(lot.fichiers), "options": asdict(lot.options),
                     "statut": etat.get("etat"), "consultants": consultants(lot),
                     "archive": any(f["nom"].lower().endswith(".zip") for f in lot.fichiers)}
            if ligne["statut"] in FIGES:  # plus rien n'y changera : gardé dans le résumé de l'utilisateur
                resumes[lot_id] = ligne
                nouveaux = True
        if mots and not any(all(m in _sans_accents(n) for m in mots) for n in ligne["consultants"]):
            return None
        return ligne

    if mots:
        tous = [v for i in ids if (v := vue(i))]
        pages = max(1, -(-len(tous) // par_page))
        page = min(max(1, page), pages)
        trouves, total = tous[(page - 1) * par_page:page * par_page], len(tous)
    else:
        pages = max(1, -(-len(ids) // par_page))
        page = min(max(1, page), pages)
        trouves = [v for i in ids[(page - 1) * par_page:page * par_page] if (v := vue(i))]
        total = len(ids) - len(disparus)
    if disparus:
        ecrire_json(_index(auteur), {"lots": [i for i in _ids_de(auteur) if i not in disparus]})
        for lot_id in disparus:
            nouveaux = resumes.pop(lot_id, None) is not None or nouveaux
    if nouveaux:
        try:
            ecrire_json(_index(auteur).with_suffix(".resumes.json"), resumes)
        except OSError:
            pass
    return {"lots": trouves, "page": page, "pages": pages, "total": total}
