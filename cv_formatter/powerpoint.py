"""CV source en PowerPoint : signale ce qui mérite une relecture (plusieurs personnes, pas un CV, diapositives masquées).

La lecture elle-même passe par le PDF, comme pour Word (pdf_source.py). Ici, uniquement des remarques pour le
rapport : une fausse alerte coûte un coup d'œil, un mélange de deux consultants coûte bien plus."""

from __future__ import annotations

import re
import unicodedata
from pathlib import Path

from pptx import Presentation

_EMAIL = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
# Rubriques écrites une seule fois par CV (« Expériences » se répète, elle, d'une diapositive à la suivante).
_UNE_FOIS = {
    "formation", "formations", "formation et certifications", "formations et certifications", "diplomes", "etudes",
    "education", "langues", "languages",
}
_INDICES = re.compile(r"\b(?:experiences?|formations?|competences?|diplomes?|parcours|missions?|langues|education|skills|languages|curriculum|cv)\b")


def _plier(texte: str) -> str:
    texte = "".join(c for c in unicodedata.normalize("NFD", texte) if not unicodedata.combining(c)).lower()
    return re.sub(r"\s+", " ", texte.replace("&", "et")).strip(" .:|-–—•")


def _masquees(path: Path) -> int:
    try:
        return sum(1 for slide in Presentation(str(path)).slides if slide.element.get("show") in ("0", "false"))
    except Exception:  # ancien format .ppt, ou fichier que LibreOffice lit mieux que python-pptx
        return 0


def remarques(path: Path, texte: str) -> list[str]:
    """`texte` : SourceDocument.text, une section « --- Page N --- » par diapositive visible."""
    diapositives = [d for d in re.split(r"^--- Page \d+ ---$", texte, flags=re.M) if d.strip()]
    notes: list[str] = []
    rubriques = [{_plier(ligne) for ligne in d.splitlines()} & _UNE_FOIS for d in diapositives]
    repetee = any(sum(r in presentes for presentes in rubriques) >= 2 for r in _UNE_FOIS)
    if repetee or len({e.lower() for e in _EMAIL.findall(texte)}) >= 2:
        notes.append("PowerPoint : ce fichier semble contenir les CV de plusieurs personnes, or il est traité comme un seul CV. "
                     "Vérifier ; au besoin, déposer un fichier par consultant.")
    elif not _INDICES.search(_plier(texte)):
        notes.append("PowerPoint : ce fichier ne ressemble pas à un CV (aucune rubrique habituelle trouvée). Vérifier.")
    masquees = _masquees(path)
    if masquees:
        notes.append(f"PowerPoint : {masquees} diapositive(s) masquée(s), non reprise(s).")
    return notes
