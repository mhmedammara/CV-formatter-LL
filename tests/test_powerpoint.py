"""CV sources en PowerPoint (données fictives) : conversion réelle par LibreOffice, remarques, archives."""

from __future__ import annotations

import subprocess
import zipfile
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.util import Cm, Pt

from cv_formatter.__main__ import collect_files, parse_args, run
from cv_formatter.export_pdf import libreoffice
from cv_formatter.pdf_source import load_source
from cv_formatter.powerpoint import remarques

avec_libreoffice = pytest.mark.skipif(libreoffice() is None, reason="LibreOffice absent")


def _texte(slide, x: float, y: float, w: float, lignes: list[str]) -> None:
    cadre = slide.shapes.add_textbox(Cm(x), Cm(y), Cm(w), Cm(1)).text_frame
    cadre.word_wrap = True
    for i, ligne in enumerate(lignes):
        p = cadre.paragraphs[0] if i == 0 else cadre.add_paragraph()
        p.text = ligne
        p.runs[0].font.size = Pt(12)


def _cv_pptx(cible: Path) -> Path:
    """Deux colonnes, un tableau, un groupe, et une diapositive masquée ; formes empilées dans le désordre."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _texte(slide, 9, 4, 14, ["Expériences", "Banque Alpha - Chef de projet", "Janvier 2020 - Mars 2023", "Pilotage du déploiement"])
    _texte(slide, 1, 4, 7, ["Compétences", "Python", "Gestion de projet"])
    _texte(slide, 1, 1, 20, ["Jean DUPONT", "jean.dupont@exemple.fr"])
    tableau = slide.shapes.add_table(2, 2, Cm(1), Cm(12), Cm(20), Cm(2)).table
    for (r, c), t in {(0, 0): "Formation", (0, 1): "Année", (1, 0): "Master Informatique", (1, 1): "2015"}.items():
        tableau.cell(r, c).text = t
    groupe = slide.shapes.add_group_shape()
    groupe.shapes.add_textbox(Cm(1), Cm(16), Cm(10), Cm(1)).text_frame.text = "Anglais courant"
    masquee = prs.slides.add_slide(prs.slide_layouts[6])
    _texte(masquee, 1, 1, 10, ["Tarif interne 650"])
    masquee.element.set("show", "0")
    prs.save(str(cible))
    return cible


def _verifier(path: Path) -> None:
    source = load_source(path)
    assert source.page_count == 1 and source.text_is_reliable and source.document_date is None
    for attendu in ("Jean DUPONT", "Janvier 2020 - Mars 2023", "Master Informatique", "2015", "Anglais courant", "Gestion de projet"):
        assert attendu in source.reference_text
    assert "Tarif interne" not in source.reference_text
    # Une expérience reste d'un seul tenant : poste, dates et description à la suite.
    assert "Chef de projet\nJanvier 2020 - Mars 2023\nPilotage" in "\n".join(l.strip() for l in source.text.splitlines())


@avec_libreoffice
def test_pptx_et_ppt_lus(tmp_path: Path):
    pptx = _cv_pptx(tmp_path / "CV Jean.pptx")
    _verifier(pptx)
    assert remarques(pptx, load_source(pptx).text) == ["PowerPoint : 1 diapositive(s) masquée(s), non reprise(s)."]
    ancien = tmp_path / "ancien"
    subprocess.run([str(libreoffice()), f"-env:UserInstallation={(tmp_path / 'profil').as_uri()}", "--headless",
                    "--convert-to", "ppt", "--outdir", str(ancien), str(pptx)], capture_output=True, timeout=100, check=True)
    _verifier(ancien / "CV Jean.ppt")


@avec_libreoffice
def test_pptx_illisible_n_arrete_pas_le_lot(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    monkeypatch.delenv("OPENAI_API_KEY", raising=False)
    entree = tmp_path / "entree"
    entree.mkdir()
    (entree / "abime.pptx").write_bytes(b"PK\x03\x04 abime")
    _cv_pptx(entree / "bon.pptx")
    assert run(parse_args([str(entree), "--sortie", str(tmp_path / "sortie")])) == 1
    rapport = (tmp_path / "sortie" / "rapport.md").read_text(encoding="utf-8")
    assert "abime.pptx" in rapport and "lecture impossible" in rapport and "clé OpenAI absente" in rapport


def _pages(*textes: str) -> str:
    return "\n".join(f"--- Page {i} ---\n{t}" for i, t in enumerate(textes, 1))


def test_remarques(tmp_path: Path):
    absent = tmp_path / "x.ppt"
    # CV sur deux diapositives : « Expériences » répétée, rien à signaler.
    assert remarques(absent, _pages("Jean\nExpériences\nA\nFormation\nMaster", "Expériences (suite)\nB")) == []
    for plusieurs in (_pages("Jean\nExpériences\nFORMATION :", "Anne\nExpériences\nFormation"),
                      _pages("CV Jean a@x.fr", "CV Anne b@x.fr")):
        assert "plusieurs personnes" in remarques(absent, plusieurs)[0]
    assert "ne ressemble pas à un CV" in remarques(absent, _pages("Nos offres 2026", "Tarifs"))[0]


def test_archive_doublons_et_fichiers_ignores(tmp_path: Path):
    """« CV.pdf » et « CV.pptx » côte à côte (nos propres résultats, par exemple) : un seul CV, comme avant."""
    with zipfile.ZipFile(tmp_path / "drive.zip", "w") as archive:
        for nom in ("A/CV Jean.pdf", "A/CV Jean.pptx", "B/CV Anne.pptx", "B/CV Jean.pptx", "tarifs.xlsx", "autre.zip",
                    ".DS_Store", "Thumbs.db", "__MACOSX/CV.pdf", "~$CV Anne.pptx"):
            archive.writestr(nom, b"x")
    ignores: list[str] = []
    fichiers = collect_files([tmp_path / "drive.zip"], tmp_path / "sortie", ignored=ignores)
    assert [f"{f.parent.name}/{f.name}" for f in fichiers] == ["A/CV Jean.pdf", "B/CV Anne.pptx", "B/CV Jean.pptx"]
    assert ignores == ["tarifs.xlsx (format non pris en charge)", "autre.zip (format non pris en charge)",
                       "CV Jean.pptx (même CV déjà lu dans un autre format)"]
