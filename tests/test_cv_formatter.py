"""Tests de non-régression (données fictives uniquement : aucun vrai CV dans le dépôt).

Lancer : python -m pytest -q
"""

from __future__ import annotations

import io
import json
import zipfile
from collections.abc import Iterable, Iterator
from pathlib import Path
from types import SimpleNamespace as NS
from typing import Any

import pymupdf
import pytest
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.presentation import Presentation as PresentationFile
from pptx.shapes.autoshape import Shape
from pptx.shapes.base import BaseShape
from pptx.shapes.group import GroupShape
from pptx.util import Emu

from cv_formatter import contenu
from cv_formatter.__main__ import (
    Job,
    collect_files,
    copy_originals,
    default_input,
    json_edited,
    make_jobs,
    needs_extraction,
    photo_decision,
    safe_name,
)
from cv_formatter.anonymisation import anonymize, initials
from cv_formatter.config import (
    FONTS_DIR,
    HEADER_TEXT_OFFSET,
    INPUT_DIR,
    LEFT_X,
    RIGHT_X,
    TEMPLATE_PATH,
    TEXT_INSET,
    WIDTH_SAFETY_MARGIN,
    cm,
)
from cv_formatter.controle import apply_verdicts, build_claims, fingerprint_data, photo_verdict
from cv_formatter.extraction import EXTRACTION_VERSION
from cv_formatter.layout import PT_PER_CM, Para, Run, cap_center_offset, line_count, para_height, scale, text_width
from cv_formatter.pdf_source import SourceDocument, fix_text, load_source
from cv_formatter.rapport import CVReport, write_report_json
from cv_formatter.render_pptx import NS as XML_NS, RenderResult, render_cv, split_long_para, text_of
from cv_formatter.schema import CV, Verdict
from cv_formatter.verification import verify
from cv_formatter.visage import FaceCheck, check_face

SOURCE = """Jean DUPONT
Chef de projet SI
jean.dupont@example.com | 06 12 34 56 78 | Lyon (69003)
linkedin.com/in/jean-dupont
Expériences
Chef de projet SI — ACME Conseil (mission chez Banque Exemple) — Janvier 2020 – Présent
Pilotage d'un portefeuille de 200 projets IT avec Power BI et SAP S4/HANA
Animation des comités de pilotage et suivi du budget de 2,3 M€
Développeur — ACME Conseil — 2016 - 2019 (alternance)
Développement de l'outil de suivi de140 magasins
Compétences : pilotage de portefeuille, gestion de projet, conduite du changement
Outils : Power BI, SAP S4/HANA, Jira
Formation
Master Management de projet — Université Exemple — 2014 - 2016
Certification Scrum PSPO I
Langues : Anglais courant (TOEIC 890), depuis trois ans en gestion de projet
INWI (3ième opérateur telecom)
"""


def make_cv(**overrides: Any) -> CV:
    data = {
        "langue_source": "fr",
        "prenom": "Jean",
        "nom": "DUPONT",
        "titre": "Chef de projet SI",
        "contact": {"email": "jean.dupont@example.com", "telephone": "06 12 34 56 78", "localisation": "Lyon (69003)", "linkedin": "linkedin.com/in/jean-dupont"},
        "annees_experience": {"valeur": None, "citation": None},
        "expertise": ["Pilotage de portefeuille", "Gestion de projet", "Conduite du changement"],
        "outils_si": ["Power BI", "SAP S4/HANA", "Jira"],
        "competences_detaillees": [],
        "langues": [{"langue": "Anglais", "niveau": "Courant (TOEIC 890)"}],
        "certifications": [{"intitule": "Scrum PSPO I", "organisme": None, "date": None}],
        "formations": [{"diplome": "Master Management de projet", "etablissement": "Université Exemple", "lieu": None, "periode": "2014 - 2016", "details": None}],
        "experiences": [
            {"poste": "Chef de projet SI", "entreprise": "ACME Conseil", "client": "Banque Exemple", "lieu": None,
             "periode_texte": "Janvier 2020 – Présent", "debut": "2020-01", "fin": "present", "type": "mission", "contexte": None,
             "realisations": ["Pilotage d'un portefeuille de 200 projets IT avec Power BI et SAP S4/HANA",
                              "Animation des comités de pilotage et suivi du budget de 2,3 M€"], "environnement": ["Power BI", "SAP S4/HANA"]},
            {"poste": "Développeur", "entreprise": "ACME Conseil", "client": None, "lieu": None, "periode_texte": "2016 - 2019",
             "debut": "2016", "fin": "2019", "type": "alternance", "contexte": None,
             "realisations": ["Développement de l'outil de suivi de 140 magasins"], "environnement": []},
        ],
        "projets": [],
        "photo_candidate": None,
        "sections_non_reprises": [],
    }
    data.update(overrides)
    return CV.model_validate(data)


def all_confirmed(cv: CV) -> list[Verdict]:
    return [Verdict(id=c.id, statut="confirme", explication="") for c in build_claims(cv)]


# --- Contrôle déterministe -----------------------------------------------------------------


def test_faithful_extraction_is_untouched():
    checked, findings = verify(make_cv(), SOURCE, [], apply_removals=True)
    assert [f for f in findings if f.action == "retiré"] == []
    assert len(checked.experiences[0].realisations) == 2


@pytest.mark.parametrize(
    "bullet",
    [
        "Pilotage d'un portefeuille de 350 projets IT",  # nombre inventé
        "Certification PMP obtenue",  # sigle inventé
        "Migration vers Salesforce",  # outil inventé (nom propre)
    ],
)
def test_invented_bullet_is_removed(bullet: str):
    cv = make_cv()
    cv.experiences[0].realisations.append(bullet)
    checked, findings = verify(cv, SOURCE, [], apply_removals=True)
    assert bullet not in checked.experiences[0].realisations
    assert any(f.action == "retiré" and f.text == bullet for f in findings)


def test_tolerances_keep_true_information():
    cv = make_cv(outils_si=["PowerBI", "SAP S4/HANA"])  # forme collée
    cv.experiences[1].realisations = ["Développement de l'outil de suivi de 140 magasins"]  # « de140 » dans le PDF
    cv.experiences[0].entreprise = "INWI (3ème opérateur télécom)"  # « 3ième » dans le PDF
    _, findings = verify(cv, SOURCE + "\nACME Conseil", [], apply_removals=True)
    assert [f for f in findings if f.action == "retiré"] == []


def test_contact_must_be_visible():
    cv = make_cv(contact={"email": "autre.personne@example.com", "telephone": "07 99 99 99 99", "localisation": None, "linkedin": None})
    checked, _ = verify(cv, SOURCE, [], apply_removals=True)
    assert checked.contact.email is None and checked.contact.telephone is None


def test_doubtful_reference_only_flags():
    cv = make_cv()
    cv.experiences[0].realisations.append("Pilotage d'un portefeuille de 350 projets IT")
    checked, findings = verify(cv, SOURCE, [], apply_removals=False)
    assert len(checked.experiences[0].realisations) == 3
    assert all(f.action == "à vérifier" for f in findings)


def test_company_name_checked_including_first_word():
    cv = make_cv()
    cv.experiences[1].entreprise = "Capgemini"  # un seul mot, absent du CV : n'était pas contrôlé avant
    checked, findings = verify(cv, SOURCE, [], apply_removals=True)
    assert checked.experiences[1].entreprise is None
    assert any(f.text == "Capgemini" and f.action == "retiré" for f in findings)


# --- Employeur / client ----------------------------------------------------------------------

HEADER = "Mohammed AMMARA\nConsultant confirmé Logiclever\n3 ans d’expérience\nmohammed@logiclever.com\n"
EXPERIENCE = "Clem’ (Opérateur d’infrastructure de recharge)\nProduct Owner : portail web\nAnimer les cérémonies agiles Scrum\n"


def _ammara(**exp: Any) -> CV:
    experience = {"poste": "Product Owner", "entreprise": "Logiclever", "client": "Clem’", "lieu": None, "periode_texte": None,
                  "debut": None, "fin": None, "type": "mission", "contexte": None,
                  "realisations": ["Animer les cérémonies agiles Scrum"], "environnement": []}
    experience.update(exp)
    return make_cv(prenom="Mohammed", nom="AMMARA", titre="Consultant confirmé Logiclever", contact={"email": None, "telephone": None, "localisation": None, "linkedin": None},
                   expertise=[], outils_si=[], langues=[], certifications=[], formations=[], experiences=[experience])


def test_employer_named_only_in_cv_header_is_detached():
    """Cas réel : CV mis en forme par Logiclever pour un consultant qui travaillait chez Clem' AVANT de rejoindre
    Logiclever. « Logiclever » n'apparaît que dans le titre : ce n'est pas l'employeur de l'expérience."""
    body = EXPERIENCE  # texte hors en-tête (cf. SourceDocument.body_text)
    checked, findings = verify(_ammara(), HEADER + EXPERIENCE, [], apply_removals=True, body_text=body)
    exp = checked.experiences[0]
    assert (exp.entreprise, exp.client) == ("Clem’", None)
    assert any(f.text == "Logiclever" and f.action == "retiré" and "en-tête" in f.reason for f in findings)
    report = CVReport(source="cv.pdf", findings=findings)  # rapport : une correction, pas un retrait
    assert [(f.text, f.remplacement) for f in report.corrected] == [("Logiclever", "Clem’")] and report.removed == []


def test_employer_named_only_in_email_domain_is_detached():
    source = "Mohammed AMMARA\ncontact : mohammed@logiclever.com\n" + EXPERIENCE
    body = EXPERIENCE + "contact :  \n"  # e-mails retirés du texte de référence
    checked, _ = verify(_ammara(), source, [], apply_removals=True, body_text=body)
    assert checked.experiences[0].entreprise == "Clem’"


def test_employer_named_in_experience_or_group_heading_is_kept():
    body = "Logiclever (2022 - Présent)\n" + EXPERIENCE  # titre de rubrique regroupant les missions
    checked, findings = verify(_ammara(), HEADER + body, [], apply_removals=True, body_text=body)
    exp = checked.experiences[0]
    assert (exp.entreprise, exp.client) == ("Logiclever", "Clem’") and not [f for f in findings if f.action == "retiré"]


def test_client_named_only_in_header_is_removed():
    source = "Jean DUPONT\nConsultant chez Banque Exemple\n" + SOURCE.split("\n", 2)[2].replace("(mission chez Banque Exemple) ", "")
    body = source.split("\n", 2)[2]
    checked, _ = verify(make_cv(), source, [], apply_removals=True, body_text=body)
    assert checked.experiences[0].client is None and checked.experiences[0].entreprise == "ACME Conseil"


def test_freelance_mention_requires_proof():
    cv = make_cv()
    cv.experiences[0].type = "freelance"
    checked, findings = verify(cv, SOURCE, [], apply_removals=True)
    assert checked.experiences[0].type == "emploi" and any("freelance" in f.reason for f in findings)
    checked, _ = verify(cv, SOURCE + "\nBanque Exemple (Freelance)", [], apply_removals=True)
    assert checked.experiences[0].type == "freelance"


def test_linkedin_export_quirks():
    """Export LinkedIn : e-mail coupé en fin de ligne, niveau de langue traduit de l'anglais."""
    source = SOURCE.replace("jean.dupont@example.com", "jean.dupont@exam\nple.com") + "\nFrançais (Native or Bilingual)"
    cv = make_cv(langues=[{"langue": "Français", "niveau": "Langue maternelle ou bilingue"}])
    checked, findings = verify(cv, source, [], apply_removals=True)
    assert checked.contact.email == "jean.dupont@example.com"
    assert not [f for f in findings if "Langue" in f.label]


def _linkedin_pdf(tmp_path: Path):
    """Export LinkedIn fictif : l'entreprise n'est écrite qu'une fois au-dessus de ses deux postes."""
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    page.insert_text((22, 100), "www.linkedin.com/in/jean-dupont (LinkedIn)", fontsize=11)
    y = 120
    for size, text in [(16, "Expérience"), (12, "ACME Conseil"), (10.5, "3 ans 10 mois"), (11.5, "Chef de projet SI"),
                       (10.5, "octobre 2015 - novembre 2018 (3 ans 2 mois)"), (11.5, "IT Consultant"),
                       (10.5, "février 2015 - septembre 2015 (8 mois)"), (10.5, "Consultant fonctionnel chez Banque Exemple"),
                       (12, "Autre Société"), (11.5, "Stagiaire"), (10.5, "juin 2013 - août 2013 (3 mois)"), (16, "Formation")]:
        page.insert_text((224, y), text, fontsize=size)
        y += 20
    path = tmp_path / "Profile.pdf"
    doc.save(path)
    return load_source(path, with_photos=False)


def test_linkedin_roles_keep_their_company(tmp_path: Path):
    source = _linkedin_pdf(tmp_path)
    assert [(r.company, r.title) for r in source.linkedin_roles] == [
        ("ACME Conseil", "Chef de projet SI"), ("ACME Conseil", "IT Consultant"), ("Autre Société", "Stagiaire")]
    cv = make_cv()
    cv.experiences = [cv.experiences[1].model_copy(update={  # 2e poste attribué au client cité dans sa description
        "poste": "Consultant informatique", "entreprise": "Banque Exemple", "client": None, "type": "emploi",
        "periode_texte": "février 2015 - septembre 2015", "debut": "2015-02", "fin": "2015-09", "realisations": []})]
    checked, findings = verify(cv, source.reference_text, source.links, apply_removals=True, linkedin=source.linkedin_roles)
    exp = checked.experiences[0]
    assert (exp.entreprise, exp.client) == ("ACME Conseil", "Banque Exemple")
    assert any("LinkedIn" in f.reason for f in findings)


def test_non_linkedin_cv_has_no_linkedin_structure(tmp_path: Path):
    assert _pdf(tmp_path, [[(60, EXPERIENCE)]]).linkedin_roles == []


def _pdf(tmp_path: Path, pages: list[list[tuple[float, str]]]):
    """PDF fictif : pour chaque page, des zones de texte (ordonnée, texte multiligne)."""
    doc = pymupdf.open()
    for blocks in pages:
        page = doc.new_page(width=595, height=842)
        for y, text in blocks:
            page.insert_textbox(pymupdf.Rect(40, y, 555, y + 14 * (text.count("\n") + 2)), text, fontsize=11)
    path = tmp_path / "cv.pdf"
    doc.save(path)
    return load_source(path, with_photos=False)


def test_body_text_excludes_header_title_contacts_and_running_footers(tmp_path: Path):
    footer = (815, "Logiclever - Dossier de compétences")
    source = _pdf(tmp_path, [
        [(30, "Mohammed AMMARA\nConsultant confirmé Logiclever\nmohammed@logiclever.com"), (200, EXPERIENCE), footer],
        [(60, "COSUMAR - Raffinerie de Sucre\nStage ingénieur maintenance"), footer],
    ])
    body = source.body_text("Mohammed", "AMMARA", "Consultant confirmé Logiclever")
    assert body is not None and "logiclever" not in body.lower() and "Clem" in body and "COSUMAR" in body
    checked, _ = verify(_ammara(), source.reference_text, source.links, apply_removals=True, body_text=body)
    assert (checked.experiences[0].entreprise, checked.experiences[0].client) == ("Clem’", None)


# --- Contre-vérification -------------------------------------------------------------------


def test_cross_check_removes_atomic_items_but_never_whole_experiences():
    cv = make_cv()
    verdicts = all_confirmed(cv)
    for v in verdicts:
        if v.id in ("E0.P", "E0.R1", "C0"):
            v.statut = "absent"
    findings = apply_verdicts(cv, verdicts, apply_removals=True)
    assert len(cv.experiences) == 2 and cv.experiences[0].poste is None  # seul le poste est vidé
    assert len(cv.experiences[0].realisations) == 1  # E0.R1 absent : retiré
    assert cv.certifications == []  # C0 absent : retiré
    assert {f.action for f in findings} == {"retiré"}


def test_cross_check_inexact_atomic_item_is_removed():
    cv = make_cv()
    apply_verdicts(cv, [Verdict(id="E0.R0", statut="inexact", explication="rattachée à une autre expérience")], apply_removals=True)
    assert cv.experiences[0].realisations == ["Animation des comités de pilotage et suivi du budget de 2,3 M€"]


def test_cross_check_detaches_employer_and_shows_client_as_company():
    cv = _ammara()
    verdicts = [Verdict(id="E0.E", statut="absent", explication="Logiclever n'apparaît que dans le titre"),
                Verdict(id="E0.K", statut="inexact", explication="Clem' est l'entreprise, pas un client")]
    findings = apply_verdicts(cv, verdicts, apply_removals=True)
    assert (cv.experiences[0].entreprise, cv.experiences[0].client) == ("Clem’", None)
    assert any("affiché comme entreprise" in f.reason for f in findings)


def test_cross_check_contested_client_or_dates_are_removed():
    cv = make_cv()
    apply_verdicts(cv, [Verdict(id="E0.K", statut="absent", explication=""), Verdict(id="E0.D", statut="inexact", explication="")], apply_removals=True)
    exp = cv.experiences[0]
    assert exp.entreprise == "ACME Conseil" and exp.client is None
    assert (exp.periode_texte, exp.debut, exp.fin) == (None, None, None)


def test_cross_check_unproven_freelance_mention_is_dropped():
    cv = make_cv()
    cv.experiences[0].type = "freelance"
    apply_verdicts(cv, [Verdict(id="E0.F", statut="absent", explication="")], apply_removals=True)
    assert cv.experiences[0].type == "emploi"


def test_contested_language_level_keeps_the_language():
    cv = make_cv()
    apply_verdicts(cv, [Verdict(id="L0.N", statut="inexact", explication="score listé à part")], apply_removals=True)
    assert [(lang.langue, lang.niveau) for lang in cv.langues] == [("Anglais", None)]


def test_client_only_experience_is_never_presented_as_employer(tmp_path: Path):
    cv = make_cv()
    cv.experiences[0] = cv.experiences[0].model_copy(update={"poste": None, "entreprise": None, "client": "Banque Exemple"})
    claims = " ".join(c.text for c in build_claims(cv) if c.id.startswith("E0."))
    assert "chez « Banque Exemple »" not in claims and "pour le client « Banque Exemple »" in claims
    _, prs = _render(tmp_path, cv, source_pages=1)
    assert "Client : Banque Exemple" in _all_text(prs)


def test_claims_never_anchor_on_the_checked_fact():
    claims = {c.id: c.text for c in build_claims(_ammara())}
    assert "Logiclever" in claims["E0.E"] and "Clem" not in claims["E0.E"]
    assert "Clem" in claims["E0.K"] and "Logiclever" not in claims["E0.K"]
    assert not any(c.startswith(("M", "E0.V")) for c in claims)  # plus de méthodes ni d'environnement


def test_cross_check_accepts_bracketed_ids():
    cv = make_cv()
    verdicts = [Verdict(id="[C0]", statut="absent", explication="introuvable")]
    apply_verdicts(cv, verdicts, apply_removals=True)
    assert cv.certifications == []


def test_cross_check_only_flags_when_reference_is_doubtful():
    cv = make_cv()
    findings = apply_verdicts(cv, [Verdict(id="E0.E", statut="absent", explication="")], apply_removals=False)
    assert cv.experiences[0].entreprise == "ACME Conseil" and findings[0].action == "à vérifier"


def test_nature_contradiction_excludes_from_years_without_removal():
    cv = make_cv()
    cv.experiences[0].type = "emploi"
    findings = apply_verdicts(cv, [Verdict(id="E0.T", statut="inexact", explication="stage")], apply_removals=True)
    assert cv.experiences[0].type == "autre" and len(cv.experiences) == 2
    assert findings and findings[0].action == "à vérifier"


def test_photo_verdict_parsing():
    assert photo_verdict([Verdict(id="[PHOTO]", statut="inexact", explication="badge")]) == (False, "badge")
    assert photo_verdict([Verdict(id="PHOTO", statut="confirme", explication="")]) == (True, "")
    assert photo_verdict([]) == (None, "")


# --- Cache et entrée -----------------------------------------------------------------------------


def _job(stored: dict[str, Any], sha: str = "abc") -> Job:
    job = Job(INPUT_DIR / "cv.pdf", CVReport(source="cv.pdf"), INPUT_DIR / "cv.json")
    job.source = SourceDocument(INPUT_DIR / "cv.pdf", b"", sha, 1, "", "", [])
    job.stored, job.cv = stored, CV.model_validate(stored["cv"])
    return job


def test_json_edited_ignores_schema_changes_and_old_extractions_are_redone():
    data = make_cv().model_dump() | {"methodes": ["Scrum"]}  # champ d'une ancienne version du schéma
    stored: dict[str, Any] = {"_meta": {"sha256": "abc", "empreinte": fingerprint_data(data)}, "cv": data}
    assert not json_edited(stored)
    assert needs_extraction(_job(stored), forcer=False, depuis_json=False)  # consigne antérieure : refaite
    assert not needs_extraction(_job(stored), forcer=False, depuis_json=True)
    stored["_meta"]["version_extraction"] = EXTRACTION_VERSION
    assert not needs_extraction(_job(stored), forcer=False, depuis_json=False)
    edited: dict[str, Any] = {"_meta": {"sha256": "abc", "empreinte": fingerprint_data(data)}, "cv": data | {"titre": "Corrigé à la main"}}
    assert json_edited(edited) and not needs_extraction(_job(edited), forcer=False, depuis_json=False)


def test_input_folder_is_the_default_and_zips_are_unpacked(tmp_path: Path):
    assert default_input() == INPUT_DIR and INPUT_DIR.name == "Input"
    folder = tmp_path / "Input"
    folder.mkdir()
    (folder / "a.pdf").write_bytes(b"%PDF-1.4")
    with zipfile.ZipFile(folder / "drive.zip", "w") as archive:
        archive.writestr("b.pdf", b"%PDF-1.4")
    names = sorted(p.name for p in collect_files([folder], tmp_path / "sortie"))
    assert names == ["a.pdf", "b.pdf"]


def test_originals_are_copied_under_unique_names(tmp_path: Path):
    """Deux « CV.pdf » de dossiers différents d'une archive gardent chacun leur copie (service web : bouton « Original »)."""
    with zipfile.ZipFile(tmp_path / "drive.zip", "w") as archive:
        archive.writestr("Equipe A/CV.pdf", b"%PDF-1.4 A")
        archive.writestr("Equipe B/CV.pdf", b"%PDF-1.4 B")
        archive.writestr("Equipe B/modele.xlsx", b"pas un CV")
    output = tmp_path / "sortie"
    jobs = make_jobs(collect_files([tmp_path / "drive.zip"], output), tmp_path / "cache", by_hash=True)
    copy_originals(jobs, output / "originaux")
    copies = [j.report.original for j in jobs if j.report.original]
    assert [p.name for p in copies] == ["CV.pdf", "CV (2).pdf"]
    assert [p.read_bytes() for p in copies] == [b"%PDF-1.4 A", b"%PDF-1.4 B"]
    write_report_json([j.report for j in jobs], output / "rapport.json", "")
    rapport = json.loads((output / "rapport.json").read_text(encoding="utf-8"))
    assert [cv["original"] for cv in rapport["cv"]] == ["originaux/CV.pdf", "originaux/CV (2).pdf"]


# --- Années d'expérience ----------------------------------------------------------------------


@pytest.mark.parametrize(
    "text, expected",
    [
        ("Jan - Déc 2021", ("2021-01", "2021-12")),  # le modèle lisait parfois « 2021 → 2021 » (0 mois)
        ("Apr - Sep 2024", ("2024-04", "2024-09")),
        ("06/2022 – 04/2024", ("2022-06", "2024-04")),
        ("Depuis fev. 2024", ("2024-02", "present")),
        ("septembre 2024 - Aujourd’hui", ("2024-09", "present")),
        ("janvier 2025 - Present (1 an 10 mois)", ("2025-01", "present")),
        ("Septembre 2021 - En cours (CDI)", ("2021-09", "present")),
        ("2023 - Mai 2024", ("2023", "2024-05")),
        ("2016 - 2019", ("2016", "2019")),
        ("Juill – Dec 2018", ("2018-07", "2018-12")),  # « Juill » inconnu : seul « Dec 2018 » était lu (début = fin)
        ("Juill. 2019 - Août 2020", ("2019-07", "2020-08")),
        ("Depuis 1 an", (None, None)),  # illisible : on garde la lecture du modèle
    ],
)
def test_period_parsing(text: str, expected: tuple[str | None, str | None]):
    assert contenu.parse_period(text) == expected


def test_period_read_by_code_overrides_model():
    cv = make_cv()
    cv.experiences[0] = cv.experiences[0].model_copy(update={"periode_texte": "Janvier 2020 - Décembre 2021", "debut": "2020", "fin": "2020"})
    checked, _ = verify(cv, SOURCE + "\nJanvier 2020 - Décembre 2021", [], apply_removals=True)
    assert (checked.experiences[0].debut, checked.experiences[0].fin) == ("2020-01", "2021-12")


def test_years_exclude_alternance_and_round_up():
    label, origin, _ = contenu.experience_label(make_cv())
    assert "alternance" in origin
    months = contenu.computed_years(make_cv())[1]
    assert "prouvés" in months
    # mission depuis janvier 2020 : arrondi supérieur
    import datetime as dt

    today = dt.date.today()
    expected = -(-((today.year - 2020) * 12 + today.month) // 12)
    assert label == f"{expected} ans d’expérience"


def test_no_experience_means_no_pill():
    cv = make_cv()
    cv.experiences = [cv.experiences[1]]  # seulement l'alternance
    label, _, _ = contenu.experience_label(cv)
    assert label is None


def test_internship_and_keywords_excluded():
    cv = make_cv()
    cv.experiences[0].type = "emploi"
    cv.experiences[0].poste = "Stage chef de projet"
    assert contenu.computed_years(cv)[0] is None or "stage" in contenu.computed_years(cv)[1]


def test_stated_years_never_exceeded_and_lowered_when_unproven():
    cv = make_cv(annees_experience={"valeur": 2, "citation": "2 ans"})
    assert contenu.experience_label(cv)[0] == "2 ans d’expérience"  # jamais plus que l'annonce
    cv = make_cv(annees_experience={"valeur": 30, "citation": "30 ans"})
    label, _, warning = contenu.experience_label(cv)
    assert label != "30 ans d’expérience" and warning is not None and "ramenées" in warning


def test_founder_role_counts():
    cv = make_cv()
    cv.experiences = [cv.experiences[0].model_copy(update={"type": "creation_entreprise", "debut": "2024-02", "periode_texte": "Depuis février 2024"})]
    years = contenu.computed_years(cv)[0]
    assert years is not None and years >= 1


# --- Photo ----------------------------------------------------------------------------------


def _badge() -> Image.Image:
    img = Image.new("RGB", (400, 400), "white")
    draw = ImageDraw.Draw(img)
    draw.ellipse((10, 10, 390, 390), fill=(255, 93, 36))
    font = ImageFont.truetype(str(FONTS_DIR / "Lexend-SemiBold.ttf"), 46)
    draw.text((200, 200), "CERTIFIED", fill="white", font=font, anchor="mm")
    return img


def test_badge_is_not_a_face():
    assert check_face(_badge()).found is False


@pytest.mark.parametrize(
    "local, llm, edited, keep",
    [
        (True, True, False, True),
        (True, False, False, True),
        (False, True, False, True),
        (False, False, False, False),
        (False, None, False, False),
        (False, False, True, True),
        (None, None, False, True),
        (None, False, False, False),
    ],
)
def test_photo_decision_matrix(local: bool | None, llm: bool | None, edited: bool, keep: bool):
    assert photo_decision(FaceCheck(local, 0.9, "détail"), llm, "", edited)[0] is keep


def test_photo_circle_always_contains_the_face():
    """Photo dans une forme en « œuf » (plus large en bas) : le plus grand cercle de la forme passe sous le visage ;
    le cercle retenu doit contenir le visage, sinon la forme d'origine est conservée (aucun visage coupé)."""
    import numpy as np

    from cv_formatter.pdf_source import best_circle

    ys, xs = np.indices((500, 400))
    egg = ((xs - 200) / (120 + 0.12 * ys)) ** 2 + ((ys - 260) / 240) ** 2 <= 1
    face = (150.0, 60.0, 250.0, 170.0)  # visage en haut de la forme
    found = best_circle(egg, face)
    assert found is not None
    cx, cy, r = found
    assert all(np.hypot(x - cx, y - cy) <= r for x in (face[0], face[2]) for y in (face[1], face[3]))
    assert best_circle(egg, (0.0, 0.0, 399.0, 499.0)) is None  # rectangle impossible à inscrire : on n'en invente pas


def test_pdf_photo_candidate_detected(tmp_path: Path):
    buf = io.BytesIO()
    _badge().save(buf, "PNG")
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.insert_image(pymupdf.Rect(40, 40, 160, 160), stream=buf.getvalue())
    for i, line in enumerate(["Jean DUPONT — Chef de projet SI", "Expérience : ACME Conseil, 2020 - 2024", "Compétences : SAP, Power BI"]):
        page.insert_text((40, 200 + 20 * i), line, fontsize=12)  # assez de texte : page non scannée
    pdf = tmp_path / "cv.pdf"
    doc.save(pdf)
    source = load_source(pdf)
    assert len(source.candidates) == 1 and source.text_is_reliable


def _pdf_with_photo(
    tmp_path: Path, photo: Image.Image, banner: tuple[float, float, float] | None, stencil: Image.Image | None = None
) -> Path:
    """CV d'une page : photo (115 x 150 pt) qui dépasse d'un bandeau d'en-tête, comme dans les CV réels.
    `stencil` : forme de la photo (blanc = visible) posée en masque binaire /Mask, comme le font certains pilotes PDF."""
    import numpy as np

    buf = io.BytesIO()
    photo.save(buf, "PNG")  # sans perte : les pixels de la photo restent exacts
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    if banner:
        page.draw_rect(pymupdf.Rect(0, 100, 595, 230), color=None, fill=banner)
    xref = page.insert_image(pymupdf.Rect(60, 90, 175, 240), stream=buf.getvalue())
    if stencil is not None:  # image-masque à 1 bit par pixel : 0 = peint, 1 = transparent
        mask = doc.get_new_xref()
        doc.update_object(mask, f"<< /Type /XObject /Subtype /Image /Width {photo.width} /Height {photo.height} /ImageMask true /BitsPerComponent 1 >>")
        doc.update_stream(mask, np.packbits(np.asarray(stencil.convert("L")) == 0, axis=1).tobytes(), new=True)
        doc.xref_set_key(xref, "Mask", f"{mask} 0 R")
    for i, line in enumerate(["Jean DUPONT — Chef de projet SI", "Expérience : ACME Conseil, 2020 - 2024", "Compétences : SAP, Power BI"]):
        page.insert_text((200, 300 + 20 * i), line, fontsize=12)  # assez de texte : page non scannée
    pdf = tmp_path / "cv.pdf"
    doc.save(pdf)
    return pdf


def test_photo_dark_on_dark_banner_has_no_white_spots(tmp_path: Path):
    """Photo sombre posée sur le bandeau noir de l'en-tête : la zone visible ne dépend pas de la couleur du fond.
    Ses pixels proches du bandeau (costume, cheveux) passaient pour « hors de la photo » et étaient blanchis."""
    import numpy as np

    photo = Image.new("RGB", (300, 330), (160, 165, 170))
    ImageDraw.Draw(photo).rectangle((40, 150, 260, 330), fill=(18, 24, 40))  # costume bleu nuit, presque le noir du bandeau
    candidate = load_source(_pdf_with_photo(tmp_path, photo, (0.1, 0.1, 0.1))).candidates[0]
    assert candidate.fill_ratio > 0.99  # rectangle plein, pas une « forme » à détourer
    pixels = np.asarray(candidate.image)
    assert (pixels.min(axis=2) >= 250).mean() < 0.01  # aucune tache blanche
    assert pixels[int(pixels.shape[0] * 0.85), pixels.shape[1] // 2].max() < 60  # le costume est resté sombre


def test_pale_photo_on_white_page_is_not_cropped(tmp_path: Path):
    """Photo très claire sur une page blanche : tout le cadre est gardé (elle était rognée à ses seules parties foncées)."""
    photo = Image.new("RGB", (300, 330), (249, 249, 249))
    ImageDraw.Draw(photo).ellipse((100, 60, 200, 180), fill=(205, 175, 155))
    candidate = load_source(_pdf_with_photo(tmp_path, photo, None)).candidates[0]
    assert candidate.fill_ratio > 0.99
    # Cadre entier : 115 pt de large à 5 px par point, hauteur dans les proportions de la photo (300 x 330).
    assert candidate.image.width >= 570 and candidate.image.height >= 625


def test_blank_white_image_is_not_a_photo_candidate(tmp_path: Path):
    """Image toute blanche sur une page blanche (calage, fond) : pas une candidate, sinon elle décalerait la numérotation
    des suivantes et le numéro `photo_candidate` déjà enregistré dans le cache pointerait sur une autre image."""
    assert load_source(_pdf_with_photo(tmp_path, Image.new("RGB", (300, 330), "white"), None)).candidates == []


@pytest.mark.parametrize("mask", ["progressif", "binaire"])
def test_cutout_photo_keeps_its_shape_on_dark_banner(tmp_path: Path, mask: str):
    """Photo détourée sur un bandeau noir, par un masque de transparence progressif (PNG à fond transparent) ou binaire
    (/Mask) : la forme est celle de l'image, l'extérieur est blanchi et le costume sombre ne l'est pas."""
    import numpy as np

    photo = Image.new("RGB", (300, 330), (160, 165, 170))
    ImageDraw.Draw(photo).rectangle((40, 150, 260, 330), fill=(18, 24, 40))
    shape = Image.new("L", photo.size, 0)
    ImageDraw.Draw(shape).ellipse((0, 0, photo.width - 1, photo.height - 1), fill=255)
    if mask == "progressif":
        photo.putalpha(shape)
    candidate = load_source(_pdf_with_photo(tmp_path, photo, (0.1, 0.1, 0.1), shape if mask == "binaire" else None)).candidates[0]
    assert 0.7 < candidate.fill_ratio < 0.85  # une ellipse remplit π/4 ≈ 0,785 de son cadre
    pixels = np.asarray(candidate.image)
    assert pixels[0, 0].min() >= 250  # coin hors de la forme : blanc, pas noir comme le bandeau
    assert pixels[int(pixels.shape[0] * 0.8), pixels.shape[1] // 2].max() < 60  # le costume est resté sombre


# --- Typographie / mesure -------------------------------------------------------------------


def test_typography_helpers():
    assert contenu.tame_caps("CHEF DE PROJET SI JUNIOR") == "Chef de projet SI junior"
    assert contenu.tame_caps("PMO IT/IS CONTRAT EN ALTERNANCE") == "PMO IT/IS contrat en alternance"
    assert contenu.tame_caps("Expert MAXIMO/MAS") == "Expert MAXIMO/MAS"
    assert contenu.tame_caps("CONSULTANTE AMOA SI") == "Consultante AMOA SI"
    assert contenu.clean_item("gestion des sprints, etc.") == "Gestion des sprints, etc."
    assert contenu.clean_item("spaCy") == "spaCy"
    assert contenu.clean_item("dbt", capitalize=False) == "dbt"
    assert fix_text("Ing´enieur") == "Ingénieur"
    assert safe_name("CV - Expert MAXIMO/MAS") == "CV - Expert MAXIMO-MAS"


def test_measurement_and_split():
    para = Para([Run("mot " * 40, "regular", 10)], bullet="•", indent=0.4)
    assert line_count(para, 12.44) > 1
    long = Para([Run("mot " * 3000, "regular", 10)])
    pieces = split_long_para(long, 12.44)
    assert len(pieces) > 1 and all(para_height(p, 12.44) <= 12.0 for p in pieces)


def test_measurement_matches_powerpoint_rules():
    # PowerPoint ne fusionne pas les espaces : « Scrum  ·  SAFe » est plus large que « Scrum · SAFe ».
    single, double = "Scrum · SAFe", "Scrum  ·  SAFe"
    middle = (text_width(single, "regular", 10) + text_width(double, "regular", 10)) / 2
    width = middle * (1 + WIDTH_SAFETY_MARGIN) / PT_PER_CM + 2 * TEXT_INSET
    assert line_count(Para([Run(single, "regular", 10)]), width) == 1
    assert line_count(Para([Run(double, "regular", 10)]), width) == 2
    # Insécables avant le point : une ligne coupée finit par « · » au lieu de commencer par lui.
    assert contenu.inline_para(["Scrum", "SAFe", "Jira"])[0].text == "Scrum  ·  SAFe  ·  Jira"
    # PowerPoint arrondit l'espace avant au point entier (1,6 -> 2 ; 8,8 -> 9) : la mesure fait de même.
    paras = [Para([Run("x", "regular", 10)], space_before=2), Para([Run("x", "regular", 10)], space_before=11)]
    assert [p.space_before for p in scale(paras, 0.8)] == [2.0, 9.0]


# --- Rendu PPTX ------------------------------------------------------------------------------


def _shape_texts(shapes: Iterable[BaseShape]) -> Iterator[str]:
    for sh in shapes:
        if isinstance(sh, GroupShape):  # groupe (icône + titre de section)
            yield from _shape_texts(sh.shapes)
        elif isinstance(sh, Shape):
            yield sh.text_frame.text


def _all_text(prs: PresentationFile) -> str:
    return " ".join(text for slide in prs.slides for text in _shape_texts(slide.shapes))


def _render(tmp_path: Path, cv: CV, template: Path = TEMPLATE_PATH, **kwargs: Any) -> tuple[RenderResult, PresentationFile]:
    out = tmp_path / "cv.pptx"
    result = render_cv(cv, None, template, out, experience_label=kwargs.pop("experience_label", None), contact=cv.contact.model_dump(), **kwargs)
    return result, Presentation(str(out))


def test_render_one_page_and_fields(tmp_path: Path):
    cv = make_cv()
    result, prs = _render(tmp_path, cv, experience_label="5 ans d’expérience", source_pages=1)
    text = _all_text(prs)
    assert result.pages == 1 and len(prs.slides) == 1
    assert "{{" not in text and "Jean DUPONT" in text and "SI & OUTILS" in text and "5 ans d’expérience" in text
    assert "ACME Conseil" in text and "Client : Banque Exemple" in text
    rels = [r.target_ref for r in prs.slides[0].part.rels.values() if r.is_external]
    assert "mailto:jean.dupont@example.com" in rels and any("linkedin.com/in/jean-dupont" in r for r in rels)


def test_render_never_shows_methode_nor_environment_and_hides_short_blocks(tmp_path: Path):
    cv = make_cv(outils_si=["Power BI", "Jira"])  # 2 éléments : bloc trop court
    result, prs = _render(tmp_path, cv, source_pages=1)
    text = _all_text(prs)
    assert "MÉTHODE" not in text.upper() and "Environnement" not in text
    assert "SI & OUTILS" not in text and "EXPERTISE" in text
    assert any("SI & outils" in note and "non affiché" in note for note in result.notes)


def test_render_skills_order_expertise_si_langues(tmp_path: Path):
    _, prs = _render(tmp_path, make_cv(), source_pages=1)
    tops = {sh.text_frame.text.split("\n")[0]: sh.top for sh in prs.slides[0].shapes if isinstance(sh, Shape)}
    assert tops["EXPERTISE"] < tops["SI & OUTILS"] < tops["LANGUES"]


def test_render_freelance_client_is_labelled(tmp_path: Path):
    cv = make_cv()
    cv.experiences[0] = cv.experiences[0].model_copy(update={"entreprise": None, "client": "Banque Exemple", "type": "freelance"})
    _, prs = _render(tmp_path, cv, source_pages=1)
    text = _all_text(prs)
    assert "Client : Banque Exemple" in text and "Freelance" in text


def test_render_mission_titles_and_clean_linkedin(tmp_path: Path):
    cv = make_cv(contact={"email": None, "telephone": None, "localisation": None,
                          "linkedin": "https://www.linkedin.com/in/jean-dupont?jobid=1234&lipi=urn%3Ali"})
    cv.experiences[0].realisations = ["Mission Banque Exemple :", "Pilotage d'un portefeuille de 200 projets IT"]
    _, prs = _render(tmp_path, cv, source_pages=1)
    text = _all_text(prs)
    # Texte « LinkedIn », lien vers l'URL réelle (une URL longue passait à la ligne au milieu de l'identifiant).
    assert "LinkedIn" in text and "linkedin.com/in" not in text and "jobid" not in text
    rels = [r.target_ref for r in prs.slides[0].part.rels.values() if r.is_external]
    assert "https://www.linkedin.com/in/jean-dupont" in rels
    a = "{%s}" % XML_NS["a"]
    title = next(p for p in prs.slides[0].shapes.element.iter(a + "p") if text_of(p) == "Mission Banque Exemple")
    assert title.find(f".//{a}buNone") is not None  # intitulé sans puce


def test_unused_template_placeholder_is_removed(tmp_path: Path):
    prs = Presentation(str(TEMPLATE_PATH))
    box = prs.slides[0].shapes.add_textbox(Emu(0), Emu(0), Emu(100000), Emu(100000))
    box.text_frame.text = "MÉTHODE{{methode}}"  # champ d'un ancien modèle que l'outil ne remplit plus
    template = tmp_path / "ancien_modele.pptx"
    prs.save(str(template))
    result, out = _render(tmp_path, make_cv(), template=template, source_pages=1)
    assert "{{" not in _all_text(out) and "MÉTHODE" not in _all_text(out)
    assert any("{{methode}}" in note for note in result.notes)


def test_render_long_cv_paginates_only_experiences(tmp_path: Path):
    cv = make_cv()
    cv.experiences = [cv.experiences[0].model_copy(update={"realisations": [f"Réalisation numéro {i} " * 6 for i in range(12)]}) for _ in range(8)]
    result, prs = _render(tmp_path, cv, source_pages=4)
    assert result.pages > 1
    for slide in list(prs.slides)[1:]:
        texts = " ".join(_shape_texts(slide.shapes))
        assert "Expériences (suite)" in texts and "Formation" not in texts and "Certifications" not in texts


def _has_text(shape: BaseShape) -> bool:
    return isinstance(shape, Shape) and shape.has_text_frame and bool(shape.text_frame.text.strip())


def _in_slide(group: GroupShape, shape: BaseShape) -> tuple[int, int]:
    """Coin haut gauche (EMU, repère de la diapositive) d'un enfant d'un groupe à l'échelle 1:1."""
    ch_off = group.element.find("p:grpSpPr/a:xfrm/a:chOff", XML_NS)
    assert ch_off is not None
    return group.left + shape.left - int(ch_off.get("x", "0")), group.top + shape.top - int(ch_off.get("y", "0"))


def test_section_headers_are_aligned(tmp_path: Path):
    """Icône calée sur la marge du texte de sa colonne et centrée sur la hauteur de capitale du titre ;
    titre à la même distance de l'icône partout (pages de suite comprises)."""
    cv = make_cv()
    cv.experiences = [cv.experiences[0].model_copy(update={"realisations": [f"Réalisation numéro {i} " * 6 for i in range(12)]}) for _ in range(8)]
    _, prs = _render(tmp_path, cv, source_pages=4)
    margins = {cm(LEFT_X + TEXT_INSET), cm(RIGHT_X + TEXT_INSET)}
    titles: list[str] = []
    for slide in prs.slides:
        for group in (sh for sh in slide.shapes if isinstance(sh, GroupShape)):
            texts = [sh for sh in group.shapes if _has_text(sh)]
            if not texts:  # icône des coordonnées
                continue
            title = texts[0]
            assert isinstance(title, Shape)
            icon = next(sh for sh in group.shapes if sh.shape_id != title.shape_id)
            (ix, iy), (tx, ty) = _in_slide(group, icon), _in_slide(group, title)
            frame = title.text_frame
            size = frame.paragraphs[0].runs[0].font.size
            assert size is not None
            assert ix in margins
            assert abs(iy + icon.height / 2 - (ty + title.height / 2) - cm(cap_center_offset(size.pt))) < 1000  # < 0,03 mm
            assert abs(tx + frame.margin_left - ix - cm(HEADER_TEXT_OFFSET)) < 1000
            assert frame.paragraphs[0].space_after == 0  # l'espace après du modèle faisait remonter le titre
            titles.append(frame.text)
    assert {"Expériences", "Compétences", "Certifications", "Formation", "Expériences (suite)"} <= set(titles)


def test_contact_rows_are_aligned(tmp_path: Path):
    """Texte aligné sur les titres de la colonne droite, icônes sur un même axe et centrées sur leur ligne ;
    avec moins de lignes, le bloc reste centré au même endroit."""

    def rows(cv: CV) -> list[tuple[Shape, BaseShape]]:
        _, prs = _render(tmp_path, cv, source_pages=1)
        shapes = list(prs.slides[0].shapes)
        values = {v for v in cv.contact.model_dump().values() if v} | ({"LinkedIn"} if cv.contact.linkedin else set())
        boxes = [sh for sh in shapes if isinstance(sh, Shape) and _has_text(sh) and sh.text_frame.text in values]
        icons = [sh for sh in shapes if not _has_text(sh) and sh.top < cm(6.5) and cm(13.8) < sh.left < cm(15)]
        pairs = [(box, min(icons, key=lambda i: abs(i.top + i.height / 2 - box.top - box.height / 2))) for box in boxes]
        return sorted(pairs, key=lambda pair: pair[0].top)

    full = rows(make_cv())
    assert len(full) == 4
    axis = [icon.left + icon.width / 2 for _, icon in full]
    assert max(axis) - min(axis) < 1000
    for box, icon in full:
        size = box.text_frame.paragraphs[0].runs[0].font.size
        assert size is not None
        assert abs(box.left + box.text_frame.margin_left - cm(RIGHT_X + TEXT_INSET + HEADER_TEXT_OFFSET)) < 10
        assert abs(icon.top + icon.height / 2 - (box.top + box.height / 2) - cm(cap_center_offset(size.pt))) < 1000

    def center(pairs: list[tuple[Shape, BaseShape]]) -> float:
        return (pairs[0][0].top + pairs[-1][0].top + pairs[-1][0].height) / 2

    partial = rows(make_cv(contact={"email": "jean.dupont@example.com", "telephone": None, "localisation": "Lyon (69003)", "linkedin": None}))
    assert len(partial) == 2 and abs(center(partial) - center(full)) < 1000


# --- Anonymisation -----------------------------------------------------------------------------


def test_anonymisation_leaks_nothing():
    cv = make_cv()
    cv.experiences[0].realisations.append("Contact : jean.dupont@example.com, 06 12 34 56 78, Jean DUPONT")
    anon = anonymize(cv)
    dump = anon.model_dump_json()
    assert initials(cv) == "J. D."
    for leak in ("jean.dupont@example.com", "06 12 34 56 78", "DUPONT", "linkedin.com/in/jean-dupont"):
        assert leak not in dump
    assert anon.contact.localisation == "Lyon (69003)"


@pytest.mark.parametrize(
    ("prenom", "nom", "expected"),
    [
        ("Jean", "Dupont", "J. D."),
        ("Mohamed Amine", "BEN ALI", "M. B."),
        ("Jean-Pierre", "Dupont", "J. D."),
        ("Nohaila", "EL GHAZALI", "N. E."),
        (None, "Jean Pierre Dupont", "J. P."),
        ("Jean", None, "J."),
        (None, None, "Consultant"),
    ],
)
def test_initials_are_two_letters_at_most(prenom: str | None, nom: str | None, expected: str):
    cv = make_cv(prenom=prenom, nom=nom)
    assert initials(cv) == expected
    anon = anonymize(cv)
    assert " ".join(filter(None, (anon.prenom, anon.nom))) == expected


def test_extraction_request_shape():
    """L'appel GPT-6 Luna : PDF joint, store=False, sortie stricte, refus détectés."""
    from cv_formatter.extraction import ExtractionError, check_response

    with pytest.raises(ExtractionError):
        check_response(NS(status="incomplete", incomplete_details=NS(reason="max_output_tokens"), output=[]))
    with pytest.raises(ExtractionError):
        check_response(NS(status="completed", output=[NS(type="message", content=[NS(type="refusal", refusal="non")])]))


# --- Audit des CV traités en production (décembre 2026) ------------------------------------------


def _spaced_chars(text: str, letter_gap: float = 2.0, word_gap: float = 4.4, width: float = 5.0) -> list[dict[str, Any]]:
    """Caractères d'une ligne aux lettres espacées, à la manière de Canva : chaque lettre suivie d'une espace qui la
    touche ; entre deux mots, l'écart est plus large."""
    chars: list[dict[str, Any]] = []
    x = 0.0
    words = text.split(" ")
    for wi, word in enumerate(words):
        for li, letter in enumerate(word):
            chars.append({"c": letter, "bbox": (x, 0.0, x + width, 10.0)})
            x += width
            if wi < len(words) - 1 or li < len(word) - 1:
                gap = word_gap if li == len(word) - 1 else letter_gap
                chars.append({"c": " ", "bbox": (x, 0.0, x + gap, 10.0)})
                x += gap
    return chars


def test_letter_spaced_line_is_read_as_words():
    from cv_formatter.pdf_source import despace

    assert despace(_spaced_chars("OCT 2021 À MAI 2022 - TOTAL ENERGIES"), 8) == "OCT 2021 À MAI 2022 - TOTAL ENERGIES"
    assert despace(_spaced_chars("EXPÉRIENCES"), 13.6) == "EXPÉRIENCES"
    normal = [{"c": c, "bbox": (i * 5.0, 0.0, i * 5.0 + 5, 10.0)} for i, c in enumerate("Chef de projet")]
    assert despace(normal, 10) is None


def test_letter_spaced_cv_is_not_flagged_as_invented(tmp_path: Path):
    """CV Canva aux titres espacés (« M B A  M A R K E T I N G ») : les mots courts (MBA, OCT, MAI) n'existaient dans le
    texte que lettre par lettre ; le diplôme et la période étaient retirés comme inventés et la pastille faussée."""
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    lines = [
        "Omar ITRI - Product Owner, expériences en interface avec les directions métier",
        "B U S I N E S S  A N A L Y S T",
        "O C T  2 0 2 1  À  M A I  2 0 2 2  -  T O T A L  E N E R G I E S",
        "2 0 1 9 - 2 0 2 1  I N S E E C  P A R I S  -  M B A  M A R K E T I N G  D I G I T A L",
    ]
    for i, line in enumerate(lines):
        page.insert_text((40, 80 + 20 * i), line, fontsize=8)
    pdf = tmp_path / "canva.pdf"
    doc.save(pdf)
    source = load_source(pdf)
    cv = make_cv(formations=[{"diplome": "MBA MARKETING DIGITAL", "etablissement": "INSEEC PARIS", "lieu": None, "periode": "2019-2021", "details": None}])
    cv.experiences = [cv.experiences[0].model_copy(update={
        "poste": "BUSINESS ANALYST", "entreprise": "TOTAL ENERGIES", "client": None, "periode_texte": "OCT 2021 À MAI 2022",
        "debut": "2021-10", "fin": "2022-05", "realisations": []})]
    at_stake = {"MBA MARKETING DIGITAL", "OCT 2021 À MAI 2022", "TOTAL ENERGIES"}
    checked, findings = verify(cv, source.reference_text, [], True, source.body_text("Omar", "ITRI", None))
    assert not at_stake & {f.text for f in findings if f.action == "retiré"}
    assert checked.formations[0].diplome == "MBA MARKETING DIGITAL" and checked.experiences[0].periode_texte == "OCT 2021 À MAI 2022"
    assert checked.experiences[0].entreprise == "TOTAL ENERGIES"
    _, findings = verify(cv, source.text, [], True)  # texte brut, lettre par lettre : c'était le défaut
    assert {"MBA MARKETING DIGITAL", "OCT 2021 À MAI 2022"} <= {f.text for f in findings if f.action == "retiré"}


def test_single_date_periods_do_not_lower_the_stated_years():
    """« Octobre 2023 », « Mars 2019 » : début connu, durée inconnue. Chaque période comptait pour un mois et le CV qui
    annonçait 13 ans affichait « 6 ans » ; les dates ne prouvant pas le total, le nombre annoncé est gardé, à confirmer."""
    base = make_cv().experiences[0]
    single = [base.model_copy(update={"periode_texte": t, "debut": d, "fin": d, "type": "mission"}) for t, d in (("Octobre 2023", "2023-10"), ("Mars 2019", "2019-03"))]
    complete = base.model_copy(update={"periode_texte": "Février 2011 - Mars 2012", "debut": "2011-02", "fin": "2012-03", "type": "emploi"})
    cv = make_cv(annees_experience={"valeur": 13, "citation": "13 Ans D'EXPERIENCES"})
    cv.experiences = single + [complete]
    label, origin, warning = contenu.experience_label(cv)
    assert label == "13 ans d’expérience" and "non vérifiable" in origin and warning is not None and "à confirmer" in warning
    cv.experiences = [complete]  # périodes complètes qui en justifient moins : toujours ramené
    assert contenu.experience_label(cv)[0] == "2 ans d’expérience"
    # Dates qui prouvent déjà au moins le nombre annoncé : cohérent, sans alerte, même si une période est incomplète.
    cv = make_cv(annees_experience={"valeur": 2, "citation": "2 ans"})
    cv.experiences = single + [complete]
    label, origin, warning = contenu.experience_label(cv)
    assert label == "2 ans d’expérience" and "cohérent" in origin and warning is None


@pytest.mark.parametrize(
    "text, debut, fin, shown",
    [
        ("09/2025 – Aujourd’hui", "2025-09", "present", "Septembre 2025 – Aujourd’hui"),
        ("06/2022 – 04/2024", "2022-06", "2024-04", "Juin 2022 – Avril 2024"),
        ("Aout 2022", "2022-08", "2022-08", "Août 2022"),
        ("Janvier 2022 à 07/2022", "2022-01", "2022-07", "Janvier 2022 – Juillet 2022"),
        ("Juin 2022 – Septembre 2024", "2022-06", "2024-09", "Juin 2022 – Septembre 2024"),
        ("2ans", None, None, "2ans"),
    ],
)
def test_periods_are_displayed_in_one_format(text: str, debut: str | None, fin: str | None, shown: str):
    """Les périodes en chiffres (« 09/2025 ») et d'un seul mois restaient telles quelles, les autres en toutes lettres."""
    exp = make_cv().experiences[0].model_copy(update={"periode_texte": text, "debut": debut, "fin": fin})
    assert contenu.format_period(exp) == shown


def test_units_and_misspelled_elisions_are_not_inventions():
    """« 24/7 » traduit en « 24 h/24 et 7 j/7 » : la puce était retirée (« h », « j » introuvables). « Aujourd’hui » écrit
    « Aujhourdh’ui » dans le CV : la période du poste actuel était retirée (« hui » introuvable)."""
    source = SOURCE + "\nsupporting 24/7 high-availability distributed environments\nFev 2026-Aujhourdh’ui"
    cv = make_cv()
    bullet = "Environnements distribués à haute disponibilité 24 h/24 et 7 j/7"
    cv.experiences[0] = cv.experiences[0].model_copy(update={"periode_texte": "Fev 2026-Aujourd’hui", "debut": "2026-02", "fin": "present"})
    cv.experiences[0].realisations.append(bullet)
    checked, findings = verify(cv, source, [], apply_removals=True)
    assert [f for f in findings if f.action == "retiré"] == []
    assert checked.experiences[0].periode_texte == "Fev 2026-Aujourd’hui" and bullet in checked.experiences[0].realisations
    cv.experiences[0].realisations.append("Mission chez L’Oréal")  # nom élidé absent du CV : toujours retiré
    checked, _ = verify(cv, source, [], apply_removals=True)
    assert "Mission chez L’Oréal" not in checked.experiences[0].realisations


def _red_face(image: Image.Image) -> Any:
    """Faux détecteur de visage : le carré rouge pur dessiné dans les images de test."""
    import numpy as np

    from cv_formatter.visage import Face

    pixels = np.asarray(image.convert("RGB")).astype(int)
    ys, xs = np.nonzero((pixels[:, :, 0] > 230) & (pixels[:, :, 1] < 30) & (pixels[:, :, 2] < 30))
    if len(xs) == 0:
        return None
    return Face(0.95, (float(xs.min()), float(ys.min()), float(xs.max() - xs.min() + 1), float(ys.max() - ys.min() + 1)))


def test_badge_over_photo_gives_a_clean_circle(monkeypatch: pytest.MonkeyPatch):
    """Photo en galet entamée par deux badges posés dessus (« 8 ans d'expérience », « Paris et périphérie ») : aucun cercle
    ne contenait le visage avec les marges cheveux/menton, la forme d'origine était gardée avec deux encoches blanches."""
    import numpy as np

    from cv_formatter import pdf_source

    image = Image.new("RGB", (911, 837), (120, 130, 140))
    ImageDraw.Draw(image).rectangle((300, 135, 619, 549), fill=(255, 0, 0))
    mask = Image.new("L", image.size, 0)
    draw = ImageDraw.Draw(mask)
    draw.ellipse((0, 0, 910, 836), fill=255)
    draw.rounded_rectangle((650, 0, 910, 125), radius=40, fill=0)  # badge en haut à droite
    draw.rounded_rectangle((0, 715, 300, 836), radius=40, fill=0)  # badge en bas à gauche
    monkeypatch.setattr(pdf_source, "find_face", _red_face)
    circle = pdf_source._inscribed_circle(image, mask)  # pyright: ignore[reportPrivateUsage]
    assert circle is not None and circle.width == circle.height
    pixels = np.asarray(circle)
    assert pixels[0, 0].min() >= 250  # coin hors du cercle : blanc
    ys, xs = np.indices(pixels.shape[:2])
    r = circle.width / 2
    disc = np.hypot(xs - r, ys - r) < 0.95 * r
    assert (pixels[disc].min(axis=1) >= 250).sum() == 0  # aucune encoche blanche dans le cercle


def _scanned_cv(tmp_path: Path) -> Path:
    """CV scanné : une seule image couvre la page ; photo ronde sur un bandeau marine, veste presque de la même couleur."""
    page_image = Image.new("RGB", (1240, 1754), "white")
    draw = ImageDraw.Draw(page_image)
    draw.rectangle((0, 0, 330, 1754), fill=(30, 40, 60))  # bandeau latéral marine
    draw.ellipse((60, 60, 300, 300), fill=(225, 225, 230))  # photo ronde, fond clair
    draw.pieslice((60, 60, 300, 300), 30, 150, fill=(32, 42, 62))  # veste sombre qui touche le bord du cercle
    draw.rectangle((150, 110, 210, 190), fill=(255, 0, 0))  # « visage »
    buf = io.BytesIO()
    page_image.save(buf, "PNG")
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.insert_image(page.rect, stream=buf.getvalue())
    pdf = tmp_path / "scan.pdf"
    doc.save(pdf)
    return pdf


def test_scanned_cv_photo_is_found(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    """CV scanné : la photo fait partie de l'image de la page (écartée comme photo par sa taille) ; le rapport disait
    « aucune photo dans le CV ». Elle est découpée autour du visage, ronde comme dans le CV, veste comprise."""
    import numpy as np

    from cv_formatter import pdf_source

    monkeypatch.setattr(pdf_source, "find_face", _red_face)
    source = load_source(_scanned_cv(tmp_path))
    photos = [c for c in source.candidates if c.from_page]
    assert len(photos) == 1 and photos[0].index == 1 and 0.7 < photos[0].fill_ratio < 0.85
    pixels = np.asarray(photos[0].image)
    assert pixels[0, 0].min() >= 250  # hors du cercle : blanc, pas marine
    h, w = pixels.shape[:2]
    assert pixels[int(h * 0.88), w // 2].max() < 80  # la veste n'a pas été blanchie


def test_text_cv_without_photo_gets_no_page_candidate(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    from cv_formatter import pdf_source

    monkeypatch.setattr(pdf_source, "find_face", _red_face)
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.draw_rect(pymupdf.Rect(40, 40, 160, 160), color=None, fill=(1, 0, 0))  # dessin vectoriel, pas une image de page
    for i, line in enumerate(["Jean DUPONT — Chef de projet SI", "Expérience : ACME Conseil, 2020 - 2024", "Compétences : SAP, Power BI"]):
        page.insert_text((200, 300 + 20 * i), line, fontsize=12)
    pdf = tmp_path / "cv.pdf"
    doc.save(pdf)
    assert load_source(pdf).candidates == []


def test_photo_choice_keeps_model_decision_unless_it_never_saw_the_scan():
    from cv_formatter.__main__ import photo_choice
    from cv_formatter.pdf_source import PhotoCandidate

    image = Image.new("RGB", (100, 100))
    logo = PhotoCandidate(1, 0, 12, image, 1.0)
    scan = PhotoCandidate(1, 0, 0, image, 0.78, from_page=True)
    assert photo_choice(1, [logo], 1) == 1  # choix du modèle
    assert photo_choice(None, [logo], None) is None  # logo écarté par le modèle
    assert photo_choice(None, [scan], None) == 1  # extraction antérieure : le modèle n'a pas vu la photo du scan
    assert photo_choice(None, [scan], 1) is None  # le modèle l'a vue et l'a écartée


@pytest.mark.parametrize(
    "prenom, nom, filename, header, expected",
    [
        ("Gassem", "Taoufik", "CV_Taoufik_Gassem_ServiceNow_ITSM.pdf", "GASSEM TAOUFIK  •  SERVICENOW ITSM", ("Taoufik", "Gassem")),
        ("Nassima", "Ait Ouali", "CV_Nassima_Ait Ouali.pdf", "Ait Ouali Nassima", ("Nassima", "Ait Ouali")),  # déjà juste
        ("Fernand Kouame", "Kouakou", "2026_CV_Dispo_Fernand_KOUAKOU.pdf", "KOUAKOU FERNAND KOUAME", ("Fernand Kouame", "Kouakou")),
        ("Jean", "DUPONT", "CV_DUPONT_Jean.pdf", "DUPONT Jean", ("Jean", "DUPONT")),  # casse du CV : elle prime
        ("Gassem", "Taoufik", "Profile.pdf", "GASSEM TAOUFIK", ("Gassem", "Taoufik")),  # nom de fichier muet
    ],
)
def test_first_and_last_name_follow_the_file_name_when_the_cv_is_ambiguous(
    prenom: str, nom: str, filename: str, header: str, expected: tuple[str, str]
):
    """« GASSEM TAOUFIK » : rien dans le CV ne dit lequel est le prénom ; le modèle avait pris le premier et le CV
    anonyme portait « G. T. ». Les fichiers sont toujours nommés « Prénom Nom »."""
    cv = make_cv(prenom=prenom, nom=nom)
    note = contenu.name_order_from_filename(cv, filename, f"{header}\nChef de projet SI\n")
    assert (cv.prenom, cv.nom) == expected
    assert (note is not None) == (expected != (prenom, nom))


def test_tesseract_reads_french_and_english(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    """CV scanné lu par Tesseract (service en ligne) : le français seul lisait mal les termes anglais (« KPI »,
    « EasyVista ») et le contrôle levait 11 alertes « à vérifier » sur un CV juste ; 5 avec « fra+eng »."""
    from cv_formatter import ocr

    for lang in ("fra", "eng"):
        (tmp_path / f"{lang}.traineddata").write_bytes(b"x")
    monkeypatch.setenv("TESSDATA_PREFIX", str(tmp_path))
    ocr._tessdata.cache_clear()  # pyright: ignore[reportPrivateUsage]
    try:
        assert ocr._tessdata() == (str(tmp_path), "fra+eng")  # pyright: ignore[reportPrivateUsage]
        (tmp_path / "eng.traineddata").unlink()
        ocr._tessdata.cache_clear()  # pyright: ignore[reportPrivateUsage]
        assert ocr._tessdata() == (str(tmp_path), "fra")  # pyright: ignore[reportPrivateUsage]
    finally:
        ocr._tessdata.cache_clear()  # pyright: ignore[reportPrivateUsage]


def test_long_title_keeps_as_many_segments_as_fit(tmp_path: Path):
    """Titre trop long pour l'en-tête : il était réduit à son premier segment (« AMOA ») même quand les deux ou trois
    premiers tenaient."""
    from cv_formatter.render_pptx import _title_prefixes  # pyright: ignore[reportPrivateUsage]

    title = "AMOA – Product Owner – Business Analyst (AGILITE) – Incident Problem Change Manager (ITIL) – Experte fonctionnelle SERVICE NOW"
    assert _title_prefixes(title)[0].endswith("(ITIL)") and _title_prefixes(title)[-1] == "AMOA"
    result, prs = _render(tmp_path, make_cv(titre=title), source_pages=1)
    note = next(n for n in result.notes if n.startswith("Titre raccourci"))
    assert "Product Owner" in note and "Product Owner" in _all_text(prs)


def test_glyph_missing_from_lexend_is_written_and_measured_in_arial(tmp_path: Path):
    """« → » n'existe pas dans Lexend : PowerPoint le dessinait en Times New Roman, LibreOffice avançait de la largeur du
    glyphe manquant et la flèche chevauchait le mot suivant (« Vesta →SAP » dans le PDF)."""
    from cv_formatter import libreoffice
    from cv_formatter.layout import FALLBACK_FONT, fallback_segments

    assert fallback_segments("Vesta → SAP") == [("Vesta ", False), ("→", True), (" SAP", False)]
    assert abs(text_width("→", "regular", 10) - 10.0) < 0.05  # 1 em, comme Arial et Liberation Sans
    cv = make_cv()
    cv.experiences[0].realisations = ["Migration Vesta → SAP S/4HANA (data cleansing)"]
    _, prs = _render(tmp_path, cv, source_pages=1)
    a = "{%s}" % XML_NS["a"]
    arrows = [r for r in prs.slides[0].shapes.element.iter(a + "r") if r.findtext(a + "t") == "→"]
    assert arrows and all(r.find(f"{a}rPr/{a}latin").get("typeface") == FALLBACK_FONT for r in arrows)
    preparation = libreoffice.prepare(tmp_path / "cv.pptx", tmp_path / "copie.pptx")
    assert not any("non calibrée" in reason for reason in preparation.skipped)


# --- Audit du 18/12/2026 : coupures de ligne, titres, contenu masqué -------------------------------


def _photo(tmp_path: Path) -> Path:
    path = tmp_path / "photo.jpg"
    Image.new("RGB", (200, 200), (180, 150, 130)).save(path)
    return path


def _identity_paragraphs(prs: PresentationFile, name_part: str) -> tuple[list[str], float]:
    """Paragraphes et largeur (cm) de la zone du nom et du titre."""
    for shape in prs.slides[0].shapes:
        if _has_text(shape) and name_part in shape.text_frame.text.replace("\u00a0", " "):
            return [p.text for p in shape.text_frame.paragraphs], shape.width / 360000
    raise AssertionError(name_part)


def test_tools_are_never_split_mid_name():
    from cv_formatter.config import RIGHT_WIDTH
    from cv_formatter.layout import lines

    items = ["Méthodes agiles (Scrum, SAFe)", "N8n", "Kameleoon (A/B test)", "Content Square", "Google Analytics 4", "AEM by Adobe",
             "Draw IO", "Magento", "Drupal", "Magélia", "Jira / Confluence", "Trello", "Notion", "Adobe experience manager", "Dam by Adobe"]
    for factor in (1.0, 0.75):
        para = scale(contenu.inline_para(items, width=RIGHT_WIDTH), factor)[0]
        found = lines(para, RIGHT_WIDTH)
        assert len(found) > 3
        for line in found[:-1]:  # chaque ligne coupée finit par « · » : jamais au milieu d'un outil
            assert para.text[line.start:line.end].rstrip(" \u00a0").endswith("·"), para.text[line.start:line.end]
    long = "Lean/ 6 Sigma (8D, VSM, 5S, Kanban, amélioration continue, résolution de problèmes complexes)"
    assert " " in contenu.inline_para([long, "SAP"], width=RIGHT_WIDTH)[0].text.split("·")[0]  # plus long qu'une ligne : sécable


def test_formation_period_is_never_split():
    from cv_formatter.schema import Formation

    form = Formation(diplome="CPGE - MPSI", etablissement="Lycée du Parc des Loges", lieu="Évry, France", periode="2019 - 2020", details=None)
    assert "2019\u00a0-\u00a02020" in contenu.formation_paras([form])[1].text


def test_title_never_ends_with_a_lone_word(tmp_path: Path):
    from cv_formatter.layout import lines

    for title in ("Product Owner Front / Auto IA", "Senior Scrum Master / Coach Agile — certifié SAFe",
                  "Consultante fonctionnelle ISU UTILITIES BILLING", "Consultant Senior SDM Business Analyst ServiceNow",
                  "Business process owner / business analyst data & process"):
        cv = make_cv(titre=title)
        render_cv(cv, _photo(tmp_path), TEMPLATE_PATH, tmp_path / "cv.pptx", experience_label="7 ans d’expérience", contact=cv.contact.model_dump())
        paras, width = _identity_paragraphs(Presentation(str(tmp_path / "cv.pptx")), "Jean DUPONT")
        shown = paras[1]
        assert shown.replace("\u00a0", " ") == contenu.tame_caps(title)
        title_run = Presentation(str(tmp_path / "cv.pptx")).slides[0].shapes
        size = next(p.runs[0].font.size.pt for sh in title_run if _has_text(sh) and "Jean DUPONT" in sh.text_frame.text
                    for p in sh.text_frame.paragraphs[1:2])
        found = lines(Para([Run(shown, "medium", size)]), width)
        last = shown[found[-1].start:found[-1].end].strip()
        assert len(found) == 1 or sum(any(c.isalnum() for c in w) for w in last.replace("\u00a0", " ").split()) >= 2, (title, shown)


def test_compound_surname_stays_on_one_line(tmp_path: Path):
    cv = make_cv(prenom="Nohaila", nom="EL GHAZALI")
    render_cv(cv, _photo(tmp_path), TEMPLATE_PATH, tmp_path / "cv.pptx", experience_label=None, contact=cv.contact.model_dump())
    paras, _ = _identity_paragraphs(Presentation(str(tmp_path / "cv.pptx")), "Nohaila")
    assert paras[0] == "Nohaila EL\u00a0GHAZALI"


def test_all_caps_title_keeps_brand_case():
    source = "PROCESS OWNER | PRODUCT OWNER SERVICENOW ITSM\nAdministration de la plateforme ServiceNow"
    assert contenu.tame_caps_like_source("PROCESS OWNER | PRODUCT OWNER SERVICENOW ITSM", source) == "Process owner | product owner ServiceNow ITSM"
    assert contenu.tame_caps_like_source("Chef de projet", source) == "Chef de projet"


def test_degree_is_kept_before_short_courses(tmp_path: Path):
    from cv_formatter.schema import Formation

    courses = [Formation(diplome=f"Cours de Genesys Framework 8.1 module avancé numéro {i}", etablissement="Genesys University",
                         lieu=None, periode=str(2010 + i), details=None) for i in range(10)]
    degree = Formation(diplome="Diplôme d'ingénieur en électronique", etablissement="École Polytechnique de Turin", lieu=None, periode="1998", details=None)
    cv = make_cv(formations=courses + [degree])
    _, prs = _render(tmp_path, cv, source_pages=3)
    text = _all_text(prs).replace("\u00a0", " ")
    assert "Diplôme d'ingénieur en électronique" in text
    assert sum(c.diplome in text for c in courses) < len(courses)  # la place manquait bien : des cours ont été retirés


def test_one_page_cv_hides_bullets_one_by_one_without_enlarging(tmp_path: Path):
    cv = make_cv()
    bullet = "Pilotage des chantiers de migration des données clients et coordination des équipes métier et IT sur le périmètre"
    recent = [cv.experiences[0].model_copy(update={"type": "emploi", "client": None, "realisations": [f"{bullet} {i}" for i in range(7)]})
              for _ in range(2)]
    old = cv.experiences[0].model_copy(update={"type": "emploi", "client": None, "poste": "Business analyst", "periode_texte": "2015 - 2019",
                                               "debut": "2015", "fin": "2019", "realisations": [f"{bullet} ancienne {i}" for i in range(15)]})
    cv.experiences = recent + [old]
    result, prs = _render(tmp_path, cv, source_pages=1)
    assert result.pages == 1
    note = next(n for n in result.notes if "réalisations de" in n)
    assert "Business analyst — ACME Conseil (" in note and "puces sur 15, les premières restent affichées)" in note  # puces masquées une à une, pas toutes
    assert f"{bullet} ancienne 0" in _all_text(prs).replace("\u00a0", " ")
    assert not any("pour tenir" in n and "100 %" in n for n in result.notes)
