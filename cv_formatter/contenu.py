"""Mise en forme du contenu : dates en français, années d'expérience, paragraphes stylés."""

from __future__ import annotations

import dataclasses
import datetime as dt
import re
import unicodedata
from typing import overload

from .config import BLACK, BLUE, DARK_GREY, GREY, ORANGE
from .layout import Block, Para, Run, fits_one_line
from .schema import CV, Certification, Experience, Formation, Langue, Projet

Date = tuple[int, int | None]  # (année, mois éventuel)

MOIS = [
    "janvier", "février", "mars", "avril", "mai", "juin",
    "juillet", "août", "septembre", "octobre", "novembre", "décembre",
]

# Mois reconnus dans les périodes écrites (français et anglais, abrégés ou non).
_MONTH_TOKENS = {
    1: ("jan", "janv", "janvier", "january"),
    2: ("fev", "fevr", "fevrier", "feb", "february"),
    3: ("mar", "mars", "march"),
    4: ("avr", "avril", "apr", "april"),
    5: ("mai", "may"),
    6: ("juin", "jun", "june"),
    7: ("juil", "juill", "juillet", "jul", "july"),
    8: ("aout", "aug", "august"),
    9: ("sep", "sept", "septembre", "september"),
    10: ("oct", "octobre", "october"),
    11: ("nov", "novembre", "november"),
    12: ("dec", "decembre", "december"),
}
_MONTH_LOOKUP = {token: month for month, tokens in _MONTH_TOKENS.items() for token in tokens}

PRO_TYPES = {"emploi", "mission", "freelance", "creation_entreprise"}  # alternance et stages exclus


def strip_accents(text: str) -> str:
    text = unicodedata.normalize("NFD", text)
    return "".join(c for c in text if not unicodedata.combining(c))


_LOWER_WORDS = {
    "a", "à", "au", "aux", "d", "de", "des", "du", "en", "et", "l", "la", "le", "les", "ou", "par", "pour", "sur",
    "un", "une", "avec", "dans", "chez", "the", "of", "and", "for",
}
# Sigles de plus de 3 lettres courants dans les CV de consultants : gardés en majuscules (« CONSULTANTE AMOA SI »).
KNOWN_ACRONYMS = {
    "AMOA", "AMOE", "GMAO", "RGPD", "RGAA", "SIRH", "ITIL", "ITSM", "CMDB", "TOGAF", "CMMI", "COBIT", "ISTQB",
    "PMBOK", "PSPO", "CSPO", "BPMN", "LDAP", "SIEM", "HTML", "JSON", "REST", "SOAP", "TOEIC", "TOEFL", "IELTS",
    "HANA", "MOOC", "MIAGE", "DEUST", "DESS", "CNAM", "INSA", "ESSEC", "EDHEC", "INSEEC", "ESLSCA", "ESIEE",
    "EPITA", "EFREI", "SCADA", "IFRS", "SWIFT", "DORA",
}


@overload
def tame_caps(text: str) -> str: ...
@overload
def tame_caps(text: None) -> None: ...
def tame_caps(text: str | None) -> str | None:
    """« CHEF DE PROJET SI JUNIOR » -> « Chef de projet SI junior » (casse seulement, aucun mot changé).

    Ne s'applique qu'à un texte entièrement en majuscules ; les sigles courts (SI, PO, MBA, IT/IS…)
    restent en majuscules. Utilisé pour les titres, postes et diplômes, pas pour les noms d'entreprise."""
    if not text or not any(c.isalpha() for c in text) or text != text.upper() or len(text) < 8:
        return text
    words = re.split(r"(\s+)", text)
    out: list[str] = []
    first = True
    for word in words:
        if not word.strip():
            out.append(word)
            continue
        parts = [re.sub(r"[^A-ZÀ-ÖØ-Þ]", "", p) for p in re.split(r"[/-]", word)]
        core = word.lower().strip("’'.,;:()&|-")
        if core in _LOWER_WORDS and not first:
            out.append(word.lower())
        elif any(parts) and all(len(p) <= 3 or p in KNOWN_ACRONYMS for p in parts) and core not in _LOWER_WORDS:
            out.append(word)  # sigle : SI, PO, MBA, IT/IS, MER, AMOA…
        else:
            low = word.lower()
            out.append(low[:1].upper() + low[1:] if first else low)
        first = False
    return "".join(out)


_CAMEL = re.compile(r"\b[A-Za-z]*[a-z][A-Z][A-Za-z]*\b")  # ServiceNow, PowerBI, DataStage


def tame_caps_like_source(text: str | None, source_text: str) -> str | None:
    """tame_caps, puis chaque mot retrouve la casse que le CV lui donne ailleurs : un titre en capitales
    « PRODUCT OWNER SERVICENOW » devient « Product owner ServiceNow », pas « … servicenow »."""
    tamed = tame_caps(text)
    if not tamed or tamed == text:
        return tamed
    forms: dict[str, str] = {}
    for word in _CAMEL.findall(source_text):
        forms.setdefault(word.lower(), word)
    def restore(match: re.Match[str]) -> str:
        word = match.group(0)
        form = forms.get(word.lower())
        return form if form and word in (word.lower(), word.capitalize()) else word

    return re.sub(r"[A-Za-z]+", restore, tamed)


def _name_words(text: str | None) -> list[str]:
    return re.findall(r"[a-z]+", strip_accents((text or "").lower()))


def name_order_from_filename(cv: CV, filename: str, source_text: str) -> str | None:
    """Remet prénom et nom dans l'ordre donné par le nom du fichier, toujours « Prénom Nom » chez Logiclever
    (« 2026_CV_Dispo_Fernand_KOUAKOU.pdf »), quand le CV lui-même ne permet pas de les distinguer : écrits dans la
    même casse (« GASSEM TAOUFIK », « Ait Ouali Nassima »), le premier n'est pas forcément le prénom et le modèle
    peut les inverser. Avec la convention « Jean DUPONT » (nom seul en majuscules), la lecture du modèle est gardée.
    Corrige `cv` sur place ; renvoie la note du rapport, ou None."""
    first, last = _name_words(cv.prenom), _name_words(cv.nom)
    stem = _name_words(re.sub(r"\.[A-Za-z0-9]+$", "", filename))
    if not first or not last or first[0] not in stem or last[0] not in stem or stem.index(first[0]) < stem.index(last[0]):
        return None

    def written(word: str, line: str) -> str | None:
        """Le mot tel qu'il est écrit dans la ligne (casse d'origine)."""
        for token in re.findall(r"[^\W\d_]+", line):
            if strip_accents(token.lower()) == word:
                return token
        return None

    # Ligne qui porte les deux (l'en-tête), sinon leurs premières apparitions dans le CV.
    pair = (written(first[0], source_text), written(last[0], source_text))
    for line in source_text.splitlines():
        a, b = written(first[0], line), written(last[0], line)
        if a and b:
            pair = (a, b)
            break
    if pair[0] and pair[1] and pair[0].isupper() != pair[1].isupper():
        return None  # « DUPONT Jean » : la casse désigne le nom, le modèle l'a lu ainsi
    cv.prenom, cv.nom = cv.nom, cv.prenom
    return (f"Prénom et nom inversés d'après le nom du fichier (« {filename} », toujours « Prénom Nom ») : "
            f"prénom {cv.prenom}, nom {cv.nom}")


def clean_item(text: str, capitalize: bool = True) -> str:
    """Nettoyage purement typographique : espaces, puce parasite, ponctuation finale, majuscule.

    La majuscule initiale n'est ajoutée que si le premier mot est entièrement en minuscules
    (on ne touche pas aux graphies de marque comme « spaCy », « eMI3 », « iOS »). Les listes
    d'outils passent `capitalize=False` : leur orthographe est conservée telle quelle.
    """
    text = re.sub(r"\s+", " ", text or "").strip()
    text = re.sub(r"^[-–—•●○▪■·*>›]+\s*", "", text)
    text = re.sub(r"[\s,;:]+$", "", text)
    text = re.sub(r"(?<!\.)(?<!\betc)\.$", "", text)  # point final isolé (on garde « etc. » et « ... »)
    first = text.split(" ", 1)[0] if text else ""
    if capitalize and first.isalpha() and first.islower():
        text = text[0].upper() + text[1:]
    return text


# --- Dates -----------------------------------------------------------------------------


def parse_date(value: str | None) -> Date | None:
    if not value:
        return None
    match = re.fullmatch(r"\s*(\d{4})(?:-(\d{1,2}))?\s*", value)
    if not match:
        return None
    year = int(match.group(1))
    month = int(match.group(2)) if match.group(2) else None
    if month is not None and not 1 <= month <= 12:
        return None
    return year, month


def months_in_text(text: str) -> list[int]:
    tokens = re.findall(r"[a-z]+", strip_accents(text.lower()))
    return [_MONTH_LOOKUP[t] for t in tokens if t in _MONTH_LOOKUP]


_PRESENT_WORDS = re.compile(r"\b(?:present|aujourd'?\s?hui|en cours|actuel(?:lement)?|now|today|current|ce jour)\b")


def parse_period(text: str | None) -> tuple[str | None, str | None]:
    """Début et fin d'une période écrite, au format « AAAA-MM », « AAAA » ou « present ».

    « Apr - Sep 2024 », « Jan - Déc 2021 », « 06/2022 – 04/2024 », « Depuis fév. 2024 », « Sep 2023 - Présent ».
    Lecture faite par le code (et non par le modèle, dont la normalisation varie d'un passage à l'autre) ;
    (None, None) si la période ne se lit pas sans ambiguïté."""
    if not text:
        return None, None
    folded = strip_accents(re.sub(r"\(.*?\)", " ", text).lower()).replace("’", "'")
    dates: list[tuple[int, int | None]] = []
    pending: list[int] = []  # mois en attente de leur année (« Apr - Sep 2024 »)
    for num_month, num_year, year, word in re.findall(r"(\d{1,2})[/.](\d{4})|((?:19|20)\d{2})|([a-z]+)", folded):
        if num_year:
            if not 1 <= int(num_month) <= 12:
                return None, None
            dates.append((int(num_year), int(num_month)))
        elif year:
            dates += [(int(year), month) for month in pending] or [(int(year), None)]
            pending = []
        elif word in _MONTH_LOOKUP:
            pending.append(_MONTH_LOOKUP[word])
    present = bool(_PRESENT_WORDS.search(folded)) or folded.strip().startswith("depuis")
    if pending or not dates or len(dates) > 2 or (present and len(dates) == 2):
        return None, None

    def fmt(date: tuple[int, int | None]) -> str:
        return f"{date[0]}-{date[1]:02d}" if date[1] else str(date[0])

    if len(dates) == 2:
        if (dates[1][0], dates[1][1] or 0) < (dates[0][0], dates[0][1] or 0):
            return None, None
        return fmt(dates[0]), fmt(dates[1])
    return fmt(dates[0]), ("present" if present else fmt(dates[0]))


def _dates_consistent(exp: Experience) -> bool:
    """Vérifie que début/fin normalisés correspondent à la période écrite dans le CV, relue par le code
    (mois en lettres ou en chiffres : « 09/2025 – Aujourd’hui », « Aout 2022 »)."""
    if not exp.periode_texte or parse_date(exp.debut) is None:
        return False
    return parse_period(exp.periode_texte) == (exp.debut, exp.fin)


def single_date(exp: Experience) -> bool:
    """Période réduite à une seule date (« Octobre 2023 », « 2024 ») : le début est connu, pas la durée."""
    if not exp.periode_texte or exp.fin == "present" or exp.debut is None or exp.debut != exp.fin:
        return False
    folded = strip_accents(re.sub(r"\(.*?\)", " ", exp.periode_texte).lower())
    return len(re.findall(r"\d{1,2}[/.]\d{4}|(?<!\d)(?:19|20)\d{2}(?!\d)", folded)) == 1 and not _PRESENT_WORDS.search(folded)


def _fmt(date: Date) -> str:
    year, month = date
    return f"{MOIS[month - 1].capitalize()} {year}" if month else str(year)


def clean_period_text(text: str) -> str:
    text = re.sub(r"\s+", " ", text).strip()
    text = re.sub(r"\s*[-–—]\s*", " – ", text)
    text = re.sub(r"\b(?:présent|present|aujourd['’]hui|now|current|today)\b", "Aujourd’hui", text, flags=re.I)
    return text[:1].upper() + text[1:]


def format_period(exp: Experience) -> str | None:
    start = parse_date(exp.debut)
    if start is not None and _dates_consistent(exp):
        if exp.fin == "present":
            return f"{_fmt(start)} – Aujourd’hui"
        end = parse_date(exp.fin)
        if end is None or end == start:
            return _fmt(start)
        return f"{_fmt(start)} – {_fmt(end)}"
    return clean_period_text(exp.periode_texte) if exp.periode_texte else None


_ALTERNANCE = re.compile(r"\b(alternance|alternant|alternante|apprenti|apprentie|apprentissage|professionnalisation|work[- ]study)\b", re.I)
_STAGE = re.compile(r"\b(stage|stagiaire|intern|internship|pfe)\b", re.I)
TYPE_LABELS = {"alternance": "alternance", "stage": "stage", "benevolat": "bénévolat", "autre": "hors emploi (tutorat, job étudiant…)"}


def effective_type(exp: Experience) -> str:
    """Type retenu pour le décompte : une mention « alternance » ou « stage » dans l'intitulé, le
    contexte ou la période l'emporte sur la classification (sécurité contre la surestimation)."""
    text = " ".join(x for x in (exp.poste, exp.contexte, exp.periode_texte) if x)
    if _ALTERNANCE.search(text):
        return "alternance"
    if _STAGE.search(text):
        return "stage"
    return exp.type


def _index(date: Date, is_end: bool, other_has_month: bool) -> int:
    """Indice de mois (début inclus, fin exclue). Année seule : « 2020 – 2022 » vaut 2 ans ; face à
    une date précise au mois, l'année seule est lue au milieu de l'année (ni janvier, ni décembre)."""
    year, month = date
    if month is None:
        return year * 12 + (6 if other_has_month else 0)
    return year * 12 + (month - 1) + (1 if is_end else 0)


def computed_years(cv: CV, document_date: dt.date | None = None) -> tuple[int | None, str, bool, str | None]:
    """Années d'expérience professionnelle prouvées par les dates du CV.

    Comptent : emploi, mission, freelance, création d'entreprise.
    Ne comptent pas : alternance, stage, bénévolat, autre, projets. Un poste « en cours » est compté
    jusqu'à aujourd'hui ; si le CV (date du PDF) a plus d'un an, un avertissement invite à vérifier
    qu'il l'est toujours. Union des périodes (les trous ne comptent pas), arrondi à l'année supérieure
    dès qu'au moins un mois est prouvé (aucune expérience prouvée : pas de pastille).
    Renvoie (années, détail, complet, avertissement) ; complet = toutes les expériences pro ont une période
    complète (une date seule, « Octobre 2023 », ne dit pas la durée).
    """
    today = dt.date.today()
    now_index = today.year * 12 + today.month  # mois en cours inclus
    intervals: list[tuple[int, int]] = []
    excluded: list[str] = []
    current: list[str] = []
    complete = True
    for exp in cv.experiences:
        name = " — ".join(x for x in (exp.poste, exp.entreprise) if x) or "expérience"
        kind = effective_type(exp)
        if kind not in PRO_TYPES:
            excluded.append(f"{name} ({TYPE_LABELS.get(kind, kind)})")
            continue
        start = parse_date(exp.debut)
        end = None if exp.fin == "present" else parse_date(exp.fin)
        if start is None or (end is None and exp.fin != "present"):
            complete = False
            continue
        if single_date(exp):
            # « Octobre 2023 » : la durée n'est pas écrite. Le mois reste compté, mais les dates ne prouvent plus
            # le total : elles ne peuvent pas faire baisser le nombre annoncé par le CV (13 ans affichés 6).
            complete = False
        end_is_precise = exp.fin == "present" or (end is not None and end[1] is not None)
        start_index = _index(start, False, end_is_precise)
        if end is None:  # poste en cours
            end_index = now_index
            current.append(name)
        else:
            end_index = min(_index(end, True, start[1] is not None), now_index)
        if end_index > start_index:
            intervals.append((start_index, end_index))
    stale = None
    if current and document_date and (today - document_date).days > 365:
        stale = (
            f"CV daté de {MOIS[document_date.month - 1]} {document_date.year} : le poste en cours "
            f"({', '.join(dict.fromkeys(current))}) est compté jusqu'à aujourd'hui — vérifier qu'il est toujours d'actualité"
        )
    detail_ref = "postes en cours comptés jusqu'à aujourd'hui" if current else "aucun poste en cours"
    excl = f" ; non comptés : {', '.join(excluded)}" if excluded else ""
    if not intervals:
        return None, f"aucune période professionnelle datée hors alternance/stage{excl}", complete, None
    intervals.sort()
    total, (cur_start, cur_end) = 0, intervals[0]
    for start, end in intervals[1:]:
        if start <= cur_end:
            cur_end = max(cur_end, end)
        else:
            total += cur_end - cur_start
            cur_start, cur_end = start, end
    total += cur_end - cur_start
    if total <= 0:  # aucune expérience prouvée : pas de pastille
        return None, f"aucune période professionnelle datée hors alternance/stage{excl}", complete, None
    years = -(-total // 12)  # arrondi à l'année supérieure (demande de l'équipe commerciale)
    detail = f"{total} mois prouvés par les dates, arrondis à l'année supérieure, {detail_ref}{excl}"
    return years, detail, complete, stale


def experience_label(cv: CV, document_date: dt.date | None = None) -> tuple[str | None, str, str | None]:
    """Texte de la pastille, explication pour le rapport et éventuel avertissement.

    Un nombre écrit dans le CV est vérifié : si les dates en justifient moins, c'est le nombre
    justifié qui est affiché (jamais de surestimation)."""
    computed, detail, complete, stale = computed_years(cv, document_date)
    stated = cv.annees_experience.valeur
    warning = stale
    if stated:
        quote = f"« {cv.annees_experience.citation} »" if cv.annees_experience.citation else str(stated)
        if computed is not None and computed >= stated:
            # Les dates prouvent au moins le nombre annoncé, même s'il en manque (poste non daté, date seule).
            years = stated
            origin = f"mentionné dans le CV : {quote}, cohérent avec les dates ({detail})"
        elif computed is not None and complete:
            years = computed
            origin = f"le CV annonce {stated} ans ({quote}) mais ses dates n'en justifient que {computed} : {computed} retenu ({detail})"
            warning = " ; ".join(x for x in (f"Années d'expérience ramenées de {stated} (annoncé) à {computed} (justifié par les dates)", stale) if x)
        else:
            years = stated
            origin = f"mentionné dans le CV : {quote} — non vérifiable par les dates ({detail})"
            warning = " ; ".join(x for x in (f"Années d'expérience ({stated}) annoncées par le CV mais non vérifiables : à confirmer", stale) if x)
    else:
        if computed is None:
            return None, f"non affiché ({detail})", None
        years, origin = computed, f"calculé à partir des dates : {detail}"
    label = "1 an d’expérience" if years == 1 else f"{years} ans d’expérience"
    return label, origin, warning


def sort_experiences(experiences: list[Experience]) -> list[Experience]:
    """Tri antichronologique si toutes les expériences sont datées, sinon ordre du CV."""
    keys: list[tuple[tuple[int, int], tuple[int, int]]] = []
    for exp in experiences:
        start = parse_date(exp.debut)
        if start is None:
            return experiences
        end = (9999, 12) if exp.fin == "present" else (parse_date(exp.fin) or start)
        keys.append(((end[0], end[1] or 0), (start[0], start[1] or 0)))
    order = sorted(range(len(experiences)), key=keys.__getitem__, reverse=True)
    return [experiences[i] for i in order]


# --- Paragraphes stylés --------------------------------------------------------------

BODY = 10.0
TYPE_TAGS = {"alternance": "Alternance", "stage": "Stage", "freelance": "Freelance"}  # mention à côté des dates
# Séparateur des éléments sur une ligne : espaces insécables avant le point, pour qu'une ligne coupée
# finisse par « · » au lieu de commencer par lui.
SEP = "\u00a0\u00a0·  "
NBSP = "\u00a0"


def keep_together(text: str) -> str:
    """Espaces insécables : le texte ne sera jamais coupé en fin de ligne (« 2019 - 2020 », « Power BI »)."""
    return text.replace(" ", NBSP)


def experience_block(exp: Experience, keep: int | None = None) -> Block:
    """Poste, puis « Employeur · Client : X · Lieu » (le client est toujours libellé : la relation
    employeur / client ne peut pas être mal lue), puis la période et les réalisations. L'environnement
    technique d'une expérience n'est pas affiché."""
    # Un client n'est jamais affiché seul en titre : il reste libellé « Client : … » (sinon il passerait pour l'employeur).
    poste = clean_item(tame_caps(exp.poste)) if exp.poste else None  # « chargée de recouvrement » -> « Chargée … »
    head_text = poste or exp.entreprise or ("Mission" if exp.client else "Bénévolat" if exp.type == "benevolat" else "Expérience")
    paras = [Para([Run(head_text, "semibold", 12, BLACK)], space_before=11, keep_with_next=True)]

    org: list[Run] = []
    if exp.poste and exp.entreprise:
        org.append(Run(exp.entreprise, "medium", BODY, BLUE))
    if exp.client and exp.client != head_text:
        org.append(Run("Client : " + exp.client, "regular", BODY, BLUE))
    if exp.lieu:
        org.append(Run(exp.lieu, "regular", BODY, BLUE))
    if org:
        runs: list[Run] = []
        for i, run in enumerate(org):
            if i:
                runs.append(Run(SEP, "regular", BODY, BLUE))
            runs.append(run)
        paras.append(Para(runs, space_before=1, keep_with_next=True))

    period = format_period(exp)
    if period:
        label = SEP.join(x for x in (period, TYPE_TAGS.get(exp.type)) if x)
        paras.append(Para([Run(label, "medium", 9.5, ORANGE)], space_before=1, keep_with_next=True))

    if exp.contexte:
        paras.append(Para([Run(clean_item(exp.contexte), "regular", BODY, DARK_GREY)], space_before=3, line_spacing=1.1))
    shown = exp.realisations if keep is None else exp.realisations[:keep]
    while keep is not None and shown and shown[-1].rstrip().endswith(":"):  # intitulé sans ses puces
        shown = shown[:-1]
    for item in shown:
        text = clean_item(item)
        if not text:
            continue
        if item.rstrip().endswith(":"):  # intitulé de mission ou de rubrique (« Product Backlog Refinement : »)
            paras.append(Para([Run(text, "semibold", BODY, BLACK)], space_before=4, line_spacing=1.1, keep_with_next=True))
        else:
            paras.append(Para([Run(text, "regular", BODY, BLACK)], bullet="•", indent=0.4, space_before=2, line_spacing=1.1))
    suite_title = " — ".join(x for x in (poste, exp.entreprise or exp.client) if x) or head_text
    continuation = Para([Run(f"{suite_title} (suite)", "medium", BODY, GREY)], space_before=0, keep_with_next=True)
    return Block(paras, continuation)


def project_block(prj: Projet, titles_only: bool = False) -> Block:
    paras = [Para([Run(clean_item(tame_caps(prj.nom)), "semibold", 11, BLACK)], space_before=10, keep_with_next=True)]
    meta = [x for x in (prj.cadre, clean_period_text(prj.periode_texte) if prj.periode_texte else None) if x]
    if meta:
        paras.append(Para([Run(SEP.join(meta), "medium", 9.5, ORANGE)], space_before=1, keep_with_next=True))
    if titles_only:
        paras[-1].keep_with_next = False
        return Block(paras, None)
    for line in prj.description:
        text = clean_item(line)
        if text:
            paras.append(Para([Run(text, "regular", BODY, BLACK)], bullet="•", indent=0.4, space_before=2, line_spacing=1.1))
    continuation = Para([Run(f"{clean_item(tame_caps(prj.nom))} (suite)", "medium", BODY, GREY)], keep_with_next=True)
    return Block(paras, continuation)


def label_para(text: str) -> Para:
    """Libellé de bloc de la colonne droite (style du modèle : Lexend gras 10 pt)."""
    return Para([Run(text, "bold", BODY, BLACK)], line_spacing=1.15, keep_with_next=True)


def bullet_paras(items: list[str], size: float = BODY) -> list[Para]:
    # « PRODUCT MANAGEMENT » -> « Product management » (casse seulement ; un nom de produit à chiffres reste tel quel).
    texts = [clean_item(item if any(c.isdigit() for c in item) else tame_caps(item)) for item in items]
    return [Para([Run(text, "regular", size, BLACK)], bullet="•", indent=0.35, line_spacing=1.1, space_before=1) for text in texts if text]


def inline_para(items: list[str], size: float = BODY, width: float | None = None) -> list[Para]:
    """Éléments sur une ligne, séparés par « · ». Avec `width` (cm), un élément qui tient sur une ligne n'est
    jamais coupé (« Google Analytics ⏎ 4 ») : la ligne se coupe seulement après un « · »."""
    cleaned = [clean_item(i, False) for i in items if clean_item(i, False)]
    paras = [Para([Run(SEP.join(cleaned), "regular", size, BLACK)], line_spacing=1.15, space_before=1)] if cleaned else []
    return [glue_items(p, width) for p in paras] if width is not None else paras


def glue_items(para: Para, width: float) -> Para:
    """Rend insécable chaque élément d'une liste en ligne qui tient sur une ligne, à la taille du paragraphe
    (à refaire après une réduction : un élément trop long à 10 pt peut tenir à 7,5 pt)."""
    run = para.runs[0]
    items = [i.replace(NBSP, " ") for i in run.text.split(SEP)]
    glued = [keep_together(i) if fits_one_line(i + SEP.rstrip(), run.style, run.size, width) else i for i in items]
    return dataclasses.replace(para, runs=[dataclasses.replace(run, text=SEP.join(glued))])


def langues_paras(langues: list[Langue]) -> list[Para]:
    paras: list[Para] = []
    for lang in langues:
        runs = [Run(clean_item(lang.langue), "semibold", BODY, BLACK)]
        if lang.niveau:
            runs.append(Run(" : " + lang.niveau.strip(), "regular", BODY, BLACK))
        paras.append(Para(runs, line_spacing=1.1, space_before=1))
    return paras


def certification_paras(certifications: list[Certification]) -> list[Para]:
    paras: list[Para] = []
    for i, cert in enumerate(certifications):
        paras.append(Para([Run(clean_item(tame_caps(cert.intitule)), "semibold", BODY, BLACK)], line_spacing=1.05, space_before=0 if i == 0 else 5, keep_with_next=True))
        meta = [x.strip() for x in (cert.organisme, cert.date) if x and x.strip()]
        if meta:
            paras.append(Para([Run(SEP.join(meta), "regular", 9, GREY)], line_spacing=1.05, space_before=1))
    if paras:
        paras[-1].keep_with_next = False
    return paras


_DEGREE = re.compile(
    r"\b(dipl[oô]mes?|master|mast[eè]re|msc|licence|bachelor|bsc|mba|doctorat|phd|ph\.d|ing[ée]nieure?|deug|deust|dut|"
    r"bts|but|bac|baccalaur[ée]at|cpge|classe pr[ée]paratoire|grande [ée]cole|magist[eè]re|maîtrise|dess|dea)\b", re.I)


def is_degree(formation: Formation) -> bool:
    """Diplôme (Master, Licence, ingénieur, DEUG…) plutôt que formation courte ou cours d'éditeur."""
    return bool(_DEGREE.search(formation.diplome))


def formation_paras(formations: list[Formation], with_details: bool = True) -> list[Para]:
    paras: list[Para] = []
    for i, form in enumerate(formations):
        details = form.details if with_details else None
        paras.append(Para([Run(clean_item(tame_caps(form.diplome)), "semibold", BODY, BLACK)], line_spacing=1.05, space_before=0 if i == 0 else 5, keep_with_next=True))
        place = ", ".join(x.strip() for x in (form.etablissement, form.lieu) if x and x.strip())
        meta = SEP.join(x for x in (place, keep_together(form.periode.strip()) if form.periode else "") if x)
        if meta:
            paras.append(Para([Run(meta, "regular", 9, GREY)], line_spacing=1.05, space_before=1, keep_with_next=bool(details)))
        if details:
            paras.append(Para([Run(clean_item(details), "regular", 9, GREY)], line_spacing=1.05, space_before=1))
    if paras:
        paras[-1].keep_with_next = False
    return paras
