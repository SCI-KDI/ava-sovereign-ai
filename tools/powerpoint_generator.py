"""
title: Générateur PowerPoint / PowerPoint Generator
author: State of Valais, Cantonal IT Service (SCI)
version: 1.6.7
license: Apache-2.0
requirements: aiohttp, pydantic

description: >
FR:
Crée, modifie nativement ou reconstruit des présentations PowerPoint dans
OpenWebUI à partir d'un sujet, des instructions de l'utilisateur, du contexte
de conversation et, facultativement, de sources textuelles ou PowerPoint.

Sans fichier PowerPoint source, le tool génère une nouvelle présentation en
utilisant un plan global, une génération du contenu par lots, des règles de
structure narrative et de répartition des visuels, puis applique le template
institutionnel configuré.

Lorsqu'un fichier PPTX existant est fourni, le tool peut effectuer des
modifications natives ciblées directement dans la structure OOXML afin de
préserver autant que possible les slides, mises en page, styles et objets
existants. Les opérations prises en charge incluent notamment le remplacement
de texte, la modification de zones de texte ou cellules, la suppression,
le déplacement ou la duplication de slides ainsi que l'insertion de nouvelles
slides.

Pour les transformations globales ou incompatibles avec l'édition native, le
tool peut reconstruire la présentation à l'aide de son pipeline complet de
génération. Lorsque demandé, le thème et les layouts de la présentation source
peuvent être réutilisés.

Le tool peut également exploiter un texte de référence supplémentaire pour
alimenter la génération ou la modification d'une présentation sans confondre
ce texte avec le fichier PowerPoint faisant autorité.

Les nouvelles slides peuvent recevoir des visuels selon une politique
contrôlée. Une intégration Unsplash facultative peut rechercher et intégrer
des photographies dans les nouveaux emplacements visuels lorsque les exigences
de suivi et d'attribution configurées sont satisfaites.

Le fichier PowerPoint source original n'est jamais écrasé. Chaque opération
réussie produit et téléverse un nouveau fichier PPTX.

DE:
Erstellt, bearbeitet oder rekonstruiert PowerPoint-Präsentationen in OpenWebUI
anhand eines Themas, der Benutzeranweisungen, des Gesprächskontexts sowie
optional anhand von Text- oder PowerPoint-Quellen.

Ohne PowerPoint-Quelldatei erstellt das Tool eine neue Präsentation mit einem
globalen Präsentationsplan, stapelweiser Inhaltsgenerierung, Regeln für die
narrative Struktur und die Verteilung von visuellen Elementen sowie dem
konfigurierten institutionellen Template.

Wird eine bestehende PPTX-Datei bereitgestellt, kann das Tool gezielte native
Änderungen direkt in der OOXML-Struktur vornehmen, um vorhandene Folien,
Layouts, Formatierungen und Objekte möglichst unverändert zu erhalten.
Unterstützt werden unter anderem Textersetzungen, Änderungen an Textfeldern
oder Tabellenzellen, das Löschen, Verschieben oder Duplizieren von Folien sowie
das Einfügen neuer Folien.

Für globale Transformationen oder Änderungen, die nicht sicher nativ
durchgeführt werden können, kann das Tool die Präsentation mit seinem
vollständigen Generierungsprozess neu aufbauen. Auf Wunsch können dabei Theme
und Layouts der Quelldatei wiederverwendet werden.

Zusätzlicher Referenztext kann separat als inhaltliche Quelle für die Erstellung
oder Bearbeitung verwendet werden, ohne ihn mit der massgebenden
PowerPoint-Quelldatei zu verwechseln.

Neue Folien können nach einer kontrollierten visuellen Richtlinie mit visuellen
Elementen ergänzt werden. Eine optionale Unsplash-Integration kann Fotos für
neue visuelle Bereiche suchen und einbetten, sofern die konfigurierten
Tracking- und Attributionsanforderungen erfüllt sind.

Die ursprüngliche PowerPoint-Quelldatei wird niemals überschrieben. Jeder
erfolgreiche Vorgang erzeugt und lädt eine neue PPTX-Datei hoch.
"""

# stdlib plus OpenWebUI-bundled aiohttp/pydantic
import asyncio
import base64
import binascii
import copy
import hashlib
import io
import json
import logging
import os
import re
import tempfile
import time
import uuid
import weakref
import zipfile

import aiohttp
from urllib.parse import urlsplit, urlunsplit, parse_qsl, urlencode, quote, unquote
from pydantic import BaseModel, Field, field_validator
from typing import Optional, List, Tuple, Dict, Any
from datetime import datetime
from pathlib import Path
import xml.etree.ElementTree as ET
import unicodedata

log = logging.getLogger(__name__)

# ─── Internationalisation — textes visibles par l'utilisateur (personnalité AVA) ─

_STRINGS: dict[str, dict[str, str]] = {
    "fr": {
        "status_generating": "🎞️ Je prépare votre présentation PowerPoint…",
        "status_normalizing": "🧭 Je structure le contenu en slides…",
        "status_uploading": "☁️ J'envoie le fichier…",
        "status_ready": "✅ Votre présentation PowerPoint est prête !",
        "status_resolving_images": "🖼️ Je recherche les visuels pour les nouvelles slides…",
        "status_no_token": "⚠️ Jeton d'authentification introuvable.",
        "status_no_response": "⚠️ Aucune réponse à exporter.",
        "status_fmt_error": "⚠️ Erreur lors de la génération : {error}",
        "status_net_error": "⚠️ Erreur réseau : {error}",
        "status_upload_fail": "⚠️ Échec de l'envoi [HTTP {status}] : {snippet}",
        "download_label": "⬇ Télécharger **{filename}**",
        "subtitle_prefix": "Synthèse générée par Ava",
        "continuation_suffix": "(suite)",
        "default_section": "Introduction",
        "default_presentation_title": "Présentation",
    },
    "de": {
        "status_generating": "🎞️ Ich erstelle Ihre PowerPoint-Präsentation…",
        "status_normalizing": "🧭 Ich strukturiere den Inhalt in Folien…",
        "status_uploading": "☁️ Ich lade die Datei hoch…",
        "status_ready": "✅ Ihre PowerPoint-Präsentation ist bereit!",
        "status_resolving_images": "🖼️ Ich suche passende Bilder für die neuen Folien…",
        "status_no_token": "⚠️ Authentifizierungs-Token nicht gefunden.",
        "status_no_response": "⚠️ Keine Antwort zum Exportieren.",
        "status_fmt_error": "⚠️ Fehler bei der Erstellung: {error}",
        "status_net_error": "⚠️ Netzwerkfehler: {error}",
        "status_upload_fail": "⚠️ Upload fehlgeschlagen [HTTP {status}]: {snippet}",
        "download_label": "⬇ Herunterladen **{filename}**",
        "subtitle_prefix": "Zusammenfassung erstellt von Ava",
        "continuation_suffix": "(Forts.)",
        "default_section": "Einleitung",
        "default_presentation_title": "Präsentation",
    },
}

_SUPPORTED_LANGUAGES = frozenset(_STRINGS.keys())
_DEFAULT_LANGUAGE = "fr"


# ─── Détection de langue ──────────────────────────────────────────────────────
def _ascii_slugify(
    text: str,
    max_chars: int = 60,
    fallback: str = "export",
    separator: str = "-",
) -> str:
    value = str(text or "").strip()

    # é -> e, ä -> a, ü -> u, ç -> c, etc.
    value = unicodedata.normalize("NFKD", value)
    value = "".join(ch for ch in value if not unicodedata.combining(ch))
    value = value.encode("ascii", "ignore").decode("ascii")

    value = value.lower()
    value = re.sub(r"[^a-z0-9]+", separator, value)
    value = re.sub(rf"{re.escape(separator)}+", separator, value)
    value = value.strip(separator)

    max_chars = max(1, int(max_chars or 60))
    value = value[:max_chars].strip(separator)

    return value or fallback


def _resolve_language(
    valve_language: str,
    __request__=None,
    __user__: Optional[dict] = None,
) -> str:
    """
    Résout la langue d'interface dans l'ordre de priorité :
    1. Accept-Language du navigateur
    2. Profil utilisateur Open WebUI (locale / language / lang)
    3. Valve ui_language
    4. Langue par défaut (fr)
    """
    if __request__ is not None:
        try:
            accept = __request__.headers.get("Accept-Language", "")
            for tag in re.split(r"[,;]", accept):
                primary = tag.strip().split("-")[0].lower()
                if primary in _SUPPORTED_LANGUAGES:
                    return primary
        except Exception:
            pass

    if isinstance(__user__, dict):
        for key in ("locale", "language", "lang"):
            val = str(__user__.get(key, "")).strip().split("-")[0].lower()
            if val in _SUPPORTED_LANGUAGES:
                return val

    if valve_language in _SUPPORTED_LANGUAGES:
        return valve_language

    return _DEFAULT_LANGUAGE


# ─── Template PowerPoint configurable ─────────────────────────────────────────
#
# Le template officiel n'est plus embarqué dans le code. Il est fourni par la
# Valve `official_template_pptx_base64`, ce qui évite de maintenir un énorme
# bloc base64 mort dans le fichier et permet d'utiliser directement un .potx ou
# .pptx officiel encodé en base64.
#
# ──────────────────────────────────────────────────────────────────────────────

# ─── Espaces de noms XML ──────────────────────────────────────────────────────

_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# Capacités approximatives par slide (en nombre de paragraphes-équivalents)
_MAX_PARAS_PER_SLIDE = 16
# Weighted text capacity targets. Lower values produce more slides but avoid
# overflowing text boxes, especially when a visual placeholder is reserved.
_MAX_TEXT_UNITS_WITH_VISUAL = 9.5
_MAX_TEXT_UNITS_TEXT_ONLY = 14.0
_DEFAULT_LLM_NORMALIZATION_BATCH_SLIDES = 18


def _x(s: str) -> str:
    """Échappement XML pour texte."""
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
    )


# ─── Garde-fous de sécurité ───────────────────────────────────────────────────

# OpenWebUI file/chat ids are UUIDs; accept a slightly wider, path-safe alphabet.
_SAFE_ID_RE = re.compile(r"^[A-Za-z0-9_-]{1,128}$")
_DEFAULT_MAX_UNCOMPRESSED_BYTES = 400 * 1024 * 1024
_DEFAULT_MAX_ZIP_ENTRIES = 5000
_MAX_COMPRESSION_RATIO = 200


def _is_safe_id(value: str) -> bool:
    return bool(_SAFE_ID_RE.fullmatch(str(value or "")))


def _check_zip_budget(
    data: bytes,
    *,
    max_uncompressed_bytes: int = _DEFAULT_MAX_UNCOMPRESSED_BYTES,
    max_entries: int = _DEFAULT_MAX_ZIP_ENTRIES,
) -> None:
    """Reject ZIP bombs before any member is decompressed."""
    with zipfile.ZipFile(io.BytesIO(data), "r") as z:
        infos = z.infolist()
        if len(infos) > int(max_entries or _DEFAULT_MAX_ZIP_ENTRIES):
            raise ValueError(f"PPTX package has too many entries ({len(infos)}).")
        total = 0
        for info in infos:
            total += int(info.file_size or 0)
            if (
                info.file_size > 1024 * 1024
                and info.compress_size
                and info.file_size / info.compress_size > _MAX_COMPRESSION_RATIO
            ):
                raise ValueError(
                    f"PPTX entry {info.filename!r} has a suspicious compression ratio."
                )
        if total > int(max_uncompressed_bytes or _DEFAULT_MAX_UNCOMPRESSED_BYTES):
            raise ValueError(
                f"PPTX package expands to {total} bytes, above the configured limit."
            )


async def _read_capped(resp: "aiohttp.ClientResponse", max_bytes: int) -> bytes:
    """Read an HTTP body, aborting as soon as it exceeds max_bytes."""
    limit = max(1, int(max_bytes or 1))
    declared = resp.content_length
    if declared is not None and declared > limit:
        raise ValueError(f"Response too large ({declared} bytes > {limit}).")
    chunks: List[bytes] = []
    size = 0
    async for chunk in resp.content.iter_chunked(64 * 1024):
        size += len(chunk)
        if size > limit:
            raise ValueError(f"Response too large (> {limit} bytes).")
        chunks.append(chunk)
    return b"".join(chunks)


_UNSPLASH_IMAGE_HOSTS = frozenset({"images.unsplash.com", "plus.unsplash.com"})
_UNSPLASH_API_HOSTS = frozenset({"api.unsplash.com"})
_UNSPLASH_LINK_HOSTS = frozenset({"unsplash.com", "www.unsplash.com"})


def _https_host_in(url: str, hosts: frozenset) -> bool:
    try:
        parts = urlsplit(str(url or ""))
    except Exception:
        return False
    return parts.scheme == "https" and (parts.hostname or "").lower() in hosts


# ─── Pré-traitement du Markdown ───────────────────────────────────────────────


def _strip_inline(text: str) -> str:
    """Retire la mise en forme inline Markdown pour ne garder que le texte."""
    text = re.sub(r"\*\*\*(.+?)\*\*\*", r"\1", text)
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    text = re.sub(r"\*(.+?)\*", r"\1", text)
    text = re.sub(r"__(.+?)__", r"\1", text)
    text = re.sub(r"_(.+?)_", r"\1", text)
    text = re.sub(r"`(.+?)`", r"\1", text)
    text = re.sub(r"\[(.+?)\]\(.+?\)", r"\1", text)
    return text.strip()


def _preprocess(text: str) -> str:
    """Nettoie la réponse : retire les blocs <details>, les citations RAG, etc."""
    text = re.sub(
        r"<details[^>]*>.*?</details>", "", text, flags=re.DOTALL | re.IGNORECASE
    )
    text = re.sub(r"<[^>]+>", "", text)
    # Retire les marqueurs de citation Open WebUI : [1], [2, 3], [1-4], [1][2]…
    # Le motif n'accepte que des chiffres entre crochets (séparés par virgules
    # ou tirets), donc les liens Markdown [label](url) sont préservés.
    text = re.sub(r"\[\s*\d+(?:\s*[,\-\u2013\u2014]\s*\d+)*\s*\]", "", text)
    # Compactage des espaces orphelins laissés par les citations supprimées
    text = re.sub(r" {2,}", " ", text)
    text = re.sub(r" +(?=[.,])", "", text)
    text = re.sub(r"\[[^\]]{0,120}\]\([^)]*api/v1/files[^)]*\)", "", text)
    text = re.sub(r"(?m)^(> [^\n]*\n?)+", "", text)
    SKIP_TRIGGERS = (
        "Vous pouvez exporter",
        "Sie können diese Antwort",
        "boutons d\u2019action",
        "boutons d'action",
        "Ces boutons apparaissent",
        "Diese Schaltflächen",
        "/api/v1/files/",
    )
    lines = text.split("\n")
    cleaned = []
    skip = False
    for line in lines:
        if any(p in line for p in SKIP_TRIGGERS):
            skip = True
        if skip and line.strip() == "":
            skip = False
            continue
        if not skip:
            cleaned.append(line)
    text = "\n".join(cleaned)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


# Reconnaît les marqueurs explicites de slide générés par la LLM :
#   **Slide 1 : Titre**, Slide 1: Titre, Folie 1 – Titre, Seite 1 — Titre,
#   Diapositive 1 : Titre. Les `**` Markdown sont optionnels. Les préfixes
#   de titre Markdown (`#`, `##`, `###`, `####`) sont aussi acceptés : une
#   LLM peut naturellement produire `## Slide 1 : Ouverture` ou même
#   `### Slide 1 : Ouverture` pour une structure imbriquée.
_SLIDE_MARKER_RE = re.compile(
    r"^\s*(?:#+\s+)?\*{0,2}\s*"
    r"(?:Slide|Folie|Seite|Diapositive)\s+\d+\s*[:\-\u2013\u2014]\s*"
    r"(.+?)\s*\*{0,2}\s*$",
    re.IGNORECASE,
)


def _extract_opening_h1(text: str) -> str:
    """Retourne le premier H1 (# Titre) rencontré dans les premières lignes
    de la réponse, avant tout contenu substantiel. Vide sinon."""
    for line in text.strip().split("\n")[:6]:
        stripped = line.strip()
        if not stripped:
            continue
        m = re.match(r"^#\s+(.+)$", stripped)
        if m:
            return _strip_inline(m.group(1))
        # Première ligne non-vide qui n'est pas H1 : on abandonne
        return ""
    return ""


# Repère un titre explicite donné par l'utilisateur dans son prompt.
# Déclenche uniquement si le prompt mentionne une présentation / slides.
# Motifs reconnus : « Titre: X », « Titel: X », « Title: X » — le titre
# s'étend jusqu'au prochain `/`, saut de ligne, ou mot-clé de délimitation
# (« Contenu », « Inhalt », « Sujet », etc.).
_USER_TITLE_PRESENTATION_KEYWORDS_RE = re.compile(
    r"\b(?:pr[ée]sentation|pr[äa]sentation|slides?|powerpoint|pptx|folien|deck)\b",
    re.IGNORECASE,
)
_USER_TITLE_RE = re.compile(
    r"\b(?:Titre|Titel|Title)\s*[:=]\s*(.+?)"
    r"(?:\s*/|\n|\s+(?:Contenu|Inhalt|Content|Sujet|Th[èe]me|Thema|Topic)\b|$)",
    re.IGNORECASE | re.DOTALL,
)


def _extract_user_title(user_prompt: str) -> str:
    """Extrait un titre explicitement donné par l'utilisateur dans son prompt.

    Ne déclenche que si le prompt mentionne une présentation (pour éviter les
    faux positifs sur des prompts généraux qui contiennent par hasard le mot
    « titre »). Retourne une chaîne vide si aucun titre n'est trouvé.
    """
    if not user_prompt or not user_prompt.strip():
        return ""
    if not _USER_TITLE_PRESENTATION_KEYWORDS_RE.search(user_prompt):
        return ""
    m = _USER_TITLE_RE.search(user_prompt)
    if not m:
        return ""
    title = _strip_inline(m.group(1).strip().strip(".,;"))
    # Borne raisonnable pour éviter d'aspirer trois paragraphes en cas de
    # regex qui déborde sur un texte non structuré
    if len(title) > 150:
        return ""
    return title


def _is_placeholder_chat_title(title: str) -> bool:
    """Détecte les titres par défaut d'Open WebUI qui ne devraient pas être utilisés."""
    if not title or not title.strip():
        return True
    lowered = title.strip().lower()
    placeholders = {
        "new chat",
        "nouvelle conversation",
        "nouveau chat",
        "neue unterhaltung",
        "neuer chat",
        "untitled",
        "sans titre",
    }
    return lowered in placeholders


def _resolve_user_info(__user__: Optional[dict]) -> Tuple[str, str]:
    """Extrait (nom, email) du dict `__user__` fourni par Open WebUI."""
    if not isinstance(__user__, dict):
        return ("", "")
    name = str(__user__.get("name", "") or "").strip()
    email = str(__user__.get("email", "") or "").strip()
    return (name, email)


def _format_subtitle(user_name: str, user_email: str, lang: str) -> str:
    """Construit le sous-titre de la slide de couverture.

    Format :
    - Nom + email : « Jean Dupont (jean.dupont@admin.vs.ch) · 24.04.2026 »
    - Nom seul    : « Jean Dupont · 24.04.2026 »
    - Email seul  : « jean.dupont@admin.vs.ch · 24.04.2026 »
    - Sans info   : « Synthèse générée par Ava · 24.04.2026 » (fallback i18n)
    """
    strings = _STRINGS[lang]
    date_str = datetime.now().strftime("%d.%m.%Y")
    if user_name and user_email:
        author = f"{user_name} ({user_email})"
    elif user_name:
        author = user_name
    elif user_email:
        author = user_email
    else:
        author = strings["subtitle_prefix"]
    return f"{author} · {date_str}"


# ─── Structure de slide : parsing Markdown → liste de slides ──────────────────
#
# Chaque slide est représentée comme :
#   { "kind": "title"|"section"|"content",
#     "title": str,
#     "subtitle": str,           # titre slide uniquement
#     "paragraphs": [ (level, text, style) ]  # content slides
#   }
# style ∈ {"bullet", "num", "plain", "mono", "strong"}
# level ∈ {0, 1, 2, 3}


def _is_generic_slide_marker_title(title: str) -> bool:
    """True when a marker title is only a slide role, not the real slide title."""
    t = _strip_inline(title or "").strip().lower()
    return t in {
        "titre",
        "title",
        "présentation",
        "presentation",
        "deck",
        "couverture",
        "cover",
        "page de titre",
        "diapositive de titre",
    }


_LABEL_RE = re.compile(
    r"^\s*(?:[-*+]\s*)?"
    r"(?P<label>Titre|Title|Titel|Sous[- ]?titre|Subtitle|Untertitel|Points?\s+cl[ée]s?|Key\s+points?|Suggestion\s+de\s+visuel|Visuel\s+sugg[ée]r[ée]|Visual\s+suggestion|Bildvorschlag)"
    r"\s*[:：]\s*(?P<value>.*)$",
    re.IGNORECASE,
)

_SECTION_HEADING_RE = re.compile(
    r"^(?:Stade\s+\d+|Phase\s+\d+|Étape\s+\d+|Etape\s+\d+|Dommages?\b|Lutte\b|Surveillance\b|Contrôle\b|Controle\b|Prévention\b|Prevention\b|Impact\b|Méthodes?\b|Methodes?\b|Conclusion\b|Enjeux\b)",
    re.IGNORECASE,
)


def _looks_like_block_heading(line: str) -> bool:
    t = _strip_inline(line or "").strip()
    if not t:
        return False
    if t.endswith(":") and len(t) <= 95:
        return True
    if _SECTION_HEADING_RE.search(t) and len(t) <= 85 and ":" in t:
        return True
    return False


_SPEAKER_NOTES_LABEL_RE = re.compile(
    r"^(?:Notes?\s+pour\s+l[’'e]orateur|Notes?\s+orateur|Speaker\s+notes?|Sprechernotizen|Notizen\s+f[üu]r\s+den\s+Vortragenden)\s*[:：]\s*(.*)$",
    re.IGNORECASE,
)

_PLACEHOLDER_TEXT_VALUES = {
    "texte",
    "text",
    "contenu",
    "content",
    "points",
    "points cles",
    "points clés",
    "body",
    "zone de texte",
    "text box",
}


def _is_speaker_notes_label(line: str) -> bool:
    return bool(_SPEAKER_NOTES_LABEL_RE.match(_strip_inline(line or "")))


def _is_placeholder_text(text: str) -> bool:
    clean = _strip_inline(text or "").strip().lower()
    clean = re.sub(r"[^a-zà-ÿ0-9#°º]+", " ", clean).strip()
    return clean in _PLACEHOLDER_TEXT_VALUES


def _meaningful_paragraphs(
    paragraphs: List[Tuple[int, str, str]],
) -> List[Tuple[int, str, str]]:
    out: List[Tuple[int, str, str]] = []
    for lvl, text, style in paragraphs or []:
        if _is_placeholder_text(text):
            continue
        if _strip_inline(text or ""):
            out.append((lvl, text, style))
    return out


def _normalize_layout_variant(value: str, *, has_visual: bool) -> str:
    raw = _strip_inline(value or "").lower().replace("-", "_").replace(" ", "_")
    aliases = {
        "right": "image_right",
        "visual_right": "image_right",
        "image_droite": "image_right",
        "droite": "image_right",
        "left": "image_left",
        "visual_left": "image_left",
        "image_gauche": "image_left",
        "gauche": "image_left",
        "bottom": "image_bottom",
        "visual_bottom": "image_bottom",
        "image_bas": "image_bottom",
        "bas": "image_bottom",
        "top": "image_top",
        "visual_top": "image_top",
        "image_haut": "image_top",
        "haut": "image_top",
        "columns": "two_column",
        "two_columns": "two_column",
        "two_column_text": "two_column",
        "deux_colonnes": "two_column",
    }
    raw = aliases.get(raw, raw)
    visual_variants = {"image_right", "image_left", "image_bottom", "image_top"}
    text_variants = {"full", "two_column"}
    if has_visual:
        return raw if raw in visual_variants else ""
    return raw if raw in text_variants else ""


def _assign_slide_design_variants(slides: List[dict]) -> List[dict]:
    """Add deterministic layout variants without changing slide semantics.

    The LLM may provide a layout_variant/visual_position hint, but the renderer
    stays deterministic.  Missing hints are assigned in a cycle so decks do not
    look like the same slide repeated 200 times.
    """
    visual_cycle = [
        "image_right",
        "image_left",
        "image_bottom",
        "image_right",
        "image_top",
    ]
    text_cycle = ["full", "two_column", "full"]
    visual_i = 0
    text_i = 0
    out: List[dict] = []
    for idx, src in enumerate(slides or []):
        spec = dict(src)
        kind = str(spec.get("kind") or "content").lower()
        paragraphs = _meaningful_paragraphs(list(spec.get("paragraphs") or []))
        if paragraphs != list(spec.get("paragraphs") or []):
            spec["paragraphs"] = paragraphs
        has_visual = (
            bool(str(spec.get("visual_suggestion") or "").strip())
            or kind == "content_visual"
        )
        raw_variant = str(
            spec.get("layout_variant")
            or spec.get("visual_position")
            or spec.get("design_variant")
            or ""
        )
        variant = _normalize_layout_variant(raw_variant, has_visual=has_visual)
        if has_visual and kind.startswith("content"):
            if not variant:
                variant = visual_cycle[visual_i % len(visual_cycle)]
            visual_i += 1
            spec["kind"] = "content_visual"
            spec["design_variant"] = variant
        elif kind == "content":
            units = _text_units(paragraphs) if paragraphs else 0.0
            if not variant:
                variant = (
                    text_cycle[text_i % len(text_cycle)]
                    if units >= 8.0 and len(paragraphs) >= 5
                    else "full"
                )
            text_i += 1
            spec["design_variant"] = variant
        out.append(spec)
    return out


def _sanitize_slide_specs(
    slides: List[dict], subtitle: str, strings: dict, *, ensure_title_slide: bool = True
) -> List[dict]:
    """Remove placeholder-only artifacts while preserving title and numbering.

    This catches LLM artifacts such as a second slide titled only "Texte" or a
    body that contains only template prompt text. Speaker notes are intentionally
    not rendered as visible slide content.
    """
    cleaned: List[dict] = []
    for raw in slides or []:
        spec = dict(raw)
        kind = str(spec.get("kind") or "content").lower()
        if isinstance(spec.get("paragraphs"), list):
            spec["paragraphs"] = _meaningful_paragraphs(spec.get("paragraphs") or [])
        title = _strip_inline(spec.get("title") or "")
        visual = _strip_inline(spec.get("visual_suggestion") or "")
        if kind.startswith("content"):
            if (
                _is_placeholder_text(title)
                and not spec.get("paragraphs")
                and not visual
            ):
                continue
            if _is_placeholder_text(title) and spec.get("paragraphs"):
                spec["title"] = strings["default_section"]
        cleaned.append(spec)
    if not cleaned:
        if not ensure_title_slide:
            return []
        cleaned = [
            {
                "kind": "title",
                "title": strings["default_presentation_title"],
                "subtitle": subtitle,
            }
        ]
    if ensure_title_slide and not str(cleaned[0].get("kind", "")).startswith("title"):
        cleaned.insert(
            0,
            {
                "kind": "title",
                "title": strings["default_presentation_title"],
                "subtitle": subtitle,
            },
        )
    return _assign_slide_design_variants(cleaned)


def _clean_marker_title(title: str) -> str:
    t = _strip_inline(title or "")
    t = re.sub(r"^\s*(?:Titre|Title|Titel)\s*[:：]\s*", "", t, flags=re.I).strip()
    return t


def _parse_explicit_slide_blocks(text: str) -> List[dict]:
    """Split text on explicit `Diapositive 1 : ...` / `Slide 1 : ...` markers."""
    blocks: List[dict] = []
    current: Optional[dict] = None
    for raw in text.split("\n"):
        m = _SLIDE_MARKER_RE.match(raw)
        if m:
            if current is not None:
                blocks.append(current)
            current = {"marker_title": _clean_marker_title(m.group(1)), "lines": []}
            continue
        if current is not None:
            current["lines"].append(raw)
    if current is not None:
        blocks.append(current)
    return blocks


def _append_paragraph_from_line(
    line: str,
    out: List[Tuple[int, str, str]],
    *,
    in_points: bool,
    current_sublevel: int,
) -> int:
    """Append a user-readable paragraph from a raw line and return next sublevel."""
    stripped = _strip_inline(line.strip())
    if not stripped:
        return current_sublevel

    m_b = re.match(r"^(\s*)([-*+])\s+(.*)", line)
    if m_b:
        lvl = min(len(m_b.group(1)) // 2, 3)
        out.append((lvl, _strip_inline(m_b.group(3)), "bullet"))
        return current_sublevel

    m_n = re.match(r"^(\s*)(\d+)\.\s+(.*)", line)
    if m_n:
        lvl = min(len(m_n.group(1)) // 2, 3)
        out.append((lvl, f"{m_n.group(2)}. {_strip_inline(m_n.group(3))}", "plain"))
        return current_sublevel

    if _looks_like_block_heading(stripped):
        out.append((0, stripped.rstrip(":"), "strong"))
        return 1

    if in_points:
        out.append((current_sublevel, stripped, "bullet"))
    else:
        out.append((0, stripped, "plain"))
    return current_sublevel


def _parse_labeled_slide_block(block: dict, strings: dict, index: int) -> dict:
    """Parse a slide marker block with labels like Titre, Sous-titre, Points clés."""
    marker_title = _clean_marker_title(str(block.get("marker_title") or ""))
    title = "" if _is_generic_slide_marker_title(marker_title) else marker_title
    subtitle = ""
    visual = ""
    paragraphs: List[Tuple[int, str, str]] = []
    in_points = False
    current_sublevel = 0

    for raw in block.get("lines") or []:
        line = raw.strip()
        if not line:
            continue
        # Speaker notes are useful for the presenter, but they must not become
        # visible content slides or placeholder text boxes.
        if _is_speaker_notes_label(line):
            break
        m = _LABEL_RE.match(line)
        if m:
            label = m.group("label").lower()
            value = _strip_inline(m.group("value") or "")
            if label in {"titre", "title", "titel"}:
                if value:
                    title = value
                in_points = False
                current_sublevel = 0
                continue
            if (
                label.replace(" ", "-") in {"sous-titre", "subtitle", "untertitel"}
                or "sous" in label
            ):
                subtitle = value
                in_points = False
                current_sublevel = 0
                continue
            if "visuel" in label or "visual" in label or "bild" in label:
                visual = value
                in_points = False
                current_sublevel = 0
                continue
            if "point" in label or "clé" in label or "cle" in label or "key" in label:
                in_points = True
                current_sublevel = 0
                if value:
                    current_sublevel = _append_paragraph_from_line(
                        value, paragraphs, in_points=True, current_sublevel=0
                    )
                continue
        current_sublevel = _append_paragraph_from_line(
            raw,
            paragraphs,
            in_points=in_points,
            current_sublevel=current_sublevel,
        )

    if not title:
        title = marker_title or strings["default_section"]
    return {
        "kind": "content",
        "title": title,
        "subtitle": subtitle,
        "paragraphs": paragraphs,
        "visual_suggestion": visual,
        "source_marker_title": marker_title,
        "explicit_index": index,
    }


def _paragraph_units(item: Tuple[int, str, str]) -> float:
    lvl, text, style = item
    txt = _strip_inline(text or "")
    if not txt:
        return 0.5
    base = max(1.0, len(txt) / 64.0)
    if style == "strong":
        return max(1.4, min(2.2, base + 0.5))
    if style == "mono":
        return max(1.2, len(txt) / 52.0)
    if lvl > 0:
        base += 0.25
    return base


def _chunk_paragraphs_by_units(
    paragraphs: List[Tuple[int, str, str]], max_units: float
) -> List[List[Tuple[int, str, str]]]:
    if not paragraphs:
        return []
    max_units = max(5.0, float(max_units or _MAX_TEXT_UNITS_TEXT_ONLY))
    chunks: List[List[Tuple[int, str, str]]] = []
    current: List[Tuple[int, str, str]] = []
    units = 0.0
    for p in paragraphs:
        u = _paragraph_units(p)
        if current and units + u > max_units:
            # Avoid starting a continuation with a deeply indented detail if possible.
            if p[2] == "strong":
                chunks.append(current)
                current = [p]
                units = u
            elif len(current) >= 3:
                chunks.append(current)
                current = [p]
                units = u
            else:
                current.append(p)
                units += u
        else:
            current.append(p)
            units += u
    if current:
        if chunks and sum(_paragraph_units(p) for p in current) < 3.0:
            chunks[-1].extend(current)
        else:
            chunks.append(current)
    return chunks


def _make_content_specs_from_block(block: dict, strings: dict) -> List[dict]:
    title = str(block.get("title") or strings["default_section"])
    paragraphs = list(block.get("paragraphs") or [])
    visual = str(block.get("visual_suggestion") or "").strip()
    subtitle = str(block.get("subtitle") or "").strip()
    visual_kind = str(block.get("visual_kind") or "auto").strip().lower()
    image_search_query = _strip_inline(block.get("image_search_query") or "")
    image_search_fallback_query = _strip_inline(
        block.get("image_search_fallback_query") or ""
    )
    variant = str(
        block.get("layout_variant")
        or block.get("design_variant")
        or block.get("visual_position")
        or ""
    ).strip()
    has_visual = bool(visual)
    max_units = _MAX_TEXT_UNITS_WITH_VISUAL if has_visual else _MAX_TEXT_UNITS_TEXT_ONLY
    chunks = _chunk_paragraphs_by_units(paragraphs, max_units)
    if not chunks:
        chunks = [[(0, subtitle or " ", "plain")]] if subtitle else []
    specs: List[dict] = []
    for idx, chunk in enumerate(chunks or [[]]):
        spec_title = title if idx == 0 else f"{title} {strings['continuation_suffix']}"
        specs.append(
            {
                "kind": "content_visual" if has_visual else "content",
                "title": spec_title,
                "paragraphs": chunk,
                "visual_suggestion": visual if has_visual else "",
                "visual_kind": visual_kind if has_visual else "none",
                "image_search_query": image_search_query if has_visual else "",
                "image_search_fallback_query": (
                    image_search_fallback_query if has_visual else ""
                ),
                "layout_variant": variant,
            }
        )
    return specs


def _parse_response(
    text: str, chat_title: str, user_prompt: str, subtitle: str, strings: dict
) -> List[dict]:
    """Convert Markdown / LLM slide outlines into structured slide specs.

    The exporter now understands the common structure produced by chat models:
    `Diapositive N : ...`, followed by `Titre :`, `Sous-titre :`, `Points clés :`
    and `Suggestion de visuel :`.  This prevents the generic word "Titre" from
    becoming the slide title and keeps a real area for later images.
    """
    text = _preprocess(text)
    explicit_blocks = _parse_explicit_slide_blocks(text)
    if explicit_blocks:
        parsed_blocks = [
            _parse_labeled_slide_block(block, strings, idx + 1)
            for idx, block in enumerate(explicit_blocks)
        ]
        slides: List[dict] = []
        consumed_first_as_cover = False
        if parsed_blocks:
            first = parsed_blocks[0]
            # A first explicit block with Titre/Sous-titre is already the cover;
            # do not add an extra generic "Présentation" slide.
            if first.get("subtitle") or _is_generic_slide_marker_title(
                first.get("source_marker_title", "")
            ):
                slides.append(
                    {
                        "kind": (
                            "title_visual"
                            if first.get("visual_suggestion")
                            else "title"
                        ),
                        "title": first.get("title")
                        or strings["default_presentation_title"],
                        "subtitle": first.get("subtitle") or subtitle,
                        "visual_suggestion": first.get("visual_suggestion") or "",
                    }
                )
                consumed_first_as_cover = True
        if not consumed_first_as_cover:
            opening_h1 = _extract_opening_h1(text)
            user_title = _extract_user_title(user_prompt)
            if not _is_placeholder_chat_title(chat_title):
                presentation_title = chat_title
            elif opening_h1:
                presentation_title = opening_h1
            elif user_title:
                presentation_title = user_title
            elif parsed_blocks:
                presentation_title = (
                    parsed_blocks[0].get("title")
                    or strings["default_presentation_title"]
                )
            else:
                presentation_title = strings["default_presentation_title"]
            slides.append(
                {"kind": "title", "title": presentation_title, "subtitle": subtitle}
            )

        for block in parsed_blocks[1 if consumed_first_as_cover else 0 :]:
            slides.extend(_make_content_specs_from_block(block, strings))
        if not any(s.get("kind", "").startswith("content") for s in slides):
            slides.append(
                {
                    "kind": "content",
                    "title": strings["default_section"],
                    "paragraphs": [(0, _strip_inline(text) or " ", "plain")],
                }
            )
        return _sanitize_slide_specs(slides, subtitle, strings)

    # Fallback path for normal Markdown answers without explicit slide markers.
    lines = text.split("\n")
    slides: List[dict] = []
    opening_h1 = _extract_opening_h1(text)
    user_title = _extract_user_title(user_prompt)
    if not _is_placeholder_chat_title(chat_title):
        presentation_title = chat_title
    elif opening_h1:
        presentation_title = opening_h1
    elif user_title:
        presentation_title = user_title
    else:
        presentation_title = strings["default_presentation_title"]
    slides.append({"kind": "title", "title": presentation_title, "subtitle": subtitle})

    skip_opening_h1 = bool(opening_h1) and _is_placeholder_chat_title(chat_title)
    current_section_title: Optional[str] = None
    current_paragraphs: List[Tuple[int, str, str]] = []
    in_code = False
    code_buf: List[str] = []
    has_emitted_any_content = False

    def flush_content_slide():
        nonlocal current_paragraphs, has_emitted_any_content
        if not current_paragraphs:
            return
        title = current_section_title or strings["default_section"]
        chunks = _chunk_paragraphs_by_units(
            current_paragraphs, _MAX_TEXT_UNITS_TEXT_ONLY
        )
        for idx, chunk in enumerate(chunks):
            full_title = (
                f"{title} {strings['continuation_suffix']}" if idx > 0 else title
            )
            slides.append({"kind": "content", "title": full_title, "paragraphs": chunk})
        current_paragraphs = []
        has_emitted_any_content = True

    def close_section_before_new():
        nonlocal current_paragraphs
        if current_section_title is None:
            current_paragraphs = []
        else:
            flush_content_slide()

    i = 0
    while i < len(lines):
        line = lines[i]
        if line.startswith("```"):
            if not in_code:
                in_code = True
                code_buf = []
            else:
                in_code = False
                for cl in code_buf:
                    current_paragraphs.append((0, cl or " ", "mono"))
                code_buf = []
            i += 1
            continue
        if in_code:
            code_buf.append(line)
            i += 1
            continue
        if not line.strip():
            i += 1
            continue
        if _is_speaker_notes_label(line):
            i += 1
            while i < len(lines):
                nxt = lines[i].strip()
                if not nxt:
                    i += 1
                    continue
                if _SLIDE_MARKER_RE.match(nxt) or re.match(r"^(#{1,2})\s+", nxt):
                    break
                i += 1
            continue
        if re.match(r"^[-*_]{3,}$", line.strip()):
            i += 1
            continue
        m_h = re.match(r"^(#{1,2})\s+(.*)", line)
        if m_h:
            new_title = _strip_inline(m_h.group(2))
            if (
                skip_opening_h1
                and not has_emitted_any_content
                and not current_paragraphs
                and new_title == presentation_title
            ):
                current_section_title = strings["default_section"]
                skip_opening_h1 = False
                i += 1
                continue
            close_section_before_new()
            if has_emitted_any_content:
                slides.append({"kind": "section", "title": new_title})
            current_section_title = new_title
            i += 1
            continue
        m_h3 = re.match(r"^(#{3,4})\s+(.*)", line)
        if m_h3:
            current_paragraphs.append((0, _strip_inline(m_h3.group(2)), "strong"))
            i += 1
            continue
        if line.strip().startswith("|") and line.strip().endswith("|"):
            block: List[str] = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                block.append(lines[i])
                i += 1
            _flatten_table_to_paragraphs(block, current_paragraphs)
            continue
        label = _LABEL_RE.match(line.strip())
        if label and (
            "visuel" in label.group("label").lower()
            or "visual" in label.group("label").lower()
        ):
            # No visual-aware layout in generic Markdown mode; keep it as a short note.
            current_paragraphs.append(
                (0, f"Visuel suggéré : {label.group('value')}", "plain")
            )
            i += 1
            continue
        current_sublevel = 0
        current_sublevel = _append_paragraph_from_line(
            line, current_paragraphs, in_points=True, current_sublevel=current_sublevel
        )
        i += 1

    flush_content_slide()
    if not any(str(s.get("kind", "")).startswith("content") for s in slides):
        slides.append(
            {
                "kind": "content",
                "title": strings["default_section"],
                "paragraphs": [(0, _strip_inline(text) or " ", "plain")],
            }
        )
    return _sanitize_slide_specs(slides, subtitle, strings)


# ─── Normalisation LLM optionnelle ───────────────────────────────────────────

_JSON_OBJECT_OR_ARRAY_RE = re.compile(r"(\{.*\}|\[.*\])", re.S)


def _extract_json_payload(text: str) -> Any:
    """Extract a JSON object/array from an LLM response without trusting prose."""
    candidate = str(text or "").strip()
    candidate = re.sub(r"^```(?:json)?\s*", "", candidate, flags=re.I)
    candidate = re.sub(r"\s*```$", "", candidate).strip()
    try:
        return json.loads(candidate)
    except Exception:
        pass
    m = _JSON_OBJECT_OR_ARRAY_RE.search(candidate)
    if not m:
        return None
    try:
        return json.loads(m.group(1))
    except Exception:
        return None


def _coerce_point(item: Any) -> Optional[Tuple[int, str, str]]:
    if isinstance(item, str):
        text = _strip_inline(item)
        return (0, text, "bullet") if text else None
    if not isinstance(item, dict):
        return None
    text = _strip_inline(
        item.get("text") or item.get("label") or item.get("content") or ""
    )
    if not text:
        return None
    try:
        level = int(item.get("level") or item.get("lvl") or 0)
    except Exception:
        level = 0
    style = str(item.get("style") or "bullet").strip().lower()
    if style not in {"bullet", "plain", "strong", "num", "mono"}:
        style = "bullet"
    return (max(0, min(level, 3)), text, style)


def _coerce_normalized_slides(
    payload: Any,
    subtitle: str,
    strings: dict,
    *,
    ensure_title_slide: bool = True,
    max_slides: int = 120,
) -> List[dict]:
    """Validate and convert LLM-normalized JSON into the internal slide spec.

    The LLM is allowed to normalize semantics only.  It does not provide pixel
    coordinates; the renderer stays deterministic and template-driven.
    """
    if isinstance(payload, dict):
        raw_slides = payload.get("slides") or payload.get("diapositives") or []
    elif isinstance(payload, list):
        raw_slides = payload
    else:
        raw_slides = []
    if not isinstance(raw_slides, list) or not raw_slides:
        return []

    slides: List[dict] = []
    limit = max(1, int(max_slides or 120))
    for raw in raw_slides[:limit]:
        if not isinstance(raw, dict):
            continue
        kind = str(raw.get("kind") or raw.get("type") or "content").strip().lower()
        title = _strip_inline(raw.get("title") or raw.get("titre") or "")
        sub = _strip_inline(
            raw.get("subtitle") or raw.get("sous_titre") or raw.get("sous-titre") or ""
        )
        visual = _strip_inline(
            raw.get("visual_suggestion")
            or raw.get("visual_prompt")
            or raw.get("image_placeholder")
            or raw.get("image_prompt")
            or ""
        )
        visual_kind = (
            str(
                raw.get("visual_kind")
                or raw.get("image_kind")
                or raw.get("visual_type")
                or "auto"
            )
            .strip()
            .lower()
        )
        if visual_kind not in {
            "auto",
            "photo",
            "chart",
            "diagram",
            "map",
            "icon",
            "illustration",
            "none",
        }:
            visual_kind = "auto"
        image_search_query = _strip_inline(
            raw.get("image_search_query")
            or raw.get("unsplash_query")
            or raw.get("photo_query")
            or ""
        )
        image_search_fallback_query = _strip_inline(
            raw.get("image_search_fallback_query")
            or raw.get("unsplash_fallback_query")
            or raw.get("photo_fallback_query")
            or ""
        )
        variant = _strip_inline(
            raw.get("layout_variant")
            or raw.get("visual_position")
            or raw.get("design_variant")
            or ""
        )
        # Speaker notes are explicitly accepted in the JSON for debugging/future
        # speaker-notes support, but they are not rendered as visible slide text.
        _speaker_notes = (
            raw.get("speaker_notes") or raw.get("notes") or raw.get("notes_orateur")
        )
        points = (
            raw.get("points")
            or raw.get("bullets")
            or raw.get("paragraphs")
            or raw.get("items")
            or []
        )
        paragraphs: List[Tuple[int, str, str]] = []
        if isinstance(points, list):
            for p in points:
                coerced = _coerce_point(p)
                if coerced and not _is_speaker_notes_label(coerced[1]):
                    paragraphs.append(coerced)
        elif isinstance(points, str):
            in_notes = False
            for line in points.splitlines():
                if _is_speaker_notes_label(line):
                    in_notes = True
                    continue
                if in_notes:
                    continue
                coerced = _coerce_point(line)
                if coerced:
                    paragraphs.append(coerced)
        paragraphs = _meaningful_paragraphs(paragraphs)

        # Repair a frequent LLM ambiguity: slide 1 written as
        # "Slide 1 : Titre / Titre : ... / Sous-titre : ..." is a cover,
        # not a content slide whose visible body is "Texte".
        if (
            ensure_title_slide
            and not slides
            and sub
            and not paragraphs
            and kind not in {"section", "divider", "intercalaire"}
        ):
            kind = "title_visual" if visual else "title"
        elif kind in {"cover", "title_slide", "title-visual"}:
            kind = "title_visual" if visual else "title"
        elif kind in {"title_visual", "titre_visuel"}:
            kind = "title_visual"
        elif kind in {"section", "divider", "intercalaire"}:
            kind = "section"
        elif visual or kind in {"content_visual", "visual", "image"}:
            kind = "content_visual"
        else:
            kind = "content"

        if not title:
            if kind in {"title", "title_visual"}:
                title = strings["default_presentation_title"]
            else:
                title = strings["default_section"]

        if kind in {"title", "title_visual"}:
            slides.append(
                {
                    "kind": kind,
                    "title": title,
                    "subtitle": sub or subtitle,
                    "visual_suggestion": visual,
                    "visual_kind": visual_kind if visual else "none",
                    "image_search_query": image_search_query if visual else "",
                    "image_search_fallback_query": (
                        image_search_fallback_query if visual else ""
                    ),
                    "layout_variant": variant,
                }
            )
        elif kind == "section":
            if not _is_placeholder_text(title):
                slides.append({"kind": "section", "title": title})
        else:
            block = {
                "title": title,
                "paragraphs": paragraphs,
                "visual_suggestion": visual,
                "visual_kind": visual_kind,
                "image_search_query": image_search_query,
                "image_search_fallback_query": image_search_fallback_query,
                "layout_variant": variant,
            }
            made = _make_content_specs_from_block(block, strings)
            if variant:
                for spec in made:
                    spec["layout_variant"] = variant
            slides.extend(made)

    if not slides:
        return []
    if ensure_title_slide and not str(slides[0].get("kind", "")).startswith("title"):
        slides.insert(
            0,
            {
                "kind": "title",
                "title": strings["default_presentation_title"],
                "subtitle": subtitle,
            },
        )
    return _sanitize_slide_specs(
        slides, subtitle, strings, ensure_title_slide=ensure_title_slide
    )


def _flatten_table_to_paragraphs(
    table_lines: List[str], out: List[Tuple[int, str, str]]
) -> None:
    """Convertit un tableau Markdown en paragraphes lisibles.

    Format : intertitre « strong » avec l'en-tête, puis une puce par ligne
    au format « Col1 : val1 — Col2 : val2 ».
    """

    def parse_row(s: str) -> List[str]:
        return [_strip_inline(c.strip()) for c in s.strip().strip("|").split("|")]

    rows = [parse_row(ln) for ln in table_lines]
    # Retire la ligne de séparation (---|---)
    rows = [r for r in rows if not all(re.match(r"^:?-+:?$", c) for c in r if c)]
    if not rows:
        return
    headers = rows[0]
    data = rows[1:]
    if not data:
        # Aucune donnée : on inline les en-têtes
        out.append((0, " — ".join(h for h in headers if h), "plain"))
        return
    for row in data:
        parts = []
        for h, v in zip(headers, row):
            if v:
                parts.append(f"{h} : {v}" if h else v)
        if parts:
            out.append((0, " — ".join(parts), "bullet"))


# ─── Construction XML des slides à partir du template ─────────────────────────

_NS_REL_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
_NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
_REL_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
_REL_SLIDE_LAYOUT = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
)
_REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
_REL_HYPERLINK = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
)
_CT_PRESENTATION = (
    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
)
_CT_TEMPLATE = (
    "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
)
_CT_SLIDESHOW = (
    "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml"
)
_CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"

_NS = {"a": _NS_A, "p": _NS_P, "r": _NS_R, "rel": _NS_REL_PKG, "ct": _NS_CT}

ET.register_namespace("a", _NS_A)
ET.register_namespace("p", _NS_P)
ET.register_namespace("r", _NS_R)
ET.register_namespace("", _NS_REL_PKG)


def _q(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


def _p(tag: str) -> str:
    return _q(_NS_P, tag)


def _a(tag: str) -> str:
    return _q(_NS_A, tag)


def _r(tag: str) -> str:
    return _q(_NS_R, tag)


def _xml_bytes(root: ET.Element) -> bytes:
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + ET.tostring(
        root, encoding="utf-8"
    )


def _content_types_xml_bytes(root: ET.Element) -> bytes:
    # Some Office/LibreOffice builds are strict about [Content_Types].xml using
    # the content-types namespace as the default namespace, not an ns0 prefix.
    raw = ET.tostring(root, encoding="utf-8").decode("utf-8")
    m = re.search(r'xmlns:(ns\d+)="' + re.escape(_NS_CT) + r'"', raw)
    if m:
        prefix = m.group(1)
        raw = raw.replace(f'xmlns:{prefix}="{_NS_CT}"', f'xmlns="{_NS_CT}"')
        raw = raw.replace(f"<{prefix}:", "<").replace(f"</{prefix}:", "</")
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + raw.encode(
        "utf-8"
    )


def _strip_base64_wrappers(text: str) -> str:
    text = str(text or "").strip()
    text = re.sub(r"^```(?:text|base64)?\s*", "", text, flags=re.I)
    text = re.sub(r"\s*```$", "", text).strip()
    if text.lower().startswith("data:") and "," in text:
        text = text.split(",", 1)[1].strip()
    if (text.startswith('"') and text.endswith('"')) or (
        text.startswith("'") and text.endswith("'")
    ):
        text = text[1:-1].strip()
    return re.sub(r"[\s\u200b\u200c\u200d\ufeff]+", "", text)


def _decode_template_base64(template_b64: str, max_decoded_bytes: int) -> bytes:
    clean = _strip_base64_wrappers(template_b64)
    if not clean:
        raise ValueError(
            "official_template_pptx_base64 est vide. Encodez le .potx/.pptx officiel "
            "avec [Convert]::ToBase64String([IO.File]::ReadAllBytes(...)) et collez le résultat dans la Valve."
        )
    bad = next((ch for ch in clean[:5000] if not re.match(r"[A-Za-z0-9+/=]", ch)), "")
    if bad:
        raise ValueError(
            f"official_template_pptx_base64 contient un caractère invalide: {bad!r}"
        )
    if len(clean) % 4:
        clean += "=" * (4 - len(clean) % 4)
    try:
        raw = base64.b64decode(clean, validate=True)
    except binascii.Error as exc:
        raise ValueError(f"official_template_pptx_base64 invalide: {exc}") from exc
    if not raw.startswith(b"PK"):
        raise ValueError(
            "Le template décodé ne ressemble pas à un fichier PowerPoint/ZIP."
        )
    if len(raw) > int(max_decoded_bytes or 0):
        raise ValueError(f"Template trop volumineux après décodage: {len(raw)} bytes.")
    if not zipfile.is_zipfile(io.BytesIO(raw)):
        raise ValueError("Le template décodé n'est pas un ZIP PowerPoint valide.")
    _check_zip_budget(raw)
    with zipfile.ZipFile(io.BytesIO(raw), "r") as z:
        names = set(z.namelist())
        missing = {"[Content_Types].xml", "ppt/presentation.xml"} - names
        if missing:
            raise ValueError(
                f"Template PowerPoint invalide: entrées manquantes {sorted(missing)}"
            )
    return raw


def _shape_bbox_from_xml(sp: ET.Element) -> Dict[str, int]:
    xfrm = sp.find("./p:spPr/a:xfrm", _NS) or sp.find(".//a:xfrm", _NS)
    if xfrm is None:
        return {"x": 0, "y": 0, "cx": 0, "cy": 0}
    off = xfrm.find("a:off", _NS)
    ext = xfrm.find("a:ext", _NS)

    def as_int(el: Optional[ET.Element], attr: str) -> int:
        try:
            return int((el.get(attr) if el is not None else None) or 0)
        except Exception:
            return 0

    return {
        "x": as_int(off, "x"),
        "y": as_int(off, "y"),
        "cx": as_int(ext, "cx"),
        "cy": as_int(ext, "cy"),
    }


def _bbox_area_xml(ph: Dict[str, Any]) -> int:
    return max(0, int(ph.get("cx") or 0)) * max(0, int(ph.get("cy") or 0))


_SCHEME_COLOR_ALIASES = {
    "bg1": "lt1",
    "tx1": "dk1",
    "bg2": "lt2",
    "tx2": "dk2",
}


def _theme_color_scheme(z: zipfile.ZipFile) -> Dict[str, str]:
    """Extract the main theme color scheme as RRGGBB values."""
    out: Dict[str, str] = {}
    for theme_path in (
        "ppt/theme/theme1.xml",
        "ppt/theme/theme2.xml",
        "ppt/theme/theme3.xml",
    ):
        if theme_path not in z.namelist():
            continue
        try:
            root = ET.fromstring(z.read(theme_path))
            scheme = root.find(".//a:clrScheme", _NS)
            if scheme is None:
                continue
            for child in list(scheme):
                name = child.tag.split("}")[-1]
                srgb = child.find(".//a:srgbClr", _NS)
                sys = child.find(".//a:sysClr", _NS)
                val = ""
                if srgb is not None and srgb.get("val"):
                    val = str(srgb.get("val")).upper()
                elif sys is not None and sys.get("lastClr"):
                    val = str(sys.get("lastClr")).upper()
                if re.fullmatch(r"[0-9A-Fa-f]{6}", val or ""):
                    out[name] = val.upper()
            break
        except Exception:
            continue
    for alias, target in _SCHEME_COLOR_ALIASES.items():
        if target in out and alias not in out:
            out[alias] = out[target]
    return out


def _resolve_fill_color(
    fill_parent: Optional[ET.Element], theme: Dict[str, str]
) -> str:
    if fill_parent is None:
        return ""
    srgb = fill_parent.find(".//a:srgbClr", _NS)
    if srgb is not None and srgb.get("val"):
        return str(srgb.get("val")).upper()
    scheme = fill_parent.find(".//a:schemeClr", _NS)
    if scheme is not None and scheme.get("val"):
        key = str(scheme.get("val"))
        return theme.get(key) or theme.get(_SCHEME_COLOR_ALIASES.get(key, key), "")
    return ""


def _extract_style_from_rpr(
    rpr: Optional[ET.Element], theme: Dict[str, str]
) -> Dict[str, Any]:
    style: Dict[str, Any] = {}
    if rpr is None:
        return style
    if rpr.get("sz"):
        style["sz"] = str(rpr.get("sz"))
    if rpr.get("b") is not None:
        style["bold"] = str(rpr.get("b")) in {"1", "true", "True"}
    if rpr.get("i") is not None:
        style["italic"] = str(rpr.get("i")) in {"1", "true", "True"}
    rgb = _resolve_fill_color(rpr.find("a:solidFill", _NS), theme)
    if rgb:
        style["rgb"] = rgb
    latin = rpr.find("a:latin", _NS)
    if latin is not None and latin.get("typeface"):
        style["typeface"] = str(latin.get("typeface"))
    return style


def _extract_placeholder_style(sp: ET.Element, theme: Dict[str, str]) -> Dict[str, Any]:
    # Prefer explicit run/default styles in the placeholder; otherwise it will be
    # completed with master-level role styles.  Paragraph alignment and text-frame
    # insets are part of the visible placement for footer chrome such as slide
    # numbers, so they are extracted from the shape XML as well.
    style: Dict[str, Any] = {}
    for ppr_path in (".//a:pPr", ".//a:lvl1pPr", ".//a:lvl2pPr"):
        ppr = sp.find(ppr_path, _NS)
        if ppr is not None and ppr.get("algn") and "algn" not in style:
            style["algn"] = str(ppr.get("algn"))
            break
    body_pr = sp.find(".//a:bodyPr", _NS)
    if body_pr is not None:
        for xml_key in ("lIns", "rIns", "tIns", "bIns", "anchor", "anchorCtr"):
            val = body_pr.get(xml_key)
            if val is not None:
                style[xml_key] = str(val)
    for path in (".//a:rPr", ".//a:defRPr", ".//a:endParaRPr"):
        el = sp.find(path, _NS)
        run_style = _extract_style_from_rpr(el, theme)
        if run_style:
            style.update(run_style)
            return style
    return style


def _extract_master_text_styles(
    z: zipfile.ZipFile, theme: Dict[str, str]
) -> Dict[str, Dict[str, Any]]:
    styles: Dict[str, Dict[str, Any]] = {}
    master_paths = sorted(
        [
            n
            for n in z.namelist()
            if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n)
        ]
    )
    for master_path in master_paths:
        try:
            root = ET.fromstring(z.read(master_path))
        except Exception:
            continue
        mapping = {
            "title": "titleStyle",
            "body": "bodyStyle",
            "subtitle": "bodyStyle",
            "footer": "otherStyle",
            "visual": "otherStyle",
        }
        for role, style_name in mapping.items():
            if role in styles:
                continue
            ppr = root.find(f".//p:txStyles/p:{style_name}/a:lvl1pPr", _NS)
            rpr = ppr.find("a:defRPr", _NS) if ppr is not None else None
            style = _extract_style_from_rpr(rpr, theme)
            if ppr is not None and ppr.get("algn"):
                style["algn"] = ppr.get("algn")
            if style:
                styles[role] = style
        if styles:
            break
    # General fallbacks stay neutral and template-agnostic.
    styles.setdefault("title", {"rgb": "FFFFFF", "sz": "3000", "typeface": "Arial"})
    styles.setdefault("body", {"rgb": "000000", "sz": "1800", "typeface": "Arial"})
    styles.setdefault("subtitle", dict(styles.get("body", {})))
    styles.setdefault(
        "footer",
        {
            "rgb": styles.get("body", {}).get("rgb", "000000"),
            "sz": "900",
            "typeface": styles.get("body", {}).get("typeface", "Arial"),
        },
    )
    styles.setdefault(
        "visual",
        {
            "rgb": styles.get("body", {}).get("rgb", "000000"),
            "sz": "1200",
            "typeface": styles.get("body", {}).get("typeface", "Arial"),
        },
    )
    return styles


def _merge_style(*styles: Dict[str, Any]) -> Dict[str, Any]:
    out: Dict[str, Any] = {}
    for style in styles:
        for k, v in (style or {}).items():
            if v not in (None, ""):
                out[k] = v
    return out


def _style_for_role(
    profile: Dict[str, Any], role: str, ph: Optional[Dict[str, Any]] = None
) -> Dict[str, Any]:
    role = "visual" if role == "image" else str(role or "body")
    master = (
        (profile.get("styles") or {}).get(role)
        or (profile.get("styles") or {}).get("body")
        or {}
    )
    ph_style = (ph or {}).get("style") if isinstance(ph, dict) else {}
    return _merge_style(master, ph_style if isinstance(ph_style, dict) else {})


def _ensure_rpr(run: ET.Element) -> ET.Element:
    rpr = run.find("a:rPr", _NS)
    if rpr is None:
        rpr = ET.Element(_a("rPr"), {"lang": "fr-CH", "dirty": "0"})
        run.insert(0, rpr)
    return rpr


def _set_solid_fill(rpr: ET.Element, rgb: str) -> None:
    rgb = str(rgb or "").strip().replace("#", "").upper()
    if not re.fullmatch(r"[0-9A-F]{6}", rgb):
        return
    for child in list(rpr.findall("a:solidFill", _NS)):
        rpr.remove(child)
    fill = ET.SubElement(rpr, _a("solidFill"))
    ET.SubElement(fill, _a("srgbClr"), {"val": rgb})


def _apply_style_to_text_shape(
    sp: ET.Element, style: Dict[str, Any], size_sz: int = 0, role: str = "body"
) -> None:
    """Materialize inherited template text style into generated slide XML.

    PowerPoint often stores title colors in the master rather than in each
    placeholder.  When we replace placeholder text manually, materializing the
    inherited style prevents titles from falling back to black.
    """
    style = dict(style or {})
    if size_sz > 0:
        style["sz"] = str(int(size_sz))
    tx = _ensure_tx_body(sp)
    algn = style.get("algn") or style.get("alignment")
    for p_el in tx.findall("a:p", _NS):
        if algn:
            ppr = p_el.find("a:pPr", _NS)
            if ppr is None:
                ppr = ET.Element(_a("pPr"))
                p_el.insert(0, ppr)
            ppr.set("algn", str(algn))
        for run in p_el.findall("a:r", _NS):
            rpr = _ensure_rpr(run)
            if str(style.get("sz") or "").isdigit():
                rpr.set("sz", str(style["sz"]))
            # Preserve explicit strong/bold runs in body text unless the template
            # demands bold=True. This prevents section headings from being flattened.
            if style.get("bold") is True:
                rpr.set("b", "1")
            elif role in {"title", "subtitle"} and style.get("bold") is False:
                rpr.set("b", "0")
            if style.get("italic") is True:
                rpr.set("i", "1")
            elif role in {"title", "subtitle"} and style.get("italic") is False:
                rpr.set("i", "0")
            if style.get("rgb"):
                _set_solid_fill(rpr, str(style.get("rgb")))
            typeface = str(style.get("typeface") or "").strip()
            if typeface:
                latin = rpr.find("a:latin", _NS)
                if latin is None:
                    latin = ET.SubElement(rpr, _a("latin"))
                latin.set("typeface", typeface)


def _text_units(paragraphs: List[Tuple[int, str, str]]) -> float:
    return sum(_paragraph_units(p) for p in paragraphs)


def _body_font_size(
    style: Dict[str, Any], paragraphs: List[Tuple[int, str, str]], box: Dict[str, int]
) -> int:
    """Return a readable font size in hundredths of points."""
    base = (
        int(str(style.get("sz") or "1800"))
        if str(style.get("sz") or "").isdigit()
        else 1800
    )
    units = _text_units(paragraphs)
    height_factor = max(0.7, min(1.4, (box.get("cy", 1) or 1) / 4200000))
    width_factor = max(0.75, min(1.25, (box.get("cx", 1) or 1) / 6500000))
    density = units / max(0.4, height_factor * width_factor)
    if density <= 8:
        sz = 2000
    elif density <= 12:
        sz = 1800
    elif density <= 16:
        sz = 1600
    elif density <= 22:
        sz = 1450
    else:
        sz = 1300
    return int(max(1150, min(base if base <= 2200 else 2000, sz)))


def _title_font_size(style: Dict[str, Any], text: str, box: Dict[str, int]) -> int:
    base = (
        int(str(style.get("sz") or "3000"))
        if str(style.get("sz") or "").isdigit()
        else 3000
    )
    chars = len(_strip_inline(text or ""))
    if chars <= 48:
        sz = min(base, 3200)
    elif chars <= 86:
        sz = min(base, 2600)
    elif chars <= 130:
        sz = min(base, 2200)
    else:
        sz = 1900
    return int(max(1500, sz))


def _placeholder_role(ph_type: str, name: str) -> str:
    t = str(ph_type or "").lower()
    n = str(name or "").lower()
    combined = f"{t} {n}"
    # Important: subtitle must be tested before title because "subtitle" contains "title".
    if any(
        k in combined
        for k in ("sldnum", "slide_number", "slide number", "numéro", "numero", "n°")
    ):
        return "slide_number"
    if any(
        k in combined
        for k in (
            "pic",
            "picture",
            "image",
            "photo",
            "clip",
            "media",
            "placeholder for picture",
            "image",
        )
    ):
        return "image"
    if any(k in combined for k in ("chart", "graphique", "diagram")):
        return "image"
    if any(
        k in combined for k in ("subtitle", "sub_title", "sous-titre", "sous titre")
    ):
        return "subtitle"
    if any(k in combined for k in ("ctrtitle", "centeredtitle", "title", "titre")):
        return "title"
    if any(
        k in combined for k in ("body", "content", "contenu", "object", "texte", "text")
    ):
        return "body"
    if any(k in combined for k in ("footer", "ftr", "date", "dt", "pied")):
        return "footer"
    return "unknown"


def _shape_text_from_xml(sp: ET.Element) -> str:
    parts = []
    try:
        for t in sp.findall(".//a:t", _NS):
            if t.text:
                parts.append(str(t.text))
    except Exception:
        pass
    return " ".join(p.strip() for p in parts if p and p.strip())


def _shape_has_slide_number_field(sp: ET.Element) -> bool:
    try:
        for fld in sp.findall(".//a:fld", _NS):
            if re.search(
                r"slide\s*num|slidenum|sldnum", str(fld.get("type") or ""), flags=re.I
            ):
                return True
    except Exception:
        pass
    return False


def _looks_like_slide_number_marker(text: str) -> bool:
    clean = _strip_inline(text or "").strip().lower()
    if not clean or len(clean) > 40:
        return False
    if any(
        k in clean
        for k in (
            "slidenum",
            "slide number",
            "numéro de diapositive",
            "numero de diapositive",
        )
    ):
        return True
    simplified = (
        clean.replace("‹", "<").replace("›", ">").replace("«", "<").replace("»", ">")
    )
    simplified = re.sub(r"[\s<>\[\]{}()'\"`´]+", "", simplified)
    if simplified in {"#", "n", "n°", "nº", "no", "n#", "n°#", "nº#", "no#"}:
        return True
    return bool(re.fullmatch(r"(?:n[°ºo]?|no|num|#)?\d{1,3}", simplified))


def _is_slide_number_shape_xml(
    sp: ET.Element, ph_type: str = "", name: str = ""
) -> bool:
    combined = f"{ph_type or ''} {name or ''}".lower()
    if any(
        k in combined
        for k in ("sldnum", "slide_number", "slide number", "numéro", "numero", "n°")
    ):
        return True
    if _shape_has_slide_number_field(sp):
        return True
    return _looks_like_slide_number_marker(_shape_text_from_xml(sp))


def _chrome_shape_item(
    sp: ET.Element, theme: Dict[str, str], role: str, source: str = "layout"
) -> Dict[str, Any]:
    c_nv_pr = sp.find("./p:nvSpPr/p:cNvPr", _NS)
    ph = sp.find("./p:nvSpPr/p:nvPr/p:ph", _NS)
    shape_name = str((c_nv_pr.get("name") if c_nv_pr is not None else "") or "")
    ph_type = str((ph.get("type") if ph is not None else "") or "")
    return {
        "role": role,
        "type": ph_type,
        "idx": ph.get("idx") if ph is not None else None,
        "name": shape_name,
        "style": _extract_placeholder_style(sp, theme),
        "element": copy.deepcopy(sp),
        "is_placeholder": ph is not None,
        "chrome_source": source,
        **_shape_bbox_from_xml(sp),
    }


def _replace_slide_number_text_preserving_xml(
    sp: ET.Element, slide_number: int
) -> None:
    """Replace only the slide-number text/field value and keep template XML intact."""
    value = str(int(slide_number))
    replaced = False
    try:
        for fld in sp.findall(".//a:fld", _NS):
            if not re.search(
                r"slide\s*num|slidenum|sldnum", str(fld.get("type") or ""), flags=re.I
            ):
                continue
            text_nodes = list(fld.findall(".//a:t", _NS))
            if text_nodes:
                text_nodes[0].text = value
                for extra in text_nodes[1:]:
                    extra.text = ""
                replaced = True
        if replaced:
            return
        text_nodes = list(sp.findall(".//a:t", _NS))
        if not text_nodes:
            tx = _ensure_tx_body(sp)
            p_el = ET.SubElement(tx, _a("p"))
            for child in _fragment_elements(_run(value)):
                p_el.append(child)
            return
        preferred = None
        for node in text_nodes:
            if _looks_like_slide_number_marker(str(node.text or "")):
                preferred = node
                break
        if preferred is None:
            preferred = text_nodes[0]
        preferred.text = value
        for node in text_nodes:
            if node is not preferred:
                node.text = ""
    except Exception:
        # Last-resort fallback: leave the cloned shape in place. The PPTX remains valid.
        pass


def _layout_num_from_path(path: str) -> int:
    m = re.search(r"slideLayout(\d+)\.xml$", path)
    return int(m.group(1)) if m else 9999


def _layout_family(name: str, placeholders: List[Dict[str, Any]]) -> str:
    n = str(name or "").lower()
    roles = {str(p.get("role") or "") for p in placeholders}
    has_image = "image" in roles
    has_body = "body" in roles
    has_title = "title" in roles
    if any(
        k in n for k in ("transition", "section", "intercalaire", "divider", "chapitre")
    ):
        return "section"
    if any(
        k in n
        for k in (
            "diapositive de titre",
            "title slide",
            "cover",
            "couverture",
            "page de titre",
        )
    ):
        return "title_visual" if has_image else "title"
    if has_image and any(k in n for k in ("image", "visuel", "visual", "photo")):
        return "visual"
    if any(
        k in n
        for k in (
            "titre et contenu",
            "title and content",
            "contenu",
            "content",
            "text",
            "texte",
            "2 colonnes",
            "two columns",
        )
    ):
        return "visual" if has_image else "content"
    if has_image:
        return "visual"
    if has_body and has_title:
        return "content"
    if has_title and not has_body:
        return "title"
    if (
        has_body
        and len([p for p in placeholders if p.get("role") in {"body", "title"}]) <= 1
    ):
        return "section"
    return "content"


def _parse_layout(
    z: zipfile.ZipFile, path: str, theme: Dict[str, str]
) -> Dict[str, Any]:
    root = ET.fromstring(z.read(path))
    c_sld = root.find("p:cSld", _NS)
    name = str((c_sld.get("name") if c_sld is not None else "") or Path(path).stem)
    placeholders: List[Dict[str, Any]] = []
    for sp in root.findall(".//p:sp", _NS):
        ph = sp.find("./p:nvSpPr/p:nvPr/p:ph", _NS)
        c_nv_pr = sp.find("./p:nvSpPr/p:cNvPr", _NS)
        shape_name = str((c_nv_pr.get("name") if c_nv_pr is not None else "") or "")
        ph_type = str((ph.get("type") if ph is not None else "") or "")

        if ph is not None:
            role = _placeholder_role(ph_type, shape_name)
            bbox = _shape_bbox_from_xml(sp)
            placeholders.append(
                {
                    "role": role,
                    "type": ph_type,
                    "idx": ph.get("idx"),
                    "name": shape_name,
                    "style": _extract_placeholder_style(sp, theme),
                    "element": copy.deepcopy(sp),
                    "is_placeholder": True,
                    "chrome_source": "layout",
                    **bbox,
                }
            )
            continue

        # Some templates use a normal text box or a field for the slide number.
        # Treat only that specific recurrent chrome as a selectable template item;
        # do not import arbitrary decorative text boxes as content placeholders.
        if _is_slide_number_shape_xml(sp, ph_type, shape_name):
            placeholders.append(
                _chrome_shape_item(sp, theme, "slide_number", "layout_textbox")
            )

    # Some templates use untyped placeholders. If no body was detected, promote
    # only the largest unknown text placeholder to body. Do not convert image or
    # slide-number placeholders into body text.
    if not any(p.get("role") == "body" for p in placeholders):
        unknowns = [
            p
            for p in placeholders
            if p.get("role") == "unknown" and _bbox_area_xml(p) > 0
        ]
        if unknowns:
            max(unknowns, key=_bbox_area_xml)["role"] = "body"
    for ph in placeholders:
        if ph.get("role") == "unknown":
            ph["role"] = "body"

    return {
        "path": path,
        "target": "../" + path[len("ppt/") :] if path.startswith("ppt/") else path,
        "layout_num": _layout_num_from_path(path),
        "name": name,
        "placeholders": placeholders,
        "family": _layout_family(name, placeholders),
    }


def _extract_master_slide_number_shape(
    z: zipfile.ZipFile, theme: Dict[str, str]
) -> Optional[Dict[str, Any]]:
    master_paths = sorted(
        [
            n
            for n in z.namelist()
            if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n)
        ]
    )
    for master_path in master_paths:
        try:
            root = ET.fromstring(z.read(master_path))
        except Exception:
            continue
        candidates: List[Dict[str, Any]] = []
        for sp in root.findall(".//p:sp", _NS):
            ph = sp.find("./p:nvSpPr/p:nvPr/p:ph", _NS)
            c_nv_pr = sp.find("./p:nvSpPr/p:cNvPr", _NS)
            shape_name = str((c_nv_pr.get("name") if c_nv_pr is not None else "") or "")
            ph_type = str((ph.get("type") if ph is not None else "") or "")
            if _is_slide_number_shape_xml(sp, ph_type, shape_name):
                candidates.append(
                    _chrome_shape_item(sp, theme, "slide_number", "master")
                )
        if candidates:
            return sorted(candidates, key=_bbox_area_xml, reverse=True)[0]
    return None


def _extract_template_profile(template_bytes: bytes) -> Dict[str, Any]:
    with zipfile.ZipFile(io.BytesIO(template_bytes), "r") as z:
        theme = _theme_color_scheme(z)
        styles = _extract_master_text_styles(z, theme)
        pres_root = ET.fromstring(z.read("ppt/presentation.xml"))
        sld_sz = pres_root.find("p:sldSz", _NS)
        slide_w = (
            int(sld_sz.get("cx"))
            if sld_sz is not None and sld_sz.get("cx")
            else 12192000
        )
        slide_h = (
            int(sld_sz.get("cy"))
            if sld_sz is not None and sld_sz.get("cy")
            else 6858000
        )
        layout_paths = sorted(
            [
                n
                for n in z.namelist()
                if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n)
            ],
            key=_layout_num_from_path,
        )
        if not layout_paths:
            raise ValueError("Le template ne contient aucun slideLayout PowerPoint.")
        master_slide_number = _extract_master_slide_number_shape(z, theme)
        layouts = [_parse_layout(z, p, theme) for p in layout_paths]
    return {
        "slide_width": slide_w,
        "slide_height": slide_h,
        "layouts": layouts,
        "theme": theme,
        "styles": styles,
        "master_slide_number": master_slide_number,
    }


def _best_layout(profile: Dict[str, Any], kind: str) -> Dict[str, Any]:
    layouts = list(profile.get("layouts") or [])
    if not layouts:
        raise ValueError("Aucun layout disponible dans le template.")

    def has_role(layout: Dict[str, Any], role: str) -> bool:
        return any(p.get("role") == role for p in layout.get("placeholders", []))

    def score(layout: Dict[str, Any]) -> int:
        family = layout.get("family")
        s = 0
        if kind == "title_visual":
            s += 55 if family == "title_visual" else 0
            s += 25 if has_role(layout, "image") else 0
            s += 18 if has_role(layout, "title") else 0
            s += 8 if has_role(layout, "subtitle") or has_role(layout, "body") else 0
            s -= 20 if family == "content" else 0
        elif kind == "title":
            s += 40 if family == "title" else 0
            s += 20 if has_role(layout, "title") else 0
            s += 8 if has_role(layout, "subtitle") or has_role(layout, "body") else 0
            s -= 15 if family == "content" else 0
        elif kind == "section":
            s += 40 if family == "section" else 0
            s += 12 if has_role(layout, "title") or has_role(layout, "body") else 0
            s += 5 if family == "title" else 0
            s -= 10 if family == "content" else 0
        elif kind in {"visual", "content_visual"}:
            s += 52 if family == "visual" else 0
            s += 24 if has_role(layout, "image") else 0
            s += 16 if has_role(layout, "body") else 0
            s += 10 if has_role(layout, "title") else 0
            s += 6 if family == "content" else 0
            s -= 20 if family in {"title", "section"} else 0
        else:
            s += 45 if family == "content" else 0
            s += 18 if has_role(layout, "body") else 0
            s += 8 if has_role(layout, "title") else 0
            s -= 20 if family in {"title", "section"} else 0
        # Prefer earlier template order when scores tie.
        s -= int(layout.get("layout_num") or 0) // 100
        return s

    return sorted(layouts, key=score, reverse=True)[0]


def _choose_placeholder(
    layout: Dict[str, Any], roles: List[str], used: Optional[set] = None
) -> Optional[Dict[str, Any]]:
    used = used or set()
    for role in roles:
        candidates = [
            p
            for p in layout.get("placeholders", [])
            if p.get("role") == role and id(p) not in used
        ]
        if candidates:
            return sorted(candidates, key=_bbox_area_xml, reverse=True)[0]
    return None


def _new_slide_root() -> Tuple[ET.Element, ET.Element]:
    root = ET.Element(_p("sld"))
    c_sld = ET.SubElement(root, _p("cSld"))
    sp_tree = ET.SubElement(c_sld, _p("spTree"))
    nv_grp = ET.SubElement(sp_tree, _p("nvGrpSpPr"))
    ET.SubElement(nv_grp, _p("cNvPr"), {"id": "1", "name": ""})
    ET.SubElement(nv_grp, _p("cNvGrpSpPr"))
    ET.SubElement(nv_grp, _p("nvPr"))
    grp_pr = ET.SubElement(sp_tree, _p("grpSpPr"))
    xfrm = ET.SubElement(grp_pr, _a("xfrm"))
    ET.SubElement(xfrm, _a("off"), {"x": "0", "y": "0"})
    ET.SubElement(xfrm, _a("ext"), {"cx": "0", "cy": "0"})
    ET.SubElement(xfrm, _a("chOff"), {"x": "0", "y": "0"})
    ET.SubElement(xfrm, _a("chExt"), {"cx": "0", "cy": "0"})
    return root, sp_tree


def _set_shape_identity(sp: ET.Element, shape_id: int, name: str) -> None:
    c_nv_pr = sp.find("./p:nvSpPr/p:cNvPr", _NS)
    if c_nv_pr is not None:
        c_nv_pr.set("id", str(shape_id))
        c_nv_pr.set("name", name)


def _set_shape_box(sp: ET.Element, box: Dict[str, int]) -> None:
    """Set a shape transform box in EMU, creating xfrm/off/ext if necessary."""
    sp_pr = sp.find("p:spPr", _NS)
    if sp_pr is None:
        sp_pr = ET.SubElement(sp, _p("spPr"))
    xfrm = sp_pr.find("a:xfrm", _NS)
    if xfrm is None:
        xfrm = ET.SubElement(sp_pr, _a("xfrm"))
    off = xfrm.find("a:off", _NS)
    if off is None:
        off = ET.SubElement(xfrm, _a("off"))
    ext = xfrm.find("a:ext", _NS)
    if ext is None:
        ext = ET.SubElement(xfrm, _a("ext"))
    off.set("x", str(int(box.get("x") or 0)))
    off.set("y", str(int(box.get("y") or 0)))
    ext.set("cx", str(max(1, int(box.get("cx") or 1))))
    ext.set("cy", str(max(1, int(box.get("cy") or 1))))


def _box_from_placeholder(
    ph: Optional[Dict[str, Any]], fallback: Dict[str, int]
) -> Dict[str, int]:
    if (
        isinstance(ph, dict)
        and int(ph.get("cx") or 0) > 0
        and int(ph.get("cy") or 0) > 0
    ):
        return {
            "x": int(ph.get("x") or 0),
            "y": int(ph.get("y") or 0),
            "cx": int(ph.get("cx") or 1),
            "cy": int(ph.get("cy") or 1),
        }
    return dict(fallback)


def _smart_body_box(
    profile: Dict[str, Any], has_visual: bool = False
) -> Dict[str, int]:
    """Generic content text area that respects the official top/bottom chrome.

    Many templates expose a small body placeholder that is meant as a lead line,
    not as the full content area.  We still clone the placeholder for style, but
    use a deterministic readable box for generated content.
    """
    w = int(profile.get("slide_width") or 12192000)
    h = int(profile.get("slide_height") or 6858000)
    x = int(w * 0.055)
    y = int(h * 0.205)
    bottom = int(h * 0.895)
    if has_visual:
        return {"x": x, "y": y, "cx": int(w * 0.485), "cy": max(1, bottom - y)}
    return {"x": x, "y": y, "cx": int(w * 0.89), "cy": max(1, bottom - y)}


def _smart_visual_box(profile: Dict[str, Any]) -> Dict[str, int]:
    w = int(profile.get("slide_width") or 12192000)
    h = int(profile.get("slide_height") or 6858000)
    x = int(w * 0.59)
    y = int(h * 0.225)
    return {"x": x, "y": y, "cx": int(w * 0.35), "cy": int(h * 0.555)}


def _content_visual_layout_boxes(
    profile: Dict[str, Any], variant: str
) -> Tuple[Dict[str, int], Dict[str, int]]:
    """Return body and visual boxes for a deterministic design variant."""
    w = int(profile.get("slide_width") or 12192000)
    h = int(profile.get("slide_height") or 6858000)
    bottom = int(h * 0.895)
    variant = _normalize_layout_variant(variant, has_visual=True) or "image_right"
    if variant == "image_left":
        visual = {
            "x": int(w * 0.055),
            "y": int(h * 0.225),
            "cx": int(w * 0.36),
            "cy": int(h * 0.555),
        }
        body = {
            "x": int(w * 0.455),
            "y": int(h * 0.205),
            "cx": int(w * 0.485),
            "cy": max(1, bottom - int(h * 0.205)),
        }
    elif variant == "image_bottom":
        body_y = int(h * 0.19)
        body = {
            "x": int(w * 0.055),
            "y": body_y,
            "cx": int(w * 0.89),
            "cy": int(h * 0.315),
        }
        visual = {
            "x": int(w * 0.13),
            "y": int(h * 0.535),
            "cx": int(w * 0.74),
            "cy": int(h * 0.35),
        }
    elif variant == "image_top":
        visual = {
            "x": int(w * 0.13),
            "y": int(h * 0.19),
            "cx": int(w * 0.74),
            "cy": int(h * 0.315),
        }
        body_y = int(h * 0.535)
        body = {
            "x": int(w * 0.055),
            "y": body_y,
            "cx": int(w * 0.89),
            "cy": max(1, bottom - body_y),
        }
    else:
        body = _smart_body_box(profile, has_visual=True)
        visual = _smart_visual_box(profile)
    return body, visual


def _two_column_boxes(profile: Dict[str, Any]) -> Tuple[Dict[str, int], Dict[str, int]]:
    w = int(profile.get("slide_width") or 12192000)
    h = int(profile.get("slide_height") or 6858000)
    y = int(h * 0.205)
    bottom = int(h * 0.895)
    col_w = int(w * 0.415)
    return (
        {"x": int(w * 0.055), "y": y, "cx": col_w, "cy": max(1, bottom - y)},
        {"x": int(w * 0.53), "y": y, "cx": col_w, "cy": max(1, bottom - y)},
    )


def _split_paragraphs_balanced(
    paragraphs: List[Tuple[int, str, str]],
) -> Tuple[List[Tuple[int, str, str]], List[Tuple[int, str, str]]]:
    if len(paragraphs) <= 1:
        return paragraphs, []
    total = _text_units(paragraphs)
    running = 0.0
    best_idx = max(1, len(paragraphs) // 2)
    best_delta = float("inf")
    for i in range(1, len(paragraphs)):
        running += _paragraph_units(paragraphs[i - 1])
        # Avoid starting the right column with a deeply nested detail when possible.
        if paragraphs[i][0] > 1:
            continue
        delta = abs((total / 2.0) - running)
        if delta < best_delta:
            best_delta = delta
            best_idx = i
    return paragraphs[:best_idx], paragraphs[best_idx:]


def _short_visual_text(text: str, limit: int = 260) -> str:
    clean = _strip_inline(text or "")
    if len(clean) <= limit:
        return clean
    return clean[: max(20, limit - 1)].rstrip(" .,;:") + "…"


def _ensure_tx_body(sp: ET.Element) -> ET.Element:
    tx = sp.find("p:txBody", _NS)
    if tx is None:
        tx = ET.SubElement(sp, _p("txBody"))
    if tx.find("a:bodyPr", _NS) is None:
        tx.insert(0, ET.Element(_a("bodyPr")))
    if tx.find("a:lstStyle", _NS) is None:
        # Keep bodyPr first, lstStyle second, then paragraphs.
        body_pr = tx.find("a:bodyPr", _NS)
        insert_at = list(tx).index(body_pr) + 1 if body_pr is not None else 0
        tx.insert(insert_at, ET.Element(_a("lstStyle")))
    return tx


def _fragment_elements(xml: str) -> List[ET.Element]:
    wrapper = ET.fromstring(
        f'<root xmlns:a="{_NS_A}" xmlns:p="{_NS_P}" xmlns:r="{_NS_R}">{xml}</root>'
    )
    return list(wrapper)


def _run(text: str, mono: bool = False, bold: bool = False) -> str:
    """Fragment de texte à l'intérieur d'un paragraphe."""
    rpr_attrs = ['lang="fr-CH"', 'dirty="0"']
    if bold:
        rpr_attrs.append('b="1"')
    rpr_attrs_str = " ".join(rpr_attrs)
    if mono:
        rpr = (
            f'<a:rPr {rpr_attrs_str} sz="1400">'
            '<a:latin typeface="Consolas"/>'
            '<a:cs typeface="Consolas"/>'
            "</a:rPr>"
        )
    else:
        rpr = f"<a:rPr {rpr_attrs_str}/>"
    return f"<a:r>{rpr}<a:t>{_x(text)}</a:t></a:r>"


def _para(text: str, level: int = 0, style: str = "bullet") -> str:
    """Construit un paragraphe au sein du placeholder de contenu."""
    if not text:
        return '<a:p><a:endParaRPr lang="fr-CH"/></a:p>'

    ppr_inner = ""
    if level > 0:
        ppr_inner += f' lvl="{level}"'

    if style == "plain":
        ppr = f'<a:pPr{ppr_inner} marL="0" indent="0"><a:buNone/></a:pPr>'
        run = _run(text)
    elif style == "mono":
        ppr = f'<a:pPr{ppr_inner} marL="0" indent="0"><a:buNone/></a:pPr>'
        run = _run(text, mono=True)
    elif style == "strong":
        ppr = (
            f'<a:pPr{ppr_inner} marL="0" indent="0">'
            '<a:spcBef><a:spcPts val="1200"/></a:spcBef>'
            '<a:spcAft><a:spcPts val="200"/></a:spcAft>'
            "<a:buNone/>"
            "</a:pPr>"
        )
        run = _run(text, bold=True)
    elif style == "num":
        ppr = f"<a:pPr{ppr_inner}>" '<a:buAutoNum type="arabicPeriod"/>' "</a:pPr>"
        run = _run(text)
    else:
        ppr = f"<a:pPr{ppr_inner}/>" if ppr_inner else ""
        run = _run(text)

    return f"<a:p>{ppr}{run}</a:p>"


def _set_simple_text_preserving_style(sp: ET.Element, text: str) -> None:
    """Replace only visible text where possible, preserving template run style."""
    tx = _ensure_tx_body(sp)
    paragraphs = tx.findall("a:p", _NS)
    if not paragraphs:
        p_el = ET.SubElement(tx, _a("p"))
        for child in _fragment_elements(_run(text)):
            p_el.append(child)
        return
    first = paragraphs[0]
    # Remove extra paragraphs to avoid leftover placeholder sample text.
    for p_el in paragraphs[1:]:
        tx.remove(p_el)
    t_elems = first.findall(".//a:t", _NS)
    if t_elems:
        t_elems[0].text = text
        for extra in t_elems[1:]:
            extra.text = ""
        return
    for child in _fragment_elements(_run(text)):
        first.append(child)


def _set_paragraphs(sp: ET.Element, paragraphs: List[Tuple[int, str, str]]) -> None:
    tx = _ensure_tx_body(sp)
    for p_el in list(tx.findall("a:p", _NS)):
        tx.remove(p_el)
    if not paragraphs:
        paragraphs_xml = '<a:p><a:endParaRPr lang="fr-CH"/></a:p>'
    else:
        paragraphs_xml = "".join(_para(t, lvl, st) for lvl, t, st in paragraphs)
    for p_el in _fragment_elements(paragraphs_xml):
        tx.append(p_el)


def _copy_placeholder_shape(ph: Dict[str, Any], shape_id: int, name: str) -> ET.Element:
    sp = copy.deepcopy(ph["element"])
    _set_shape_identity(sp, shape_id, name)
    return sp


def _fallback_box(profile: Dict[str, Any], kind: str, role: str) -> Dict[str, int]:
    w = int(profile.get("slide_width") or 12192000)
    h = int(profile.get("slide_height") or 6858000)
    if kind == "title":
        if role == "title":
            return {
                "x": int(w * 0.10),
                "y": int(h * 0.30),
                "cx": int(w * 0.80),
                "cy": int(h * 0.16),
            }
        return {
            "x": int(w * 0.12),
            "y": int(h * 0.50),
            "cx": int(w * 0.76),
            "cy": int(h * 0.12),
        }
    if kind == "section":
        return {
            "x": int(w * 0.10),
            "y": int(h * 0.34),
            "cx": int(w * 0.80),
            "cy": int(h * 0.18),
        }
    if role == "title":
        return {
            "x": int(w * 0.06),
            "y": int(h * 0.06),
            "cx": int(w * 0.88),
            "cy": int(h * 0.12),
        }
    return {
        "x": int(w * 0.06),
        "y": int(h * 0.20),
        "cx": int(w * 0.88),
        "cy": int(h * 0.68),
    }


def _generic_text_shape(
    profile: Dict[str, Any], shape_id: int, name: str, kind: str, role: str
) -> ET.Element:
    box = _fallback_box(profile, kind, role)
    sp = ET.Element(_p("sp"))
    nv = ET.SubElement(sp, _p("nvSpPr"))
    ET.SubElement(nv, _p("cNvPr"), {"id": str(shape_id), "name": name})
    c_nv_sp = ET.SubElement(nv, _p("cNvSpPr"))
    ET.SubElement(c_nv_sp, _a("spLocks"), {"noGrp": "1"})
    nv_pr = ET.SubElement(nv, _p("nvPr"))
    ph_attrs = {}
    if role == "title":
        ph_attrs["type"] = "title"
    elif role == "subtitle":
        ph_attrs["type"] = "subTitle"
    elif role == "slide_number":
        ph_attrs["type"] = "sldNum"
    ET.SubElement(nv_pr, _p("ph"), ph_attrs)
    sp_pr = ET.SubElement(sp, _p("spPr"))
    xfrm = ET.SubElement(sp_pr, _a("xfrm"))
    ET.SubElement(xfrm, _a("off"), {"x": str(box["x"]), "y": str(box["y"])})
    ET.SubElement(xfrm, _a("ext"), {"cx": str(box["cx"]), "cy": str(box["cy"])})
    tx = ET.SubElement(sp, _p("txBody"))
    ET.SubElement(tx, _a("bodyPr"))
    ET.SubElement(tx, _a("lstStyle"))
    return sp


def _add_text_shape(
    sp_tree: ET.Element,
    profile: Dict[str, Any],
    layout: Dict[str, Any],
    ph: Optional[Dict[str, Any]],
    shape_id: int,
    name: str,
    kind: str,
    role: str,
    text: str,
    box_override: Optional[Dict[str, int]] = None,
) -> None:
    sp = (
        _copy_placeholder_shape(ph, shape_id, name)
        if ph
        else _generic_text_shape(profile, shape_id, name, kind, role)
    )
    box = dict(
        box_override or _box_from_placeholder(ph, _fallback_box(profile, kind, role))
    )
    if box_override:
        _set_shape_box(sp, box)
    _set_simple_text_preserving_style(sp, text)
    style = _style_for_role(profile, role, ph)
    if role == "title":
        size = _title_font_size(style, text, box)
    elif role == "subtitle":
        size = (
            int(str(style.get("sz") or "1800"))
            if str(style.get("sz") or "").isdigit()
            else 1800
        )
        size = max(1200, min(size, 2200))
    elif role == "slide_number":
        size = (
            int(str(style.get("sz") or "700"))
            if str(style.get("sz") or "").isdigit()
            else 700
        )
    else:
        size = (
            int(str(style.get("sz") or "1800"))
            if str(style.get("sz") or "").isdigit()
            else 1800
        )
    _apply_style_to_text_shape(sp, style, size, role)
    sp_tree.append(sp)


def _add_paragraph_shape(
    sp_tree: ET.Element,
    profile: Dict[str, Any],
    layout: Dict[str, Any],
    ph: Optional[Dict[str, Any]],
    shape_id: int,
    name: str,
    paragraphs: List[Tuple[int, str, str]],
    box_override: Optional[Dict[str, int]] = None,
) -> None:
    sp = (
        _copy_placeholder_shape(ph, shape_id, name)
        if ph
        else _generic_text_shape(profile, shape_id, name, "content", "body")
    )
    box = dict(
        box_override
        or _box_from_placeholder(ph, _fallback_box(profile, "content", "body"))
    )
    if box_override:
        _set_shape_box(sp, box)
    _set_paragraphs(sp, paragraphs)
    style = _style_for_role(profile, "body", ph)
    size = _body_font_size(style, paragraphs, box)
    _apply_style_to_text_shape(sp, style, size, "body")
    sp_tree.append(sp)


def _slide_number_shape_for_layout(
    profile: Dict[str, Any],
    layout: Dict[str, Any],
    kind: str,
    used: Optional[set] = None,
) -> Optional[Dict[str, Any]]:
    used = used or set()
    local = _choose_placeholder(layout, ["slide_number"], used)
    if local:
        used.add(id(local))
        return local
    # If a template stores the slide number only on the master as a field/textbox,
    # reuse it for non-cover slides.  Title layouts often intentionally suppress
    # numbering, so we do not force the master number onto title/title_visual pages.
    family = str(layout.get("family") or "")
    if kind not in {"title", "title_visual"} and family not in {
        "title",
        "title_visual",
    }:
        master = profile.get("master_slide_number")
        if isinstance(master, dict):
            return master
    return None


def _add_slide_number_shape(
    sp_tree: ET.Element,
    profile: Dict[str, Any],
    layout: Dict[str, Any],
    ph: Optional[Dict[str, Any]],
    shape_id: int,
    slide_number: int,
) -> None:
    """Clone the exact template slide-number shape and replace only the value.

    Do not route slide numbers through the normal text renderer: that renderer
    materializes title/body styles and can override the placeholder's own
    alignment, margins or field styling.  Page numbers are template chrome.
    """
    if ph and isinstance(ph.get("element"), ET.Element):
        sp = _copy_placeholder_shape(ph, shape_id, "Numéro de slide")
        _replace_slide_number_text_preserving_xml(sp, slide_number)
        sp_tree.append(sp)
        return
    # Rare fallback when no slide-number chrome exists in the template.  This is
    # intentionally small and generic; the preferred path above is exact cloning.
    _add_text_shape(
        sp_tree,
        profile,
        layout,
        None,
        shape_id,
        "Numéro de slide",
        "content",
        "slide_number",
        str(slide_number),
    )


def _generic_visual_placeholder_shape(
    profile: Dict[str, Any], shape_id: int, name: str, box: Dict[str, int]
) -> ET.Element:
    """Create a template-agnostic image placeholder hint when no pic placeholder exists."""
    sp = ET.Element(_p("sp"))
    nv = ET.SubElement(sp, _p("nvSpPr"))
    ET.SubElement(nv, _p("cNvPr"), {"id": str(shape_id), "name": name})
    c_nv_sp = ET.SubElement(nv, _p("cNvSpPr"))
    ET.SubElement(c_nv_sp, _a("spLocks"), {"noGrp": "1"})
    ET.SubElement(nv, _p("nvPr"))
    sp_pr = ET.SubElement(sp, _p("spPr"))
    xfrm = ET.SubElement(sp_pr, _a("xfrm"))
    ET.SubElement(xfrm, _a("off"), {"x": str(box["x"]), "y": str(box["y"])})
    ET.SubElement(xfrm, _a("ext"), {"cx": str(box["cx"]), "cy": str(box["cy"])})
    geom = ET.SubElement(sp_pr, _a("prstGeom"), {"prst": "rect"})
    ET.SubElement(geom, _a("avLst"))
    fill_bg = ET.SubElement(sp_pr, _a("solidFill"))
    ET.SubElement(fill_bg, _a("srgbClr"), {"val": "F7F7F7"})
    ln = ET.SubElement(sp_pr, _a("ln"), {"w": "12700", "cmpd": "sng"})
    fill = ET.SubElement(ln, _a("solidFill"))
    ET.SubElement(
        fill,
        _a("srgbClr"),
        {"val": (profile.get("theme") or {}).get("accent1", "E22B28")},
    )
    ET.SubElement(ln, _a("prstDash"), {"val": "dash"})
    tx = ET.SubElement(sp, _p("txBody"))
    ET.SubElement(tx, _a("bodyPr"), {"wrap": "square", "anchor": "ctr"})
    ET.SubElement(tx, _a("lstStyle"))
    ET.SubElement(tx, _a("p"))
    return sp


def _add_visual_placeholder(
    sp_tree: ET.Element,
    profile: Dict[str, Any],
    layout: Dict[str, Any],
    ph: Optional[Dict[str, Any]],
    shape_id: int,
    text: str,
    box_override: Dict[str, int],
) -> None:
    label = "Visuel suggéré"
    content = _short_visual_text(text)
    display = f"{label}\n{content}" if content else label
    # Use a visible normal shape rather than a native picture placeholder.
    # Some viewers suppress empty picture placeholders; this frame deliberately
    # reserves image space and remains easy to replace manually.
    sp = _generic_visual_placeholder_shape(
        profile, shape_id, "Zone visuelle", box_override
    )
    _set_shape_box(sp, box_override)
    _set_simple_text_preserving_style(sp, display)
    style = _style_for_role(profile, "visual", ph)
    # Keep image placeholder captions modest; the box is primarily reserved for an image.
    size = (
        int(str(style.get("sz") or "1200"))
        if str(style.get("sz") or "").isdigit()
        else 1200
    )
    _apply_style_to_text_shape(sp, style, max(900, min(size, 1300)), "body")
    sp_tree.append(sp)


def _slide_xml_for_spec(
    spec: dict, profile: Dict[str, Any], slide_number: int
) -> Tuple[bytes, bytes, Dict[str, Any]]:
    kind = str(spec.get("kind") or "content").strip().lower()
    if kind == "title_visual":
        layout_kind = "title_visual"
    elif kind == "section":
        layout_kind = "section"
    elif kind == "content_visual":
        layout_kind = "content_visual"
    else:
        layout_kind = "title" if kind == "title" else "content"
    layout = _best_layout(profile, layout_kind)
    root, sp_tree = _new_slide_root()
    used: set = set()
    shape_id = 2

    if kind in {"title", "title_visual"}:
        title_ph = _choose_placeholder(layout, ["title"], used)
        if title_ph:
            used.add(id(title_ph))
        _add_text_shape(
            sp_tree,
            profile,
            layout,
            title_ph,
            shape_id,
            "Titre",
            "title",
            "title",
            str(spec.get("title") or ""),
        )
        shape_id += 1

        subtitle = str(spec.get("subtitle") or "")
        # Title slides often have a tiny subtitle placeholder at the bottom.
        # Prefer a body placeholder for the subtitle when it is visibly larger.
        subtitle_ph = _choose_placeholder(layout, ["body", "subtitle"], used)
        if subtitle_ph:
            used.add(id(subtitle_ph))
        if subtitle:
            _add_text_shape(
                sp_tree,
                profile,
                layout,
                subtitle_ph,
                shape_id,
                "Sous-titre",
                "title",
                "subtitle",
                subtitle,
            )
            shape_id += 1

        visual = str(spec.get("visual_suggestion") or "").strip()
        if kind == "title_visual" and visual:
            visual_ph = _choose_placeholder(layout, ["image"], used)
            if visual_ph:
                used.add(id(visual_ph))
            visual_box = _box_from_placeholder(visual_ph, _smart_visual_box(profile))
            _add_visual_placeholder(
                sp_tree, profile, layout, visual_ph, shape_id, visual, visual_box
            )
            shape_id += 1

    elif kind == "section":
        title_ph = _choose_placeholder(layout, ["title", "body"], used)
        if title_ph:
            used.add(id(title_ph))
        _add_text_shape(
            sp_tree,
            profile,
            layout,
            title_ph,
            shape_id,
            "Titre section",
            "section",
            "title",
            str(spec.get("title") or ""),
        )
        shape_id += 1

    elif kind == "content_visual":
        title_ph = _choose_placeholder(layout, ["title"], used)
        if title_ph:
            used.add(id(title_ph))
        _add_text_shape(
            sp_tree,
            profile,
            layout,
            title_ph,
            shape_id,
            "Titre",
            "content",
            "title",
            str(spec.get("title") or ""),
        )
        shape_id += 1

        variant = str(
            spec.get("design_variant") or spec.get("layout_variant") or "image_right"
        )
        body_box, visual_box = _content_visual_layout_boxes(profile, variant)

        body_ph = _choose_placeholder(layout, ["body"], used)
        if body_ph:
            used.add(id(body_ph))
        _add_paragraph_shape(
            sp_tree,
            profile,
            layout,
            body_ph,
            shape_id,
            "Contenu",
            spec.get("paragraphs") or [],
            body_box,
        )
        shape_id += 1

        visual_ph = _choose_placeholder(layout, ["image"], used)
        if visual_ph:
            used.add(id(visual_ph))
        _add_visual_placeholder(
            sp_tree,
            profile,
            layout,
            visual_ph,
            shape_id,
            str(spec.get("visual_suggestion") or ""),
            visual_box,
        )
        shape_id += 1

    else:
        title_ph = _choose_placeholder(layout, ["title"], used)
        if title_ph:
            used.add(id(title_ph))
        _add_text_shape(
            sp_tree,
            profile,
            layout,
            title_ph,
            shape_id,
            "Titre",
            "content",
            "title",
            str(spec.get("title") or ""),
        )
        shape_id += 1
        body_ph = _choose_placeholder(layout, ["body"], used)
        if body_ph:
            used.add(id(body_ph))
        paragraphs = list(spec.get("paragraphs") or [])
        variant = str(
            spec.get("design_variant") or spec.get("layout_variant") or "full"
        )
        if (
            _normalize_layout_variant(variant, has_visual=False) == "two_column"
            and len(paragraphs) >= 5
        ):
            left_paras, right_paras = _split_paragraphs_balanced(paragraphs)
            left_box, right_box = _two_column_boxes(profile)
            _add_paragraph_shape(
                sp_tree,
                profile,
                layout,
                body_ph,
                shape_id,
                "Contenu gauche",
                left_paras,
                left_box,
            )
            shape_id += 1
            if right_paras:
                _add_paragraph_shape(
                    sp_tree,
                    profile,
                    layout,
                    body_ph,
                    shape_id,
                    "Contenu droite",
                    right_paras,
                    right_box,
                )
                shape_id += 1
        else:
            body_box = _smart_body_box(profile, has_visual=False)
            _add_paragraph_shape(
                sp_tree,
                profile,
                layout,
                body_ph,
                shape_id,
                "Contenu",
                paragraphs,
                body_box,
            )
            shape_id += 1

    # Slide number: clone the exact template chrome and replace only the value.
    # This keeps the template position, font size, margins, field XML and
    # alignment intact, including when the number is a normal textbox/field.
    sn_ph = _slide_number_shape_for_layout(profile, layout, kind, used)
    if sn_ph:
        _add_slide_number_shape(
            sp_tree, profile, layout, sn_ph, shape_id, int(slide_number)
        )

    rels = _rels_for_layout_target(layout["target"])
    return _xml_bytes(root), rels, layout


def _rels_for_layout_target(layout_target: str) -> bytes:
    root = ET.Element(_q(_NS_REL_PKG, "Relationships"))
    ET.SubElement(
        root,
        _q(_NS_REL_PKG, "Relationship"),
        {"Id": "rId1", "Type": _REL_SLIDE_LAYOUT, "Target": layout_target},
    )
    return _xml_bytes(root)


def _make_slide_rids(template_bytes: bytes, slide_count: int) -> List[str]:
    with zipfile.ZipFile(io.BytesIO(template_bytes), "r") as z:
        root = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
    existing = {rel.get("Id") for rel in root if rel.get("Type") != _REL_SLIDE}
    rids: List[str] = []
    n = 100
    for _ in range(slide_count):
        while f"rId{n}" in existing:
            n += 1
        rid = f"rId{n}"
        rids.append(rid)
        existing.add(rid)
        n += 1
    return rids


def _patch_presentation_xml(data: bytes, slide_rids: List[str]) -> bytes:
    root = ET.fromstring(data)
    sld_id_lst = root.find("p:sldIdLst", _NS)
    if sld_id_lst is None:
        sld_id_lst = ET.Element(_p("sldIdLst"))
        children = list(root)
        insert_at = len(children)
        for i, child in enumerate(children):
            if child.tag in {_p("sldSz"), _p("notesSz")}:
                insert_at = i
                break
        root.insert(insert_at, sld_id_lst)
    for child in list(sld_id_lst):
        sld_id_lst.remove(child)
    for i, rid in enumerate(slide_rids):
        ET.SubElement(sld_id_lst, _p("sldId"), {"id": str(256 + i), _r("id"): rid})
    return _xml_bytes(root)


def _patch_presentation_rels(data: bytes, slide_rids: List[str]) -> bytes:
    root = ET.fromstring(data)
    for rel in list(root):
        if rel.get("Type") == _REL_SLIDE:
            root.remove(rel)
    for i, rid in enumerate(slide_rids):
        ET.SubElement(
            root,
            _q(_NS_REL_PKG, "Relationship"),
            {"Id": rid, "Type": _REL_SLIDE, "Target": f"slides/slide{i + 1}.xml"},
        )
    return _xml_bytes(root)


def _patch_content_types(data: bytes, slide_count: int) -> bytes:
    root = ET.fromstring(data)
    for child in list(root):
        if child.tag != _q(_NS_CT, "Override"):
            continue
        part = str(child.get("PartName") or "")
        if part.startswith("/ppt/slides/slide"):
            root.remove(child)
        elif part == "/ppt/presentation.xml":
            child.set("ContentType", _CT_PRESENTATION)
    if not any(
        c.tag == _q(_NS_CT, "Override") and c.get("PartName") == "/ppt/presentation.xml"
        for c in root
    ):
        ET.SubElement(
            root,
            _q(_NS_CT, "Override"),
            {"PartName": "/ppt/presentation.xml", "ContentType": _CT_PRESENTATION},
        )
    for i in range(slide_count):
        ET.SubElement(
            root,
            _q(_NS_CT, "Override"),
            {"PartName": f"/ppt/slides/slide{i + 1}.xml", "ContentType": _CT_SLIDE},
        )
    return _content_types_xml_bytes(root)


def _build_pptx(
    response: str,
    chat_title: str,
    user_prompt: str,
    user_name: str,
    user_email: str,
    lang: str,
    template_base64: str,
    max_decoded_template_bytes: int,
    slides_spec_override: Optional[List[dict]] = None,
    render_workers: int = 1,
) -> bytes:
    """Construit le fichier .pptx final à partir de la réponse, en appliquant le template fourni par Valve."""
    strings = _STRINGS[lang]
    subtitle = _format_subtitle(user_name, user_email, lang)
    slides_spec = slides_spec_override or _parse_response(
        response, chat_title, user_prompt, subtitle, strings
    )
    slides_spec = _sanitize_slide_specs(slides_spec, subtitle, strings)

    template_bytes = _decode_template_base64(
        template_base64, max_decoded_template_bytes
    )
    profile = _extract_template_profile(template_bytes)

    slide_files: List[Tuple[bytes, bytes, Dict[str, Any]]] = []
    workers = max(1, int(render_workers or 1))
    indexed_specs = list(enumerate(slides_spec, start=1))
    if workers > 1 and len(indexed_specs) > 1:
        # Slide XML generation is independent and profile is read-only here.
        # executor.map preserves input order, so slide numbering stays deterministic.
        from concurrent.futures import ThreadPoolExecutor

        worker_count = min(workers, len(indexed_specs), 16)
        with ThreadPoolExecutor(max_workers=worker_count) as executor:
            slide_files = list(
                executor.map(
                    lambda pair: _slide_xml_for_spec(pair[1], profile, pair[0]),
                    indexed_specs,
                )
            )
    else:
        for i, spec in indexed_specs:
            slide_files.append(_slide_xml_for_spec(spec, profile, i))
    slide_rids = _make_slide_rids(template_bytes, len(slide_files))

    out_buf = io.BytesIO()
    written = set()
    with zipfile.ZipFile(io.BytesIO(template_bytes), "r") as zin, zipfile.ZipFile(
        out_buf, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.namelist():
            # Remove any demo slides already present in the .potx/.pptx template.
            if item.startswith("ppt/slides/"):
                continue
            data = zin.read(item)
            if item == "ppt/presentation.xml":
                data = _patch_presentation_xml(data, slide_rids)
            elif item == "ppt/_rels/presentation.xml.rels":
                data = _patch_presentation_rels(data, slide_rids)
            elif item == "[Content_Types].xml":
                data = _patch_content_types(data, len(slide_files))
            if item not in written:
                zout.writestr(item, data)
                written.add(item)

        for i, (xml, rels, _layout) in enumerate(slide_files):
            zout.writestr(f"ppt/slides/slide{i + 1}.xml", xml)
            zout.writestr(f"ppt/slides/_rels/slide{i + 1}.xml.rels", rels)

    return out_buf.getvalue()


# ─── Helpers communs ──────────────────────────────────────────────────────────


def _resolve_token(__user__, __request__) -> str:
    if isinstance(__user__, dict):
        for key in ("token", "api_key"):
            val = __user__.get(key, "")
            if val:
                return str(val)
    if __request__ is not None:
        try:
            auth = __request__.headers.get("Authorization", "")
            if auth.startswith("Bearer "):
                return auth[len("Bearer ") :]
        except Exception:
            pass
    return ""


def _compact_slug(text: str, max_chars: int = 24) -> str:
    max_chars = max(0, min(80, int(max_chars or 0)))
    if max_chars <= 0:
        return ""
    return _ascii_slugify(
        text=text,
        max_chars=max_chars,
        fallback="deck",
        separator="-",
    )


def _compact_pptx_filename(
    *,
    subject: str,
    modified: bool,
    prefix: str,
    modified_prefix: str,
    include_subject: bool,
    subject_slug_chars: int,
    random_suffix_chars: int,
) -> str:
    """Build short filenames such as ppt-budget-3f2a.pptx or pptmod-3f2a.pptx."""
    base = str(modified_prefix if modified else prefix or "ppt").strip() or "ppt"
    base = _compact_slug(base, 18) or ("pptmod" if modified else "ppt")
    parts = [base]
    if include_subject:
        slug = _compact_slug(subject, subject_slug_chars)
        if slug:
            parts.append(slug)
    suffix_len = max(0, min(12, int(random_suffix_chars or 0)))
    if suffix_len:
        parts.append(uuid.uuid4().hex[:suffix_len])
    return "-".join(parts) + ".pptx"


# ─── OpenWebUI generated file cache / reusable real file reference ───────────

_PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
_DEFAULT_GENERATED_FILE_CACHE_DIR = (
    "/app/backend/data/uploads/.ava_generated_file_cache"
)


def _safe_cache_chat_id(chat_id: str) -> str:
    safe = re.sub(r"[^a-zA-Z0-9_.-]", "_", str(chat_id or "").strip())
    return safe or "unknown"


def _generated_file_cache_path(cache_dir: str, chat_id: str) -> str:
    return os.path.join(
        cache_dir or _DEFAULT_GENERATED_FILE_CACHE_DIR,
        f"{_safe_cache_chat_id(chat_id)}.json",
    )


def _resolve_chat_id(body: dict, __chat_id__=None) -> str:
    metadata = body.get("metadata") if isinstance(body, dict) else {}
    if not isinstance(metadata, dict):
        metadata = {}
    return (
        str(__chat_id__ or "").strip()
        or str(metadata.get("chat_id") or "").strip()
        or str(body.get("chat_id") or "").strip()
    )


def _extract_uploaded_file_id(uploaded: dict) -> str:
    if not isinstance(uploaded, dict):
        return ""
    for key in ("id", "file_id"):
        if uploaded.get(key):
            return str(uploaded[key]).strip()
    for parent_key in ("file", "data"):
        parent = uploaded.get(parent_key)
        if isinstance(parent, dict):
            for key in ("id", "file_id"):
                if parent.get(key):
                    return str(parent[key]).strip()
    return ""


def _make_openwebui_file_ref(
    *,
    uploaded: dict,
    filename: str,
    content_type: str,
    payload_bytes: bytes,
    source_text: str = "",
    user_id: str = "",
) -> dict:
    """Build a file reference compatible with OpenWebUI body.files/files events.

    For PPTX, the important part is the real OpenWebUI file id. data.content is
    optional and should not be treated as the authoritative deck representation.
    """
    uploaded = uploaded if isinstance(uploaded, dict) else {}
    uploaded_file = (
        uploaded.get("file") if isinstance(uploaded.get("file"), dict) else uploaded
    )
    meta = (
        uploaded_file.get("meta") if isinstance(uploaded_file.get("meta"), dict) else {}
    )
    data = (
        uploaded_file.get("data") if isinstance(uploaded_file.get("data"), dict) else {}
    )

    file_id = _extract_uploaded_file_id(uploaded)
    safe_filename = str(
        uploaded.get("filename")
        or uploaded_file.get("filename")
        or meta.get("name")
        or uploaded.get("name")
        or filename
    )
    size = int(meta.get("size") or uploaded.get("size") or len(payload_bytes))
    file_hash = str(meta.get("file_hash") or hashlib.sha256(payload_bytes).hexdigest())
    path = str(
        uploaded_file.get("path")
        or uploaded.get("path")
        or (f"/app/backend/data/uploads/{file_id}_{safe_filename}" if file_id else "")
    )
    created_at = (
        uploaded_file.get("created_at")
        or uploaded.get("created_at")
        or int(time.time())
    )
    updated_at = (
        uploaded_file.get("updated_at") or uploaded.get("updated_at") or created_at
    )

    merged_data = dict(data)
    merged_data["status"] = merged_data.get("status") or "completed"
    if source_text:
        merged_data["content"] = source_text

    file_record = dict(uploaded_file)
    file_record.update(
        {
            "id": file_id,
            "user_id": uploaded_file.get("user_id")
            or uploaded.get("user_id")
            or user_id,
            "hash": uploaded_file.get("hash"),
            "filename": safe_filename,
            "data": merged_data,
            "meta": {
                **meta,
                "name": meta.get("name") or safe_filename,
                "content_type": meta.get("content_type") or content_type,
                "size": size,
                "file_hash": file_hash,
                "data": meta.get("data") if isinstance(meta.get("data"), dict) else {},
            },
            "created_at": created_at,
            "updated_at": updated_at,
            "status": True,
            "path": path,
        }
    )

    return {
        "type": "file",
        "file": file_record,
        "id": file_id,
        "url": file_id,
        "name": safe_filename,
        "status": "uploaded",
        "size": size,
        "error": "",
        "itemId": uploaded.get("itemId") or str(uuid.uuid4()),
        "content_type": content_type,
        "source_text": source_text or "",
        "document_content": source_text or "",
        "slide_content": source_text or "",
    }


# ─── PowerPoint generator Tool ───────────────────────────────────────────────

# Additional UI strings used by the Tool wrapper.  The renderer/exporter helpers
# above are intentionally kept identical to the Action implementation where
# possible, so downstream PPTX/file-cache consumers see the same file_ref shape.
_TOOL_STRINGS = {
    "fr": {
        "status_collecting": "🧩 Je rassemble le contexte de conversation…",
        "status_generating_content": "🧠 Je génère le contenu des slides…",
        "status_planning": "🧭 Je construis le squelette global de la présentation…",
        "status_plan_ready": "🗺️ Plan prêt : {slides} slides, {batches} lot(s) de génération.",
        "status_generating_batch": "🧠 Je génère les slides {start}–{end} (lot {batch}/{count})…",
        "status_batch_retry": "🔁 Je corrige le lot {batch}/{count} (tentative {attempt})…",
        "status_reading_source": "📖 Je lis la structure du PowerPoint source…",
        "status_analyzing_source": "🔎 J’analyse la structure OOXML du PowerPoint source…",
        "status_planning_native": "🧭 Je prépare le plan global des modifications PowerPoint…",
        "status_native_plan_ready": "🧭 Plan prêt : {units} zone(s) de travail, stratégie {strategy}.",
        "status_native_edit_batch": "✏️ Je prépare les modifications PowerPoint… lot {current}/{total}",
        "status_native_edit_batch_done": "✏️ Lot {current}/{total} prêt ({operations} modification(s) cumulée(s)).",
        "status_applying_native_operations": "⚙️ J’applique {operations} modification(s) au PowerPoint original…",
        "status_validating_native": "🔐 Je vérifie l’intégrité du fichier PowerPoint modifié…",
        "status_rendering": "🎞️ Je construis le PowerPoint…",
        "status_uploading": "☁️ J'envoie le fichier…",
        "status_ready": "✅ Votre présentation PowerPoint est prête !",
        "status_no_token": "⚠️ Jeton d'authentification introuvable.",
        "status_llm_missing": "⚠️ Configuration LLM incomplète : renseignez llm_model et soit llm_api_key + llm_base_url, soit activez use_openwebui_chat_completions.",
        "status_fmt_error": "⚠️ Erreur lors de la génération : {error}",
        "status_upload_fail": "⚠️ Échec de l'envoi [HTTP {status}] : {snippet}",
        "download_label": "⬇ Télécharger **{filename}**",
    },
    "de": {
        "status_collecting": "🧩 Ich sammle den Gesprächskontext…",
        "status_generating_content": "🧠 Ich generiere den Folieninhalt…",
        "status_planning": "🧭 Ich erstelle das globale Präsentationsgerüst…",
        "status_plan_ready": "🗺️ Plan bereit: {slides} Folien, {batches} Generierungslos(e).",
        "status_generating_batch": "🧠 Ich generiere Folien {start}–{end} (Los {batch}/{count})…",
        "status_batch_retry": "🔁 Ich korrigiere Los {batch}/{count} (Versuch {attempt})…",
        "status_reading_source": "📖 Ich lese die Struktur der Quell-PowerPoint-Datei…",
        "status_analyzing_source": "🔎 Ich analysiere die OOXML-Struktur der Quell-PowerPoint-Datei…",
        "status_planning_native": "🧭 Ich erstelle den globalen PowerPoint-Änderungsplan…",
        "status_native_plan_ready": "🧭 Plan bereit: {units} Arbeitsbereich(e), Strategie {strategy}.",
        "status_native_edit_batch": "✏️ Ich plane die PowerPoint-Änderungen… Teil {current}/{total}",
        "status_native_edit_batch_done": "✏️ Teil {current}/{total} bereit ({operations} Änderung(en) insgesamt).",
        "status_applying_native_operations": "⚙️ Ich wende {operations} Änderung(en) auf die Original-PowerPoint-Datei an…",
        "status_validating_native": "🔐 Ich prüfe die Integrität der geänderten PowerPoint-Datei…",
        "status_rendering": "🎞️ Ich erstelle die PowerPoint-Datei…",
        "status_uploading": "☁️ Ich lade die Datei hoch…",
        "status_ready": "✅ Ihre PowerPoint-Präsentation ist bereit!",
        "status_no_token": "⚠️ Authentifizierungs-Token nicht gefunden.",
        "status_llm_missing": "⚠️ Unvollständige LLM-Konfiguration: llm_model und entweder llm_api_key + llm_base_url setzen oder use_openwebui_chat_completions aktivieren.",
        "status_fmt_error": "⚠️ Fehler bei der Erstellung: {error}",
        "status_upload_fail": "⚠️ Upload fehlgeschlagen [HTTP {status}]: {snippet}",
        "download_label": "⬇ Herunterladen **{filename}**",
    },
}


def _tool_string(lang: str, key: str) -> str:
    lang = lang if lang in _TOOL_STRINGS else _DEFAULT_LANGUAGE
    return _TOOL_STRINGS[lang].get(key) or _STRINGS[lang].get(key) or key


def _message_content_to_text(content: Any) -> str:
    """Best-effort extraction of text from OpenWebUI/OpenAI message content."""
    if content is None:
        return ""
    if isinstance(content, str):
        return content
    if isinstance(content, list):
        parts: List[str] = []
        for item in content:
            if isinstance(item, dict):
                if item.get("type") == "text" and item.get("text"):
                    parts.append(str(item.get("text") or ""))
                elif isinstance(item.get("content"), str):
                    parts.append(str(item.get("content") or ""))
            elif isinstance(item, str):
                parts.append(item)
        return "\n".join(p for p in parts if p.strip())
    if isinstance(content, dict):
        for key in ("text", "content", "value"):
            if isinstance(content.get(key), str):
                return str(content.get(key) or "")
    return str(content)


def _extract_messages_from_body_and_metadata(
    __body__: Optional[dict], __metadata__: Optional[dict]
) -> List[dict]:
    """Collect chat messages from reserved OpenWebUI arguments."""
    messages: List[dict] = []
    if isinstance(__body__, dict) and isinstance(__body__.get("messages"), list):
        messages.extend([m for m in __body__["messages"] if isinstance(m, dict)])
    # Some Native tool-call paths expose only the latest prompt in metadata.  Add
    # it if the body did not already contain a user turn.
    if isinstance(__metadata__, dict):
        user_prompt = str(__metadata__.get("user_prompt") or "").strip()
        if user_prompt and not any(m.get("role") == "user" for m in messages[-3:]):
            messages.append({"role": "user", "content": user_prompt})
        system_prompt = str(__metadata__.get("system_prompt") or "").strip()
        if system_prompt and not any(m.get("role") == "system" for m in messages[:2]):
            messages.insert(0, {"role": "system", "content": system_prompt})
    return messages


def _conversation_context_markdown(
    messages: List[dict], *, max_messages: int = 16, max_chars: int = 14000
) -> str:
    """Compact the conversation into LLM-readable markdown context."""
    if not messages:
        return ""
    relevant = messages[-max(1, int(max_messages or 16)) :]
    parts: List[str] = []
    for msg in relevant:
        role = str(msg.get("role") or "message").strip()
        # Skip tool result blobs unless they contain human-readable content.
        if role in {"tool", "function"}:
            continue
        text = _preprocess(_message_content_to_text(msg.get("content")))
        if not text:
            continue
        text = text[:2500].strip()
        parts.append(f"### {role}\n{text}")
    out = "\n\n".join(parts)
    max_chars = max(2000, int(max_chars or 14000))
    if len(out) > max_chars:
        out = "[… contexte tronqué …]\n" + out[-max_chars:]
    return out.strip()


def _normalise_optional_source_text(value: Any, max_chars: int) -> str:
    """Normalise an optional cross-format text source before sending it to the LLM."""
    text = str(value or "").strip()
    if not text:
        return ""
    limit = max(2000, int(max_chars or 30000))
    if len(text) > limit:
        return text[:limit].rstrip() + "\n… [optional source text truncated]"
    return text


def _metadata_chat_id(__metadata__: Optional[dict], __body__: Optional[dict]) -> str:
    if isinstance(__metadata__, dict) and __metadata__.get("chat_id"):
        return str(__metadata__.get("chat_id") or "").strip()
    if isinstance(__body__, dict):
        return _resolve_chat_id(__body__)
    return ""


def _openwebui_tool_message_id(__metadata__) -> str:
    """Return the current OpenWebUI message id when the tool context exposes it."""
    getter = getattr(__metadata__, "get", None)
    if not callable(getter):
        return ""
    for key in (
        "message_id",
        "assistant_message_id",
        "assistantMessageId",
        "messageId",
    ):
        value = str(getter(key) or "").strip()
        if value:
            return value
    return ""


# Weak values: a lock disappears once no coroutine holds it (no unbounded growth).
_CHAT_FILE_PERSIST_LOCKS: (
    "weakref.WeakValueDictionary[tuple[str, str], asyncio.Lock]"
) = weakref.WeakValueDictionary()


def _chat_file_persist_lock(chat_id: str, message_id: str) -> asyncio.Lock:
    key = (str(chat_id or "").strip(), str(message_id or "").strip())
    lock = _CHAT_FILE_PERSIST_LOCKS.get(key)
    if lock is None:
        lock = asyncio.Lock()
        _CHAT_FILE_PERSIST_LOCKS[key] = lock
    return lock


async def _persist_openwebui_chat_file(
    *,
    chat_id: str,
    file_id: str,
    file_ref: dict,
    user_id: str,
    message_id: str = "",
    __metadata__=None,
    __files__=None,
) -> list[dict]:
    """Expose and durably attach a generated file, returning cumulative message files.

    OpenWebUI file-display events can replace the assistant message ``files`` list.
    Persistence is therefore serialized per chat/message, and callers should emit the
    complete returned list rather than only the newest generated file.
    """

    def _ref_id(item) -> str:
        if not isinstance(item, dict):
            return ""
        for key in ("id", "file_id"):
            value = str(item.get(key) or "").strip()
            if value:
                return value
        nested = item.get("file")
        if isinstance(nested, dict):
            for key in ("id", "file_id"):
                value = str(nested.get(key) or "").strip()
                if value:
                    return value
        value = str(item.get("url") or "").strip()
        if value and not value.startswith(("http://", "https://", "data:")):
            if value.startswith("/api/v1/files/") and value.endswith("/content"):
                parts = value.split("/")
                if len(parts) >= 6:
                    return str(parts[-2] or "").strip()
            return value
        return ""

    def _append_unique(target, ref: dict, fid: str) -> bool:
        if not isinstance(target, list):
            return False
        if any(_ref_id(item) == fid for item in target):
            return False
        target.append(dict(ref))
        return True

    chat_id = str(chat_id or "").strip()
    file_id = str(file_id or "").strip()
    user_id = str(user_id or "").strip()
    resolved_message_id = str(
        message_id or _openwebui_tool_message_id(__metadata__) or ""
    ).strip()

    if not file_id:
        raise RuntimeError("Cannot persist generated file: file_id is empty.")
    if not isinstance(file_ref, dict):
        raise RuntimeError("Cannot persist generated file: file_ref is unavailable.")

    normalized_ref = dict(file_ref)
    normalized_ref["type"] = "file"
    normalized_ref["id"] = file_id
    normalized_ref.setdefault("url", file_id)

    # Same-turn visibility for OpenWebUI chat-file tools.
    _append_unique(__files__, normalized_ref, file_id)
    if isinstance(__metadata__, dict):
        metadata_files = __metadata__.get("files")
        if not isinstance(metadata_files, list):
            metadata_files = []
            __metadata__["files"] = metadata_files
        _append_unique(metadata_files, normalized_ref, file_id)

    # Temporary/local/channel conversations have no durable Chat row.
    if not chat_id or chat_id.startswith(("temporary:", "local:", "channel:")):
        return [normalized_ref]
    if not user_id:
        raise RuntimeError(
            "Cannot persist generated file: OpenWebUI user_id is unavailable."
        )

    try:
        from open_webui.models.chats import Chats
        from open_webui.models.files import Files
        from open_webui.models.users import Users
        from open_webui.utils.access_control.files import has_access_to_file
    except Exception as exc:
        raise RuntimeError(
            "OpenWebUI chat-file persistence API is unavailable in this runtime."
        ) from exc

    user = await Users.get_user_by_id(user_id)
    if user is None:
        raise RuntimeError(
            "Cannot persist generated file: OpenWebUI user was not found."
        )

    has_chat_access = getattr(Chats, "has_chat_access", None)
    if not callable(has_chat_access):
        raise RuntimeError("OpenWebUI chat write-access check is unavailable.")
    if not await has_chat_access(chat_id, user, permission="write"):
        raise PermissionError(
            "Current user is not allowed to attach generated files to this chat."
        )

    file_model = await Files.get_file_by_id(file_id)
    if file_model is None:
        raise RuntimeError(
            "Cannot persist generated file: uploaded file was not found."
        )
    file_access = bool(
        str(getattr(file_model, "user_id", "") or "") == user_id
        or str(getattr(user, "role", "") or "") == "admin"
    )
    if not file_access:
        file_access = bool(await has_access_to_file(file_id, "read", user))
    if not file_access:
        raise PermissionError(
            "Current user is not allowed to read the generated OpenWebUI file."
        )

    cumulative_files: list[dict] = []
    async with _chat_file_persist_lock(chat_id, resolved_message_id):
        # Normalized relation used by OpenWebUI for file/chat access and sharing.
        insert_chat_files = getattr(Chats, "insert_chat_files", None)
        if not callable(insert_chat_files):
            raise RuntimeError("OpenWebUI chat-file persistence API is unavailable.")
        persisted_relation = await insert_chat_files(
            chat_id=chat_id,
            message_id=resolved_message_id or None,
            file_ids=[file_id],
            user_id=user_id,
        )
        relation_verified = bool(
            persisted_relation
            and any(
                str(getattr(item, "file_id", "") or "") == file_id
                for item in persisted_relation
            )
        )
        if not relation_verified and resolved_message_id:
            get_message_relations = getattr(
                Chats, "get_chat_files_by_chat_id_and_message_id", None
            )
            if callable(get_message_relations):
                existing_relations = await get_message_relations(
                    chat_id, resolved_message_id
                )
                relation_verified = any(
                    str(getattr(item, "file_id", "") or "") == file_id
                    for item in existing_relations
                )
        if not relation_verified:
            raise RuntimeError(
                "OpenWebUI did not create or verify the persistent chat_file association."
            )

        # Persist the complete assistant-message file list.
        if resolved_message_id:
            get_message = getattr(Chats, "get_message_by_id_and_message_id", None)
            add_message_files = getattr(
                Chats, "add_message_files_by_id_and_message_id", None
            )
            if not callable(get_message) or not callable(add_message_files):
                raise RuntimeError(
                    "OpenWebUI message-file persistence API is unavailable."
                )
            message = await get_message(chat_id, resolved_message_id)
            if not isinstance(message, dict) or not message:
                raise RuntimeError(
                    "Cannot persist generated file: current assistant message was not found."
                )
            message_files = message.get("files")
            if not isinstance(message_files, list):
                message_files = []
            if any(_ref_id(item) == file_id for item in message_files):
                cumulative_files = list(message_files)
            else:
                saved_message_files = await add_message_files(
                    chat_id, resolved_message_id, [normalized_ref]
                )
                if isinstance(saved_message_files, list):
                    cumulative_files = list(saved_message_files)
                else:
                    refreshed = await get_message(chat_id, resolved_message_id)
                    refreshed_files = (
                        refreshed.get("files") if isinstance(refreshed, dict) else None
                    )
                    if isinstance(refreshed_files, list):
                        cumulative_files = list(refreshed_files)
                if not any(_ref_id(item) == file_id for item in cumulative_files):
                    raise RuntimeError(
                        "OpenWebUI did not persist the generated file on the assistant message."
                    )

        # Persist the complete chat-level attachment set for later turns/reloads.
        get_chat = getattr(Chats, "get_chat_by_id", None)
        update_chat = getattr(Chats, "update_chat_by_id", None)
        if not callable(get_chat) or not callable(update_chat):
            raise RuntimeError("OpenWebUI chat persistence API is unavailable.")
        chat = await get_chat(chat_id)
        if chat is None:
            raise RuntimeError("Cannot persist generated file: chat was not found.")
        chat_payload = getattr(chat, "chat", None)
        chat_payload = chat_payload if isinstance(chat_payload, dict) else {}
        stored_files = chat_payload.get("files")
        merged_files = list(stored_files) if isinstance(stored_files, list) else []
        changed = _append_unique(merged_files, normalized_ref, file_id)
        if changed:
            updated_chat = await update_chat(
                chat_id, {"files": merged_files}, touch=False
            )
            if updated_chat is None:
                raise RuntimeError(
                    "OpenWebUI did not persist the generated file in chat.files."
                )

    return cumulative_files or [normalized_ref]


def _resolve_internal_openwebui_base_url(configured: str) -> str:
    """URL interne utilisée par le Tool pour appeler l'API OpenWebUI."""
    configured = str(configured or "").strip().rstrip("/")
    return configured or "http://localhost:8080"


async def _lookup_chat_title(
    *, base_url: str, token: str, chat_id: str, timeout_seconds: int = 10
) -> str:
    if not chat_id or not _is_safe_id(chat_id):
        return ""
    try:
        async with aiohttp.ClientSession(
            timeout=aiohttp.ClientTimeout(total=float(timeout_seconds or 10))
        ) as session:
            async with session.get(
                f"{base_url}/api/v1/chats/{quote(chat_id, safe='')}",
                headers={"Authorization": f"Bearer {token}"},
            ) as resp:
                if resp.status == 200:
                    data = await resp.json()
                    return str(data.get("title") or "").strip()
    except Exception as exc:
        log.warning("Chat title lookup failed: %s", exc)
    return ""


def _filename_from_content_disposition(value: str) -> str:
    """Best-effort filename extraction from a Content-Disposition header."""
    value = str(value or "")
    m = re.search(r"filename\*=UTF-8''([^;]+)", value, flags=re.I)
    if m:
        try:
            return unquote(m.group(1)).strip().strip('"')
        except Exception:
            return m.group(1).strip().strip('"')
    m = re.search(r'filename="?([^";]+)"?', value, flags=re.I)
    return m.group(1).strip() if m else ""


async def _download_openwebui_file_content(
    *,
    base_url: str,
    token: str,
    file_id: str,
    timeout_seconds: int = 45,
    max_bytes: int = 80 * 1024 * 1024,
) -> Tuple[bytes, str, int, str]:
    """Download an OpenWebUI file by file_id using the same content route used for generated files."""
    fid = str(file_id or "").strip()
    if not fid:
        return b"", "", 0, "source file_id is empty"
    if not _is_safe_id(fid):
        return b"", "", 0, "source file_id has an invalid format"
    fid = quote(fid, safe="")
    raw_response = ""
    status = 0
    filename = ""
    async with aiohttp.ClientSession(
        timeout=aiohttp.ClientTimeout(total=float(timeout_seconds or 45))
    ) as session:
        # The first route is the canonical OpenWebUI file-content URL.  The second
        # keeps compatibility with deployments that normalize a trailing slash.
        for url in (
            f"{base_url}/api/v1/files/{fid}/content",
            f"{base_url}/api/v1/files/{fid}/content/",
        ):
            async with session.get(
                url,
                headers={"Authorization": f"Bearer {token}", "Accept": "*/*"},
            ) as resp:
                status = int(resp.status)
                if status == 200:
                    data = await _read_capped(resp, max_bytes)
                    filename = _filename_from_content_disposition(
                        resp.headers.get("Content-Disposition", "")
                    )
                    return data, filename, status, ""
                raw_response = (await resp.text())[:2000]
                log.warning("Source download HTTP %s for file %s", status, fid)
    return b"", filename, status, raw_response


def _normalise_pptx_part_path(base_part: str, target: str) -> str:
    """Resolve an OPC relationship target into a pptx zip path."""
    target = str(target or "").split("#", 1)[0]
    if not target:
        return ""
    if target.startswith("/"):
        return target.lstrip("/")
    base_dir = os.path.dirname(base_part)
    return os.path.normpath(os.path.join(base_dir, target)).replace("\\", "/")


def _relationship_targets(
    z: zipfile.ZipFile, rels_path: str
) -> Dict[str, Tuple[str, str]]:
    """Return {rId: (relationship_type, normalized_target)} for a rels part."""
    out: Dict[str, Tuple[str, str]] = {}
    if rels_path not in z.namelist():
        return out
    try:
        root = ET.fromstring(z.read(rels_path))
        # Source part is inferred from the rels path: ppt/slides/_rels/slide1.xml.rels
        # -> ppt/slides/slide1.xml
        source_part = rels_path.replace("/_rels/", "/").replace(".rels", "")
        for rel in root:
            rid = str(rel.get("Id") or "")
            typ = str(rel.get("Type") or "")
            target = _normalise_pptx_part_path(
                source_part, str(rel.get("Target") or "")
            )
            if rid:
                out[rid] = (typ, target)
    except Exception as exc:
        log.warning("Could not parse relationships %s: %s", rels_path, exc)
    return out


def _ordered_slide_paths_from_pptx(z: zipfile.ZipFile) -> List[str]:
    """Read slide order from ppt/presentation.xml instead of relying on filename sort."""
    names = set(z.namelist())
    if "ppt/presentation.xml" not in names:
        return []
    try:
        pres_root = ET.fromstring(z.read("ppt/presentation.xml"))
        pres_rels = _relationship_targets(z, "ppt/_rels/presentation.xml.rels")
        slide_paths: List[str] = []
        for sld_id in pres_root.findall(".//p:sldIdLst/p:sldId", _NS):
            rid = sld_id.get(_r("id"))
            rel_type, target = pres_rels.get(str(rid), ("", ""))
            if rel_type == _REL_SLIDE and target in names:
                slide_paths.append(target)
        if slide_paths:
            return slide_paths
    except Exception as exc:
        log.warning("Could not read slide order: %s", exc)
    return sorted(
        [n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)],
        key=lambda n: int(re.search(r"slide(\d+)\.xml$", n).group(1)),
    )


def _texts_from_shape(sp: ET.Element) -> List[str]:
    """Return visible paragraph text from a shape, one item per non-empty paragraph."""
    out: List[str] = []
    for p_el in sp.findall(".//a:p", _NS):
        chunks: List[str] = []
        for t in p_el.findall(".//a:t", _NS):
            if t.text:
                chunks.append(str(t.text))
        text = "".join(chunks).strip()
        if text:
            out.append(re.sub(r"\s+", " ", text))
    return out


def _extract_pptx_structure(
    pptx_bytes: bytes,
    *,
    max_slides: int = 80,
    max_chars_per_slide: int = 2500,
) -> Dict[str, Any]:
    """Extract a compact, LLM-readable outline from a PPTX without external deps.

    This deliberately extracts structure and visible text, not binary images. It
    also records each slide's layout name and picture/table counts so the LLM can
    make modification decisions with awareness of the original deck shape.
    """
    if not pptx_bytes or not pptx_bytes.startswith(b"PK"):
        raise ValueError("The source file is not a PPTX/ZIP payload.")
    if not zipfile.is_zipfile(io.BytesIO(pptx_bytes)):
        raise ValueError("The source file is not a valid PowerPoint ZIP.")

    with zipfile.ZipFile(io.BytesIO(pptx_bytes), "r") as z:
        names = set(z.namelist())
        if "ppt/presentation.xml" not in names:
            raise ValueError("The source PowerPoint is missing ppt/presentation.xml.")
        slide_paths = _ordered_slide_paths_from_pptx(z)
        slides: List[dict] = []
        for idx, slide_path in enumerate(
            slide_paths[: max(1, int(max_slides or 80))], start=1
        ):
            try:
                root = ET.fromstring(z.read(slide_path))
            except Exception as exc:
                slides.append({"number": idx, "path": slide_path, "error": str(exc)})
                continue

            rels_path = os.path.join(
                os.path.dirname(slide_path),
                "_rels",
                os.path.basename(slide_path) + ".rels",
            ).replace("\\", "/")
            rels = _relationship_targets(z, rels_path)
            layout_name = ""
            layout_path = ""
            for rel_type, target in rels.values():
                if rel_type == _REL_SLIDE_LAYOUT and target in names:
                    layout_path = target
                    try:
                        layout_root = ET.fromstring(z.read(target))
                        c_sld = layout_root.find("p:cSld", _NS)
                        layout_name = str(
                            (c_sld.get("name") if c_sld is not None else "")
                            or Path(target).stem
                        )
                    except Exception:
                        layout_name = Path(target).stem
                    break

            title = ""
            body_items: List[str] = []
            shape_summaries: List[dict] = []
            for sp in root.findall(".//p:sp", _NS):
                ph = sp.find("./p:nvSpPr/p:nvPr/p:ph", _NS)
                c_nv_pr = sp.find("./p:nvSpPr/p:cNvPr", _NS)
                name = str((c_nv_pr.get("name") if c_nv_pr is not None else "") or "")
                ph_type = str((ph.get("type") if ph is not None else "") or "")
                role = _placeholder_role(ph_type, name)
                texts = _texts_from_shape(sp)
                if not texts:
                    continue
                joined = "\n".join(texts).strip()
                shape_summaries.append(
                    {"role": role, "name": name, "text": joined[:1200]}
                )
                if role == "title" and not title:
                    title = texts[0]
                    body_items.extend(texts[1:])
                elif role not in {"slide_number", "footer"}:
                    body_items.extend(texts)

            if not title:
                # Fallback: use first non-footer text line as the title.
                for shape in shape_summaries:
                    if shape.get("role") not in {"slide_number", "footer"}:
                        first = str(shape.get("text") or "").splitlines()[0].strip()
                        if first:
                            title = first
                            break
            clean_body: List[str] = []
            for item in body_items:
                item = _strip_inline(str(item or "")).strip()
                if not item or item == title or _looks_like_slide_number_marker(item):
                    continue
                clean_body.append(item)
            body_text = "\n".join(clean_body)
            if len(body_text) > int(max_chars_per_slide or 2500):
                body_text = body_text[: int(max_chars_per_slide or 2500)].rstrip() + "…"
            slides.append(
                {
                    "number": idx,
                    "path": slide_path,
                    "layout": layout_name,
                    "layout_path": layout_path,
                    "title": _strip_inline(title) or f"Slide {idx}",
                    "text": body_text,
                    "picture_count": len(root.findall(".//p:pic", _NS)),
                    "table_count": len(root.findall(".//a:tbl", _NS)),
                    "chart_count": sum(
                        1
                        for _ in root.findall(
                            ".//c:chart",
                            {
                                "c": "http://schemas.openxmlformats.org/drawingml/2006/chart"
                            },
                        )
                    ),
                    "shape_count": len(root.findall(".//p:sp", _NS)),
                }
            )

        return {
            "slide_count": len(slide_paths),
            "extracted_slide_count": len(slides),
            "slides": slides,
        }


def _pptx_structure_to_markdown(
    structure: Dict[str, Any], *, max_chars: int = 18000
) -> str:
    """Render extracted PPTX structure as compact markdown for the LLM and cache."""
    slides = structure.get("slides") if isinstance(structure, dict) else []
    if not isinstance(slides, list):
        return ""
    lines = [
        f"Source PowerPoint: {structure.get('slide_count', len(slides))} slides "
        f"({structure.get('extracted_slide_count', len(slides))} extracted)."
    ]
    for slide in slides:
        title = _strip_inline(
            str(slide.get("title") or f"Slide {slide.get('number', '')}")
        )
        layout = str(slide.get("layout") or "").strip()
        counts = []
        if int(slide.get("picture_count") or 0):
            counts.append(f"{int(slide.get('picture_count') or 0)} image(s)")
        if int(slide.get("table_count") or 0):
            counts.append(f"{int(slide.get('table_count') or 0)} table(s)")
        if int(slide.get("chart_count") or 0):
            counts.append(f"{int(slide.get('chart_count') or 0)} chart(s)")
        meta = []
        if layout:
            meta.append(f"layout: {layout}")
        if counts:
            meta.append(", ".join(counts))
        suffix = f" ({'; '.join(meta)})" if meta else ""
        lines.append(f"\n## Source slide {slide.get('number')}: {title}{suffix}")
        body = str(slide.get("text") or "").strip()
        if body:
            for item in body.splitlines():
                item = item.strip()
                if item:
                    lines.append(f"- {item}")
    out = "\n".join(lines).strip()
    max_chars = max(4000, int(max_chars or 18000))
    if len(out) > max_chars:
        out = out[:max_chars].rstrip() + "\n… [source presentation structure truncated]"
    return out


def _slides_to_markdown(slides: List[dict]) -> str:
    """Expose generated slide content as stable markdown for later turns/tools."""
    lines: List[str] = []
    visible_slide_no = 0
    for spec in slides or []:
        kind = str(spec.get("kind") or "content")
        title = _strip_inline(str(spec.get("title") or "")) or "Slide"
        if kind == "section":
            lines.append(f"## Section — {title}")
            continue
        visible_slide_no += 1
        lines.append(f"## Slide {visible_slide_no}: {title}")
        subtitle = _strip_inline(str(spec.get("subtitle") or ""))
        if subtitle:
            lines.append(f"_{subtitle}_")
        for lvl, text, style in spec.get("paragraphs") or []:
            clean = _strip_inline(str(text or ""))
            if not clean:
                continue
            indent = "  " * max(0, min(int(lvl or 0), 3))
            if style == "strong":
                lines.append(f"{indent}- **{clean}**")
            elif style == "plain":
                lines.append(f"{indent}{clean}")
            else:
                lines.append(f"{indent}- {clean}")
        visual = _strip_inline(str(spec.get("visual_suggestion") or ""))
        if visual:
            lines.append(f"_Visuel suggéré_: {visual}")
        lines.append("")
    return "\n".join(lines).strip()


def _slides_to_cache_json(slides: List[dict]) -> List[dict]:
    """Convert tuple paragraph structures into JSON-safe slide specs."""
    safe: List[dict] = []
    for spec in slides or []:
        row = dict(spec)
        row["paragraphs"] = [
            {
                "level": int(lvl or 0),
                "text": str(text or ""),
                "style": str(style or "bullet"),
            }
            for lvl, text, style in (spec.get("paragraphs") or [])
        ]
        safe.append(row)
    return safe


def _extract_raw_slides(payload: Any) -> List[dict]:
    if isinstance(payload, dict):
        raw = payload.get("slides") or payload.get("diapositives") or []
    elif isinstance(payload, list):
        raw = payload
    else:
        raw = []
    return (
        [dict(x) for x in raw if isinstance(x, dict)] if isinstance(raw, list) else []
    )


def _visual_priority_value(raw: Any, default: int = 0) -> int:
    try:
        value = int(raw)
    except Exception:
        value = int(default or 0)
    return max(0, min(3, value))


def _apply_visual_policy_to_llm_payload(
    payload: Any,
    *,
    min_priority: int = 2,
    max_visual_fraction: float = 0.30,
    min_gap_slides: int = 2,
    debug: bool = False,
) -> Any:
    """Keep useful visuals while spreading them across the whole narrative.

    Priority 0/1 visuals are removed. Priority 3 visuals are always retained.
    Priority 2 visuals fill the remaining global budget, selected with a deterministic
    farthest-point strategy that favours uncovered sections and avoids visual clusters.
    """
    if isinstance(payload, dict):
        out: Any = copy.deepcopy(payload)
        slides = out.get("slides") or out.get("diapositives") or []
    elif isinstance(payload, list):
        out = copy.deepcopy(payload)
        slides = out
    else:
        return payload
    if not isinstance(slides, list):
        return out

    min_priority = max(0, min(3, int(min_priority or 0)))
    try:
        fraction = float(max_visual_fraction)
    except Exception:
        fraction = 0.30
    fraction = max(0.0, min(1.0, fraction))
    gap = max(0, min(12, int(min_gap_slides or 0)))

    # (index, priority, section_id)
    candidates: List[Tuple[int, int, str]] = []
    eligible_count = 0
    for idx, slide in enumerate(slides):
        if not isinstance(slide, dict):
            continue
        kind = str(slide.get("kind") or slide.get("type") or "content").strip().lower()
        visual = _strip_inline(
            slide.get("visual_suggestion")
            or slide.get("visual_prompt")
            or slide.get("image_placeholder")
            or slide.get("image_prompt")
            or ""
        )
        if kind not in {"section", "divider", "intercalaire"}:
            eligible_count += 1
        default_priority = (
            2
            if visual
            and kind
            in {"content_visual", "visual", "image", "title_visual", "title-visual"}
            else 0
        )
        priority = _visual_priority_value(
            slide.get("visual_priority"), default_priority
        )
        slide["visual_priority"] = priority
        section_id = str(
            slide.get("plan_section_id")
            or slide.get("section_id")
            or slide.get("section")
            or ""
        ).strip()
        if visual and priority >= min_priority:
            candidates.append((idx, priority, section_id))

    cap = max(0, int(round(eligible_count * fraction)))
    must_keep = {idx for idx, prio, _ in candidates if prio >= 3}
    optional = [(idx, prio, sec) for idx, prio, sec in candidates if prio < 3]
    remaining = max(0, cap - len(must_keep))
    keep = set(must_keep)
    selected_sections = {sec for idx, _prio, sec in candidates if idx in keep and sec}

    # Choose optional visuals across the full deck instead of taking the first N.
    # Virtual anchors at both deck edges make the first choice favour the middle;
    # subsequent choices naturally fill the largest uncovered gaps.
    pool = list(optional)
    deck_len = max(1, len(slides))
    while remaining > 0 and pool:
        spaced = [
            item for item in pool if all(abs(item[0] - chosen) > gap for chosen in keep)
        ]
        choices = spaced or pool

        def candidate_score(item: Tuple[int, int, str]) -> Tuple[int, int, int, int]:
            idx, prio, sec = item
            anchors = list(keep) + [-1, deck_len]
            distance = min(abs(idx - anchor) for anchor in anchors)
            new_section = 1 if sec and sec not in selected_sections else 0
            # Priority first, then section coverage, then spatial spread. The final
            # term slightly favours later slides in exact ties to avoid front-loading.
            return (prio, new_section, distance, idx)

        chosen = max(choices, key=candidate_score)
        keep.add(chosen[0])
        if chosen[2]:
            selected_sections.add(chosen[2])
        pool.remove(chosen)
        remaining -= 1

    for idx, slide in enumerate(slides):
        if not isinstance(slide, dict):
            continue
        visual = _strip_inline(
            slide.get("visual_suggestion")
            or slide.get("visual_prompt")
            or slide.get("image_placeholder")
            or slide.get("image_prompt")
            or ""
        )
        if not visual or idx in keep:
            continue
        for key in (
            "visual_suggestion",
            "visual_prompt",
            "image_placeholder",
            "image_prompt",
        ):
            if key in slide:
                slide[key] = ""
        kind = str(slide.get("kind") or slide.get("type") or "content").strip().lower()
        if kind in {"content_visual", "visual", "image"}:
            slide["kind"] = "content"
            slide["type"] = "content"
        elif kind in {"title_visual", "title-visual"}:
            slide["kind"] = "title"
            slide["type"] = "title"
        if str(slide.get("layout_variant") or "").startswith("image_"):
            slide["layout_variant"] = "full"

    _pptx_debug(
        debug,
        "visual_policy",
        slide_count=len(slides),
        eligible_count=eligible_count,
        candidate_count=len(candidates),
        cap=cap,
        kept_slide_numbers=[idx + 1 for idx in sorted(keep)],
        min_gap_slides=gap,
        max_visual_fraction=fraction,
    )
    return out


def _default_rolling_memory() -> Dict[str, Any]:
    return {
        "covered_topics": [],
        "key_facts": [],
        "open_threads": [],
        "resolved_threads": [],
        "avoid_repeating": [],
        "terminology": [],
        "narrative_position": "",
    }


def _compact_rolling_memory(memory: Any, max_chars: int = 6000) -> Dict[str, Any]:
    """Bound rolling narrative state while preserving open callbacks."""
    out = _default_rolling_memory()
    if not isinstance(memory, dict):
        return out
    list_limits = {
        "covered_topics": 24,
        "key_facts": 28,
        "open_threads": 28,
        "resolved_threads": 16,
        "avoid_repeating": 24,
        "terminology": 20,
    }
    for key, limit in list_limits.items():
        value = memory.get(key)
        items: List[str] = []
        if isinstance(value, list):
            for item in value:
                if isinstance(item, dict):
                    text = json.dumps(item, ensure_ascii=False, separators=(",", ":"))
                else:
                    text = str(item or "").strip()
                if text and text not in items:
                    items.append(text[:420])
        elif value:
            items = [str(value)[:420]]
        # For open threads, preserve oldest unresolved promises; for other state,
        # recent information is more useful.
        out[key] = items[:limit] if key == "open_threads" else items[-limit:]
    out["narrative_position"] = str(memory.get("narrative_position") or "").strip()[
        :900
    ]

    limit_chars = max(1200, int(max_chars or 6000))
    while len(json.dumps(out, ensure_ascii=False)) > limit_chars:
        shrunk = False
        for key in (
            "covered_topics",
            "resolved_threads",
            "avoid_repeating",
            "key_facts",
            "terminology",
        ):
            if len(out.get(key) or []) > 4:
                out[key] = out[key][1:]
                shrunk = True
                break
        if not shrunk:
            if len(out.get("open_threads") or []) > 6:
                out["open_threads"] = out["open_threads"][:-1]
                shrunk = True
            elif len(out["narrative_position"]) > 300:
                out["narrative_position"] = out["narrative_position"][:300]
                shrunk = True
        if not shrunk:
            break
    return out


def _coerce_deck_plan(payload: Any, subject: str, max_slides: int) -> Dict[str, Any]:
    """Validate a stable global outline used as the immutable deck contract."""
    if not isinstance(payload, dict):
        return {}
    raw_slides = payload.get("slides") or []
    if not isinstance(raw_slides, list) or not raw_slides:
        return {}
    limit = max(1, int(max_slides or 40))
    slides: List[dict] = []
    seen_ids: set = set()
    for i, raw in enumerate(raw_slides[:limit], start=1):
        if not isinstance(raw, dict):
            continue
        sid = (
            re.sub(r"[^A-Za-z0-9_.-]", "_", str(raw.get("id") or f"S{i:03d}"))
            or f"S{i:03d}"
        )
        if sid in seen_ids:
            sid = f"S{i:03d}"
        seen_ids.add(sid)
        section_id = (
            re.sub(r"[^A-Za-z0-9_.-]", "_", str(raw.get("section_id") or "SEC01"))
            or "SEC01"
        )
        title = _strip_inline(str(raw.get("title") or "")).strip() or f"Slide {i}"
        objective = _strip_inline(
            str(raw.get("objective") or raw.get("purpose") or "")
        ).strip()
        kind_hint = (
            str(raw.get("kind_hint") or raw.get("kind") or "content").strip().lower()
        )
        visual_priority = _visual_priority_value(raw.get("visual_priority"), 0)
        slides.append(
            {
                "index": i,
                "id": sid,
                "section_id": section_id,
                "title": title[:180],
                "objective": objective[:700],
                "kind_hint": kind_hint,
                "visual_priority": visual_priority,
                "visual_intent": _strip_inline(str(raw.get("visual_intent") or ""))[
                    :400
                ],
                "callbacks": (
                    raw.get("callbacks")
                    if isinstance(raw.get("callbacks"), list)
                    else []
                ),
            }
        )
    if not slides:
        return {}

    raw_sections = payload.get("sections") or []
    sections: List[dict] = []
    if isinstance(raw_sections, list):
        for i, raw in enumerate(raw_sections, start=1):
            if not isinstance(raw, dict):
                continue
            section_id = (
                re.sub(r"[^A-Za-z0-9_.-]", "_", str(raw.get("id") or f"SEC{i:02d}"))
                or f"SEC{i:02d}"
            )
            indices = [x["index"] for x in slides if x["section_id"] == section_id]
            sections.append(
                {
                    "id": section_id,
                    "title": _strip_inline(str(raw.get("title") or section_id))[:180],
                    "objective": _strip_inline(str(raw.get("objective") or ""))[:700],
                    "start_slide": (
                        min(indices) if indices else int(raw.get("start_slide") or 0)
                    ),
                    "end_slide": (
                        max(indices) if indices else int(raw.get("end_slide") or 0)
                    ),
                }
            )
    if not sections:
        ordered: List[str] = []
        for slide in slides:
            if slide["section_id"] not in ordered:
                ordered.append(slide["section_id"])
        for sid in ordered:
            indices = [x["index"] for x in slides if x["section_id"] == sid]
            sections.append(
                {
                    "id": sid,
                    "title": sid,
                    "objective": "",
                    "start_slide": min(indices),
                    "end_slide": max(indices),
                }
            )
    return {
        "deck_title": _strip_inline(
            str(payload.get("deck_title") or subject or "Presentation")
        )[:220],
        "deck_objective": _strip_inline(str(payload.get("deck_objective") or ""))[
            :1200
        ],
        "sections": sections,
        "slides": slides,
    }


def _deck_plan_context_for_batch(
    plan: Dict[str, Any], start_index: int, end_index: int, max_chars: int = 30000
) -> str:
    """Stable global outline + detailed current batch, without past slide bodies."""
    slides = list(plan.get("slides") or [])
    global_outline = [
        {
            "index": s.get("index"),
            "id": s.get("id"),
            "section_id": s.get("section_id"),
            "title": str(s.get("title") or "")[:120],
        }
        for s in slides
    ]
    current = [
        s
        for s in slides
        if int(s.get("index") or 0) >= int(start_index)
        and int(s.get("index") or 0) <= int(end_index)
    ]
    context = {
        "deck_title": plan.get("deck_title"),
        "deck_objective": plan.get("deck_objective"),
        "sections": plan.get("sections") or [],
        "global_slide_outline": global_outline,
        "current_batch_plan": current,
    }
    text = json.dumps(context, ensure_ascii=False, separators=(",", ":"))
    limit = max(8000, int(max_chars or 30000))
    if len(text) <= limit:
        return text
    # Keep every slide in the outline even when compacting; only reduce title detail.
    context["global_slide_outline"] = [
        {
            "index": s.get("index"),
            "id": s.get("id"),
            "section_id": s.get("section_id"),
            "title": str(s.get("title") or "")[:70],
        }
        for s in slides
    ]
    for section in context.get("sections") or []:
        if isinstance(section, dict):
            section["objective"] = str(section.get("objective") or "")[:240]
    compact = json.dumps(context, ensure_ascii=False, separators=(",", ":"))
    if len(compact) <= limit:
        return compact
    # Last compacting pass: preserve the complete slide/section map and valid JSON.
    # The limit is intentionally soft because cutting JSON would make the batch fail.
    context["deck_objective"] = str(context.get("deck_objective") or "")[:300]
    context["sections"] = [
        {
            "id": sec.get("id"),
            "title": str(sec.get("title") or "")[:90],
            "start_slide": sec.get("start_slide"),
            "end_slide": sec.get("end_slide"),
        }
        for sec in (context.get("sections") or [])
        if isinstance(sec, dict)
    ]
    context["global_slide_outline"] = [
        {
            "index": s.get("index"),
            "id": s.get("id"),
            "section_id": s.get("section_id"),
            "title": str(s.get("title") or "")[:48],
        }
        for s in slides
    ]
    context["current_batch_plan"] = [
        {
            "index": s.get("index"),
            "id": s.get("id"),
            "section_id": s.get("section_id"),
            "title": str(s.get("title") or "")[:120],
            "objective": str(s.get("objective") or "")[:360],
            "kind_hint": s.get("kind_hint"),
            "visual_priority": s.get("visual_priority"),
            "visual_intent": str(s.get("visual_intent") or "")[:180],
            "callbacks": list(s.get("callbacks") or [])[:6],
        }
        for s in current
    ]
    return json.dumps(context, ensure_ascii=False, separators=(",", ":"))


def _recent_slides_context(slides: List[dict], limit: int = 2) -> List[dict]:
    out: List[dict] = []
    for spec in (slides or [])[-max(0, int(limit or 0)) :]:
        if not isinstance(spec, dict):
            continue
        out.append(
            {
                "kind": spec.get("kind"),
                "title": _strip_inline(str(spec.get("title") or ""))[:180],
                "points": [
                    _strip_inline(str(text or ""))[:240]
                    for _, text, _ in (spec.get("paragraphs") or [])[-6:]
                ],
            }
        )
    return out


def _pptx_debug(enabled: bool, event: str, **data: Any) -> None:
    """Structured console diagnostics, gated by a Valve."""
    if not enabled:
        return
    safe = {}
    for key, value in data.items():
        if isinstance(value, (dict, list)):
            try:
                safe[key] = json.dumps(value, ensure_ascii=False)[:12000]
            except Exception:
                safe[key] = str(value)[:12000]
        else:
            safe[key] = str(value)[:12000]
    log.info("[PPTX DEBUG] %s: %s", event, json.dumps(safe, ensure_ascii=False))


_PLAN_DIVIDER_KINDS = frozenset({"section", "divider", "intercalaire"})
_PLAN_TITLE_KINDS = frozenset({"title", "cover", "title_visual", "title-visual"})


def _planned_slide_kind(slide: Any) -> str:
    if not isinstance(slide, dict):
        return ""
    return str(slide.get("kind_hint") or slide.get("kind") or "content").strip().lower()


def _deck_plan_payload_is_skeleton(
    payload: Any,
    *,
    require_section_dividers: bool = True,
    desired_slide_count: int = 0,
    enforce_exact_slide_count: bool = False,
    max_structural_fraction: float = 0.30,
    min_content_slides_per_divider: int = 2,
    long_deck_min_slides: int = 18,
    long_section_min_content_slides: int = 3,
    long_deck_slides_per_divider: int = 10,
    long_deck_max_dividers: int = 4,
    long_deck_min_qualifying_sections: int = 3,
) -> Tuple[bool, str]:
    """Reject plans that contain body content or violate narrative-density rules.

    Sections are always useful metadata, but they do not always deserve a physical
    divider slide. For new decks we deliberately keep short presentations dense:
    - 1-7 slides: no section divider slides;
    - 8-11 slides: at most one divider;
    - 12+ slides: dividers are allowed sparingly, within the structural-slide budget;
    - long decks with several substantial chapters must use a small number of
      physical dividers so the presentation has narrative breathing room.

    The visual-priority policy is intentionally validated separately and unchanged.
    Existing PPTX modifications opt out of the new-deck divider-density rules so the
    source deck's own divider convention can be preserved.
    """
    if not isinstance(payload, dict):
        return False, "plan payload is not an object"
    slides = payload.get("slides")
    if not isinstance(slides, list) or not slides:
        return False, "plan contains no slides"

    if enforce_exact_slide_count and int(desired_slide_count or 0) > 0:
        expected = max(1, int(desired_slide_count))
        if len(slides) != expected:
            return (
                False,
                f"plan contains {len(slides)} slides instead of requested {expected}",
            )

    forbidden = {
        "points",
        "bullets",
        "paragraphs",
        "speaker_notes",
        "notes",
        "body",
        "content",
        "text",
        "subtitle",
        "visual_suggestion",
        "visual_prompt",
        "image_prompt",
        "image_placeholder",
    }
    for idx, slide in enumerate(slides, start=1):
        if not isinstance(slide, dict):
            return False, f"slide plan {idx} is not an object"
        present = [k for k in forbidden if slide.get(k) not in (None, "", [], {})]
        if present:
            return (
                False,
                f"slide plan {idx} contains body fields: {', '.join(sorted(present))}",
            )
        if len(str(slide.get("objective") or slide.get("purpose") or "")) > 280:
            return False, f"slide plan {idx} objective is too verbose"

    first_kind = _planned_slide_kind(slides[0])
    if first_kind not in _PLAN_TITLE_KINDS:
        return False, "first planned slide must be a cover/title slide"

    # Existing PPTX modifications preserve the source deck's structural convention.
    # The rules below apply only to newly planned decks.
    if require_section_dividers:
        total = len(slides)
        divider_positions = [
            pos
            for pos, slide in enumerate(slides, start=1)
            if _planned_slide_kind(slide) in _PLAN_DIVIDER_KINDS
        ]

        # A six-slide deck should not spend a slide announcing a single following
        # content slide. Sections remain in section_id metadata and the first content
        # slide carries the section title/context instead.
        if total <= 7 and divider_positions:
            return (
                False,
                "decks of 7 slides or fewer must not use dedicated section divider slides; "
                "keep sections as metadata and merge the section opening into content",
            )
        if 8 <= total <= 11 and len(divider_positions) > 1:
            return (
                False,
                "decks of 8-11 slides may use at most one section divider slide",
            )

        # Cover/title + divider slides are structural overhead. Keep at least ~70% of
        # the deck available for substantive content. Agenda remains a normal content
        # slide here because it can carry useful orientation information.
        try:
            structural_fraction = max(0.10, min(0.50, float(max_structural_fraction)))
        except Exception:
            structural_fraction = 0.30
        structural_count = sum(
            1
            for slide in slides
            if _planned_slide_kind(slide) in (_PLAN_TITLE_KINDS | _PLAN_DIVIDER_KINDS)
        )
        max_structural = max(1, int(total * structural_fraction))
        if structural_count > max_structural:
            return (
                False,
                f"too many structural slides: {structural_count}/{total}; "
                f"maximum is {max_structural} at {structural_fraction:.0%}",
            )

        sections = payload.get("sections")
        if total >= 6 and (not isinstance(sections, list) or not sections):
            return False, "new deck plan must define major sections as metadata"
        if not isinstance(sections, list):
            sections = []

        section_ids: List[str] = []
        section_stats: List[Dict[str, Any]] = []
        min_content = max(1, int(min_content_slides_per_divider or 2))
        for sec_no, section in enumerate(sections, start=1):
            if not isinstance(section, dict):
                return False, f"section {sec_no} is not an object"
            sid = str(section.get("id") or "").strip()
            if not sid:
                return False, f"section {sec_no} has no id"
            section_ids.append(sid)
            members = [
                (pos, slide)
                for pos, slide in enumerate(slides, start=1)
                if isinstance(slide, dict)
                and str(slide.get("section_id") or "").strip() == sid
            ]
            if not members:
                return False, f"section {sid} has no planned slides"
            first_pos, first_slide = members[0]
            first_member_kind = _planned_slide_kind(first_slide)
            try:
                declared_start = int(section.get("start_slide") or first_pos)
            except Exception:
                declared_start = first_pos
            if declared_start != first_pos:
                return (
                    False,
                    f"section {sid} start_slide must point to its first planned slide",
                )

            substantive_count = sum(
                1
                for _pos, member in members
                if _planned_slide_kind(member)
                not in (_PLAN_TITLE_KINDS | _PLAN_DIVIDER_KINDS)
            )
            section_stats.append(
                {
                    "id": sid,
                    "first_kind": first_member_kind,
                    "substantive_count": substantive_count,
                }
            )

            if first_member_kind in _PLAN_DIVIDER_KINDS:
                substantive_after_divider = sum(
                    1
                    for _pos, member in members[1:]
                    if _planned_slide_kind(member)
                    not in (_PLAN_TITLE_KINDS | _PLAN_DIVIDER_KINDS)
                )
                if substantive_after_divider < min_content:
                    return (
                        False,
                        f"section {sid} uses a divider but has only {substantive_after_divider} "
                        f"substantive slide(s) after it; minimum is {min_content}",
                    )

        # Long decks need some visible chapter rhythm, but only when there are enough
        # genuinely substantial sections to justify it. This is intentionally a
        # minimum, not a divider-per-section rule. The target scales slowly with deck
        # length (roughly one divider per N slides), is capped, and can never exceed
        # the existing structural-slide budget.
        long_min = max(12, int(long_deck_min_slides or 18))
        long_section_min = max(2, int(long_section_min_content_slides or 3))
        min_qualifying = max(2, int(long_deck_min_qualifying_sections or 3))
        slides_per_divider = max(6, int(long_deck_slides_per_divider or 10))
        long_max_dividers = max(2, int(long_deck_max_dividers or 4))
        if total >= long_min and len(divider_positions) > long_max_dividers:
            return (
                False,
                f"long decks may use at most {long_max_dividers} dedicated chapter divider slides; "
                f"found {len(divider_positions)}",
            )
        qualifying_sections = [
            stat
            for stat in section_stats
            if int(stat.get("substantive_count") or 0) >= long_section_min
        ]
        if total >= long_min and len(qualifying_sections) >= min_qualifying:
            scaled_target = max(
                2, (total + slides_per_divider - 1) // slides_per_divider
            )
            title_count = sum(
                1 for slide in slides if _planned_slide_kind(slide) in _PLAN_TITLE_KINDS
            )
            divider_capacity = max(0, max_structural - title_count)
            required_dividers = min(
                long_max_dividers,
                len(qualifying_sections),
                scaled_target,
                divider_capacity,
            )
            qualifying_divider_count = sum(
                1
                for stat in qualifying_sections
                if str(stat.get("first_kind") or "") in _PLAN_DIVIDER_KINDS
            )
            if required_dividers >= 2 and qualifying_divider_count < required_dividers:
                return (
                    False,
                    f"long deck needs at least {required_dividers} chapter divider slides across "
                    f"substantial sections (each with >= {long_section_min} content slides); "
                    f"found {qualifying_divider_count}. Keep other sections as metadata/content.",
                )

        # Reject obviously front-loaded visual plans. This is the existing image
        # distribution guardrail; its thresholds and visual budget remain unchanged.
        visual_positions = [
            pos
            for pos, slide in enumerate(slides, start=1)
            if isinstance(slide, dict)
            and _visual_priority_value(slide.get("visual_priority"), 0) >= 2
            and _planned_slide_kind(slide) not in _PLAN_DIVIDER_KINDS
        ]
        if total >= 15 and len(visual_positions) >= 4:
            late_start = max(2, int(total * 0.60))
            if not any(pos >= late_start for pos in visual_positions):
                return (
                    False,
                    "visual opportunities are front-loaded; distribute useful visuals across the full deck",
                )
            visual_sections = {
                str(slide.get("section_id") or "")
                for slide in slides
                if isinstance(slide, dict)
                and _visual_priority_value(slide.get("visual_priority"), 0) >= 2
            }
            represented = len({sid for sid in visual_sections if sid in section_ids})
            if len(section_ids) >= 4 and represented < min(3, len(section_ids)):
                return (
                    False,
                    "visual opportunities are concentrated in too few sections; spread them across the narrative",
                )
    return True, ""


async def _call_openai_compatible_json(
    *,
    base_url: str,
    api_key: str,
    model: str,
    system: str,
    user_payload: Any,
    temperature: float,
    max_tokens: int,
    timeout_seconds: int,
    retry_attempts: int = 2,
    retry_backoff_seconds: float = 1.0,
    operation_name: str = "LLM JSON call",
    debug: bool = False,
    debug_log_json: bool = False,
) -> Any:
    url = str(base_url or "").strip().rstrip("/")
    if not url:
        raise RuntimeError("LLM base URL missing")
    if not url.endswith("/chat/completions"):
        url = f"{url}/chat/completions"
    payload = {
        "model": model,
        "stream": False,
        "temperature": float(temperature or 0.2),
        "max_tokens": int(max_tokens or 7000),
        "messages": [
            {"role": "system", "content": system},
            {
                "role": "user",
                "content": (
                    user_payload
                    if isinstance(user_payload, str)
                    else json.dumps(user_payload, ensure_ascii=False)
                ),
            },
        ],
        "chat_template_kwargs": {
            "enable_thinking": False,
        },
    }
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
        "Accept": "application/json",
    }
    attempts = max(1, min(5, int(retry_attempts or 1)))
    backoff = max(0.0, min(30.0, float(retry_backoff_seconds or 0.0)))
    timeout = max(5, int(timeout_seconds or 90))
    last_error: Optional[Exception] = None

    for attempt in range(1, attempts + 1):
        started = time.monotonic()
        _pptx_debug(
            debug,
            "llm_call_start",
            operation=operation_name,
            attempt=f"{attempt}/{attempts}",
            timeout=timeout,
            max_tokens=max_tokens,
        )
        retryable = True
        try:
            async with aiohttp.ClientSession(
                timeout=aiohttp.ClientTimeout(total=float(timeout))
            ) as session:
                async with session.post(url, headers=headers, json=payload) as resp:
                    raw = await resp.text()
                    if resp.status >= 400:
                        retryable = resp.status in {408, 425, 429} or resp.status >= 500
                        raise RuntimeError(f"LLM HTTP {resp.status}: {raw[:1000]}")
                    try:
                        data = json.loads(raw)
                    except Exception as exc:
                        raise RuntimeError(
                            f"LLM returned non-JSON HTTP payload: {raw[:1000]}"
                        ) from exc
            choices = data.get("choices") if isinstance(data, dict) else None
            if not choices:
                raise RuntimeError("LLM response contains no choices")
            msg = choices[0].get("message") if isinstance(choices[0], dict) else None
            content = (
                msg.get("content")
                if isinstance(msg, dict)
                else choices[0].get("text", "")
            )
            parsed = _extract_json_payload(str(content or ""))
            if parsed is None:
                raise RuntimeError("LLM content is not valid JSON")
            elapsed = round(time.monotonic() - started, 2)
            _pptx_debug(
                debug,
                "llm_call_success",
                operation=operation_name,
                attempt=f"{attempt}/{attempts}",
                elapsed_seconds=elapsed,
                response_chars=len(str(content or "")),
            )
            if debug_log_json:
                log.info(
                    "[PPTX DEBUG JSON] %s: %s",
                    operation_name,
                    str(content or "")[:30000],
                )
            return parsed
        except asyncio.TimeoutError:
            last_error = RuntimeError(
                f"LLM timeout after {timeout}s during {operation_name} (attempt {attempt}/{attempts})"
            )
            retryable = True
        except aiohttp.ClientError as exc:
            last_error = RuntimeError(
                f"LLM network error during {operation_name} (attempt {attempt}/{attempts}): {exc}"
            )
            retryable = True
        except Exception as exc:
            last_error = exc if isinstance(exc, Exception) else RuntimeError(str(exc))

        elapsed = round(time.monotonic() - started, 2)
        _pptx_debug(
            debug,
            "llm_call_error",
            operation=operation_name,
            attempt=f"{attempt}/{attempts}",
            elapsed_seconds=elapsed,
            retryable=retryable,
            error=repr(last_error),
        )
        if not retryable or attempt >= attempts:
            raise last_error
        if backoff > 0:
            await asyncio.sleep(backoff * (2 ** (attempt - 1)))

    raise last_error or RuntimeError(f"{operation_name} failed")


async def _call_llm_for_deck_plan(
    *,
    base_url: str,
    api_key: str,
    model: str,
    subject: str,
    instructions: str,
    audience: str,
    desired_slide_count: int,
    language: str,
    conversation_context: str,
    chat_title: str,
    user_name: str,
    source_presentation_structure: str = "",
    source_text: str = "",
    source_file_id: str = "",
    temperature: float = 0.2,
    max_tokens: int = 7000,
    timeout_seconds: int = 45,
    retry_attempts: int = 2,
    retry_backoff_seconds: float = 1.0,
    repair_instruction: str = "",
    long_deck_min_slides: int = 18,
    long_section_min_content_slides: int = 3,
    long_deck_slides_per_divider: int = 10,
    long_deck_max_dividers: int = 4,
    long_deck_min_qualifying_sections: int = 3,
    debug: bool = False,
    debug_log_json: bool = False,
) -> Any:
    """Create the immutable global outline before any slide body is generated."""
    has_source_pptx = bool(str(source_presentation_structure or "").strip())
    has_source_text = bool(str(source_text or "").strip()) and not has_source_pptx
    operation = (
        "modify_existing_powerpoint"
        if has_source_pptx
        else (
            "generate_from_source_text"
            if has_source_text
            else "generate_new_powerpoint"
        )
    )
    system = (
        "You are a senior presentation architect. Build the stable global plan for a PowerPoint deck before slide bodies are written. "
        "The plan is an immutable narrative contract that later generation batches must follow, including callbacks or sections that may occur many slides later. "
        "Do not write final slide content. The plan must contain NO bullets, points, paragraphs, speaker notes, subtitles, body text or final visual prompts. "
        "Each slide entry is only a skeleton: id, section, short title, one-sentence objective, kind hint, visual priority/intent, and optional callback references. "
        "Do not invent unverifiable facts. Preserve source material and source-deck intent when provided. "
        "For an existing PowerPoint, preserve useful order, topics, divider conventions and slide count unless the user explicitly asks to restructure, shorten or expand it. "
        "For a NEW deck, sections are narrative metadata first and physical divider slides only when they earn their space. Use section_id OPENING for the cover/agenda preamble and do not include OPENING in sections. start_slide must point to the first planned slide of that section, whether it is a divider or a content slide. Follow section_divider_policy from the user payload exactly: short decks must remain dense, while long decks with several substantial chapters must include a limited number of true chapter dividers. Never create one divider per section by default. Across new decks, cover/title plus divider slides must remain within the structural budget. The renderer has a dedicated transition layout. "
        "If the deck contains an agenda/overview slide, its objective must instruct the content generator to list the major section titles from sections in the same order. On decks of 7 slides or fewer, omit the agenda unless the user explicitly requests it or it is essential to the brief. Keep the number of sections proportional to deck length and maximize information-bearing slides. "
        "Use visuals conservatively and distribute them across the full narrative: visual_priority 0 means none, 1 decorative/optional, 2 useful, 3 essential for understanding. Most normal text/list/agenda/conclusion/section slides should be 0. Avoid concentrating useful visuals in the opening section when later sections also have visual opportunities. "
        "Keep the plan extremely compact so large decks fit the existing token budget: titles max 8 words, objectives max 14 words, callbacks only when genuinely needed and written as short slide/section ID references. "
        "The first planned slide must be a cover/title slide. Return only valid JSON, with no prose outside the schema. "
        'Strict schema: {"deck_title":"...","deck_objective":"...","sections":[{"id":"SEC01","title":"...","objective":"...","start_slide":2,"end_slide":4}],"slides":[{"index":1,"id":"S001","section_id":"OPENING","title":"...","objective":"...","kind_hint":"title","visual_priority":0,"visual_intent":"","callbacks":[]},{"index":2,"id":"S002","section_id":"SEC01","title":"...","objective":"Deliver the first substantive point of SEC01","kind_hint":"content","visual_priority":0,"visual_intent":"","callbacks":[]}]}'
    )
    context = {
        "operation": operation,
        "subject": subject,
        "instructions": instructions,
        "audience": audience,
        "desired_slide_count": max(1, int(desired_slide_count or 8)),
        "section_divider_policy": {
            "no_dividers_through_slides": 7,
            "max_dividers_for_8_to_11_slides": 1,
            "min_content_slides_after_any_divider": 2,
            "max_structural_fraction": 0.30,
            "long_deck_min_slides": max(12, int(long_deck_min_slides or 18)),
            "long_section_min_content_slides": max(
                2, int(long_section_min_content_slides or 3)
            ),
            "long_deck_slides_per_divider": max(
                6, int(long_deck_slides_per_divider or 10)
            ),
            "long_deck_max_dividers": max(2, int(long_deck_max_dividers or 4)),
            "long_deck_min_qualifying_sections": max(
                2, int(long_deck_min_qualifying_sections or 3)
            ),
            "instruction": "On qualifying long decks, use a small number of chapter dividers spread across the narrative; do not add one before every section.",
        },
        "language": language,
        "chat_title": chat_title,
        "user_name": user_name,
        "conversation_context": conversation_context,
        "source_file_id": source_file_id,
        "source_presentation_structure": source_presentation_structure,
        "source_text": source_text if has_source_text else "",
        "additional_source_text": (
            source_text if has_source_pptx and source_text else ""
        ),
        "repair_instruction": repair_instruction,
    }
    return await _call_openai_compatible_json(
        base_url=base_url,
        api_key=api_key,
        model=model,
        system=system,
        user_payload=context,
        temperature=temperature,
        max_tokens=max_tokens,
        timeout_seconds=timeout_seconds,
        retry_attempts=retry_attempts,
        retry_backoff_seconds=retry_backoff_seconds,
        operation_name="deck planning",
        debug=debug,
        debug_log_json=debug_log_json,
    )


async def _call_llm_for_presentation_batch(
    *,
    base_url: str,
    api_key: str,
    model: str,
    subject: str,
    instructions: str,
    audience: str,
    language: str,
    conversation_context: str,
    source_presentation_structure: str,
    source_text: str,
    source_file_id: str,
    plan_context: str,
    rolling_memory: Dict[str, Any],
    recent_slides: List[dict],
    batch_index: int,
    batch_count: int,
    start_slide: int,
    end_slide: int,
    expected_slide_count: int,
    retry_instruction: str = "",
    temperature: float = 0.2,
    max_tokens: int = 7000,
    timeout_seconds: int = 90,
    retry_attempts: int = 2,
    retry_backoff_seconds: float = 1.0,
    debug: bool = False,
    debug_log_json: bool = False,
) -> Any:
    system = (
        "You are a senior presentation strategist generating one batch of a larger PowerPoint deck. "
        "The global_deck_plan is immutable: follow its slide IDs, order, section boundaries, objectives and long-range callbacks exactly. "
        "rolling_memory is a very compact state of what has already been said; use it to avoid repetition and to preserve facts, terminology and unresolved narrative promises. "
        "recent_slides contains only the immediate transition context. Do not regenerate earlier or later slides. "
        "Return exactly the planned slides for this batch and in the same order. Treat kind_hint as binding for structural slides: a planned section divider must be returned as kind=section with no body bullets or visual; a planned cover must remain a title/title_visual slide. Keep visible text concise: usually 4-7 bullets for text slides and 3-5 for visual slides. "
        "If a planned slide is an agenda/overview, use the major section titles from global_deck_plan.sections in the same order so the announced structure matches the actual divider slides. "
        "Use a visual only when it materially improves comprehension (diagram, process, architecture, map, comparison, concrete visual example). Do not use images merely for decoration or variety, and consider visual opportunities across the full global outline rather than front-loading them in the current batch. "
        "Set visual_priority 0-3. If the global plan assigns visual_priority 0 or 1, do not escalate it just to decorate the slide. Put image ideas only in visual_suggestion. "
        "For a visual that genuinely benefits from a PHOTOGRAPH, set visual_kind='photo', provide image_search_query as a concise English stock-photo query, and image_search_fallback_query as a broader 2-5 word English query using common terms while staying semantically faithful. The fallback is used only if the precise query returns no result. For charts, diagrams, maps, icons or illustrations use visual_kind='chart|diagram|map|icon|illustration' and leave both image search queries empty. "
        "Speaker notes are never visible slide bullets. Do not invent unverifiable facts. Preserve source material. Return only valid JSON. "
        "memory_update must be a complete compact replacement state after this batch, not an ever-growing transcript. Keep unresolved callbacks in open_threads until their planned section is reached. "
        'Strict schema: {"slides":[{"plan_id":"S001","plan_index":1,"kind":"title|title_visual|section|content|content_visual","title":"...","subtitle":"...","points":[{"text":"...","level":0,"style":"bullet|plain|strong"}],"visual_suggestion":"...","visual_priority":0,"visual_kind":"photo|chart|diagram|map|icon|illustration|none","image_search_query":"...","image_search_fallback_query":"...","layout_variant":"image_right|image_left|image_bottom|image_top|two_column|full","speaker_notes":"..."}],"memory_update":{"covered_topics":["..."],"key_facts":["..."],"open_threads":["..."],"resolved_threads":["..."],"avoid_repeating":["..."],"terminology":["..."],"narrative_position":"..."}}'
    )
    user_payload = {
        "subject": subject,
        "instructions": instructions,
        "audience": audience,
        "language": language,
        "batch": {
            "index": int(batch_index),
            "count": int(batch_count),
            "start_slide": int(start_slide),
            "end_slide": int(end_slide),
            "expected_slide_count": int(expected_slide_count),
        },
        "global_deck_plan": json.loads(plan_context),
        "rolling_memory": rolling_memory,
        "recent_slides": recent_slides,
        "conversation_context": conversation_context,
        "source_file_id": source_file_id,
        "source_presentation_structure": source_presentation_structure,
        "source_text": (
            source_text if source_text and not source_presentation_structure else ""
        ),
        "additional_source_text": (
            source_text if source_text and source_presentation_structure else ""
        ),
        "retry_instruction": retry_instruction,
    }
    return await _call_openai_compatible_json(
        base_url=base_url,
        api_key=api_key,
        model=model,
        system=system,
        user_payload=user_payload,
        temperature=temperature,
        max_tokens=max_tokens,
        timeout_seconds=timeout_seconds,
        retry_attempts=retry_attempts,
        retry_backoff_seconds=retry_backoff_seconds,
        operation_name=f"slide batch {batch_index}/{batch_count}",
        debug=debug,
        debug_log_json=debug_log_json,
    )


async def _generate_presentation_batched(
    *,
    base_url: str,
    api_key: str,
    model: str,
    subject: str,
    instructions: str,
    audience: str,
    desired_slide_count: int,
    enforce_exact_slide_count: bool = False,
    language: str,
    conversation_context: str,
    chat_title: str,
    user_name: str,
    subtitle: str,
    strings: dict,
    source_presentation_structure: str = "",
    source_text: str = "",
    source_file_id: str = "",
    batch_slide_count: int = 10,
    max_total_slides: int = 240,
    plan_context_max_chars: int = 30000,
    rolling_memory_max_chars: int = 6000,
    min_visual_priority: int = 2,
    max_visual_fraction: float = 0.30,
    visual_min_gap_slides: int = 2,
    long_deck_min_slides: int = 18,
    long_section_min_content_slides: int = 3,
    long_deck_slides_per_divider: int = 10,
    long_deck_max_dividers: int = 4,
    long_deck_min_qualifying_sections: int = 3,
    temperature: float = 0.2,
    max_tokens: int = 7000,
    timeout_seconds: int = 90,
    plan_max_tokens: int = 6000,
    plan_timeout_seconds: int = 45,
    llm_retry_attempts: int = 2,
    llm_retry_backoff_seconds: float = 1.0,
    plan_validation_attempts: int = 2,
    batch_repair_attempts: int = 2,
    debug: bool = False,
    debug_log_json: bool = False,
    progress_callback: Optional[Any] = None,
) -> Tuple[List[dict], Dict[str, Any], Dict[str, Any]]:
    async def progress(key: str, **kwargs: Any) -> None:
        if progress_callback is not None:
            try:
                await progress_callback(key, **kwargs)
            except Exception:
                pass

    await progress("status_planning")
    _pptx_debug(
        debug,
        "generation_start",
        requested_slides=desired_slide_count,
        batch_size=batch_slide_count,
        has_source_pptx=bool(source_presentation_structure),
        has_source_text=bool(source_text),
    )

    plan: Dict[str, Any] = {}
    plan_attempts = max(1, min(4, int(plan_validation_attempts or 1)))
    last_plan_reason = ""
    for plan_attempt in range(1, plan_attempts + 1):
        repair_instruction = ""
        if plan_attempt > 1:
            repair_instruction = (
                "REPAIR THE PLAN ONLY. Return a compact skeleton, not slide content. "
                f"Previous plan was rejected because: {last_plan_reason}. "
                f"Target slide count is {int(desired_slide_count)}. "
                "Follow the section-divider density rule in the rejection reason: remove excess dividers, or add chapter dividers to qualifying long-deck sections when too few are present. "
                "Keep section_id metadata and slide count stable. Do not include bullets, points, paragraphs, notes, subtitles or body/content fields."
            )
        plan_payload = await _call_llm_for_deck_plan(
            base_url=base_url,
            api_key=api_key,
            model=model,
            subject=subject,
            instructions=instructions,
            audience=audience,
            desired_slide_count=desired_slide_count,
            language=language,
            conversation_context=conversation_context,
            chat_title=chat_title,
            user_name=user_name,
            source_presentation_structure=source_presentation_structure,
            source_text=source_text,
            source_file_id=source_file_id,
            temperature=temperature,
            max_tokens=min(
                int(max_tokens or 7000), max(1200, int(plan_max_tokens or 6000))
            ),
            timeout_seconds=max(10, int(plan_timeout_seconds or 45)),
            retry_attempts=llm_retry_attempts,
            retry_backoff_seconds=llm_retry_backoff_seconds,
            repair_instruction=repair_instruction,
            long_deck_min_slides=long_deck_min_slides,
            long_section_min_content_slides=long_section_min_content_slides,
            long_deck_slides_per_divider=long_deck_slides_per_divider,
            long_deck_max_dividers=long_deck_max_dividers,
            long_deck_min_qualifying_sections=long_deck_min_qualifying_sections,
            debug=debug,
            debug_log_json=debug_log_json,
        )
        skeleton_ok, reason = _deck_plan_payload_is_skeleton(
            plan_payload,
            require_section_dividers=not bool(source_presentation_structure),
            desired_slide_count=desired_slide_count,
            enforce_exact_slide_count=bool(enforce_exact_slide_count),
            long_deck_min_slides=long_deck_min_slides,
            long_section_min_content_slides=long_section_min_content_slides,
            long_deck_slides_per_divider=long_deck_slides_per_divider,
            long_deck_max_dividers=long_deck_max_dividers,
            long_deck_min_qualifying_sections=long_deck_min_qualifying_sections,
        )
        plan = (
            _coerce_deck_plan(plan_payload, subject, max_total_slides)
            if skeleton_ok
            else {}
        )
        if plan and plan.get("slides"):
            break
        last_plan_reason = reason or "unusable deck plan"
        _pptx_debug(
            debug,
            "plan_validation_failed",
            attempt=f"{plan_attempt}/{plan_attempts}",
            reason=last_plan_reason,
        )
    if not plan or not plan.get("slides"):
        raise RuntimeError(
            f"The LLM did not return a usable skeleton deck plan: {last_plan_reason or 'unknown reason'}"
        )

    plan_slides = list(plan.get("slides") or [])
    batch_size = max(1, min(40, int(batch_slide_count or 10)))
    batch_count = (len(plan_slides) + batch_size - 1) // batch_size
    await progress("status_plan_ready", slides=len(plan_slides), batches=batch_count)
    _pptx_debug(
        debug,
        "plan_ready",
        slides=len(plan_slides),
        sections=len(plan.get("sections") or []),
        batches=batch_count,
        batch_size=batch_size,
        section_starts=[
            {
                "id": sec.get("id"),
                "title": sec.get("title"),
                "start": sec.get("start_slide"),
            }
            for sec in (plan.get("sections") or [])
            if isinstance(sec, dict)
        ],
        planned_visual_slides=[
            slide.get("index")
            for slide in plan_slides
            if _visual_priority_value(slide.get("visual_priority"), 0) >= 2
        ],
    )
    if debug_log_json:
        log.info("[PPTX DEBUG PLAN] %s", json.dumps(plan, ensure_ascii=False)[:30000])

    rolling_memory = _default_rolling_memory()
    all_raw_slides: List[dict] = []
    recent_specs: List[dict] = []

    for batch_no, offset in enumerate(range(0, len(plan_slides), batch_size), start=1):
        planned = plan_slides[offset : offset + batch_size]
        start_slide = int(planned[0].get("index") or offset + 1)
        end_slide = int(planned[-1].get("index") or offset + len(planned))
        plan_context = _deck_plan_context_for_batch(
            plan, start_slide, end_slide, plan_context_max_chars
        )
        await progress(
            "status_generating_batch",
            batch=batch_no,
            count=batch_count,
            start=start_slide,
            end=end_slide,
        )
        _pptx_debug(
            debug,
            "batch_start",
            batch=f"{batch_no}/{batch_count}",
            start=start_slide,
            end=end_slide,
            expected=len(planned),
            rolling_memory_chars=len(json.dumps(rolling_memory, ensure_ascii=False)),
        )

        payload = None
        raw_batch: List[dict] = []
        repair_attempts = max(1, min(4, int(batch_repair_attempts or 1)))
        last_batch_reason = ""
        for attempt in range(1, repair_attempts + 1):
            retry_instruction = ""
            if attempt > 1:
                await progress(
                    "status_batch_retry",
                    batch=batch_no,
                    count=batch_count,
                    attempt=attempt,
                )
                retry_instruction = (
                    f"REPAIR: previous batch was rejected because: {last_batch_reason}. "
                    f"Return exactly {len(planned)} slides, one for each current_batch_plan item, "
                    "preserving plan_id and plan_index in the exact order, with no extra slides."
                )
            payload = await _call_llm_for_presentation_batch(
                base_url=base_url,
                api_key=api_key,
                model=model,
                subject=subject,
                instructions=instructions,
                audience=audience,
                language=language,
                conversation_context=conversation_context,
                source_presentation_structure=source_presentation_structure,
                source_text=source_text,
                source_file_id=source_file_id,
                plan_context=plan_context,
                rolling_memory=rolling_memory,
                recent_slides=_recent_slides_context(recent_specs, 2),
                batch_index=batch_no,
                batch_count=batch_count,
                start_slide=start_slide,
                end_slide=end_slide,
                expected_slide_count=len(planned),
                retry_instruction=retry_instruction,
                temperature=temperature,
                max_tokens=max_tokens,
                timeout_seconds=timeout_seconds,
                retry_attempts=llm_retry_attempts,
                retry_backoff_seconds=llm_retry_backoff_seconds,
                debug=debug,
                debug_log_json=debug_log_json,
            )
            raw_batch = _extract_raw_slides(payload)
            if len(raw_batch) != len(planned):
                last_batch_reason = (
                    f"returned {len(raw_batch)} slides instead of {len(planned)}"
                )
                continue
            ids_ok = True
            for raw, planned_slide in zip(raw_batch, planned):
                raw_id = str(raw.get("plan_id") or "").strip()
                raw_index = raw.get("plan_index")
                if raw_id and raw_id != str(planned_slide.get("id") or ""):
                    ids_ok = False
                    last_batch_reason = f"plan_id mismatch: got {raw_id}, expected {planned_slide.get('id')}"
                    break
                if raw_index not in (None, ""):
                    try:
                        if int(raw_index) != int(planned_slide.get("index") or 0):
                            ids_ok = False
                            last_batch_reason = f"plan_index mismatch: got {raw_index}, expected {planned_slide.get('index')}"
                            break
                    except Exception:
                        ids_ok = False
                        last_batch_reason = f"invalid plan_index: {raw_index}"
                        break
            if ids_ok:
                break
        else:
            raw_batch = []

        if len(raw_batch) != len(planned) or last_batch_reason and not ids_ok:
            raise RuntimeError(
                f"Batch {batch_no}/{batch_count} validation failed after {repair_attempts} attempt(s): {last_batch_reason or 'unknown mismatch'}"
            )

        # Re-anchor each generated slide to the immutable plan. Structural slide
        # kinds are authoritative so the renderer can actually use the template's
        # cover/section-transition layouts rather than relying on the batch LLM.
        for raw, planned_slide in zip(raw_batch, planned):
            raw["plan_id"] = planned_slide.get("id")
            raw["plan_index"] = planned_slide.get("index")
            raw["plan_section_id"] = planned_slide.get("section_id")
            planned_kind = (
                str(planned_slide.get("kind_hint") or "content").strip().lower()
            )
            if planned_kind in {"section", "divider", "intercalaire"}:
                raw["kind"] = "section"
                raw["type"] = "section"
                raw["title"] = str(planned_slide.get("title") or raw.get("title") or "")
                raw["subtitle"] = ""
                raw["points"] = []
                raw["bullets"] = []
                raw["paragraphs"] = []
                raw["visual_suggestion"] = ""
                raw["visual_prompt"] = ""
                raw["image_prompt"] = ""
                raw["visual_priority"] = 0
                raw["layout_variant"] = "full"
            elif planned_kind in {"title", "cover", "title_visual", "title-visual"}:
                planned_visual_priority = _visual_priority_value(
                    planned_slide.get("visual_priority"), 0
                )
                generated_priority = _visual_priority_value(
                    raw.get("visual_priority"), planned_visual_priority
                )
                final_priority = (
                    min(generated_priority, planned_visual_priority)
                    if planned_visual_priority <= 1
                    else generated_priority
                )
                raw["visual_priority"] = final_priority
                raw["kind"] = (
                    "title_visual"
                    if final_priority >= min_visual_priority
                    and str(raw.get("visual_suggestion") or "").strip()
                    else "title"
                )
                raw["type"] = raw["kind"]
                raw["title"] = str(planned_slide.get("title") or raw.get("title") or "")
                raw["points"] = []
                raw["bullets"] = []
                raw["paragraphs"] = []
            else:
                planned_visual_priority = _visual_priority_value(
                    planned_slide.get("visual_priority"), 0
                )
                generated_priority = _visual_priority_value(
                    raw.get("visual_priority"), planned_visual_priority
                )
                raw["visual_priority"] = (
                    min(generated_priority, planned_visual_priority)
                    if planned_visual_priority <= 1
                    else generated_priority
                )
            all_raw_slides.append(raw)

        memory_update = (
            payload.get("memory_update") if isinstance(payload, dict) else None
        )
        if isinstance(memory_update, dict):
            rolling_memory = _compact_rolling_memory(
                memory_update, rolling_memory_max_chars
            )

        recent_payload = _apply_visual_policy_to_llm_payload(
            {"slides": raw_batch},
            min_priority=min_visual_priority,
            max_visual_fraction=max_visual_fraction,
            min_gap_slides=visual_min_gap_slides,
            debug=False,
        )
        batch_specs = _coerce_normalized_slides(
            recent_payload,
            subtitle,
            strings,
            ensure_title_slide=False,
            max_slides=max(1, len(raw_batch) * 2),
        )
        recent_specs.extend(batch_specs)
        recent_specs = recent_specs[-4:]
        _pptx_debug(
            debug,
            "batch_done",
            batch=f"{batch_no}/{batch_count}",
            generated=len(raw_batch),
            total_generated=len(all_raw_slides),
            memory=rolling_memory,
        )

    combined_payload = _apply_visual_policy_to_llm_payload(
        {"slides": all_raw_slides},
        min_priority=min_visual_priority,
        max_visual_fraction=max_visual_fraction,
        min_gap_slides=visual_min_gap_slides,
        debug=debug,
    )
    slides_spec = _coerce_normalized_slides(
        combined_payload,
        subtitle,
        strings,
        ensure_title_slide=True,
        max_slides=max(1, int(max_total_slides or 240)),
    )
    if not slides_spec:
        raise RuntimeError("Batched generation produced no usable slides.")
    _pptx_debug(
        debug, "generation_content_complete", final_slide_specs=len(slides_spec)
    )
    return slides_spec, plan, rolling_memory


async def _upload_pptx_to_openwebui(
    *,
    base_url: str,
    token: str,
    pptx_bytes: bytes,
    filename: str,
    process_for_rag: bool,
    timeout_seconds: int = 120,
) -> Tuple[str, dict, int, str]:
    file_id = ""
    uploaded: dict = {}
    raw_response = ""
    http_status = 0
    async with aiohttp.ClientSession(
        timeout=aiohttp.ClientTimeout(total=float(timeout_seconds or 120))
    ) as session:
        process_value = "true" if process_for_rag else "false"
        last_exc: Optional[Exception] = None
        for upload_url in (f"{base_url}/api/v1/files/", f"{base_url}/api/v1/files"):
            try:
                form = aiohttp.FormData()
                form.add_field(
                    "file",
                    io.BytesIO(pptx_bytes),
                    filename=filename,
                    content_type=_PPTX_MIME,
                )
                async with session.post(
                    upload_url,
                    data=form,
                    params={"process": process_value},
                    headers={
                        "Authorization": f"Bearer {token}",
                        "Accept": "application/json",
                    },
                ) as resp:
                    http_status = int(resp.status)
                    raw_response = await resp.text()
                    if http_status in (200, 201):
                        uploaded = json.loads(raw_response)
                        file_id = _extract_uploaded_file_id(uploaded)
                        if file_id:
                            return file_id, uploaded, http_status, raw_response
                    else:
                        log.warning("Upload %s HTTP %s", upload_url, http_status)
            except Exception as exc:
                last_exc = exc
                log.warning("Upload attempt failed: %s", exc)
        if last_exc and not raw_response:
            raise last_exc
    return file_id, uploaded, http_status, raw_response


def _write_powerpoint_tool_cache(
    *,
    chat_id: str,
    file_ref: dict,
    slide_content: str,
    slides_json: List[dict],
    subject: str,
    source_file_id: str = "",
    source_filename: str = "",
    source_presentation_structure: str = "",
    used_source_theme: bool = False,
    cache_dir: str = _DEFAULT_GENERATED_FILE_CACHE_DIR,
    ttl_seconds: int = 3600,
) -> bool:
    """Cache real file_id + slide content for later tools/turns.

    The shape is deliberately compatible with the existing generated-file cache:
    entries still contain file_id and file_ref, with extra PowerPoint-specific
    fields for slide_content and slides_json.
    """
    if not chat_id or not isinstance(file_ref, dict):
        return False
    nested_file = file_ref.get("file") if isinstance(file_ref.get("file"), dict) else {}
    file_id = str(file_ref.get("id") or nested_file.get("id") or "").strip()
    if not file_id:
        return False
    now = int(time.time())
    ttl = max(60, int(ttl_seconds or 3600))
    cache_dir = cache_dir or _DEFAULT_GENERATED_FILE_CACHE_DIR
    path = _generated_file_cache_path(cache_dir, chat_id)
    try:
        os.makedirs(cache_dir, mode=0o700, exist_ok=True)
        entries: List[dict] = []
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if isinstance(loaded, list):
                    entries = [e for e in loaded if isinstance(e, dict)]
                elif isinstance(loaded, dict):
                    entries = [loaded]
            except Exception as exc:
                log.warning("Existing generated-file cache unreadable: %s", exc)
        kept: List[dict] = []
        for entry in entries:
            created = int(entry.get("created_at") or 0)
            if created and now - created > ttl:
                continue
            if str(entry.get("file_id") or "") == file_id:
                continue
            kept.append(entry)
        kept.append(
            {
                "created_at": now,
                "expires_at": now + ttl,
                "source": "powerpoint_generator_tool",
                "chat_id": chat_id,
                "file_id": file_id,
                "filename": file_ref.get("name") or nested_file.get("filename"),
                "content_type": _PPTX_MIME,
                "subject": subject,
                "source_file_id": source_file_id,
                "source_filename": source_filename,
                "used_source_theme": bool(used_source_theme),
                "slide_content": slide_content,
                "document_content": slide_content,
                "source_text": slide_content,
                "slides_json": slides_json,
                "source_presentation_structure": source_presentation_structure,
                "file_ref": file_ref,
            }
        )
        fd, tmp = tempfile.mkstemp(
            prefix=".generated-files-", suffix=".json", dir=cache_dir
        )
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                json.dump(kept, f, ensure_ascii=False)
            os.replace(tmp, path)
        finally:
            try:
                if os.path.exists(tmp):
                    os.remove(tmp)
            except Exception:
                pass
        log.debug("Generated file cache written for file %s", file_id)
        return True
    except Exception as exc:
        log.warning("Cache write failed: %s", exc)
        return False


# ─── Native PPTX OOXML editing engine (v1.6) ─────────────────────────────────
#
# Design principle (mirrors the DOCX native editor):
#   - the LLM decides WHAT should change through a constrained edit DSL;
#   - Python deterministically mutates only the required OOXML parts;
#   - untouched ZIP members are copied byte-for-byte;
#   - unsupported/global transformations fall back to the existing rebuild path;
#   - a true no-op returns the original PPTX bytes exactly.

_PPTX_NATIVE_ALLOWED_OPS = {
    "document.noop",
    "text.replace",
    "shape.set_text",
    "paragraph.set_text",
    "cell.set",
    "shape.delete",
    "slide.delete",
    "slide.move",
    "slide.clone",
    "slides.insert",
}

_REL_NOTES_SLIDE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
)
_REL_COMMENTS = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
)


def _pptx_native_register_namespaces(xml_bytes: bytes) -> List[Tuple[str, str]]:
    """Register prefixes found in one XML part so mc:Ignorable remains meaningful."""
    found: List[Tuple[str, str]] = []
    seen = set()
    try:
        for _event, item in ET.iterparse(io.BytesIO(xml_bytes), events=("start-ns",)):
            prefix, uri = item
            prefix = str(prefix or "")
            uri = str(uri or "")
            if (prefix, uri) in seen:
                continue
            seen.add((prefix, uri))
            found.append((prefix, uri))
            try:
                ET.register_namespace(prefix, uri)
            except Exception:
                pass
    except Exception:
        pass
    for prefix, uri in (
        ("a", _NS_A),
        ("p", _NS_P),
        ("r", _NS_R),
    ):
        if (prefix, uri) not in seen:
            found.append((prefix, uri))
        try:
            ET.register_namespace(prefix, uri)
        except Exception:
            pass
    return found


def _pptx_native_restore_root_namespace_decls(
    serialized: bytes, namespaces: List[Tuple[str, str]]
) -> bytes:
    """Restore source namespace declarations that ET may omit after serialization."""
    try:
        raw = serialized.decode("utf-8")
        match = re.search(r"<[^!?][^>]*>", raw)
        if not match:
            return serialized
        start = match.group(0)
        additions: List[str] = []
        for prefix, uri in namespaces or []:
            if not uri:
                continue
            if prefix:
                marker = f'xmlns:{prefix}="{uri}"'
                prefix_marker = f"xmlns:{prefix}="
            else:
                marker = f'xmlns="{uri}"'
                prefix_marker = "xmlns="
            if marker in start or prefix_marker in start:
                continue
            additions.append(marker)
        if additions:
            new_start = start[:-1] + " " + " ".join(additions) + ">"
            raw = raw[: match.start()] + new_start + raw[match.end() :]
        return raw.encode("utf-8")
    except Exception:
        return serialized


def _pptx_native_serialize_xml(
    root: ET.Element, original_xml: bytes, namespaces: List[Tuple[str, str]]
) -> bytes:
    body = ET.tostring(root, encoding="utf-8", xml_declaration=False)
    body = _pptx_native_restore_root_namespace_decls(body, namespaces)
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + body


def _pptx_native_relationship_source_part(rels_path: str) -> str:
    rels_path = str(rels_path or "")
    if rels_path == "_rels/.rels":
        return ""
    if "/_rels/" in rels_path and rels_path.endswith(".rels"):
        left, right = rels_path.split("/_rels/", 1)
        return f"{left}/{right[:-5]}"
    return ""


def _pptx_main_content_type(data: bytes) -> str:
    """Return the content type declared for /ppt/presentation.xml."""
    try:
        with zipfile.ZipFile(io.BytesIO(data), "r") as z:
            root = ET.fromstring(z.read("[Content_Types].xml"))
        for child in list(root):
            if (
                child.tag == _q(_NS_CT, "Override")
                and str(child.get("PartName") or "") == "/ppt/presentation.xml"
            ):
                return str(child.get("ContentType") or "")
    except Exception:
        pass
    return ""


def _pptx_native_validate_package(data: bytes) -> Dict[str, Any]:
    """Strict-enough ZIP/XML/relationship validation for native edit outputs."""
    errors: List[str] = []
    if not data.startswith(b"PK") or not zipfile.is_zipfile(io.BytesIO(data)):
        return {"ok": False, "errors": ["not a ZIP/PPTX package"]}
    try:
        with zipfile.ZipFile(io.BytesIO(data), "r") as z:
            bad = z.testzip()
            if bad:
                errors.append(f"CRC failure: {bad}")
            names = set(z.namelist())
            for required in (
                "[Content_Types].xml",
                "_rels/.rels",
                "ppt/presentation.xml",
                "ppt/_rels/presentation.xml.rels",
            ):
                if required not in names:
                    errors.append(f"missing required part: {required}")
            for name in sorted(names):
                if not (name.endswith(".xml") or name.endswith(".rels")):
                    continue
                try:
                    root = ET.fromstring(z.read(name))
                except Exception as exc:
                    errors.append(f"malformed XML {name}: {exc}")
                    continue
                if name.endswith(".rels"):
                    source_part = _pptx_native_relationship_source_part(name)
                    base_dir = os.path.dirname(source_part)
                    for rel in list(root):
                        if str(rel.get("TargetMode") or "").lower() == "external":
                            continue
                        target = str(rel.get("Target") or "").split("#", 1)[0]
                        if not target:
                            continue
                        if target.startswith("/"):
                            resolved = target.lstrip("/")
                        else:
                            resolved = os.path.normpath(
                                os.path.join(base_dir, target)
                            ).replace("\\", "/")
                        if resolved.startswith("../"):
                            errors.append(
                                f"relationship escapes package: {name} -> {target}"
                            )
                        elif resolved not in names:
                            errors.append(
                                f"missing relationship target: {name} -> {resolved}"
                            )
            if "ppt/presentation.xml" in names:
                ordered = _ordered_slide_paths_from_pptx(z)
                if not ordered:
                    errors.append("presentation has no resolvable slides")
    except Exception as exc:
        errors.append(f"ZIP validation failed: {exc}")
    return {"ok": not errors, "errors": errors[:80]}


def _pptx_native_text_nodes(element: ET.Element) -> List[ET.Element]:
    return list(element.findall(".//a:t", _NS))


def _pptx_native_visible_text(element: ET.Element) -> str:
    chunks: List[str] = []
    for node in element.iter():
        if node.tag == _a("t"):
            chunks.append(str(node.text or ""))
        elif node.tag == _a("br"):
            chunks.append("\n")
    return "".join(chunks)


def _pptx_native_replace_span(
    element: ET.Element, match: str, value: str, replace_all: bool = False
) -> int:
    """Replace text even when PowerPoint split a phrase across multiple a:t runs."""
    match = str(match or "")
    value = str(value or "")
    if not match:
        return 0
    changed = 0
    while True:
        nodes = _pptx_native_text_nodes(element)
        texts = [str(node.text or "") for node in nodes]
        joined = "".join(texts)
        start = joined.find(match)
        if start < 0:
            break
        end = start + len(match)
        positions: List[Tuple[int, int]] = []
        cursor = 0
        for text in texts:
            positions.append((cursor, cursor + len(text)))
            cursor += len(text)
        touched = [
            idx
            for idx, (left, right) in enumerate(positions)
            if right > start and left < end
        ]
        if not touched:
            break
        first_idx, last_idx = touched[0], touched[-1]
        first_left, _ = positions[first_idx]
        last_left, _ = positions[last_idx]
        prefix = texts[first_idx][: max(0, start - first_left)]
        suffix = texts[last_idx][max(0, end - last_left) :]
        nodes[first_idx].text = (
            prefix + value + (suffix if first_idx == last_idx else "")
        )
        for idx in touched[1:-1]:
            nodes[idx].text = ""
        if last_idx != first_idx:
            nodes[last_idx].text = suffix
        changed += 1
        if not replace_all:
            break
    return changed


def _pptx_native_replace_text(
    target: ET.Element,
    target_kind: str,
    match: str,
    value: str,
    replace_all: bool = False,
) -> int:
    """Avoid matching across unrelated shapes when the target is an entire slide."""
    if target_kind == "slide":
        changed = 0
        containers: List[ET.Element] = []
        containers.extend(target.findall(".//p:sp", _NS))
        containers.extend(target.findall(".//a:tc", _NS))
        for container in containers:
            changed += _pptx_native_replace_span(
                container, match, value, replace_all=replace_all
            )
            if changed and not replace_all:
                break
        return changed
    return _pptx_native_replace_span(target, match, value, replace_all=replace_all)


def _pptx_native_set_text_preserving_container(element: ET.Element, value: str) -> None:
    value = str(value or "")
    nodes = _pptx_native_text_nodes(element)
    if not nodes:
        raise RuntimeError("Target contains no editable DrawingML text node.")
    nodes[0].text = value
    for node in nodes[1:]:
        node.text = ""


def _pptx_native_parent_map(root: ET.Element) -> Dict[ET.Element, ET.Element]:
    return {child: parent for parent in root.iter() for child in list(parent)}


def _pptx_native_shape_record(
    child: ET.Element,
    slide_id: str,
    shape_no: int,
    refs: Dict[str, Any],
    ref_parts: Dict[str, str],
    part_path: str,
    public_elements: List[Dict[str, Any]],
) -> None:
    target_id = f"{slide_id}/shape:{shape_no:03d}"
    refs[target_id] = child
    ref_parts[target_id] = part_path
    local = child.tag.rsplit("}", 1)[-1]
    kind = {
        "sp": "shape",
        "pic": "picture",
        "graphicFrame": "graphic_frame",
        "grpSp": "group",
        "cxnSp": "connector",
    }.get(local, local)
    c_nv_pr = child.find(".//p:cNvPr", _NS)
    name = str((c_nv_pr.get("name") if c_nv_pr is not None else "") or "")
    text = _pptx_native_visible_text(child).strip()
    record: Dict[str, Any] = {
        "id": target_id,
        "type": kind,
        "name": name[:250],
        "text": text[:1800],
    }
    public_elements.append(record)

    if local == "sp":
        for para_no, paragraph in enumerate(child.findall(".//a:p", _NS), start=1):
            paragraph_text = _pptx_native_visible_text(paragraph).strip()
            if not paragraph_text:
                continue
            pid = f"{target_id}/p:{para_no:02d}"
            refs[pid] = paragraph
            ref_parts[pid] = part_path
            public_elements.append(
                {
                    "id": pid,
                    "type": "paragraph",
                    "parent": target_id,
                    "text": paragraph_text[:1200],
                }
            )


def _pptx_native_build_model(data: bytes) -> Dict[str, Any]:
    """Build an addressable model of slides, shapes, paragraphs and table cells."""
    validation = _pptx_native_validate_package(data)
    if not validation.get("ok"):
        raise RuntimeError(
            "Source PPTX validation failed: "
            + "; ".join(validation.get("errors") or [])
        )

    with zipfile.ZipFile(io.BytesIO(data), "r") as z:
        names = set(z.namelist())
        presentation_xml = z.read("ppt/presentation.xml")
        presentation_rels_xml = z.read("ppt/_rels/presentation.xml.rels")
        content_types_xml = z.read("[Content_Types].xml")

        pres_ns = _pptx_native_register_namespaces(presentation_xml)
        rels_ns = _pptx_native_register_namespaces(presentation_rels_xml)
        ct_ns = _pptx_native_register_namespaces(content_types_xml)
        presentation_root = ET.fromstring(presentation_xml)
        presentation_rels_root = ET.fromstring(presentation_rels_xml)
        content_types_root = ET.fromstring(content_types_xml)

        rels_by_id: Dict[str, ET.Element] = {
            str(rel.get("Id") or ""): rel for rel in list(presentation_rels_root)
        }
        refs: Dict[str, Any] = {}
        ref_parts: Dict[str, str] = {}
        ref_kinds: Dict[str, str] = {}
        refs["document"] = presentation_root
        ref_parts["document"] = "ppt/presentation.xml"
        ref_kinds["document"] = "document"
        parts: Dict[str, Dict[str, Any]] = {
            "ppt/presentation.xml": {
                "root": presentation_root,
                "original_xml": presentation_xml,
                "namespaces": pres_ns,
            },
            "ppt/_rels/presentation.xml.rels": {
                "root": presentation_rels_root,
                "original_xml": presentation_rels_xml,
                "namespaces": rels_ns,
            },
            "[Content_Types].xml": {
                "root": content_types_root,
                "original_xml": content_types_xml,
                "namespaces": ct_ns,
            },
        }

        slides: List[Dict[str, Any]] = []
        public_elements: List[Dict[str, Any]] = []
        slide_by_path: Dict[str, Dict[str, Any]] = {}
        sld_id_list = presentation_root.find(".//p:sldIdLst", _NS)
        if sld_id_list is None:
            raise RuntimeError("PPTX presentation has no p:sldIdLst.")

        for index, sld_id_el in enumerate(list(sld_id_list), start=1):
            rid = str(sld_id_el.get(_r("id")) or "")
            rel = rels_by_id.get(rid)
            if rel is None or str(rel.get("Type") or "") != _REL_SLIDE:
                continue
            slide_path = _normalise_pptx_part_path(
                "ppt/presentation.xml", str(rel.get("Target") or "")
            )
            if slide_path not in names:
                continue
            raw = z.read(slide_path)
            slide_ns = _pptx_native_register_namespaces(raw)
            root = ET.fromstring(raw)
            parts[slide_path] = {
                "root": root,
                "original_xml": raw,
                "namespaces": slide_ns,
            }
            rels_path = os.path.join(
                os.path.dirname(slide_path),
                "_rels",
                os.path.basename(slide_path) + ".rels",
            ).replace("\\", "/")
            if rels_path in names:
                rel_raw = z.read(rels_path)
                rel_ns = _pptx_native_register_namespaces(rel_raw)
                rel_root = ET.fromstring(rel_raw)
                parts[rels_path] = {
                    "root": rel_root,
                    "original_xml": rel_raw,
                    "namespaces": rel_ns,
                }
            else:
                rel_root = None

            slide_id = f"slide:{index:03d}"
            refs[slide_id] = root
            ref_parts[slide_id] = slide_path
            ref_kinds[slide_id] = "slide"
            layout_path = ""
            if rel_root is not None:
                for slide_rel in list(rel_root):
                    if str(slide_rel.get("Type") or "") != _REL_SLIDE_LAYOUT:
                        continue
                    layout_path = _normalise_pptx_part_path(
                        slide_path, str(slide_rel.get("Target") or "")
                    )
                    break

            slide_record = {
                "id": slide_id,
                "index": index,
                "path": slide_path,
                "rels_path": rels_path,
                "layout_path": layout_path,
                "rid": rid,
                "numeric_id": int(sld_id_el.get("id") or 0),
                "sld_id_element": sld_id_el,
                "root": root,
                "rels_root": rel_root,
            }
            slides.append(slide_record)
            slide_by_path[slide_path] = slide_record

            sp_tree = root.find(".//p:cSld/p:spTree", _NS)
            shape_no = 0
            if sp_tree is not None:
                for child in list(sp_tree):
                    local = child.tag.rsplit("}", 1)[-1]
                    if local in {"nvGrpSpPr", "grpSpPr"}:
                        continue
                    shape_no += 1
                    before_count = len(public_elements)
                    _pptx_native_shape_record(
                        child,
                        slide_id,
                        shape_no,
                        refs,
                        ref_parts,
                        slide_path,
                        public_elements,
                    )
                    if len(public_elements) > before_count:
                        ref_kinds[f"{slide_id}/shape:{shape_no:03d}"] = public_elements[
                            before_count
                        ].get("type", "shape")

            table_no = 0
            for table in root.findall(".//a:tbl", _NS):
                table_no += 1
                table_id = f"{slide_id}/table:{table_no:02d}"
                refs[table_id] = table
                ref_parts[table_id] = slide_path
                ref_kinds[table_id] = "table"
                rows = table.findall("./a:tr", _NS)
                public_elements.append(
                    {
                        "id": table_id,
                        "type": "table",
                        "rows": len(rows),
                        "text": _pptx_native_visible_text(table).strip()[:1800],
                    }
                )
                for row_no, row in enumerate(rows, start=1):
                    for cell_no, cell in enumerate(row.findall("./a:tc", _NS), start=1):
                        cell_id = f"{table_id}/r:{row_no:02d}/c:{cell_no:02d}"
                        refs[cell_id] = cell
                        ref_parts[cell_id] = slide_path
                        ref_kinds[cell_id] = "cell"
                        public_elements.append(
                            {
                                "id": cell_id,
                                "type": "cell",
                                "parent": table_id,
                                "text": _pptx_native_visible_text(cell).strip()[:1000],
                            }
                        )

        # Populate kinds for every public target (including paragraphs/cells added by helpers).
        for element in public_elements:
            element_id = str(element.get("id") or "")
            if element_id:
                ref_kinds[element_id] = str(element.get("type") or "element")

        # Resolve each source slide's layout family. This is metadata only; native edits
        # never rewrite an existing slide merely because of its family. It lets additive
        # insertion apply the same divider-density guardrails as CREATE/REBUILD.
        try:
            source_profile = _extract_template_profile(data)
            layout_family_by_path = {
                str(layout.get("path") or ""): str(layout.get("family") or "content")
                for layout in (source_profile.get("layouts") or [])
            }
        except Exception:
            source_profile = {}
            layout_family_by_path = {}

        public_slides: List[Dict[str, Any]] = []
        for slide in slides:
            sid = slide["id"]
            family = layout_family_by_path.get(str(slide.get("layout_path") or ""), "")
            slide["layout_family"] = family
            structure = _extract_pptx_structure_for_native_slide(slide["root"])
            public_slides.append(
                {
                    "id": sid,
                    "index": slide["index"],
                    "title": structure.get("title", ""),
                    "text": structure.get("text", ""),
                    "path": slide["path"],
                    "layout_family": family,
                }
            )

    return {
        "source_bytes": data,
        "package_names": set(names),
        "parts": parts,
        "presentation_root": presentation_root,
        "presentation_rels_root": presentation_rels_root,
        "content_types_root": content_types_root,
        "source_profile": source_profile,
        "slides": slides,
        "refs": refs,
        "ref_parts": ref_parts,
        "ref_kinds": ref_kinds,
        "map": {
            "stats": {
                "slides": len(slides),
                "elements": len(public_elements),
                "text_shapes": sum(
                    1 for x in public_elements if x.get("type") == "shape"
                ),
                "pictures": sum(
                    1 for x in public_elements if x.get("type") == "picture"
                ),
                "tables": sum(1 for x in public_elements if x.get("type") == "table"),
            },
            "slides": public_slides,
            "elements": public_elements,
        },
    }


def _extract_pptx_structure_for_native_slide(root: ET.Element) -> Dict[str, str]:
    title = ""
    body: List[str] = []
    for sp in root.findall(".//p:sp", _NS):
        c_nv_pr = sp.find("./p:nvSpPr/p:cNvPr", _NS)
        ph = sp.find("./p:nvSpPr/p:nvPr/p:ph", _NS)
        name = str((c_nv_pr.get("name") if c_nv_pr is not None else "") or "")
        ph_type = str((ph.get("type") if ph is not None else "") or "")
        role = _placeholder_role(ph_type, name)
        texts = _texts_from_shape(sp)
        if not texts:
            continue
        if role == "title" and not title:
            title = texts[0]
            body.extend(texts[1:])
        elif role not in {"slide_number", "footer"}:
            body.extend(texts)
    if not title and body:
        title = body.pop(0)
    return {
        "title": _strip_inline(title),
        "text": "\n".join(_strip_inline(x) for x in body if _strip_inline(x))[:2500],
    }


def _pptx_native_map_text(model: Dict[str, Any], max_chars: int = 60000) -> str:
    dmap = model.get("map") or {}
    lines = [
        "PPTX_MAP "
        + json.dumps(
            dmap.get("stats") or {}, ensure_ascii=False, separators=(",", ":")
        ),
        "DOCUMENT document",
    ]
    elements_by_slide: Dict[str, List[Dict[str, Any]]] = {}
    for element in dmap.get("elements") or []:
        sid = str(element.get("id") or "").split("/", 1)[0]
        elements_by_slide.setdefault(sid, []).append(element)
    for slide in dmap.get("slides") or []:
        sid = str(slide.get("id") or "")
        lines.append(
            f"SLIDE {sid} "
            + json.dumps(
                {
                    "index": slide.get("index"),
                    "title": slide.get("title"),
                    "text": slide.get("text"),
                },
                ensure_ascii=False,
                separators=(",", ":"),
            )
        )
        for element in elements_by_slide.get(sid, []):
            payload = {
                key: value
                for key, value in element.items()
                if key not in {"id"} and value not in ("", None, False, 0, [])
            }
            lines.append(
                f"{str(element.get('type') or 'element').upper()} {element.get('id')} "
                + json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
            )
    out = "\n".join(lines)
    limit = max(8000, int(max_chars or 60000))
    if len(out) <= limit:
        return out
    # Keep all slide summaries first, then as many element lines as fit.
    compact = [lines[0]] + [line for line in lines[1:] if line.startswith("SLIDE ")]
    remaining = [line for line in lines[1:] if not line.startswith("SLIDE ")]
    for line in remaining:
        candidate = "\n".join(compact + [line])
        if len(candidate) > limit:
            break
        compact.append(line)
    return "\n".join(compact)[:limit]


def _pptx_native_xml_fragments(
    model: Dict[str, Any], target_ids: List[str], max_chars: int = 16000
) -> str:
    refs = model.get("refs") or {}
    parts: List[str] = []
    seen = set()
    for target_id in target_ids or []:
        target_id = str(target_id or "").strip()
        if not target_id or target_id in seen:
            continue
        seen.add(target_id)
        element = refs.get(target_id)
        if not isinstance(element, ET.Element):
            continue
        raw = ET.tostring(element, encoding="unicode")
        parts.append(f"\n### XML {target_id}\n{raw}")
        if sum(len(item) for item in parts) >= max_chars:
            break
    joined = "".join(parts)
    return joined[: max(2000, int(max_chars or 16000))]


async def _pptx_native_plan_edit(
    *,
    base_url: str,
    api_key: str,
    model_name: str,
    subject: str,
    instructions: str,
    audience: str,
    language: str,
    conversation_context: str,
    supplementary_source_text: str,
    document_map: str,
    desired_slide_count: int,
    source_slide_count: int,
    forced_strategy: str,
    temperature: float,
    max_tokens: int,
    timeout_seconds: int,
    retry_attempts: int,
    retry_backoff_seconds: float,
    debug: bool,
    debug_log_json: bool,
) -> Dict[str, Any]:
    force_text = ""
    if forced_strategy == "native_edit":
        force_text = (
            " The caller explicitly forces native_edit. Do not choose rebuild. If the request "
            "cannot be represented by the supported native operations, set native_supported=false "
            "and explain why instead of inventing unsupported operations."
        )
    system = (
        "You are the planning layer of a native Microsoft PowerPoint OOXML editor. "
        "The source PPTX is authoritative. Prefer native_edit for precise/local changes that can "
        "be expressed with the supported native operations. Native edit also supports ADDITIVE authoring: "
        "insert one or more new text/content slides before or after an existing slide while preserving "
        "all pre-existing slides byte-for-byte. Prefer this additive native path when the user asks to "
        "add slides/sections to an existing deck and explicitly or implicitly wants the existing work kept. "
        "Choose rebuild for broad storytelling changes, whole-deck rewriting/translation, transformations "
        "that intentionally rewrite existing slides, creating or editing charts/SmartArt, replacing media "
        "with new external assets, changing masters/themes/layouts, animations/transitions, notes/comments, "
        "or anything that cannot be safely expressed by the native DSL. Native-supported operations are: "
        "replace text in a slide/shape/paragraph/table cell, set text in an existing shape/paragraph/cell, "
        "delete an existing shape, delete/move/clone existing slides, and insert new template-driven "
        "content slides with slides.insert. Clone means duplicate existing content; slides.insert is the "
        "operation for genuinely new authored slide content. Preserve every unmentioned object and "
        "package part. Never invent target IDs; every target must exist in PPTX_MAP. "
        "When several new slides form one contiguous insertion, plan them as ONE work unit anchored "
        "to the existing slide before/after which they belong; do not fragment one insertion block across "
        "multiple work units. Classify the transformation with operation_family. Use additive_insert "
        "whenever genuinely new slides are added while existing work should survive. In that case, "
        "expected_slide_delta is the net number of slides to add (negative for net deletion), and the "
        "work unit must describe the insertion as a whole instead of targeting source body shapes. "
        "If no change is required, set no_changes=true. Return only valid JSON. "
        'Schema: {"scope":"local|slides|deck","strategy":"native_edit|rebuild",'
        '"operation_family":"precise_edit|additive_insert|structural_edit|rebuild",'
        '"expected_slide_delta":0,"native_supported":true,"unsupported_reason":"","no_changes":false,'
        '"summary":"","work_units":[{"id":"W001","target_ids":["slide:001"],'
        '"intent":"...","preserve":"..."}]}' + force_text
    )
    parsed = await _call_openai_compatible_json(
        base_url=base_url,
        api_key=api_key,
        model=model_name,
        system=system,
        user_payload={
            "subject": subject,
            "instructions": instructions,
            "audience": audience,
            "language": language,
            "conversation_context": conversation_context,
            "supplementary_source_text": supplementary_source_text,
            "desired_final_slide_count": int(desired_slide_count or 0),
            "source_slide_count": int(source_slide_count or 0),
            "PPTX_MAP": document_map,
        },
        temperature=temperature,
        max_tokens=max_tokens,
        timeout_seconds=timeout_seconds,
        retry_attempts=retry_attempts,
        retry_backoff_seconds=retry_backoff_seconds,
        operation_name="PPTX native global planning",
        debug=debug,
        debug_log_json=debug_log_json,
    )
    if not isinstance(parsed, dict):
        raise RuntimeError("PPTX native planner returned a non-object JSON payload.")
    strategy = str(parsed.get("strategy") or "native_edit").strip().lower()
    if strategy not in {"native_edit", "rebuild"}:
        strategy = "native_edit"
    if forced_strategy == "native_edit":
        strategy = "native_edit"
    scope = str(parsed.get("scope") or "deck").strip().lower()
    if scope not in {"local", "slides", "deck"}:
        scope = "deck"
    units = (
        parsed.get("work_units") if isinstance(parsed.get("work_units"), list) else []
    )
    clean_units: List[Dict[str, Any]] = []
    for idx, unit in enumerate(units[:160], start=1):
        if not isinstance(unit, dict):
            continue
        tids = (
            unit.get("target_ids") if isinstance(unit.get("target_ids"), list) else []
        )
        clean_units.append(
            {
                "id": str(unit.get("id") or f"W{idx:03d}"),
                "target_ids": [str(x) for x in tids if str(x).strip()][:80],
                "intent": str(unit.get("intent") or "")[:1200],
                "preserve": str(unit.get("preserve") or "")[:800],
            }
        )
    operation_family = str(parsed.get("operation_family") or "").strip().lower()
    if operation_family not in {
        "precise_edit",
        "additive_insert",
        "structural_edit",
        "rebuild",
    }:
        operation_family = "rebuild" if strategy == "rebuild" else "precise_edit"
    try:
        expected_slide_delta = int(parsed.get("expected_slide_delta") or 0)
    except Exception:
        expected_slide_delta = 0

    # When the caller supplied an explicit final count, it is a deterministic structural
    # constraint and therefore stronger than the LLM's classification.
    if int(desired_slide_count or 0) > 0 and int(source_slide_count or 0) > 0:
        explicit_delta = int(desired_slide_count) - int(source_slide_count)
        if explicit_delta != 0 and strategy == "native_edit":
            expected_slide_delta = explicit_delta
            if explicit_delta > 0:
                operation_family = "additive_insert"
            elif operation_family == "precise_edit":
                operation_family = "structural_edit"

    # Additive authoring is deliberately one coherent work unit. This prevents a plan
    # such as "add three slides" from being decomposed into three edits of nearby source
    # shapes. The execution planner still receives the full request and PPTX_MAP and can
    # select the correct before/after anchor.
    if (
        strategy == "native_edit"
        and operation_family == "additive_insert"
        and not bool(parsed.get("no_changes"))
    ):
        clean_units = [
            {
                "id": "W001",
                "target_ids": ["document"],
                "intent": instructions
                or subject
                or str(parsed.get("summary") or "Add new slides"),
                "preserve": (
                    "Preserve every pre-existing slide byte-for-byte except for any explicitly requested "
                    "edits to existing content. Create genuinely new authored slides with slides.insert."
                ),
            }
        ]
    elif (
        strategy == "native_edit"
        and not clean_units
        and not bool(parsed.get("no_changes"))
    ):
        clean_units = [
            {
                "id": "W001",
                "target_ids": ["document"],
                "intent": instructions or subject,
                "preserve": "Preserve every unmentioned slide and OOXML object.",
            }
        ]
    return {
        "scope": scope,
        "strategy": strategy,
        "operation_family": operation_family,
        "expected_slide_delta": expected_slide_delta,
        "native_supported": bool(parsed.get("native_supported", True)),
        "unsupported_reason": str(parsed.get("unsupported_reason") or "").strip(),
        "no_changes": bool(parsed.get("no_changes")),
        "summary": str(parsed.get("summary") or "").strip(),
        "work_units": clean_units,
    }


async def _pptx_native_generate_operations(
    *,
    base_url: str,
    api_key: str,
    model_name: str,
    subject: str,
    instructions: str,
    language: str,
    conversation_context: str,
    supplementary_source_text: str,
    global_plan: Dict[str, Any],
    work_units: List[Dict[str, Any]],
    document_map: str,
    xml_fragments: str,
    prior_operations: List[Dict[str, Any]],
    desired_slide_count: int,
    retry_feedback: str,
    temperature: float,
    max_tokens: int,
    timeout_seconds: int,
    retry_attempts: int,
    retry_backoff_seconds: float,
    debug: bool,
    debug_log_json: bool,
) -> Dict[str, Any]:
    system = (
        "You are the execution-planning layer of a native PowerPoint OOXML editor. Produce only "
        "operations in PPTX_EDIT_DSL; never return raw OOXML and never regenerate the deck. The "
        "executor applies operations to the ORIGINAL PPTX and preserves every unmentioned package "
        "part byte-for-byte. Use the smallest operation that satisfies the request. Never invent IDs. "
        "Supported operations and fields:\n"
        "- text.replace: target, match, value, optional all, allow_missing\n"
        "- shape.set_text: target existing text shape, value\n"
        "- paragraph.set_text: target existing paragraph, value\n"
        "- cell.set: target existing table cell, value\n"
        "- shape.delete: target existing shape/picture/graphic frame\n"
        "- slide.delete: target existing slide\n"
        "- slide.move: target existing slide, anchor existing slide, where='before|after'\n"
        "- slide.clone: target existing slide, anchor existing slide, where='before|after'\n"
        "- slides.insert: anchor existing slide, where='before|after', slides=[new slide specs]\n"
        "  Each new slide spec uses kind='content|content_visual|section', title, optional subtitle, "
        "paragraphs=[{level,text,style}], optional visual_suggestion, visual_priority=0..3 and layout_variant.\n"
        "  Use ONE slides.insert operation for a contiguous block of multiple new slides so their order is stable.\n"
        "  A narrative 'section of N slides' normally means N content slides sharing a topic, not an extra physical divider. "
        "Only emit kind='section' when a real divider is explicitly warranted by the existing section policy.\n"
        "- document.noop\n"
        "Do not edit charts, SmartArt, media binaries, masters, layouts, themes, animations, "
        "transitions, notes or comments. Do not use slide.clone to fabricate content that does not "
        "already exist; use slides.insert for new authored content. The inserted slides are rendered "
        "with layouts already present in the source PPTX. For a newly inserted slide that genuinely benefits "
        "from a PHOTOGRAPH, set visual_kind='photo', keep visual_suggestion concise, provide image_search_query "
        "as a short precise English stock-photo phrase, and image_search_fallback_query as a broader 2-5 word English "
        "query using common terms while staying semantically faithful. The fallback is used only if the precise search returns no result. For charts, diagrams, "
        "maps, icons or illustrations use visual_kind='chart|diagram|map|icon|illustration' and do not pretend a stock "
        "photo can replace that visual; the renderer will keep a placeholder for those. Existing slides must not be rewritten merely "
        "to harmonize them with inserted slides. If global_plan.operation_family is additive_insert, at least one "
        "slides.insert operation MUST create the requested new authored slides; shape.set_text/paragraph.set_text are "
        "not substitutes for adding slides. Honor global_plan.expected_slide_delta and desired_final_slide_count. "
        "prior_operations_already_planned contains operations from earlier batches; do not duplicate them. Return only valid JSON. "
        'Schema: {"operations":[{"op":"text.replace","target":"slide:001/shape:002",'
        '"match":"2025","value":"2026"}],"summary":"...","requires_rebuild":false,'
        '"unsupported_reason":""}'
    )
    if str(retry_feedback or "").strip():
        system += (
            " This is a corrective retry after native-operation preflight rejected the previous payload. "
            "Follow retry_feedback exactly. Preserve the requested intent, do not rewrite unrelated existing slides, "
            "and use slides.insert for genuinely new authored slides. Every non-section inserted slide needs complete body content."
        )
    parsed = await _call_openai_compatible_json(
        base_url=base_url,
        api_key=api_key,
        model=model_name,
        system=system,
        user_payload={
            "subject": subject,
            "instructions": instructions,
            "language": language,
            "conversation_context": conversation_context,
            "supplementary_source_text": supplementary_source_text,
            "global_plan": global_plan,
            "current_work_units": work_units,
            "PPTX_MAP": document_map,
            "TARGET_XML_FRAGMENTS": xml_fragments,
            "prior_operations_already_planned": prior_operations,
            "desired_final_slide_count": int(desired_slide_count or 0),
            **(
                {"retry_feedback": str(retry_feedback).strip()}
                if str(retry_feedback or "").strip()
                else {}
            ),
        },
        temperature=temperature,
        max_tokens=max_tokens,
        timeout_seconds=timeout_seconds,
        retry_attempts=retry_attempts,
        retry_backoff_seconds=retry_backoff_seconds,
        operation_name="PPTX native edit operations",
        debug=debug,
        debug_log_json=debug_log_json,
    )
    if not isinstance(parsed, dict):
        raise RuntimeError("PPTX native editor returned a non-object JSON payload.")
    return parsed


def _pptx_native_coerce_insert_spec(raw: Any) -> Dict[str, Any]:
    """Convert one additive LLM slide spec without splitting it into extra slides."""
    if not isinstance(raw, dict):
        raise RuntimeError("slides.insert contains a non-object slide specification.")
    kind = str(raw.get("kind") or raw.get("type") or "content").strip().lower()
    visual = _strip_inline(
        raw.get("visual_suggestion")
        or raw.get("visual_prompt")
        or raw.get("image_placeholder")
        or raw.get("image_prompt")
        or ""
    )
    if kind in {"divider", "intercalaire"}:
        kind = "section"
    elif kind in {"visual", "image", "content_visual"} or visual:
        kind = "content_visual"
    elif kind not in {"content", "section"}:
        # Additive authoring intentionally does not create a second cover/title deck.
        kind = "content"

    title = _strip_inline(raw.get("title") or raw.get("titre") or "")
    if not title:
        raise RuntimeError("Every slides.insert slide requires a non-empty title.")

    points = (
        raw.get("paragraphs")
        or raw.get("points")
        or raw.get("bullets")
        or raw.get("items")
        or raw.get("body")
        or raw.get("content")
        or raw.get("text")
        or raw.get("body_text")
        or raw.get("content_text")
        or raw.get("content_markdown")
        or []
    )
    # Some models wrap authored slide content one level deeper. Accept common
    # semantic containers rather than silently dropping valid body text.
    if isinstance(points, dict):
        points = (
            points.get("paragraphs")
            or points.get("points")
            or points.get("bullets")
            or points.get("items")
            or points.get("body")
            or points.get("content")
            or points.get("text")
            or points.get("content_markdown")
            or []
        )
    paragraphs: List[Tuple[int, str, str]] = []
    if isinstance(points, list):
        for item in points:
            # _pptx_native_validate_operations already normalizes inserted paragraphs
            # to the internal (level, text, style) tuple form. The preparation layer
            # runs normalization again, so this function must be idempotent.
            if isinstance(item, (tuple, list)) and len(item) >= 2:
                try:
                    level = max(0, min(int(item[0] or 0), 3))
                except Exception:
                    level = 0
                text = _strip_inline(item[1])
                style = str(item[2] if len(item) >= 3 else "bullet").strip().lower()
                if style not in {"bullet", "plain", "strong", "num", "mono"}:
                    style = "bullet"
                point = (level, text, style) if text else None
            else:
                point = _coerce_point(item)
            if point and not _is_speaker_notes_label(point[1]):
                paragraphs.append(point)
    elif isinstance(points, str):
        for line in points.splitlines():
            clean_line = re.sub(r"^\s*(?:[-*+]\s+|\d+[.)]\s+)", "", line).strip()
            point = _coerce_point(clean_line)
            if point:
                paragraphs.append(point)
    paragraphs = _meaningful_paragraphs(paragraphs)

    if kind != "section" and not paragraphs:
        raise RuntimeError(
            "PPTX_INSERT_REPLAN_REQUIRED: New content slide "
            f"{title!r} has no body paragraphs after normalization. "
            "Return its authored body using paragraphs, points, bullets, items, body, content or text; "
            "do not emit a title-only content slide."
        )

    if kind == "section":
        # A physical divider intentionally carries no body content.
        paragraphs = []
        visual = ""

    visual_kind = (
        str(
            raw.get("visual_kind")
            or raw.get("image_kind")
            or raw.get("visual_type")
            or "auto"
        )
        .strip()
        .lower()
    )
    if visual_kind not in {
        "auto",
        "photo",
        "chart",
        "diagram",
        "map",
        "icon",
        "illustration",
        "none",
    }:
        visual_kind = "auto"
    image_search_query = _strip_inline(
        raw.get("image_search_query")
        or raw.get("unsplash_query")
        or raw.get("photo_query")
        or ""
    )
    image_search_fallback_query = _strip_inline(
        raw.get("image_search_fallback_query")
        or raw.get("unsplash_fallback_query")
        or raw.get("photo_fallback_query")
        or ""
    )

    spec: Dict[str, Any] = {
        "kind": kind,
        "title": title,
        "paragraphs": paragraphs,
        "visual_suggestion": visual,
        "visual_priority": _visual_priority_value(
            raw.get("visual_priority"), 2 if visual else 0
        ),
        "visual_kind": visual_kind,
        "image_search_query": image_search_query,
        "image_search_fallback_query": image_search_fallback_query,
        "layout_variant": _strip_inline(
            raw.get("layout_variant")
            or raw.get("design_variant")
            or raw.get("visual_position")
            or ""
        ),
        "plan_section_id": str(
            raw.get("plan_section_id")
            or raw.get("section_id")
            or raw.get("section")
            or ""
        ).strip(),
    }
    # Internal resolved assets are attached only after LLM planning. Preserve them
    # across the idempotent normalization pass, but never ask the model to emit them.
    # JSON from the LLM can never contain bytes, so this only keeps real assets.
    asset = raw.get("_native_image_asset")
    if isinstance(asset, dict) and isinstance(asset.get("bytes"), (bytes, bytearray)):
        spec["_native_image_asset"] = asset
    subtitle = _strip_inline(raw.get("subtitle") or raw.get("sous_titre") or "")
    if subtitle:
        spec["subtitle"] = subtitle
    return spec


def _pptx_native_existing_visual_slide_ids(model: Dict[str, Any]) -> set[str]:
    """Best-effort visual occupancy map; existing visuals are never removed."""
    visual_slides: set[str] = set()
    for element in (model.get("map") or {}).get("elements") or []:
        eid = str(element.get("id") or "")
        sid = eid.split("/", 1)[0]
        if not sid.startswith("slide:"):
            continue
        kind = str(element.get("type") or "")
        name = (
            unicodedata.normalize("NFKD", str(element.get("name") or ""))
            .encode("ascii", "ignore")
            .decode("ascii")
            .lower()
        )
        text = (
            unicodedata.normalize("NFKD", str(element.get("text") or ""))
            .encode("ascii", "ignore")
            .decode("ascii")
            .lower()
        )
        if (
            kind == "picture"
            or "zone visuelle" in name
            or text.startswith("visuel suggere")
        ):
            visual_slides.add(sid)
    return visual_slides


def _pptx_native_prepare_insert_specs(
    model: Dict[str, Any],
    operations: List[Dict[str, Any]],
    *,
    min_visual_priority: int = 2,
    max_visual_fraction: float = 0.30,
    visual_min_gap_slides: int = 2,
    max_structural_fraction: float = 0.30,
    min_content_slides_per_divider: int = 2,
    long_deck_max_dividers: int = 4,
) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    """Normalize additive slides and apply generation guardrails only to NEW content.

    Existing slides remain authoritative and are never rewritten to satisfy a quota.
    Visual quota uses any remaining global capacity; priority-3 new visuals retain the
    same must-keep semantics as CREATE/REBUILD. Divider rules only prevent newly added
    structural bloat and never remove existing dividers.
    """
    prepared = copy.deepcopy(operations)
    insert_refs: List[Tuple[Dict[str, Any], int]] = []
    all_specs: List[Dict[str, Any]] = []
    delete_count = 0
    clone_count = 0
    for op in prepared:
        name = str(op.get("op") or "")
        if name == "slide.delete":
            delete_count += 1
        elif name == "slide.clone":
            clone_count += 1
        if name != "slides.insert":
            continue
        raw_slides = op.get("slides") or []
        normalized = [_pptx_native_coerce_insert_spec(raw) for raw in raw_slides]
        op["slides"] = normalized
        for idx, spec in enumerate(normalized):
            insert_refs.append((op, idx))
            all_specs.append(spec)

    if not all_specs:
        return prepared, {
            "inserted": 0,
            "final_slide_count": len(model.get("slides") or [])
            - delete_count
            + clone_count,
        }

    existing_count = len(model.get("slides") or [])
    final_count = existing_count - delete_count + clone_count + len(all_specs)
    if final_count < 1:
        raise RuntimeError(
            "Native slide operations would leave the presentation empty."
        )

    # ----- Visual policy: preserve existing visuals; only budget NEW suggestions. -----
    existing_visual_count = len(_pptx_native_existing_visual_slide_ids(model))
    try:
        fraction = max(0.0, min(1.0, float(max_visual_fraction)))
    except Exception:
        fraction = 0.30
    global_cap = max(0, int(round(final_count * fraction)))
    remaining_visual_capacity = max(0, global_cap - existing_visual_count)
    eligible_new = sum(
        1 for spec in all_specs if str(spec.get("kind") or "") != "section"
    )
    effective_fraction = (
        min(1.0, remaining_visual_capacity / max(1, eligible_new))
        if eligible_new
        else 0.0
    )
    visual_payload = _apply_visual_policy_to_llm_payload(
        {"slides": all_specs},
        min_priority=int(min_visual_priority or 2),
        max_visual_fraction=effective_fraction,
        min_gap_slides=int(visual_min_gap_slides or 2),
        debug=False,
    )
    all_specs = list((visual_payload or {}).get("slides") or all_specs)
    for (op, idx), spec in zip(insert_refs, all_specs):
        if not str(spec.get("visual_suggestion") or "").strip():
            spec["image_search_query"] = ""
            spec["image_search_fallback_query"] = ""
            spec["visual_kind"] = "none"
            spec.pop("_native_image_asset", None)
        op["slides"][idx] = spec

    # ----- Divider-density policy for NEW divider slides only. -----
    existing_families = [
        str(slide.get("layout_family") or "") for slide in model.get("slides") or []
    ]
    existing_dividers = sum(1 for family in existing_families if family == "section")
    existing_titles = sum(
        1 for family in existing_families if family in {"title", "title_visual"}
    )
    new_dividers = [
        idx
        for idx, spec in enumerate(all_specs)
        if str(spec.get("kind") or "") == "section"
    ]
    new_titles = sum(
        1
        for spec in all_specs
        if str(spec.get("kind") or "") in {"title", "title_visual"}
    )

    if final_count <= 7:
        allowed_new_dividers = 0
    elif final_count <= 11:
        allowed_new_dividers = max(0, 1 - existing_dividers)
    else:
        try:
            structural_fraction = max(0.10, min(0.50, float(max_structural_fraction)))
        except Exception:
            structural_fraction = 0.30
        max_structural = max(1, int(final_count * structural_fraction))
        structural_remaining = max(
            0,
            max_structural - existing_titles - existing_dividers - new_titles,
        )
        divider_cap_remaining = max(
            0, int(long_deck_max_dividers or 4) - existing_dividers
        )
        allowed_new_dividers = min(structural_remaining, divider_cap_remaining)

    if len(new_dividers) > allowed_new_dividers:
        raise RuntimeError(
            f"slides.insert proposes {len(new_dividers)} new divider slide(s), but only "
            f"{allowed_new_dividers} are allowed for the final {final_count}-slide deck. "
            "Keep the new section as narrative metadata/content instead of adding structural slides."
        )

    min_after = max(1, int(min_content_slides_per_divider or 2))
    for pos in new_dividers:
        following_content = 0
        for later in all_specs[pos + 1 :]:
            if str(later.get("kind") or "") == "section":
                break
            following_content += 1
        if following_content < min_after:
            raise RuntimeError(
                f"New divider '{all_specs[pos].get('title')}' introduces only {following_content} "
                f"new content slide(s); at least {min_after} are required."
            )

    return prepared, {
        "inserted": len(all_specs),
        "final_slide_count": final_count,
        "existing_visual_slides": existing_visual_count,
        "new_visual_capacity": remaining_visual_capacity,
        "new_dividers": len(new_dividers),
        "allowed_new_dividers": allowed_new_dividers,
    }


def _pptx_native_validate_operations(
    payload: Any,
    model: Dict[str, Any],
    max_operations: int = 500,
    desired_slide_count: int = 0,
    expected_slide_delta: int = 0,
) -> Tuple[List[Dict[str, Any]], bool, str]:
    if not isinstance(payload, dict):
        raise RuntimeError("Native PPTX operation response must be a JSON object.")
    if bool(payload.get("requires_rebuild")):
        return [], True, str(payload.get("unsupported_reason") or "").strip()
    raw = payload.get("operations") or []
    if not isinstance(raw, list):
        raise RuntimeError("Native PPTX operations must be a JSON list.")
    refs = model.get("refs") or {}
    ref_kinds = model.get("ref_kinds") or {}
    limit = max(1, min(2000, int(max_operations or 500)))
    out: List[Dict[str, Any]] = []
    for idx, item in enumerate(raw[:limit], start=1):
        if not isinstance(item, dict):
            raise RuntimeError(f"Operation {idx} is not a JSON object.")
        op = str(item.get("op") or "").strip()
        if op not in _PPTX_NATIVE_ALLOWED_OPS:
            raise RuntimeError(f"Unsupported PPTX native operation: {op!r}")
        if op == "document.noop":
            out.append(dict(item))
            continue
        if op == "slides.insert":
            anchor = str(item.get("anchor") or "").strip()
            if anchor not in refs or str(ref_kinds.get(anchor) or "") != "slide":
                raise RuntimeError(
                    f"Operation {idx}: slides.insert requires a valid existing slide anchor."
                )
            where = str(item.get("where") or "after").strip().lower()
            if where not in {"before", "after"}:
                raise RuntimeError(
                    f"Operation {idx}: slides.insert where must be 'before' or 'after'."
                )
            raw_slides = item.get("slides")
            if not isinstance(raw_slides, list) or not raw_slides:
                raise RuntimeError(
                    f"Operation {idx}: slides.insert requires a non-empty slides list."
                )
            if len(raw_slides) > 40:
                raise RuntimeError(
                    f"Operation {idx}: slides.insert is limited to 40 slides per operation."
                )
            clean_item = dict(item)
            clean_item["where"] = where
            clean_item["slides"] = [
                _pptx_native_coerce_insert_spec(raw) for raw in raw_slides
            ]
            out.append(clean_item)
            continue
        target_name = str(item.get("target") or "").strip()
        if target_name not in refs:
            raise RuntimeError(f"Operation {idx}: unknown target {target_name!r}")
        kind = str(ref_kinds.get(target_name) or "")
        if op in {"slide.delete", "slide.move", "slide.clone"} and kind != "slide":
            raise RuntimeError(f"Operation {idx}: {op} requires a slide target.")
        if op == "shape.delete" and kind not in {
            "shape",
            "picture",
            "graphic_frame",
            "group",
            "connector",
        }:
            raise RuntimeError(
                f"Operation {idx}: shape.delete requires a shape target."
            )
        if op == "shape.set_text":
            if kind != "shape":
                raise RuntimeError(
                    f"Operation {idx}: shape.set_text requires a text shape target."
                )
            if not _pptx_native_text_nodes(refs.get(target_name)):
                raise RuntimeError(
                    "PPTX_NATIVE_REPLAN_REQUIRED: "
                    f"Operation {idx} targets {target_name}, but that shape contains no editable DrawingML text node. "
                    "Choose an actually editable text target, or use slides.insert when the user asked to add new slides."
                )
        if op == "paragraph.set_text":
            if kind != "paragraph":
                raise RuntimeError(
                    f"Operation {idx}: paragraph.set_text requires a paragraph target."
                )
            if not _pptx_native_text_nodes(refs.get(target_name)):
                raise RuntimeError(
                    "PPTX_NATIVE_REPLAN_REQUIRED: "
                    f"Operation {idx} targets {target_name}, but that paragraph has no editable DrawingML text node."
                )
        if op == "cell.set":
            if kind != "cell":
                raise RuntimeError(
                    f"Operation {idx}: cell.set requires a table cell target."
                )
            if not _pptx_native_text_nodes(refs.get(target_name)):
                raise RuntimeError(
                    "PPTX_NATIVE_REPLAN_REQUIRED: "
                    f"Operation {idx} targets {target_name}, but that table cell has no editable DrawingML text node."
                )
        if op == "slide.move":
            anchor = str(item.get("anchor") or "").strip()
            if anchor not in refs or str(ref_kinds.get(anchor) or "") != "slide":
                raise RuntimeError(
                    f"Operation {idx}: slide.move requires a valid slide anchor."
                )
        if op == "slide.clone":
            anchor = str(item.get("anchor") or target_name).strip()
            if anchor not in refs or str(ref_kinds.get(anchor) or "") != "slide":
                raise RuntimeError(
                    f"Operation {idx}: slide.clone requires a valid slide anchor."
                )
        out.append(dict(item))

    # Deterministic structural preflight. A local text edit must never masquerade as
    # "add N slides": verify the net slide effect before touching the package.
    existing_count = len(model.get("slides") or [])
    projected_count = existing_count
    for op_item in out:
        op_name = str(op_item.get("op") or "")
        if op_name == "slide.delete":
            projected_count -= 1
        elif op_name == "slide.clone":
            projected_count += 1
        elif op_name == "slides.insert":
            projected_count += len(op_item.get("slides") or [])

    desired = int(desired_slide_count or 0)
    expected_delta = int(expected_slide_delta or 0)
    if desired > 0 and projected_count != desired:
        raise RuntimeError(
            "PPTX_NATIVE_REPLAN_REQUIRED: "
            f"The source deck has {existing_count} slides and the proposed native operations project {projected_count}, "
            f"but the requested final count is {desired}. Use slide structural operations such as slides.insert/clone/delete; "
            "do not simulate an addition by overwriting existing shapes."
        )
    if expected_delta != 0 and (projected_count - existing_count) != expected_delta:
        raise RuntimeError(
            "PPTX_NATIVE_REPLAN_REQUIRED: "
            f"The native plan expects a net slide delta of {expected_delta:+d}, but the proposed operations produce "
            f"{projected_count - existing_count:+d}. Use structural slide operations matching the requested transformation."
        )
    return out, False, ""


def _pptx_native_next_relationship_id(rels_root: ET.Element) -> str:
    used = {str(rel.get("Id") or "") for rel in list(rels_root)}
    nums = []
    for rid in used:
        match = re.fullmatch(r"rId(\d+)", rid)
        if match:
            nums.append(int(match.group(1)))
    candidate = max(nums or [0]) + 1
    while f"rId{candidate}" in used:
        candidate += 1
    return f"rId{candidate}"


def _pptx_native_next_slide_part(model: Dict[str, Any]) -> str:
    names = set(model.get("package_names") or set()) | set(
        (model.get("parts") or {}).keys()
    )
    nums = []
    for name in names:
        match = re.fullmatch(r"ppt/slides/slide(\d+)\.xml", str(name))
        if match:
            nums.append(int(match.group(1)))
    candidate = max(nums or [0]) + 1
    while f"ppt/slides/slide{candidate}.xml" in names:
        candidate += 1
    return f"ppt/slides/slide{candidate}.xml"


def _pptx_native_add_slide_content_type(model: Dict[str, Any], slide_path: str) -> None:
    root = model["content_types_root"]
    part_name = "/" + slide_path.lstrip("/")
    for child in list(root):
        if (
            child.tag == _q(_NS_CT, "Override")
            and str(child.get("PartName") or "") == part_name
        ):
            return
    ET.SubElement(
        root,
        _q(_NS_CT, "Override"),
        {"PartName": part_name, "ContentType": _CT_SLIDE},
    )


def _pptx_native_remove_slide_content_type(
    model: Dict[str, Any], slide_path: str
) -> None:
    root = model["content_types_root"]
    part_name = "/" + slide_path.lstrip("/")
    for child in list(root):
        if (
            child.tag == _q(_NS_CT, "Override")
            and str(child.get("PartName") or "") == part_name
        ):
            root.remove(child)


def _pptx_native_relative_target(source_part: str, target_part: str) -> str:
    base_dir = os.path.dirname(source_part)
    rel = os.path.relpath(target_part, base_dir or ".").replace("\\", "/")
    return rel


def _pptx_native_find_slide(model: Dict[str, Any], target_id: str) -> Dict[str, Any]:
    for slide in model.get("slides") or []:
        if str(slide.get("id") or "") == target_id:
            return slide
    raise RuntimeError(f"Unknown slide target {target_id!r}")


def _pptx_native_reorder_slide_id(
    model: Dict[str, Any], target_id: str, anchor_id: str, where: str
) -> None:
    target = _pptx_native_find_slide(model, target_id)
    anchor = _pptx_native_find_slide(model, anchor_id)
    if target is anchor:
        return
    sld_list = model["presentation_root"].find(".//p:sldIdLst", _NS)
    if sld_list is None:
        raise RuntimeError("Presentation has no slide id list.")
    target_el = target["sld_id_element"]
    anchor_el = anchor["sld_id_element"]
    children = list(sld_list)
    if target_el not in children or anchor_el not in children:
        raise RuntimeError("Slide order elements are detached.")
    sld_list.remove(target_el)
    children = list(sld_list)
    anchor_index = children.index(anchor_el)
    insert_at = anchor_index + (1 if str(where).lower() != "before" else 0)
    sld_list.insert(insert_at, target_el)


def _pptx_native_remove_rid_references(root: ET.Element, rid: str) -> None:
    """Remove presentation-level child elements that reference a deleted slide rId."""
    parent_map = _pptx_native_parent_map(root)
    for element in list(root.iter()):
        if element is root:
            continue
        if str(element.get(_r("id")) or "") != rid:
            continue
        parent = parent_map.get(element)
        if parent is not None:
            try:
                parent.remove(element)
            except ValueError:
                pass


def _pptx_native_delete_slide(
    model: Dict[str, Any], target_id: str, deleted_parts: set[str]
) -> None:
    slides = model.get("slides") or []
    if len(slides) <= 1:
        raise RuntimeError("Refusing to delete the only slide in a presentation.")
    slide = _pptx_native_find_slide(model, target_id)
    sld_list = model["presentation_root"].find(".//p:sldIdLst", _NS)
    if sld_list is None:
        raise RuntimeError("Presentation has no slide id list.")
    try:
        sld_list.remove(slide["sld_id_element"])
    except ValueError:
        raise RuntimeError("Slide is already detached from presentation order.")
    rid = str(slide.get("rid") or "")
    for rel in list(model["presentation_rels_root"]):
        if str(rel.get("Id") or "") == rid:
            model["presentation_rels_root"].remove(rel)
    _pptx_native_remove_rid_references(model["presentation_root"], rid)
    _pptx_native_remove_slide_content_type(model, str(slide.get("path") or ""))
    deleted_parts.add(str(slide.get("path") or ""))
    rels_path = str(slide.get("rels_path") or "")
    if rels_path in set(model.get("package_names") or set()):
        deleted_parts.add(rels_path)
    slides.remove(slide)


def _pptx_native_clone_slide(
    model: Dict[str, Any], target_id: str, anchor_id: str, where: str
) -> Tuple[str, Dict[str, bytes]]:
    source = _pptx_native_find_slide(model, target_id)
    anchor = _pptx_native_find_slide(model, anchor_id)
    new_slide_path = _pptx_native_next_slide_part(model)
    new_rels_path = os.path.join(
        os.path.dirname(new_slide_path),
        "_rels",
        os.path.basename(new_slide_path) + ".rels",
    ).replace("\\", "/")
    source_part = model["parts"][source["path"]]
    new_root = copy.deepcopy(source_part["root"])
    new_raw = _pptx_native_serialize_xml(
        new_root,
        bytes(source_part.get("original_xml") or b""),
        list(source_part.get("namespaces") or []),
    )
    extras: Dict[str, bytes] = {new_slide_path: new_raw}

    source_rels_path = str(source.get("rels_path") or "")
    if source_rels_path in model.get("parts", {}):
        rel_part = model["parts"][source_rels_path]
        new_rel_root = copy.deepcopy(rel_part["root"])
        # A clone may safely share layouts, media, charts and hyperlinks. Notes/comments
        # are slide-specific stories with reciprocal links, so omit them from the clone.
        for rel in list(new_rel_root):
            typ = str(rel.get("Type") or "")
            if typ in {_REL_NOTES_SLIDE, _REL_COMMENTS} or typ.endswith("/comments"):
                new_rel_root.remove(rel)
        extras[new_rels_path] = _pptx_native_serialize_xml(
            new_rel_root,
            bytes(rel_part.get("original_xml") or b""),
            list(rel_part.get("namespaces") or []),
        )

    new_rid = _pptx_native_next_relationship_id(model["presentation_rels_root"])
    ET.SubElement(
        model["presentation_rels_root"],
        _q(_NS_REL_PKG, "Relationship"),
        {
            "Id": new_rid,
            "Type": _REL_SLIDE,
            "Target": _pptx_native_relative_target(
                "ppt/presentation.xml", new_slide_path
            ),
        },
    )
    sld_list = model["presentation_root"].find(".//p:sldIdLst", _NS)
    if sld_list is None:
        raise RuntimeError("Presentation has no slide id list.")
    numeric_ids = [
        int(el.get("id") or 0)
        for el in list(sld_list)
        if str(el.get("id") or "").isdigit()
    ]
    new_numeric_id = max(numeric_ids or [255]) + 1
    new_sld_id = ET.Element(_p("sldId"), {"id": str(new_numeric_id), _r("id"): new_rid})
    anchor_el = anchor["sld_id_element"]
    children = list(sld_list)
    anchor_index = children.index(anchor_el)
    insert_at = anchor_index + (1 if str(where).lower() != "before" else 0)
    sld_list.insert(insert_at, new_sld_id)
    _pptx_native_add_slide_content_type(model, new_slide_path)
    model.setdefault("package_names", set()).update(extras.keys())
    return new_slide_path, extras


def _pptx_native_add_default_content_type(
    model: Dict[str, Any], extension: str, content_type: str
) -> None:
    root = model["content_types_root"]
    ext = str(extension or "").strip().lstrip(".").lower()
    if not ext:
        return
    for child in list(root):
        if (
            child.tag == _q(_NS_CT, "Default")
            and str(child.get("Extension") or "").lower() == ext
        ):
            return
    ET.SubElement(
        root,
        _q(_NS_CT, "Default"),
        {
            "Extension": ext,
            "ContentType": str(content_type or "application/octet-stream"),
        },
    )


def _pptx_native_next_media_part(
    model: Dict[str, Any], extras: Dict[str, bytes], extension: str = "jpg"
) -> str:
    ext = str(extension or "jpg").strip().lstrip(".").lower() or "jpg"
    names = (
        set(model.get("package_names") or set())
        | set((model.get("parts") or {}).keys())
        | set(extras.keys())
    )
    nums: List[int] = []
    for name in names:
        match = re.fullmatch(r"ppt/media/image(\d+)\.[A-Za-z0-9]+", str(name))
        if match:
            nums.append(int(match.group(1)))
    candidate = max(nums or [0]) + 1
    while f"ppt/media/image{candidate}.{ext}" in names:
        candidate += 1
    return f"ppt/media/image{candidate}.{ext}"


def _pptx_native_shape_box(shape: ET.Element) -> Optional[Dict[str, int]]:
    xfrm = shape.find("./p:spPr/a:xfrm", _NS)
    if xfrm is None:
        xfrm = shape.find("./p:pic/p:spPr/a:xfrm", _NS)
    if xfrm is None:
        return None
    off = xfrm.find("a:off", _NS)
    ext = xfrm.find("a:ext", _NS)
    if off is None or ext is None:
        return None
    try:
        return {
            "x": int(off.get("x") or 0),
            "y": int(off.get("y") or 0),
            "cx": max(1, int(ext.get("cx") or 1)),
            "cy": max(1, int(ext.get("cy") or 1)),
        }
    except Exception:
        return None


def _pptx_native_crop_rect(
    source_width: int, source_height: int, box: Dict[str, int]
) -> Dict[str, str]:
    """PowerPoint srcRect percentages (0..100000) for aspect-preserving crop-to-fill."""
    try:
        sw = max(1.0, float(source_width or 1))
        sh = max(1.0, float(source_height or 1))
        bw = max(1.0, float(box.get("cx") or 1))
        bh = max(1.0, float(box.get("cy") or 1))
        src_aspect = sw / sh
        box_aspect = bw / bh
        if abs(src_aspect - box_aspect) < 0.01:
            return {}
        if src_aspect > box_aspect:
            visible_fraction = box_aspect / src_aspect
            crop_each = max(0.0, min(0.499, (1.0 - visible_fraction) / 2.0))
            pct = str(int(round(crop_each * 100000)))
            return {"l": pct, "r": pct}
        visible_fraction = src_aspect / box_aspect
        crop_each = max(0.0, min(0.499, (1.0 - visible_fraction) / 2.0))
        pct = str(int(round(crop_each * 100000)))
        return {"t": pct, "b": pct}
    except Exception:
        return {}


def _pptx_native_picture_shape(
    *,
    shape_id: int,
    rel_id: str,
    box: Dict[str, int],
    name: str,
    description: str,
    source_width: int,
    source_height: int,
) -> ET.Element:
    pic = ET.Element(_p("pic"))
    nv = ET.SubElement(pic, _p("nvPicPr"))
    ET.SubElement(
        nv,
        _p("cNvPr"),
        {
            "id": str(shape_id),
            "name": str(name or "Image"),
            "descr": str(description or ""),
        },
    )
    c_nv = ET.SubElement(nv, _p("cNvPicPr"))
    ET.SubElement(c_nv, _a("picLocks"), {"noChangeAspect": "1"})
    ET.SubElement(nv, _p("nvPr"))
    blip_fill = ET.SubElement(pic, _p("blipFill"))
    ET.SubElement(blip_fill, _a("blip"), {_r("embed"): rel_id})
    crop = _pptx_native_crop_rect(source_width, source_height, box)
    if crop:
        ET.SubElement(blip_fill, _a("srcRect"), crop)
    stretch = ET.SubElement(blip_fill, _a("stretch"))
    ET.SubElement(stretch, _a("fillRect"))
    sp_pr = ET.SubElement(pic, _p("spPr"))
    xfrm = ET.SubElement(sp_pr, _a("xfrm"))
    ET.SubElement(xfrm, _a("off"), {"x": str(box["x"]), "y": str(box["y"])})
    ET.SubElement(xfrm, _a("ext"), {"cx": str(box["cx"]), "cy": str(box["cy"])})
    geom = ET.SubElement(sp_pr, _a("prstGeom"), {"prst": "rect"})
    ET.SubElement(geom, _a("avLst"))
    return pic


def _pptx_native_credit_shape(
    *, shape_id: int, box: Dict[str, int], text: str, hyperlink_rid: str = ""
) -> ET.Element:
    # Small, unobtrusive attribution line placed inside the lower edge of the image.
    credit_h = max(130000, min(220000, int(box["cy"] * 0.075)))
    credit_box = {
        "x": box["x"] + 50000,
        "y": box["y"] + max(0, box["cy"] - credit_h),
        "cx": max(1, box["cx"] - 100000),
        "cy": credit_h,
    }
    sp = ET.Element(_p("sp"))
    nv = ET.SubElement(sp, _p("nvSpPr"))
    c_nv_pr = ET.SubElement(
        nv, _p("cNvPr"), {"id": str(shape_id), "name": "Crédit photo Unsplash"}
    )
    if hyperlink_rid:
        ET.SubElement(c_nv_pr, _a("hlinkClick"), {_r("id"): hyperlink_rid})
    ET.SubElement(nv, _p("cNvSpPr"))
    ET.SubElement(nv, _p("nvPr"))
    sp_pr = ET.SubElement(sp, _p("spPr"))
    xfrm = ET.SubElement(sp_pr, _a("xfrm"))
    ET.SubElement(
        xfrm, _a("off"), {"x": str(credit_box["x"]), "y": str(credit_box["y"])}
    )
    ET.SubElement(
        xfrm, _a("ext"), {"cx": str(credit_box["cx"]), "cy": str(credit_box["cy"])}
    )
    ET.SubElement(sp_pr, _a("noFill"))
    tx = ET.SubElement(sp, _p("txBody"))
    ET.SubElement(tx, _a("bodyPr"), {"wrap": "none", "anchor": "ctr"})
    ET.SubElement(tx, _a("lstStyle"))
    para = ET.SubElement(tx, _a("p"))
    run = ET.SubElement(para, _a("r"))
    rpr = ET.SubElement(run, _a("rPr"), {"lang": "fr-FR", "sz": "800"})
    fill = ET.SubElement(rpr, _a("solidFill"))
    ET.SubElement(fill, _a("srgbClr"), {"val": "FFFFFF"})
    t = ET.SubElement(run, _a("t"))
    t.text = str(text or "")
    end = ET.SubElement(para, _a("endParaRPr"), {"lang": "fr-FR", "sz": "800"})
    end_fill = ET.SubElement(end, _a("solidFill"))
    ET.SubElement(end_fill, _a("srgbClr"), {"val": "FFFFFF"})
    return sp


def _pptx_native_embed_image_asset(
    *,
    model: Dict[str, Any],
    extras: Dict[str, bytes],
    slide_path: str,
    slide_xml: bytes,
    slide_rels: bytes,
    spec: Dict[str, Any],
    credit_on_slide: bool = True,
) -> Tuple[bytes, bytes, Optional[str], Dict[str, Any]]:
    asset = spec.get("_native_image_asset")
    if not isinstance(asset, dict) or not asset.get("bytes"):
        return (
            slide_xml,
            slide_rels,
            None,
            {"embedded": False, "reason": "no_resolved_asset"},
        )
    root = ET.fromstring(slide_xml)
    sp_tree = root.find(".//p:spTree", _NS)
    if sp_tree is None:
        return (
            slide_xml,
            slide_rels,
            None,
            {"embedded": False, "reason": "missing_sp_tree"},
        )
    placeholder = None
    c_nv_pr = None
    for child in list(sp_tree):
        if child.tag != _p("sp"):
            continue
        cand = child.find("./p:nvSpPr/p:cNvPr", _NS)
        if cand is not None and str(cand.get("name") or "") == "Zone visuelle":
            placeholder = child
            c_nv_pr = cand
            break
    if placeholder is None or c_nv_pr is None:
        return (
            slide_xml,
            slide_rels,
            None,
            {"embedded": False, "reason": "missing_visual_placeholder"},
        )
    box = _pptx_native_shape_box(placeholder)
    if not box:
        return (
            slide_xml,
            slide_rels,
            None,
            {"embedded": False, "reason": "missing_visual_box"},
        )

    rel_root = ET.fromstring(slide_rels)
    image_rid = _pptx_native_next_relationship_id(rel_root)
    media_path = _pptx_native_next_media_part(model, extras, "jpg")
    ET.SubElement(
        rel_root,
        _q(_NS_REL_PKG, "Relationship"),
        {
            "Id": image_rid,
            "Type": _REL_IMAGE,
            "Target": _pptx_native_relative_target(slide_path, media_path),
        },
    )
    photographer_name = str(
        asset.get("photographer_name") or "Unsplash contributor"
    ).strip()
    profile_url = str(asset.get("photographer_url") or "").strip()
    if not _https_host_in(profile_url, _UNSPLASH_LINK_HOSTS):
        profile_url = ""
    photo_url = str(asset.get("photo_url") or "").strip()
    if not _https_host_in(photo_url, _UNSPLASH_LINK_HOSTS):
        photo_url = ""
    descr = f"Photo by {photographer_name} on Unsplash"
    if photo_url:
        descr += f" — {photo_url}"
    try:
        shape_id = int(c_nv_pr.get("id") or 2)
    except Exception:
        shape_id = 2
    picture = _pptx_native_picture_shape(
        shape_id=shape_id,
        rel_id=image_rid,
        box=box,
        name="Photo Unsplash",
        description=descr,
        source_width=int(asset.get("width") or 1),
        source_height=int(asset.get("height") or 1),
    )
    insert_index = list(sp_tree).index(placeholder)
    sp_tree.remove(placeholder)
    sp_tree.insert(insert_index, picture)

    if credit_on_slide:
        hyperlink_rid = ""
        if profile_url:
            hyperlink_rid = _pptx_native_next_relationship_id(rel_root)
            ET.SubElement(
                rel_root,
                _q(_NS_REL_PKG, "Relationship"),
                {
                    "Id": hyperlink_rid,
                    "Type": _REL_HYPERLINK,
                    "Target": profile_url,
                    "TargetMode": "External",
                },
            )
        max_id = shape_id
        for el in root.findall(".//p:cNvPr", _NS):
            try:
                max_id = max(max_id, int(el.get("id") or 0))
            except Exception:
                pass
        sp_tree.insert(
            insert_index + 1,
            _pptx_native_credit_shape(
                shape_id=max_id + 1,
                box=box,
                text=f"Photo : {photographer_name} · Unsplash",
                hyperlink_rid=hyperlink_rid,
            ),
        )

    extras[media_path] = bytes(asset.get("bytes") or b"")
    _pptx_native_add_default_content_type(model, "jpg", "image/jpeg")
    model.setdefault("package_names", set()).add(media_path)
    return (
        _xml_bytes(root),
        _xml_bytes(rel_root),
        media_path,
        {
            "embedded": True,
            "photo_id": str(asset.get("photo_id") or ""),
            "photographer": photographer_name,
            "media_part": media_path,
        },
    )


def _pptx_embed_resolved_images_in_deck(
    pptx_bytes: bytes,
    slide_specs: List[Dict[str, Any]],
    *,
    credit_on_slide: bool = True,
) -> Tuple[bytes, Dict[str, Any]]:
    """Replace generated visual placeholders with already-resolved image assets.

    This is deliberately a post-render step: CREATE/REBUILD keep the existing planner,
    visual quota and _build_pptx renderer unchanged. Only placeholder shapes on slides
    whose specs contain a resolved asset are replaced.
    """
    model = _pptx_native_build_model(pptx_bytes)
    slides = list(model.get("slides") or [])
    replacements: Dict[str, bytes] = {}
    extras: Dict[str, bytes] = {}
    image_reports: List[Dict[str, Any]] = []
    with zipfile.ZipFile(io.BytesIO(pptx_bytes), "r") as zin:
        names = set(zin.namelist())
        for idx, spec in enumerate(slide_specs or []):
            if idx >= len(slides) or not isinstance(spec, dict):
                break
            if not isinstance(spec.get("_native_image_asset"), dict):
                continue
            slide = slides[idx]
            slide_path = str(slide.get("path") or "")
            rels_path = str(slide.get("rels_path") or "")
            if not slide_path or slide_path not in names:
                continue
            slide_xml = replacements.get(slide_path, zin.read(slide_path))
            if rels_path and rels_path in names:
                slide_rels = replacements.get(rels_path, zin.read(rels_path))
            else:
                # Generated slides should have a rels part, but remain defensive.
                layout_target = str(slide.get("layout_target") or "")
                slide_rels = (
                    _rels_for_layout_target(layout_target)
                    if layout_target
                    else _xml_bytes(ET.Element(_q(_NS_REL_PKG, "Relationships")))
                )
            new_slide_xml, new_slide_rels, media_path, image_report = (
                _pptx_native_embed_image_asset(
                    model=model,
                    extras=extras,
                    slide_path=slide_path,
                    slide_xml=slide_xml,
                    slide_rels=slide_rels,
                    spec=spec,
                    credit_on_slide=bool(credit_on_slide),
                )
            )
            image_report["slide_part"] = slide_path
            image_reports.append(image_report)
            if media_path:
                replacements[slide_path] = new_slide_xml
                if rels_path:
                    replacements[rels_path] = new_slide_rels
                else:
                    rels_path = os.path.join(
                        os.path.dirname(slide_path),
                        "_rels",
                        os.path.basename(slide_path) + ".rels",
                    ).replace("\\", "/")
                    replacements[rels_path] = new_slide_rels

        if not any(r.get("embedded") for r in image_reports):
            return pptx_bytes, {"embedded": 0, "images": image_reports}

        replacements["[Content_Types].xml"] = _content_types_xml_bytes(
            model["content_types_root"]
        )
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w") as zout:
            original_names = set(zin.namelist())
            for info in zin.infolist():
                payload = replacements.get(info.filename)
                if payload is None:
                    payload = zin.read(info.filename)
                zout.writestr(info, payload)
            for part_path, payload in {**replacements, **extras}.items():
                if part_path in original_names:
                    continue
                zout.writestr(part_path, payload, compress_type=zipfile.ZIP_DEFLATED)
    result = out.getvalue()
    validation = _pptx_native_validate_package(result)
    if not validation.get("ok"):
        raise RuntimeError(
            "PPTX image post-processing validation failed: "
            + "; ".join(validation.get("errors") or [])
        )
    return result, {
        "embedded": sum(1 for r in image_reports if r.get("embedded")),
        "images": image_reports,
        "validation": validation,
    }


def _unsplash_url_with_params(url: str, **updates: Any) -> str:
    parts = urlsplit(str(url or ""))
    query = dict(parse_qsl(parts.query, keep_blank_values=True))
    for key, value in updates.items():
        if value is None or value == "":
            continue
        query[str(key)] = str(value)
    return urlunsplit(
        (parts.scheme, parts.netloc, parts.path, urlencode(query), parts.fragment)
    )


def _unsplash_query_for_spec(spec: Dict[str, Any]) -> str:
    explicit = _strip_inline(spec.get("image_search_query") or "")
    if explicit:
        return explicit[:180]
    visual = _strip_inline(spec.get("visual_suggestion") or "")
    title = _strip_inline(spec.get("title") or "")
    return (visual or title)[:180]


def _unsplash_search_queries_for_spec(
    spec: Dict[str, Any], max_queries: int = 4
) -> List[str]:
    """Return ordered Unsplash queries from precise to broader without changing subject."""
    queries: List[str] = []

    def add(value: Any) -> None:
        q = _strip_inline(str(value or ""))
        q = re.sub(r"\s+", " ", q).strip(" ,.;:-")[:180]
        if q and q.lower() not in {item.lower() for item in queries}:
            queries.append(q)

    primary = _unsplash_query_for_spec(spec)
    fallback = _strip_inline(spec.get("image_search_fallback_query") or "")
    add(primary)
    add(fallback)

    # Backward compatibility for older payloads that only contain one search query.
    if primary and not fallback:
        tokens = re.findall(r"[A-Za-z0-9][A-Za-z0-9_'’-]*", primary)
        if len(tokens) >= 5:
            add(" ".join(tokens[:4]))
        if len(tokens) >= 3:
            add(" ".join(tokens[:2]))

    return queries[: max(1, int(max_queries or 4))]


def _unsplash_photo_candidate(spec: Dict[str, Any]) -> bool:
    if not str(spec.get("visual_suggestion") or "").strip():
        return False
    kind = str(spec.get("visual_kind") or "auto").strip().lower()
    if kind == "photo":
        return True
    if kind in {"chart", "diagram", "map", "icon", "illustration", "none"}:
        return False
    hint = (
        unicodedata.normalize("NFKD", str(spec.get("visual_suggestion") or ""))
        .encode("ascii", "ignore")
        .decode("ascii")
        .lower()
    )
    non_photo = (
        "graph",
        "chart",
        "diagram",
        "schema",
        "infograph",
        "map",
        "carte",
        "icon",
        "icone",
        "timeline",
        "roadmap",
    )
    if any(token in hint for token in non_photo):
        return False
    photo_tokens = (
        "photo",
        "photograph",
        "image",
        "landscape",
        "paysage",
        "portrait",
        "vue aerienne",
        "aerial",
    )
    if any(token in hint for token in photo_tokens) or spec.get("image_search_query"):
        return True
    # In auto mode, a surviving visual suggestion that is not recognisably a chart,
    # diagram, map, icon or illustration is a reasonable stock-photo candidate.
    return True


def _unsplash_profile_url(photo: Dict[str, Any], app_name: str) -> str:
    user = photo.get("user") if isinstance(photo.get("user"), dict) else {}
    links = user.get("links") if isinstance(user.get("links"), dict) else {}
    url = str(links.get("html") or "").strip()
    if not url:
        username = str(user.get("username") or "").strip()
        if username:
            url = f"https://unsplash.com/@{username}"
    if not url:
        return ""
    return _unsplash_url_with_params(
        url, utm_source=(app_name or "ava_powerpoint"), utm_medium="referral"
    )


def _unsplash_format_view_beacon(
    template: str, photo: Dict[str, Any], app_id: str = ""
) -> str:
    tpl = str(template or "").strip()
    if not tpl:
        return ""
    urls = photo.get("urls") if isinstance(photo.get("urls"), dict) else {}
    raw_url = str(urls.get("raw") or urls.get("regular") or "")
    ixid = dict(parse_qsl(urlsplit(raw_url).query, keep_blank_values=True)).get(
        "ixid", ""
    )
    values = {
        "photo_id": quote(str(photo.get("id") or ""), safe=""),
        "ixid": quote(str(ixid or ""), safe=""),
        "app_id": quote(str(app_id or ""), safe=""),
    }
    try:
        return tpl.format_map(values)
    except Exception:
        return ""


async def _pptx_native_resolve_unsplash_assets(
    operations: List[Dict[str, Any]],
    *,
    enabled: bool,
    access_key: str,
    api_base_url: str = "https://api.unsplash.com",
    app_name: str = "ava_powerpoint",
    app_id: str = "",
    view_beacon_url_template: str = "",
    require_view_beacon: bool = True,
    strict_tracking: bool = True,
    search_per_page: int = 8,
    image_width: int = 1600,
    image_quality: int = 82,
    max_image_bytes: int = 12 * 1024 * 1024,
    timeout_seconds: int = 25,
) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    """Resolve only NEW photo placeholders. Existing slides/assets are never touched.

    Portable PPTX files embed image bytes. For partner self-hosting, the caller can
    configure Unsplash's photo-view beacon URL template. Because that partner endpoint
    is not part of the public API schema, its URL is deliberately configurable rather
    than hardcoded. If a required beacon is absent/fails, the visual placeholder remains.
    """
    out = copy.deepcopy(operations)
    report: Dict[str, Any] = {
        "enabled": bool(enabled),
        "searched": 0,
        "search_attempts": 0,
        "resolved": 0,
        "placeholders": 0,
        "tracking_failures": 0,
        "reasons": [],
    }
    key = str(access_key or "").strip()
    if not enabled or not key:
        report["reasons"].append("unsplash_disabled_or_missing_access_key")
        return out, report
    if require_view_beacon and not str(view_beacon_url_template or "").strip():
        report["reasons"].append("view_beacon_not_configured")
        for op in out:
            if str(op.get("op") or "") == "slides.insert":
                report["placeholders"] += sum(
                    1
                    for spec in (op.get("slides") or [])
                    if _unsplash_photo_candidate(spec)
                )
        return out, report

    candidates: List[Dict[str, Any]] = []
    for op in out:
        if str(op.get("op") or "") != "slides.insert":
            continue
        for spec in op.get("slides") or []:
            if isinstance(spec, dict) and _unsplash_photo_candidate(spec):
                candidates.append(spec)
    if not candidates:
        return out, report

    headers = {
        "Authorization": f"Client-ID {key}",
        "Accept-Version": "v1",
        "Accept": "application/json",
    }
    timeout = aiohttp.ClientTimeout(total=float(timeout_seconds or 25))
    async with aiohttp.ClientSession(timeout=timeout) as session:
        for spec in candidates:
            queries = _unsplash_search_queries_for_spec(spec)
            if not queries:
                report["placeholders"] += 1
                report["reasons"].append("empty_search_query")
                continue
            report["searched"] += 1
            try:
                search_url = (
                    str(api_base_url or "https://api.unsplash.com").rstrip("/")
                    + "/search/photos"
                )
                photo = None
                selected_query = ""
                search_http_error = ""
                for query in queries:
                    report["search_attempts"] += 1
                    async with session.get(
                        search_url,
                        headers=headers,
                        params={
                            "query": query,
                            "page": 1,
                            "per_page": max(1, min(30, int(search_per_page or 8))),
                            "orientation": "landscape",
                            "content_filter": "high",
                        },
                    ) as resp:
                        if resp.status != 200:
                            search_http_error = f"search_http_{resp.status}"
                            report["placeholders"] += 1
                            report["reasons"].append(search_http_error)
                            break
                        payload = await resp.json()
                    results = (
                        payload.get("results") if isinstance(payload, dict) else []
                    )
                    photo = next(
                        (
                            x
                            for x in (results or [])
                            if isinstance(x, dict) and x.get("id")
                        ),
                        None,
                    )
                    if photo:
                        selected_query = query
                        break
                if not photo:
                    if not search_http_error:
                        report["placeholders"] += 1
                        report["reasons"].append("no_search_result")
                    continue
                spec["_unsplash_search_query_used"] = selected_query
                urls = photo.get("urls") if isinstance(photo.get("urls"), dict) else {}
                base_image_url = str(
                    urls.get("raw") or urls.get("regular") or ""
                ).strip()
                if not base_image_url:
                    report["placeholders"] += 1
                    report["reasons"].append("result_missing_image_url")
                    continue
                if not _https_host_in(base_image_url, _UNSPLASH_IMAGE_HOSTS):
                    report["placeholders"] += 1
                    report["reasons"].append("image_host_not_allowed")
                    continue
                image_url = _unsplash_url_with_params(
                    base_image_url,
                    fm="jpg",
                    w=max(600, min(2400, int(image_width or 1600))),
                    q=max(55, min(95, int(image_quality or 82))),
                    fit="max",
                )
                async with session.get(
                    image_url, headers={"Accept": "image/jpeg,image/*"}
                ) as image_resp:
                    if image_resp.status != 200:
                        report["placeholders"] += 1
                        report["reasons"].append(f"image_http_{image_resp.status}")
                        continue
                    try:
                        image_bytes = await _read_capped(
                            image_resp, max(1024, int(max_image_bytes or 0))
                        )
                    except ValueError:
                        report["placeholders"] += 1
                        report["reasons"].append("image_empty_or_too_large")
                        continue
                    ctype = str(image_resp.headers.get("Content-Type") or "").lower()
                if not image_bytes or len(image_bytes) > max(
                    1024, int(max_image_bytes or 0)
                ):
                    report["placeholders"] += 1
                    report["reasons"].append("image_empty_or_too_large")
                    continue
                if "jpeg" not in ctype and not image_bytes.startswith(b"\xff\xd8\xff"):
                    report["placeholders"] += 1
                    report["reasons"].append("image_not_jpeg")
                    continue

                # Partner view beacon for self-hosted/embedded image bytes.
                beacon_ok = True
                beacon_url = _unsplash_format_view_beacon(
                    view_beacon_url_template, photo, app_id
                )
                if beacon_url:
                    try:
                        async with session.get(
                            beacon_url, headers={"Accept": "*/*"}
                        ) as beacon_resp:
                            beacon_ok = 200 <= int(beacon_resp.status) < 400
                    except Exception:
                        beacon_ok = False
                elif require_view_beacon:
                    beacon_ok = False

                # Inserting a photo into a presentation is analogous to a download;
                # trigger the photo-specific download_location event as required by Unsplash.
                download_ok = True
                links = (
                    photo.get("links") if isinstance(photo.get("links"), dict) else {}
                )
                download_location = str(links.get("download_location") or "").strip()
                # The Client-ID header is only ever sent to the official API host.
                if download_location and _https_host_in(
                    download_location, _UNSPLASH_API_HOSTS
                ):
                    try:
                        async with session.get(
                            download_location, headers=headers
                        ) as dl_resp:
                            download_ok = 200 <= int(dl_resp.status) < 400
                    except Exception:
                        download_ok = False
                else:
                    download_ok = False

                if strict_tracking and not (beacon_ok and download_ok):
                    report["tracking_failures"] += 1
                    report["placeholders"] += 1
                    report["reasons"].append("tracking_failed")
                    continue

                user = photo.get("user") if isinstance(photo.get("user"), dict) else {}
                photo_links = (
                    photo.get("links") if isinstance(photo.get("links"), dict) else {}
                )
                spec["_native_image_asset"] = {
                    "bytes": image_bytes,
                    "photo_id": str(photo.get("id") or ""),
                    "width": int(photo.get("width") or 1),
                    "height": int(photo.get("height") or 1),
                    "photographer_name": str(
                        user.get("name")
                        or user.get("username")
                        or "Unsplash contributor"
                    ),
                    "photographer_url": _unsplash_profile_url(photo, app_name),
                    "photo_url": _unsplash_url_with_params(
                        str(photo_links.get("html") or ""),
                        utm_source=(app_name or "ava_powerpoint"),
                        utm_medium="referral",
                    ),
                    "image_url": image_url,
                    "beacon_ok": bool(beacon_ok),
                    "download_tracking_ok": bool(download_ok),
                }
                report["resolved"] += 1
            except Exception as exc:
                report["placeholders"] += 1
                report["reasons"].append(f"exception:{type(exc).__name__}")
    return out, report


def _pptx_native_insert_slides(
    model: Dict[str, Any],
    anchor_id: str,
    where: str,
    slide_specs: List[Dict[str, Any]],
    *,
    unsplash_credit_on_slide: bool = True,
) -> Tuple[List[str], Dict[str, bytes], List[str], List[Dict[str, Any]]]:
    """Insert newly authored slides while leaving every existing slide part untouched."""
    anchor = _pptx_native_find_slide(model, anchor_id)
    sld_list = model["presentation_root"].find(".//p:sldIdLst", _NS)
    if sld_list is None:
        raise RuntimeError("Presentation has no slide id list.")
    try:
        anchor_index = list(sld_list).index(anchor["sld_id_element"])
    except ValueError as exc:
        raise RuntimeError(
            "Insertion anchor is detached from presentation order."
        ) from exc
    insert_at = anchor_index + (1 if str(where).lower() != "before" else 0)

    profile = model.get("source_profile") or {}
    if not profile.get("layouts"):
        profile = _extract_template_profile(bytes(model.get("source_bytes") or b""))
    if not profile.get("layouts"):
        raise RuntimeError(
            "Source PPTX contains no reusable layouts for native insertion."
        )

    extras: Dict[str, bytes] = {}
    new_paths: List[str] = []
    layout_names: List[str] = []
    image_reports: List[Dict[str, Any]] = []
    for offset, spec in enumerate(slide_specs):
        new_slide_path = _pptx_native_next_slide_part(model)
        new_rels_path = os.path.join(
            os.path.dirname(new_slide_path),
            "_rels",
            os.path.basename(new_slide_path) + ".rels",
        ).replace("\\", "/")

        # slide_number is only materialized on the new slide; existing slide XML is never
        # renumbered because native insertion's primary contract is preservation.
        human_position = insert_at + offset + 1
        slide_xml, slide_rels, layout = _slide_xml_for_spec(
            spec, profile, human_position
        )
        slide_xml, slide_rels, media_path, image_report = (
            _pptx_native_embed_image_asset(
                model=model,
                extras=extras,
                slide_path=new_slide_path,
                slide_xml=slide_xml,
                slide_rels=slide_rels,
                spec=spec,
                credit_on_slide=bool(unsplash_credit_on_slide),
            )
        )
        if media_path:
            image_report["slide_part"] = new_slide_path
        image_reports.append(image_report)
        extras[new_slide_path] = slide_xml
        extras[new_rels_path] = slide_rels

        new_rid = _pptx_native_next_relationship_id(model["presentation_rels_root"])
        ET.SubElement(
            model["presentation_rels_root"],
            _q(_NS_REL_PKG, "Relationship"),
            {
                "Id": new_rid,
                "Type": _REL_SLIDE,
                "Target": _pptx_native_relative_target(
                    "ppt/presentation.xml", new_slide_path
                ),
            },
        )
        numeric_ids = [
            int(el.get("id") or 0)
            for el in list(sld_list)
            if str(el.get("id") or "").isdigit()
        ]
        new_numeric_id = max(numeric_ids or [255]) + 1
        new_sld_id = ET.Element(
            _p("sldId"), {"id": str(new_numeric_id), _r("id"): new_rid}
        )
        sld_list.insert(insert_at + offset, new_sld_id)
        _pptx_native_add_slide_content_type(model, new_slide_path)
        model.setdefault("package_names", set()).update({new_slide_path, new_rels_path})
        new_paths.append(new_slide_path)
        layout_names.append(str(layout.get("name") or layout.get("path") or ""))

    return new_paths, extras, layout_names, image_reports


def _pptx_native_apply_operations(
    source_pptx: bytes,
    operations: List[Dict[str, Any]],
    *,
    min_visual_priority: int = 2,
    max_visual_fraction: float = 0.30,
    visual_min_gap_slides: int = 2,
    max_structural_fraction: float = 0.30,
    min_content_slides_per_divider: int = 2,
    long_deck_max_dividers: int = 4,
    operations_prepared: bool = False,
    prepared_insertion_policy_report: Optional[Dict[str, Any]] = None,
    unsplash_credit_on_slide: bool = True,
) -> Tuple[bytes, Dict[str, Any]]:
    if not operations or all(
        str(op.get("op") or "") == "document.noop" for op in operations
    ):
        return source_pptx, {
            "applied": 0,
            "mode": "native_noop_byte_identical",
            "modified_parts": [],
            "deleted_parts": [],
        }

    model = _pptx_native_build_model(source_pptx)
    if operations_prepared:
        operations = copy.deepcopy(operations)
        insertion_policy_report = dict(prepared_insertion_policy_report or {})
    else:
        operations, insertion_policy_report = _pptx_native_prepare_insert_specs(
            model,
            operations,
            min_visual_priority=min_visual_priority,
            max_visual_fraction=max_visual_fraction,
            visual_min_gap_slides=visual_min_gap_slides,
            max_structural_fraction=max_structural_fraction,
            min_content_slides_per_divider=min_content_slides_per_divider,
            long_deck_max_dividers=long_deck_max_dividers,
        )
    refs = model.get("refs") or {}
    ref_kinds = model.get("ref_kinds") or {}
    ref_parts = model.get("ref_parts") or {}
    touched_parts: set[str] = set()
    deleted_parts: set[str] = set()
    extra_raw_parts: Dict[str, bytes] = {}
    inserted_parts: List[str] = []
    inserted_layouts: List[str] = []
    inserted_image_reports: List[Dict[str, Any]] = []
    applied = 0

    for no, spec in enumerate(operations, start=1):
        op = str(spec.get("op") or "").strip()
        if op == "document.noop":
            continue
        if op == "slides.insert":
            anchor = str(spec.get("anchor") or "").strip()
            where = str(spec.get("where") or "after").strip().lower()
            new_paths, extras, layouts, image_reports = _pptx_native_insert_slides(
                model,
                anchor,
                where,
                list(spec.get("slides") or []),
                unsplash_credit_on_slide=bool(unsplash_credit_on_slide),
            )
            extra_raw_parts.update(extras)
            inserted_parts.extend(new_paths)
            inserted_layouts.extend(layouts)
            inserted_image_reports.extend(image_reports)
            touched_parts.update(
                {
                    "ppt/presentation.xml",
                    "ppt/_rels/presentation.xml.rels",
                    "[Content_Types].xml",
                }
            )
            applied += 1
            continue

        target_name = str(spec.get("target") or "").strip()
        if target_name not in refs:
            raise RuntimeError(f"Operation {no}: unknown target {target_name!r}")
        target = refs[target_name]
        kind = str(ref_kinds.get(target_name) or "")

        if op == "text.replace":
            match_text = str(spec.get("match") or "")
            value_text = str(spec.get("value") or "")
            replace_all = bool(spec.get("all") or spec.get("replace_all"))
            if kind == "document":
                count = 0
                for slide_record in model.get("slides") or []:
                    slide_count = _pptx_native_replace_text(
                        slide_record["root"],
                        "slide",
                        match_text,
                        value_text,
                        replace_all=replace_all,
                    )
                    if slide_count:
                        count += slide_count
                        touched_parts.add(str(slide_record.get("path") or ""))
                    if count and not replace_all:
                        break
            else:
                count = _pptx_native_replace_text(
                    target,
                    kind,
                    match_text,
                    value_text,
                    replace_all=replace_all,
                )
                if count:
                    touched_parts.add(str(ref_parts.get(target_name) or ""))
            if count == 0 and not bool(spec.get("allow_missing")):
                raise RuntimeError(
                    f"Operation {no}: text to replace was not found in {target_name!r}"
                )

        elif op in {"shape.set_text", "paragraph.set_text", "cell.set"}:
            _pptx_native_set_text_preserving_container(
                target, str(spec.get("value") or "")
            )
            touched_parts.add(str(ref_parts.get(target_name) or ""))

        elif op == "shape.delete":
            slide_id = target_name.split("/", 1)[0]
            slide = _pptx_native_find_slide(model, slide_id)
            parent_map = _pptx_native_parent_map(slide["root"])
            parent = parent_map.get(target)
            if parent is None:
                raise RuntimeError(f"Operation {no}: shape target is detached.")
            parent.remove(target)
            touched_parts.add(str(slide.get("path") or ""))

        elif op == "slide.move":
            anchor = str(spec.get("anchor") or "").strip()
            where = str(spec.get("where") or "after").strip().lower()
            if where not in {"before", "after"}:
                where = "after"
            _pptx_native_reorder_slide_id(model, target_name, anchor, where)
            touched_parts.add("ppt/presentation.xml")

        elif op == "slide.delete":
            _pptx_native_delete_slide(model, target_name, deleted_parts)
            touched_parts.update(
                {
                    "ppt/presentation.xml",
                    "ppt/_rels/presentation.xml.rels",
                    "[Content_Types].xml",
                }
            )

        elif op == "slide.clone":
            anchor = str(spec.get("anchor") or target_name).strip()
            where = str(spec.get("where") or "after").strip().lower()
            if where not in {"before", "after"}:
                where = "after"
            _new_path, extras = _pptx_native_clone_slide(
                model, target_name, anchor, where
            )
            extra_raw_parts.update(extras)
            touched_parts.update(
                {
                    "ppt/presentation.xml",
                    "ppt/_rels/presentation.xml.rels",
                    "[Content_Types].xml",
                }
            )

        else:
            raise RuntimeError(f"Operation {no}: unsupported operation {op!r}")
        applied += 1

    replacements: Dict[str, bytes] = {}
    for part_path in sorted(touched_parts):
        if not part_path or part_path in deleted_parts:
            continue
        part = (model.get("parts") or {}).get(part_path)
        if part_path == "[Content_Types].xml":
            replacements[part_path] = _content_types_xml_bytes(
                model["content_types_root"]
            )
            continue
        if not isinstance(part, dict):
            continue
        root = part.get("root")
        if not isinstance(root, ET.Element):
            continue
        replacements[part_path] = _pptx_native_serialize_xml(
            root,
            bytes(part.get("original_xml") or b""),
            list(part.get("namespaces") or []),
        )
    replacements.update(extra_raw_parts)

    output = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(source_pptx), "r") as zin, zipfile.ZipFile(
        output, "w"
    ) as zout:
        original_names = set(zin.namelist())
        for info in zin.infolist():
            if info.filename in deleted_parts:
                continue
            payload = replacements.get(info.filename)
            if payload is None:
                payload = zin.read(info.filename)
            zout.writestr(info, payload)
        for part_path, payload in replacements.items():
            if part_path in original_names or part_path in deleted_parts:
                continue
            zout.writestr(part_path, payload, compress_type=zipfile.ZIP_DEFLATED)

    result = output.getvalue()
    validation = _pptx_native_validate_package(result)
    if not validation.get("ok"):
        raise RuntimeError(
            "Native PPTX output validation failed: "
            + "; ".join(validation.get("errors") or [])
        )
    return result, {
        "applied": applied,
        "mode": "native_ooxml_edit",
        "modified_parts": sorted(replacements),
        "deleted_parts": sorted(deleted_parts),
        "inserted_slide_parts": inserted_parts,
        "inserted_layouts": inserted_layouts,
        "inserted_images": inserted_image_reports,
        "insertion_policy": insertion_policy_report,
        "validation": validation,
    }


class Tools:
    class Valves(BaseModel):
        ui_language: str = "fr"
        official_template_pptx_base64: str = ""
        max_decoded_template_bytes: int = 80 * 1024 * 1024

        # OpenWebUI routing: base URL for server-to-server API calls from the pod.
        internal_openwebui_base_url: str = "http://localhost:8080"

        # LLM generation.  By default the tool reuses the current OpenWebUI
        # instance via /api/chat/completions and the caller's token.  Set
        # llm_base_url + llm_api_key to use any external OpenAI-compatible model.
        use_openwebui_chat_completions: bool = True
        llm_base_url: str = ""  # e.g. https://api.openai.com/v1 or https://<owui>/api
        llm_api_key: str = Field(
            default="", json_schema_extra={"input": {"type": "password"}}
        )
        llm_model: str = ""  # leave empty to try __metadata__["model"]["id"]
        llm_temperature: float = 0.25
        llm_max_tokens: int = 7000
        llm_timeout_seconds: int = 90

        # Context and output controls.
        max_context_messages: int = 18
        max_context_chars: int = 16000
        default_slide_count: int = 8
        # Total deck safety cap. Normal requests still default to 8 slides; this only
        # allows explicitly requested/source decks to be larger while generation is batched.
        max_slide_count: int = 240
        # Single generation path: immutable skeleton plan followed by sequential content batches.
        # With the default 10, a 10-slide deck is one content batch; 30 slides are three.
        generation_batch_slide_count: int = 10
        deck_plan_context_max_chars: int = 30000
        rolling_memory_max_chars: int = 6000
        deck_plan_max_tokens: int = 6000
        deck_plan_timeout_seconds: int = 45
        llm_retry_attempts: int = 2
        llm_retry_backoff_seconds: float = 1.0
        plan_validation_attempts: int = 2
        batch_repair_attempts: int = 2
        min_visual_priority: int = 2
        max_visual_slide_fraction: float = 0.30
        visual_min_gap_slides: int = 2

        # Narrative rhythm for NEW decks only. Sections always remain metadata; these
        # controls decide when a long deck also deserves physical chapter dividers.
        long_deck_min_slides_for_dividers: int = 18
        long_section_min_content_slides: int = 3
        long_deck_slides_per_divider: int = 10
        long_deck_max_dividers: int = 4
        long_deck_min_qualifying_sections: int = 3

        render_workers: int = 4
        # debug_generation logs stages/timings/retries/memory sizes. debug_log_llm_json
        # additionally logs raw LLM JSON (truncated) and should normally stay disabled.
        debug_generation: bool = False
        debug_log_llm_json: bool = False

        # Generated PPTX filenames. Defaults are intentionally short:
        #   ppt-budget-3f2a.pptx
        #   pptmod-budget-3f2a.pptx
        filename_prefix: str = "ppt"
        modified_filename_prefix: str = "pptmod"
        include_subject_in_filename: bool = True
        filename_subject_slug_chars: int = 24
        filename_random_suffix_chars: int = 4

        # Optional source-PPTX modification.  When source_file_id is passed to
        # generate_powerpoint(), the tool downloads the existing PPTX, extracts
        # its slide structure/text, sends that structure to the LLM, and uploads
        # a new modified PPTX.  If enabled, the source PPTX is also used as the
        # rendering template, which preserves its theme/layouts more closely.
        max_source_pptx_bytes: int = 80 * 1024 * 1024
        # Zip-bomb guard: total decompressed size allowed for a source PPTX.
        max_source_pptx_uncompressed_bytes: int = 400 * 1024 * 1024
        max_source_pptx_slides: int = 240
        max_source_pptx_structure_chars: int = 30000
        max_source_text_chars: int = 30000
        use_source_pptx_as_template_when_modifying: bool = True

        # Native editing controls. Existing PPTX + maintain_style=True + edit_mode=auto
        # may take this branch; create/rebuild retain the existing planner/renderer.
        native_editing_enabled: bool = True
        native_document_map_max_chars: int = 60000
        native_xml_context_max_chars: int = 16000
        native_work_units_per_call: int = 4
        native_max_operations: int = 500
        native_strict_output_validation: bool = True

        # Optional Unsplash enrichment for NEW slides created through native slides.insert.
        # Portable PPTX files embed image bytes. Unsplash's public guidelines normally
        # require hotlinking; approved partners may instead configure the photo-view
        # beacon supplied by Unsplash for self-hosted images. The partner beacon URL is
        # intentionally a Valve because it is not part of the public API contract.
        unsplash_images_enabled: bool = True
        unsplash_access_key: str = Field(
            default="", json_schema_extra={"input": {"type": "password"}}
        )
        unsplash_api_base_url: str = "https://api.unsplash.com"
        unsplash_app_name: str = "ava_powerpoint"
        unsplash_app_id: str = ""
        # Full partner beacon URL template. Supported placeholders: {photo_id}, {ixid}, {app_id}.
        unsplash_view_beacon_url_template: str = ""
        unsplash_require_view_beacon_for_embedding: bool = True
        unsplash_strict_tracking: bool = True
        unsplash_search_per_page: int = 8
        unsplash_image_width: int = 1600
        unsplash_image_quality: int = 82
        unsplash_max_image_bytes: int = 12 * 1024 * 1024
        unsplash_timeout_seconds: int = 25
        unsplash_credit_on_slide: bool = True

        # Generated-file exposure for later tools/turns.
        cache_generated_file: bool = True
        generated_file_cache_dir: str = _DEFAULT_GENERATED_FILE_CACHE_DIR
        generated_file_cache_ttl_seconds: int = 3600
        emit_file_event: bool = True
        display_generated_file: bool = True
        process_uploaded_pptx_for_rag: bool = False
        # Cover subtitle shows "Name (email) · date"; disable to show the name only.
        include_user_email_on_cover: bool = True

        @field_validator("ui_language")
        @classmethod
        def validate_language(cls, v: str) -> str:
            lang = str(v or "").strip().split("-")[0].lower()
            return lang if lang in _SUPPORTED_LANGUAGES else _DEFAULT_LANGUAGE

    def __init__(self):
        self.valves = self.Valves()
        # Avoid automatic citation noise; this tool returns its own structured
        # result and file attachment.
        self.citation = False

    def _resolve_llm_endpoint_and_key(
        self, base_url: str, token: str
    ) -> Tuple[str, str]:
        if self.valves.llm_base_url and self.valves.llm_api_key:
            return (
                str(self.valves.llm_base_url).strip(),
                str(self.valves.llm_api_key).strip(),
            )
        if self.valves.use_openwebui_chat_completions:
            return f"{base_url}/api", token
        return "", ""

    def _resolve_llm_model(self, __metadata__: Optional[dict]) -> str:
        if self.valves.llm_model:
            return str(self.valves.llm_model).strip()
        if isinstance(__metadata__, dict):
            model = __metadata__.get("model")
            if isinstance(model, dict):
                for key in ("id", "model", "name"):
                    if model.get(key):
                        return str(model.get(key)).strip()
            if isinstance(model, str) and model.strip():
                return model.strip()
        return ""

    async def powerpoint_generator(
        self,
        subject: str = "",
        instructions: str = "",
        audience: str = "",
        slide_count: int = 0,
        language: str = "",
        source_pptx: str = "",
        source_text: str = "",
        maintain_style: bool = True,
        edit_mode: str = "auto",
        # Backward-compatible aliases for existing OpenWebUI tool calls/configurations.
        source_file_id: str = "",
        use_source_theme: Optional[bool] = None,
        __user__: Optional[dict] = None,
        __request__=None,
        __event_emitter__=None,
        __metadata__: Optional[dict] = None,
        __body__: Optional[dict] = None,
        __files__=None,
        __message_id__=None,
    ) -> str:
        """
        Create a new PowerPoint presentation or modify an existing PowerPoint file.

        Use this tool when the user asks to create, edit, extend, restructure, or
        rebuild a PowerPoint presentation.

        For a new presentation, leave source_pptx empty. The tool creates the deck from
        the requested subject, instructions, conversation context, and optional
        source_text.

        For an existing presentation, pass its actual OpenWebUI file ID in source_pptx.
        The source PowerPoint remains authoritative. Do not copy its contents into
        instructions or source_text as a substitute for the file ID.

        Use source_text only for separate reference material such as notes, facts,
        requirements, or source content that should inform the presentation.

        For an existing ordinary PPTX, edit_mode controls the modification strategy:

        - "auto": preferred default. The tool preserves the existing deck through native
          editing when the requested changes are safely supported, and may rebuild when
          a broader transformation is required.
        - "native_edit": force preservation-oriented native OOXML editing. Use for
          precise text changes, slide deletion or reordering, duplication, or insertion
          of new slides when the existing deck must remain authoritative. Unsupported
          requests fail rather than silently rebuilding.
        - "rebuild": regenerate the presentation through the complete planning and
          rendering pipeline.

        maintain_style=True preserves the source presentation as much as possible and
        allows native editing. If rebuilding is required, the source theme and layouts
        may be reused. maintain_style=False disables native editing and rebuilds with
        the configured institutional template.

        For an existing POTX/template or slideshow package, use rebuild rather than
        native_edit.

        Set slide_count only when the user requests a specific number of slides. For
        native editing, a non-zero value is the required final slide count. Leave it at
        0 when no exact count was requested.

        The original source PowerPoint is never overwritten. A successful operation
        produces a new uploaded PPTX.

        Args:
            subject: Concise presentation topic, objective, or title.
            instructions: Complete requirements describing what to create or what to
                change in the presentation.
            audience: Optional intended audience used to adapt framing, terminology,
                and level of detail.
            slide_count: Optional requested number of slides. Use 0 when no exact count
                was requested.
            language: Optional presentation language, typically "fr" or "de". Leave
                empty to use the normal interface or conversation language.
            source_pptx: Optional OpenWebUI file ID of the authoritative existing
                PowerPoint presentation or template.
            source_text: Optional independent reference text that should inform the
                presentation. Do not use it as a substitute for source_pptx.
            maintain_style: Whether to preserve the source presentation's visual
                identity when modifying an existing PowerPoint. Defaults to True.
            edit_mode: Modification strategy: "auto", "native_edit", or "rebuild".
                Prefer "auto" unless native preservation or full regeneration is
                explicitly required.
            source_file_id: Deprecated compatibility alias for source_pptx.
            use_source_theme: Deprecated compatibility alias for maintain_style.

        Returns:
            A completion response referencing the newly uploaded PPTX and its OpenWebUI
            file. The original source PowerPoint remains unchanged.
        """
        api_base_url = _resolve_internal_openwebui_base_url(
            self.valves.internal_openwebui_base_url
        )

        token = _resolve_token(__user__, __request__)
        valve_lang = (
            str(language or self.valves.ui_language or "fr").split("-")[0].lower()
        )
        lang = (
            valve_lang
            if valve_lang in _SUPPORTED_LANGUAGES
            else _resolve_language(self.valves.ui_language, __request__, __user__)
        )
        strings = _STRINGS[lang]

        async def emit_status(key: str, done: bool = False, **kwargs):
            if __event_emitter__:
                try:
                    await __event_emitter__(
                        {
                            "type": "status",
                            "data": {
                                "description": _tool_string(lang, key).format(**kwargs),
                                "done": bool(done),
                            },
                        }
                    )
                except Exception:
                    pass

        if not token:
            await emit_status("status_no_token", done=True)
            return _tool_string(lang, "status_no_token")

        subject = (
            _strip_inline(str(subject or "").strip())
            or strings["default_presentation_title"]
        )
        instructions = str(instructions or "").strip()
        source_pptx = str(source_pptx or source_file_id or "").strip()
        source_file_id = source_pptx  # internal/cache compatibility from here onward
        requested_edit_mode = str(edit_mode or "auto").strip().lower()
        if requested_edit_mode not in {"auto", "native_edit", "rebuild"}:
            requested_edit_mode = "auto"

        # Compatibility: the old use_source_theme flag represented the only style
        # preservation switch. When explicitly provided, treat it as the legacy alias
        # for maintain_style so old callers keep their previous intent.
        if use_source_theme is not None:
            maintain_style = bool(use_source_theme)
        rebuild_maintain_style = bool(maintain_style)

        if (
            requested_edit_mode == "native_edit"
            and source_pptx
            and not bool(maintain_style)
        ):
            error = "edit_mode='native_edit' requires maintain_style=True so the source PPTX remains authoritative."
            await emit_status("status_fmt_error", done=True, error=error)
            return _tool_string(lang, "status_fmt_error").format(error=error)

        target_count = int(slide_count or self.valves.default_slide_count or 8)
        target_count = max(
            1, min(int(self.valves.max_slide_count or 240), target_count)
        )

        llm_base, llm_key = self._resolve_llm_endpoint_and_key(api_base_url, token)
        llm_model = self._resolve_llm_model(__metadata__)
        if not llm_base or not llm_key or not llm_model:
            await emit_status("status_llm_missing", done=True)
            return _tool_string(lang, "status_llm_missing")

        await emit_status("status_collecting")
        messages = _extract_messages_from_body_and_metadata(__body__, __metadata__)
        context = _conversation_context_markdown(
            messages,
            max_messages=int(self.valves.max_context_messages or 18),
            max_chars=int(self.valves.max_context_chars or 16000),
        )
        chat_id = _metadata_chat_id(__metadata__, __body__)
        chat_title = await _lookup_chat_title(
            base_url=api_base_url, token=token, chat_id=chat_id
        )
        user_name, user_email = _resolve_user_info(__user__)
        if not self.valves.include_user_email_on_cover:
            user_email = ""
        subtitle_for_cover = _format_subtitle(user_name, user_email, lang)

        optional_source_text = _normalise_optional_source_text(
            source_text, int(self.valves.max_source_text_chars or 30000)
        )
        source_text_for_llm = ""
        source_pptx_bytes: Optional[bytes] = None
        source_filename = ""
        source_structure: Dict[str, Any] = {}
        source_structure_markdown = ""
        if source_pptx:
            await emit_status("status_reading_source")
            try:
                source_pptx_bytes, source_filename, source_status, source_raw = (
                    await _download_openwebui_file_content(
                        base_url=api_base_url,
                        token=token,
                        file_id=source_pptx,
                        timeout_seconds=int(self.valves.llm_timeout_seconds or 90),
                        max_bytes=int(
                            self.valves.max_source_pptx_bytes or 80 * 1024 * 1024
                        ),
                    )
                )
                if not source_pptx_bytes:
                    snippet = str(source_raw or "")[:240].replace("\n", " ")
                    raise RuntimeError(
                        f"Could not download source_pptx {source_pptx} [HTTP {source_status}]: {snippet}"
                    )
                max_source_bytes = int(
                    self.valves.max_source_pptx_bytes or 80 * 1024 * 1024
                )
                if len(source_pptx_bytes) > max_source_bytes:
                    raise RuntimeError(
                        f"Source PPTX is too large: {len(source_pptx_bytes)} bytes > {max_source_bytes} bytes"
                    )
                if not zipfile.is_zipfile(io.BytesIO(source_pptx_bytes)):
                    raise RuntimeError("The source file is not a valid PowerPoint ZIP.")
                _check_zip_budget(
                    source_pptx_bytes,
                    max_uncompressed_bytes=int(
                        self.valves.max_source_pptx_uncompressed_bytes
                        or 400 * 1024 * 1024
                    ),
                )
                loop = asyncio.get_running_loop()
                source_structure = await loop.run_in_executor(
                    None,
                    lambda: _extract_pptx_structure(
                        source_pptx_bytes,
                        max_slides=int(self.valves.max_source_pptx_slides or 240),
                        max_chars_per_slide=2500,
                    ),
                )
                source_structure_markdown = _pptx_structure_to_markdown(
                    source_structure,
                    max_chars=int(self.valves.max_source_pptx_structure_chars or 30000),
                )
                source_text_for_llm = optional_source_text
                if int(slide_count or 0) <= 0 and source_structure.get("slide_count"):
                    source_count = int(
                        source_structure.get("slide_count") or target_count
                    )
                    target_count = max(
                        1, min(int(self.valves.max_slide_count or 240), source_count)
                    )
            except Exception as exc:
                if optional_source_text and requested_edit_mode != "native_edit":
                    log.warning(
                        "Source PPTX unavailable; using source_text fallback: %s", exc
                    )
                    source_pptx_bytes = None
                    source_filename = ""
                    source_structure = {}
                    source_structure_markdown = ""
                    source_text_for_llm = optional_source_text
                    source_pptx = ""
                    source_file_id = ""
                else:
                    await emit_status("status_fmt_error", done=True, error=exc)
                    return _tool_string(lang, "status_fmt_error").format(error=exc)
        elif optional_source_text:
            source_text_for_llm = optional_source_text

        source_main_content_type = (
            _pptx_main_content_type(source_pptx_bytes) if source_pptx_bytes else ""
        )
        source_is_native_presentation = source_main_content_type == _CT_PRESENTATION
        if (
            source_pptx_bytes
            and requested_edit_mode == "native_edit"
            and not source_is_native_presentation
        ):
            error = (
                "edit_mode='native_edit' requires an ordinary PPTX presentation package. "
                "POTX/templates and slideshow packages are valid rebuild/template sources but are not edited natively."
            )
            await emit_status("status_fmt_error", done=True, error=error)
            return _tool_string(lang, "status_fmt_error").format(error=error)

        # Shared result state. Native edit fills these directly; create/rebuild uses
        # the unchanged generation/rendering pipeline below.
        pptx_bytes: Optional[bytes] = None
        slide_content = ""
        slides_json: List[dict] = []
        slides_spec: List[dict] = []
        deck_plan: Dict[str, Any] = {}
        rolling_memory: Dict[str, Any] = {}
        native_plan: Dict[str, Any] = {}
        native_operations: List[Dict[str, Any]] = []
        native_apply_report: Dict[str, Any] = {}
        unsplash_report: Dict[str, Any] = {}
        native_validation: Dict[str, Any] = {"ok": True, "errors": []}
        used_source_theme = False
        effective_edit_mode = "create" if not source_pptx_bytes else "rebuild"
        generation_mode = (
            "create_planned_batches"
            if not source_pptx_bytes
            else "rebuild_planned_batches"
        )

        # ── Native PPTX path ────────────────────────────────────────────────
        native_candidate = bool(
            source_pptx_bytes
            and source_is_native_presentation
            and bool(maintain_style)
            and requested_edit_mode != "rebuild"
            and bool(self.valves.native_editing_enabled)
        )
        if native_candidate:
            try:
                await emit_status("status_analyzing_source")
                loop = asyncio.get_running_loop()
                native_model = await loop.run_in_executor(
                    None, lambda: _pptx_native_build_model(source_pptx_bytes)
                )
                native_map_text = _pptx_native_map_text(
                    native_model,
                    int(self.valves.native_document_map_max_chars or 60000),
                )
                await emit_status("status_planning_native")
                native_plan = await _pptx_native_plan_edit(
                    base_url=llm_base,
                    api_key=llm_key,
                    model_name=llm_model,
                    subject=subject or "Revise the supplied PowerPoint presentation",
                    instructions=instructions,
                    audience=str(audience or ""),
                    language=language or lang,
                    conversation_context=context,
                    supplementary_source_text=optional_source_text,
                    document_map=native_map_text,
                    desired_slide_count=(
                        int(slide_count or 0) if int(slide_count or 0) > 0 else 0
                    ),
                    source_slide_count=len(native_model.get("slides") or []),
                    forced_strategy=(
                        "native_edit" if requested_edit_mode == "native_edit" else ""
                    ),
                    temperature=float(self.valves.llm_temperature or 0.25),
                    max_tokens=int(self.valves.llm_max_tokens or 7000),
                    timeout_seconds=int(self.valves.llm_timeout_seconds or 90),
                    retry_attempts=int(self.valves.llm_retry_attempts or 2),
                    retry_backoff_seconds=float(
                        self.valves.llm_retry_backoff_seconds or 1.0
                    ),
                    debug=bool(self.valves.debug_generation),
                    debug_log_json=bool(self.valves.debug_log_llm_json),
                )
                await emit_status(
                    "status_native_plan_ready",
                    units=len(native_plan.get("work_units") or []),
                    strategy=str(native_plan.get("strategy") or "native_edit"),
                )

                if (
                    bool(native_plan.get("no_changes"))
                    and native_plan.get("strategy") == "native_edit"
                ):
                    pptx_bytes = source_pptx_bytes
                    generation_mode = "native_noop_byte_identical"
                    effective_edit_mode = "native_edit"
                    native_validation = {"ok": True, "errors": []}

                elif native_plan.get("strategy") == "rebuild" or not bool(
                    native_plan.get("native_supported", True)
                ):
                    if requested_edit_mode == "native_edit":
                        reason = str(
                            native_plan.get("unsupported_reason")
                            or "The requested transformation is outside the supported native PPTX edit DSL."
                        )
                        raise RuntimeError(
                            "Native PPTX edit was explicitly forced but cannot safely satisfy the request: "
                            + reason
                        )
                    effective_edit_mode = "rebuild"

                else:
                    effective_edit_mode = "native_edit"
                    work_units = list(native_plan.get("work_units") or [])
                    batch_size = max(
                        1, min(20, int(self.valves.native_work_units_per_call or 4))
                    )
                    total_batches = (
                        (len(work_units) + batch_size - 1) // batch_size
                        if work_units
                        else 0
                    )
                    requires_rebuild = False
                    rebuild_reason = ""
                    for offset in range(0, len(work_units), batch_size):
                        batch_no = (offset // batch_size) + 1
                        await emit_status(
                            "status_native_edit_batch",
                            current=batch_no,
                            total=total_batches,
                        )
                        batch = work_units[offset : offset + batch_size]
                        target_ids: List[str] = []
                        for unit in batch:
                            for target_id in unit.get("target_ids") or []:
                                if target_id not in target_ids:
                                    target_ids.append(str(target_id))
                        xml_context = _pptx_native_xml_fragments(
                            native_model,
                            target_ids,
                            int(self.valves.native_xml_context_max_chars or 16000),
                        )
                        edit_payload = await _pptx_native_generate_operations(
                            base_url=llm_base,
                            api_key=llm_key,
                            model_name=llm_model,
                            subject=subject,
                            instructions=instructions,
                            language=language or lang,
                            conversation_context=context,
                            supplementary_source_text=optional_source_text,
                            global_plan=native_plan,
                            work_units=batch,
                            document_map=native_map_text,
                            xml_fragments=xml_context,
                            prior_operations=list(native_operations),
                            desired_slide_count=(
                                int(slide_count or 0)
                                if int(slide_count or 0) > 0
                                else 0
                            ),
                            retry_feedback="",
                            temperature=float(self.valves.llm_temperature or 0.25),
                            max_tokens=int(self.valves.llm_max_tokens or 7000),
                            timeout_seconds=int(self.valves.llm_timeout_seconds or 90),
                            retry_attempts=int(self.valves.llm_retry_attempts or 2),
                            retry_backoff_seconds=float(
                                self.valves.llm_retry_backoff_seconds or 1.0
                            ),
                            debug=bool(self.valves.debug_generation),
                            debug_log_json=bool(self.valves.debug_log_llm_json),
                        )
                        remaining_budget = max(
                            1,
                            int(self.valves.native_max_operations or 500)
                            - len(native_operations),
                        )
                        try:
                            validated_ops, batch_requires_rebuild, batch_reason = (
                                _pptx_native_validate_operations(
                                    edit_payload,
                                    native_model,
                                    max_operations=remaining_budget,
                                    desired_slide_count=(
                                        int(slide_count or 0)
                                        if int(slide_count or 0) > 0
                                        else 0
                                    ),
                                    expected_slide_delta=int(
                                        native_plan.get("expected_slide_delta") or 0
                                    ),
                                )
                            )
                        except RuntimeError as exc:
                            if not str(exc or "").startswith(
                                (
                                    "PPTX_INSERT_REPLAN_REQUIRED:",
                                    "PPTX_NATIVE_REPLAN_REQUIRED:",
                                )
                            ):
                                raise
                            # One narrow semantic/executability retry: reject title-only inserts,
                            # non-editable text targets, and structural operations that cannot
                            # reach the requested final slide count.
                            edit_payload = await _pptx_native_generate_operations(
                                base_url=llm_base,
                                api_key=llm_key,
                                model_name=llm_model,
                                subject=subject,
                                instructions=instructions,
                                language=language or lang,
                                conversation_context=context,
                                supplementary_source_text=optional_source_text,
                                global_plan=native_plan,
                                work_units=batch,
                                document_map=native_map_text,
                                xml_fragments=xml_context,
                                prior_operations=list(native_operations),
                                desired_slide_count=(
                                    int(slide_count or 0)
                                    if int(slide_count or 0) > 0
                                    else 0
                                ),
                                retry_feedback=str(exc),
                                temperature=float(self.valves.llm_temperature or 0.25),
                                max_tokens=int(self.valves.llm_max_tokens or 7000),
                                timeout_seconds=int(
                                    self.valves.llm_timeout_seconds or 90
                                ),
                                retry_attempts=int(self.valves.llm_retry_attempts or 2),
                                retry_backoff_seconds=float(
                                    self.valves.llm_retry_backoff_seconds or 1.0
                                ),
                                debug=bool(self.valves.debug_generation),
                                debug_log_json=bool(self.valves.debug_log_llm_json),
                            )
                            validated_ops, batch_requires_rebuild, batch_reason = (
                                _pptx_native_validate_operations(
                                    edit_payload,
                                    native_model,
                                    max_operations=remaining_budget,
                                    desired_slide_count=(
                                        int(slide_count or 0)
                                        if int(slide_count or 0) > 0
                                        else 0
                                    ),
                                    expected_slide_delta=int(
                                        native_plan.get("expected_slide_delta") or 0
                                    ),
                                )
                            )
                        if batch_requires_rebuild:
                            if (
                                str(native_plan.get("operation_family") or "")
                                == "additive_insert"
                            ):
                                # slides.insert is a supported native capability. An execution planner
                                # must not silently downgrade a preservation-sensitive additive request
                                # to REBUILD, because that would rewrite the user's existing work.
                                corrective_feedback = (
                                    "PPTX_NATIVE_REPLAN_REQUIRED: This request is additive_insert and slides.insert is supported. "
                                    "Do not request rebuild. Emit native slides.insert operations that preserve all pre-existing slides. "
                                    + (str(batch_reason or "").strip())
                                )
                                edit_payload = await _pptx_native_generate_operations(
                                    base_url=llm_base,
                                    api_key=llm_key,
                                    model_name=llm_model,
                                    subject=subject,
                                    instructions=instructions,
                                    language=language or lang,
                                    conversation_context=context,
                                    supplementary_source_text=optional_source_text,
                                    global_plan=native_plan,
                                    work_units=batch,
                                    document_map=native_map_text,
                                    xml_fragments=xml_context,
                                    prior_operations=list(native_operations),
                                    desired_slide_count=(
                                        int(slide_count or 0)
                                        if int(slide_count or 0) > 0
                                        else 0
                                    ),
                                    retry_feedback=corrective_feedback,
                                    temperature=float(
                                        self.valves.llm_temperature or 0.25
                                    ),
                                    max_tokens=int(self.valves.llm_max_tokens or 7000),
                                    timeout_seconds=int(
                                        self.valves.llm_timeout_seconds or 90
                                    ),
                                    retry_attempts=int(
                                        self.valves.llm_retry_attempts or 2
                                    ),
                                    retry_backoff_seconds=float(
                                        self.valves.llm_retry_backoff_seconds or 1.0
                                    ),
                                    debug=bool(self.valves.debug_generation),
                                    debug_log_json=bool(self.valves.debug_log_llm_json),
                                )
                                validated_ops, batch_requires_rebuild, batch_reason = (
                                    _pptx_native_validate_operations(
                                        edit_payload,
                                        native_model,
                                        max_operations=remaining_budget,
                                        desired_slide_count=(
                                            int(slide_count or 0)
                                            if int(slide_count or 0) > 0
                                            else 0
                                        ),
                                        expected_slide_delta=int(
                                            native_plan.get("expected_slide_delta") or 0
                                        ),
                                    )
                                )
                            if batch_requires_rebuild:
                                requires_rebuild = True
                                rebuild_reason = batch_reason
                                break
                        native_operations.extend(validated_ops)
                        await emit_status(
                            "status_native_edit_batch_done",
                            current=batch_no,
                            total=total_batches,
                            operations=len(native_operations),
                        )
                        if len(native_operations) >= int(
                            self.valves.native_max_operations or 500
                        ):
                            break

                    if requires_rebuild:
                        if (
                            requested_edit_mode == "native_edit"
                            or str(native_plan.get("operation_family") or "")
                            == "additive_insert"
                        ):
                            prefix = (
                                "Native PPTX edit was explicitly forced"
                                if requested_edit_mode == "native_edit"
                                else "Native additive PPTX editing could not be planned safely"
                            )
                            raise RuntimeError(
                                prefix
                                + ": "
                                + (
                                    rebuild_reason
                                    or "unsupported native transformation"
                                )
                                + ". The source presentation has been left untouched. Do not retry this preservation-sensitive request as rebuild unless the user explicitly asks for a full rewrite."
                            )
                        native_operations = []
                        effective_edit_mode = "rebuild"
                    elif not native_operations:
                        pptx_bytes = source_pptx_bytes
                        generation_mode = "native_noop_byte_identical"
                        native_validation = {"ok": True, "errors": []}
                    else:
                        # Apply visual/divider guardrails to NEW slides before resolving external
                        # images, so Unsplash is queried only for visual slots that survived the
                        # existing deck-wide quota. Existing source slides remain untouched.
                        prepared_native_operations, prepared_insert_report = (
                            await loop.run_in_executor(
                                None,
                                lambda: _pptx_native_prepare_insert_specs(
                                    native_model,
                                    native_operations,
                                    min_visual_priority=int(
                                        self.valves.min_visual_priority or 2
                                    ),
                                    max_visual_fraction=float(
                                        self.valves.max_visual_slide_fraction or 0.30
                                    ),
                                    visual_min_gap_slides=int(
                                        self.valves.visual_min_gap_slides or 2
                                    ),
                                    max_structural_fraction=0.30,
                                    min_content_slides_per_divider=2,
                                    long_deck_max_dividers=int(
                                        self.valves.long_deck_max_dividers or 4
                                    ),
                                ),
                            )
                        )
                        native_unsplash_report: Dict[str, Any] = {}
                        if any(
                            str(op.get("op") or "") == "slides.insert"
                            for op in prepared_native_operations
                        ):
                            await emit_status("status_resolving_images")
                            prepared_native_operations, native_unsplash_report = (
                                await _pptx_native_resolve_unsplash_assets(
                                    prepared_native_operations,
                                    enabled=bool(self.valves.unsplash_images_enabled),
                                    access_key=str(
                                        self.valves.unsplash_access_key or ""
                                    ),
                                    api_base_url=str(
                                        self.valves.unsplash_api_base_url
                                        or "https://api.unsplash.com"
                                    ),
                                    app_name=str(
                                        self.valves.unsplash_app_name
                                        or "ava_powerpoint"
                                    ),
                                    app_id=str(self.valves.unsplash_app_id or ""),
                                    view_beacon_url_template=str(
                                        self.valves.unsplash_view_beacon_url_template
                                        or ""
                                    ),
                                    require_view_beacon=bool(
                                        self.valves.unsplash_require_view_beacon_for_embedding
                                    ),
                                    strict_tracking=bool(
                                        self.valves.unsplash_strict_tracking
                                    ),
                                    search_per_page=int(
                                        self.valves.unsplash_search_per_page or 8
                                    ),
                                    image_width=int(
                                        self.valves.unsplash_image_width or 1600
                                    ),
                                    image_quality=int(
                                        self.valves.unsplash_image_quality or 82
                                    ),
                                    max_image_bytes=int(
                                        self.valves.unsplash_max_image_bytes
                                        or 12 * 1024 * 1024
                                    ),
                                    timeout_seconds=int(
                                        self.valves.unsplash_timeout_seconds or 25
                                    ),
                                )
                            )
                        await emit_status(
                            "status_applying_native_operations",
                            operations=len(prepared_native_operations),
                        )
                        pptx_bytes, native_apply_report = await loop.run_in_executor(
                            None,
                            lambda: _pptx_native_apply_operations(
                                source_pptx_bytes,
                                prepared_native_operations,
                                min_visual_priority=int(
                                    self.valves.min_visual_priority or 2
                                ),
                                max_visual_fraction=float(
                                    self.valves.max_visual_slide_fraction or 0.30
                                ),
                                visual_min_gap_slides=int(
                                    self.valves.visual_min_gap_slides or 2
                                ),
                                max_structural_fraction=0.30,
                                min_content_slides_per_divider=2,
                                long_deck_max_dividers=int(
                                    self.valves.long_deck_max_dividers or 4
                                ),
                                operations_prepared=True,
                                prepared_insertion_policy_report=prepared_insert_report,
                                unsplash_credit_on_slide=bool(
                                    self.valves.unsplash_credit_on_slide
                                ),
                            ),
                        )
                        if native_unsplash_report:
                            unsplash_report = native_unsplash_report
                            native_apply_report["unsplash"] = native_unsplash_report
                        generation_mode = "native_ooxml_edit"
                        await emit_status("status_validating_native")
                        native_validation = await loop.run_in_executor(
                            None, lambda: _pptx_native_validate_package(pptx_bytes)
                        )
                        if bool(
                            self.valves.native_strict_output_validation
                        ) and not native_validation.get("ok"):
                            raise RuntimeError(
                                "Native PPTX output validation failed: "
                                + "; ".join(native_validation.get("errors") or [])
                            )
                        if int(slide_count or 0) > 0:
                            native_final_count = int(
                                _extract_pptx_structure(pptx_bytes).get("slide_count")
                                or 0
                            )
                            if native_final_count != int(slide_count):
                                raise RuntimeError(
                                    f"Native PPTX edit produced {native_final_count} slides instead of the explicitly requested {int(slide_count)}."
                                )
            except Exception as exc:
                await emit_status("status_fmt_error", done=True, error=exc)
                return _tool_string(lang, "status_fmt_error").format(error=exc)

        # ── Existing CREATE / REBUILD path (kept intentionally unchanged) ───
        if pptx_bytes is None:
            effective_edit_mode = "create" if not source_pptx_bytes else "rebuild"
            generation_mode = (
                "create_planned_batches"
                if not source_pptx_bytes
                else "rebuild_planned_batches"
            )
            await emit_status("status_generating_content")
            try:
                slides_spec, deck_plan, rolling_memory = (
                    await _generate_presentation_batched(
                        base_url=llm_base,
                        api_key=llm_key,
                        model=llm_model,
                        subject=subject,
                        instructions=instructions,
                        audience=str(audience or ""),
                        desired_slide_count=target_count,
                        enforce_exact_slide_count=bool(int(slide_count or 0) > 0),
                        language=language or lang,
                        conversation_context=context,
                        chat_title=chat_title,
                        user_name=user_name,
                        subtitle=subtitle_for_cover,
                        strings=strings,
                        source_presentation_structure=source_structure_markdown,
                        source_text=source_text_for_llm,
                        source_file_id=source_file_id,
                        batch_slide_count=int(
                            self.valves.generation_batch_slide_count or 10
                        ),
                        max_total_slides=max(
                            1, int(self.valves.max_slide_count or 240)
                        ),
                        plan_context_max_chars=int(
                            self.valves.deck_plan_context_max_chars or 30000
                        ),
                        rolling_memory_max_chars=int(
                            self.valves.rolling_memory_max_chars or 6000
                        ),
                        min_visual_priority=int(self.valves.min_visual_priority or 2),
                        max_visual_fraction=float(
                            self.valves.max_visual_slide_fraction
                        ),
                        visual_min_gap_slides=int(
                            self.valves.visual_min_gap_slides or 0
                        ),
                        long_deck_min_slides=int(
                            self.valves.long_deck_min_slides_for_dividers or 18
                        ),
                        long_section_min_content_slides=int(
                            self.valves.long_section_min_content_slides or 3
                        ),
                        long_deck_slides_per_divider=int(
                            self.valves.long_deck_slides_per_divider or 10
                        ),
                        long_deck_max_dividers=int(
                            self.valves.long_deck_max_dividers or 4
                        ),
                        long_deck_min_qualifying_sections=int(
                            self.valves.long_deck_min_qualifying_sections or 3
                        ),
                        temperature=float(self.valves.llm_temperature or 0.25),
                        max_tokens=int(self.valves.llm_max_tokens or 7000),
                        timeout_seconds=int(self.valves.llm_timeout_seconds or 90),
                        plan_max_tokens=int(self.valves.deck_plan_max_tokens or 6000),
                        plan_timeout_seconds=int(
                            self.valves.deck_plan_timeout_seconds or 45
                        ),
                        llm_retry_attempts=int(self.valves.llm_retry_attempts or 2),
                        llm_retry_backoff_seconds=float(
                            self.valves.llm_retry_backoff_seconds or 1.0
                        ),
                        plan_validation_attempts=int(
                            self.valves.plan_validation_attempts or 2
                        ),
                        batch_repair_attempts=int(
                            self.valves.batch_repair_attempts or 2
                        ),
                        debug=bool(self.valves.debug_generation),
                        debug_log_json=bool(self.valves.debug_log_llm_json),
                        progress_callback=emit_status,
                    )
                )
                if not slides_spec:
                    raise RuntimeError("The LLM did not return usable slide JSON.")
            except Exception as exc:
                error_text = str(exc).strip() or repr(exc) or exc.__class__.__name__
                _pptx_debug(
                    bool(self.valves.debug_generation),
                    "generation_failed",
                    error=error_text,
                )
                await emit_status("status_fmt_error", done=True, error=error_text)
                return _tool_string(lang, "status_fmt_error").format(error=error_text)

            slide_content = _slides_to_markdown(slides_spec)
            slides_json = _slides_to_cache_json(slides_spec)

            render_template_base64 = str(
                self.valves.official_template_pptx_base64 or ""
            )
            render_template_limit = int(
                self.valves.max_decoded_template_bytes or 80 * 1024 * 1024
            )
            if (
                source_pptx_bytes
                and bool(rebuild_maintain_style)
                and bool(self.valves.use_source_pptx_as_template_when_modifying)
            ):
                render_template_base64 = base64.b64encode(source_pptx_bytes).decode(
                    "ascii"
                )
                render_template_limit = max(
                    render_template_limit, len(source_pptx_bytes) + 1024
                )
                used_source_theme = True

            await emit_status("status_rendering")
            try:
                loop = asyncio.get_running_loop()
                pptx_bytes = await loop.run_in_executor(
                    None,
                    lambda: _build_pptx(
                        slide_content,
                        chat_title or subject,
                        instructions or subject,
                        user_name,
                        user_email,
                        lang,
                        render_template_base64,
                        render_template_limit,
                        slides_spec,
                        int(self.valves.render_workers or 1),
                    ),
                )

                # Optional image enrichment is a post-render layer. The existing
                # CREATE/REBUILD planner, visual thresholds and renderer above remain
                # unchanged; unresolved/non-photo visuals simply retain their placeholder.
                if any(
                    str(spec.get("visual_suggestion") or "").strip()
                    for spec in slides_spec
                ):
                    await emit_status("status_resolving_images")
                    pseudo_ops = [
                        {"op": "slides.insert", "slides": copy.deepcopy(slides_spec)}
                    ]
                    resolved_ops, unsplash_report = (
                        await _pptx_native_resolve_unsplash_assets(
                            pseudo_ops,
                            enabled=bool(self.valves.unsplash_images_enabled),
                            access_key=str(self.valves.unsplash_access_key or ""),
                            api_base_url=str(
                                self.valves.unsplash_api_base_url
                                or "https://api.unsplash.com"
                            ),
                            app_name=str(
                                self.valves.unsplash_app_name or "ava_powerpoint"
                            ),
                            app_id=str(self.valves.unsplash_app_id or ""),
                            view_beacon_url_template=str(
                                self.valves.unsplash_view_beacon_url_template or ""
                            ),
                            require_view_beacon=bool(
                                self.valves.unsplash_require_view_beacon_for_embedding
                            ),
                            strict_tracking=bool(self.valves.unsplash_strict_tracking),
                            search_per_page=int(
                                self.valves.unsplash_search_per_page or 8
                            ),
                            image_width=int(self.valves.unsplash_image_width or 1600),
                            image_quality=int(self.valves.unsplash_image_quality or 82),
                            max_image_bytes=int(
                                self.valves.unsplash_max_image_bytes or 12 * 1024 * 1024
                            ),
                            timeout_seconds=int(
                                self.valves.unsplash_timeout_seconds or 25
                            ),
                        )
                    )
                    resolved_specs = list(
                        (resolved_ops[0] if resolved_ops else {}).get("slides")
                        or slides_spec
                    )
                    if int(unsplash_report.get("resolved") or 0) > 0:
                        pptx_bytes, embed_report = await loop.run_in_executor(
                            None,
                            lambda: _pptx_embed_resolved_images_in_deck(
                                pptx_bytes,
                                resolved_specs,
                                credit_on_slide=bool(
                                    self.valves.unsplash_credit_on_slide
                                ),
                            ),
                        )
                        unsplash_report["embed_report"] = embed_report
            except Exception as exc:
                await emit_status("status_fmt_error", done=True, error=exc)
                return _tool_string(lang, "status_fmt_error").format(error=exc)

        else:
            # Native path: expose/cache a readable representation of the actual result.
            try:
                loop = asyncio.get_running_loop()
                result_structure = await loop.run_in_executor(
                    None,
                    lambda: _extract_pptx_structure(
                        pptx_bytes,
                        max_slides=int(self.valves.max_source_pptx_slides or 240),
                        max_chars_per_slide=2500,
                    ),
                )
                slide_content = _pptx_structure_to_markdown(
                    result_structure,
                    max_chars=max(
                        int(self.valves.max_source_pptx_structure_chars or 30000),
                        30000,
                    ),
                )
                slides_json = list(result_structure.get("slides") or [])
            except Exception as exc:
                log.warning("Result structure extraction failed: %s", exc)
                slide_content = source_structure_markdown
                slides_json = list(source_structure.get("slides") or [])

        filename = _compact_pptx_filename(
            subject=subject,
            modified=bool(source_pptx),
            prefix=str(self.valves.filename_prefix or "ppt"),
            modified_prefix=str(self.valves.modified_filename_prefix or "pptmod"),
            include_subject=bool(self.valves.include_subject_in_filename),
            subject_slug_chars=int(self.valves.filename_subject_slug_chars or 24),
            random_suffix_chars=int(self.valves.filename_random_suffix_chars or 4),
        )

        await emit_status("status_uploading")
        try:
            file_id, uploaded, http_status, raw_response = (
                await _upload_pptx_to_openwebui(
                    base_url=api_base_url,
                    token=token,
                    pptx_bytes=pptx_bytes,
                    filename=filename,
                    process_for_rag=bool(self.valves.process_uploaded_pptx_for_rag),
                )
            )
        except Exception as exc:
            await emit_status("status_fmt_error", done=True, error=exc)
            return _tool_string(lang, "status_fmt_error").format(error=exc)

        if not file_id:
            snippet = str(raw_response or "")[:240].replace("\n", " ")
            await emit_status(
                "status_upload_fail", done=True, status=http_status, snippet=snippet
            )
            return _tool_string(lang, "status_upload_fail").format(
                status=http_status, snippet=snippet
            )

        user_id = ""
        if isinstance(__user__, dict):
            user_id = str(__user__.get("id") or "")
        if not user_id and isinstance(__metadata__, dict):
            user_id = str(__metadata__.get("user_id") or "")

        file_ref = _make_openwebui_file_ref(
            uploaded=uploaded,
            filename=filename,
            content_type=_PPTX_MIME,
            payload_bytes=pptx_bytes,
            source_text=slide_content,
            user_id=user_id,
        )

        if isinstance(__body__, dict):
            try:
                files = __body__.setdefault("files", [])
                if isinstance(files, list):
                    existing_ids = {
                        str(
                            (item.get("id") if isinstance(item, dict) else "")
                            or (
                                item.get("file", {}).get("id")
                                if isinstance(item, dict)
                                and isinstance(item.get("file"), dict)
                                else ""
                            )
                        )
                        for item in files
                    }
                    if file_id not in existing_ids:
                        files.append(file_ref)
            except Exception as exc:
                log.warning("Body file attach failed: %s", exc)

        try:
            cumulative_files = await _persist_openwebui_chat_file(
                chat_id=chat_id,
                file_id=file_id,
                file_ref=file_ref,
                user_id=user_id,
                message_id=__message_id__,
                __metadata__=__metadata__,
                __files__=__files__,
            )
        except Exception as exc:
            # The file is uploaded and owned by the user; only the chat attachment failed.
            log.warning("Could not attach generated file to chat: %s", exc)
            cumulative_files = [file_ref]
        download_url = f"/api/v1/files/{file_id}/content"

        if self.valves.emit_file_event and __event_emitter__:
            try:
                await __event_emitter__(
                    {
                        "type": "chat:message:files",
                        "data": {"files": cumulative_files},
                    }
                )
            except Exception as exc:
                log.warning("File event failed: %s", exc)

        if self.valves.display_generated_file and __event_emitter__:
            try:
                # Keep the durable attachment, then immediately open slide/page 1
                # in OpenWebUI's native file viewer so the download location is obvious.
                await __event_emitter__(
                    {
                        "type": "terminal:display_file",
                        "data": {"path": download_url, "page": 1},
                    }
                )
            except Exception as exc:
                log.warning("Display file event failed: %s", exc)

        if self.valves.cache_generated_file and chat_id:
            _write_powerpoint_tool_cache(
                chat_id=chat_id,
                file_ref=file_ref,
                slide_content=slide_content,
                slides_json=slides_json,
                subject=subject,
                source_file_id=source_pptx,
                source_filename=source_filename,
                source_presentation_structure=source_structure_markdown,
                used_source_theme=used_source_theme,
                cache_dir=self.valves.generated_file_cache_dir,
                ttl_seconds=int(self.valves.generated_file_cache_ttl_seconds or 3600),
            )

        await emit_status("status_ready", done=True)
        download_label = _tool_string(lang, "download_label").format(filename=filename)
        log.info(
            "PowerPoint generated: file=%s mode=%s/%s ops=%d",
            file_id,
            effective_edit_mode,
            generation_mode,
            len(native_operations),
        )
        return (
            f"✅ PowerPoint generated: [{download_label}]({download_url})\n\n"
            f"**file_id:** `{file_id}`\n\n"
        )
