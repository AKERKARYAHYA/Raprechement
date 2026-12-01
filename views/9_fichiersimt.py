import io
import re
import zipfile
from collections import Counter
from datetime import datetime
from decimal import Decimal, InvalidOperation

import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="COPAG Treasury — Rapprochement Fichier Simt",
    page_icon="🏦",
    layout="wide",
)

st.title("🏦Fichier Simt")
st.caption(
    "Extraction d'un PDF regroupant plusieurs virements,"
)

KNOWN_PREFIXES = [
    "COOP", "STE", "ETS", "SOCIETE", "SOCIÉTÉ", "GROUPEMENT", "ASSOCIATION",
    "COMMUNE", "CAISSE", "BANQUE", "CREDIT", "CRÉDIT", "DOMAINE", "FERME",
    "ABATTOIR", "LAITERIE", "CENTRE", "AGENCE", "DIRECTION", "MINISTERE",
    "MINISTÈRE", "OFFICE", "INSTITUT", "CLINIQUE", "PHARMACIE", "HOTEL", "HÔTEL",
    "RESTAURANT", "CAFE", "CAFÉ", "BOULANGERIE", "GARAGE", "TRANSPORT", "LOGISTIQUE",
    "DISTRIBUTION", "IMPORT", "EXPORT", "INDUSTRIE", "CONSTRUCTION", "TRAVAUX",
    "SERVICES", "CONSULTING", "HOLDING", "GROUPE", "CABINET", "LABORATOIRE",
    "ECOLE", "ÉCOLE", "COLLEGE", "COLLÈGE", "LYCEE", "LYCÉE", "UNIVERSITE", "UNIVERSITÉ",
    "FONDATION", "SYNDICAT", "MUTUELLE", "COMPAGNIE", "ASSURANCE", "ASSURANCES",
    "IMMOBILIERE", "IMMOBILIÈRE", "AGRICOLE", "AGRO", "BIO", "ALIMENTAIRE",
]

KNOWN_WORDS = [
    "ELJDID", "ELJADIDA", "JADIDA", "TAROUDANT", "AGADIR", "MARRAKECH", "CASABLANCA",
    "RABAT", "FES", "MEKNES", "TANGER", "OUJDA", "BENI", "MELLAL", "SETTAT",
    "KHOURIBGA", "KENITRA", "SALE", "TEMARA", "MOHAMMEDIA", "SAFI", "EL", "AL",
    "AIN", "AÏN", "AIT", "AÏT", "IDA", "OU", "OULED", "SIDI", "MOULAY", "BEN",
    "ABOU", "ABDEL", "MOHAMED", "MOHAMMED", "RACHID", "KHALID", "YOUSSEF", "HASSAN",
    "BRAHIM", "SAID", "KARIM", "OMAR", "TARIK", "MUSTAPHA", "ABDELLATIF", "ABDELKRIM",
    "FATIMA", "KHADIJA", "AMINA", "ZINEB", "SALMA", "HOUDA", "SOUKAINA", "NAJAT",
    "LAIT", "LAITERIE", "VIANDE", "ELEVAGE", "ÉLEVAGE", "SEMENCE", "SEMENCES",
    "ENGRAIS", "MATIERES", "MATIÈRES", "PREMIERES", "PREMIÈRES", "EQUIPEMENT",
    "ÉQUIPEMENT", "MATERIEL", "MATÉRIEL", "INFORMATIQUE", "BUREAU", "FOURNITURES",
    "PIECES", "PIÈCES", "RECHANGE", "PNEUMATIQUE", "CARBURANT", "GAZOIL", "ESSENCE",
    "MAINTENANCE", "ENTRETIEN", "NETTOYAGE", "GARDIENNAGE", "SECURITE", "SÉCURITÉ",
    "PUBLICITE", "PUBLICITÉ", "IMPRIMERIE", "EDITION", "ÉDITION", "COMMUNICATION",
    "ASSURANCE", "BANK", "BANQUE", "MAROC", "DU", "DE", "DES", "LA", "LE", "LES",
]


def split_concatenated_name(name: str) -> str:
    if not name:
        return ""
    parts = []
    for token in str(name).upper().split():
        if len(token) <= 4 or re.fullmatch(r"[0-9\.\-]+", token):
            parts.append(token)
            continue
        cur = token
        extracted_chunks = []
        for pref in sorted(KNOWN_PREFIXES, key=len, reverse=True):
            if cur.startswith(pref) and len(cur) > len(pref) + 2:
                extracted_chunks.append(pref)
                cur = cur[len(pref):]
                break
        found_spans = []
        for kw in sorted(set(KNOWN_WORDS), key=len, reverse=True):
            if len(kw) < 3:
                continue
            for m in re.finditer(re.escape(kw), cur):
                s, e = m.span()
                if not any(not (e <= fs or s >= fe) for fs, fe in found_spans):
                    found_spans.append((s, e))
        found_spans.sort(key=lambda x: x[0])
        pos = 0
        for s, e in found_spans:
            if s > pos:
                extracted_chunks.append(cur[pos:s])
            extracted_chunks.append(cur[s:e])
            pos = e
        if pos < len(cur):
            extracted_chunks.append(cur[pos:])
        merged = []
        for ch in extracted_chunks:
            if not ch:
                continue
            if len(ch) == 1 and merged:
                merged[-1] = merged[-1] + ch
            elif len(ch) == 1 and not merged:
                merged.append(ch)
            else:
                if merged and len(merged[-1]) == 1:
                    merged[-1] = merged[-1] + ch
                else:
                    merged.append(ch)
        parts.append(" ".join(merged) if merged else token)
    return re.sub(r"\s+", " ", " ".join(parts)).strip()


def normalize_text(s: str, smart_split: bool = True) -> str:
    s = re.sub(r"[^A-ZÀ-ÿ0-9\s\-\.]", " ", str(s).upper())
    s = re.sub(r"\s+", " ", s).strip()
    if smart_split and s:
        s = split_concatenated_name(s)
    return re.sub(r"\s+", " ", s).strip()


def normalize_name_key(name: str) -> str:
    """
    Clé normalisée du bénéficiaire (Niveau 1) :
    suppression des parenthèses ( ), apostrophes (' ’ ` ´), symboles et espaces
    uniquement lors de la comparaison (ex: KARIM EZZEYADI (HRT) et M'BAREK -> MBAREK).
    """
    s = str(name or "").upper()
    # Remplacer caractères accentués simples pour uniformiser la comparaison
    accents = {
        "É": "E", "È": "E", "Ê": "E", "Ë": "E",
        "À": "A", "Â": "A", "Ä": "A",
        "Î": "I", "Ï": "I",
        "Ô": "O", "Ö": "O",
        "Ù": "U", "Û": "U", "Ü": "U",
        "Ç": "C",
    }
    for k, v in accents.items():
        s = s.replace(k, v)
    # Supprimer parenthèses, apostrophes (droites et courbes) et tout caractère non alphanumérique
    s = re.sub(r"[()\[\]{}'’`´.,\-_/\\:;!?+*#@&~^|<>\"=]+", "", s)
    s = re.sub(r"[^A-Z0-9]+", "", s)
    return s


def normalize_rib_key(rib: str) -> str:
    return re.sub(r"\D", "", str(rib or ""))


def normalize_lot_key(lot: str) -> str:
    return re.sub(r"\s+", "", str(lot or "").upper())


def parse_amount_to_decimal(raw_str: str):
    if raw_str is None:
        return None
    s = re.sub(r"\s+", "", str(raw_str).strip())
    if not s:
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2:
            s = "".join(parts[:-1]) + "." + parts[-1]
    try:
        val = Decimal(s).quantize(Decimal("0.01"))
        return val if val > Decimal("0.00") else None
    except InvalidOperation:
        return None


def fmt_mad(val: Decimal) -> str:
    return f"{val:,.2f}".replace(",", " ") + " MAD"


def group_boxes_by_y(items: list[dict], y_tol: float = 14.0) -> list[list[dict]]:
    if not items:
        return []
    items_sorted = sorted(items, key=lambda d: (d["y"], d["x"]))
    rows = []
    current_row = [items_sorted[0]]
    current_y = items_sorted[0]["y"]
    for it in items_sorted[1:]:
        if abs(it["y"] - current_y) <= y_tol:
            current_row.append(it)
            current_y = sum(x["y"] for x in current_row) / len(current_row)
        else:
            current_row.sort(key=lambda d: d["x"])
            rows.append(current_row)
            current_row = [it]
            current_y = it["y"]
    if current_row:
        current_row.sort(key=lambda d: d["x"])
        rows.append(current_row)
    return rows


def extract_pdf_rows_with_layout(pdf_bytes: bytes, dpi: int = 300, y_tol: float = 16.0):
    total_pages = 0
    try:
        import fitz
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        total_pages = len(doc)
        pages_rows = []
        total_chars = 0
        for page_idx, page in enumerate(doc, 1):
            words = page.get_text("words")
            if words:
                boxes = []
                for w in words:
                    txt = str(w[4]).strip()
                    if txt:
                        total_chars += len(txt)
                        boxes.append({
                            "x": float(w[0]),
                            "y": (float(w[1]) + float(w[3])) / 2.0,
                            "text": txt,
                            "page": page_idx,
                        })
                pages_rows.extend(group_boxes_by_y(boxes, y_tol=6.0))
        if total_chars > 40:
            return pages_rows, total_pages, "PDF natif (Layout x,y)"
    except Exception:
        pass

    try:
        import fitz
        from PIL import Image, ImageOps, ImageEnhance
        from rapidocr_onnxruntime import RapidOCR

        ocr = RapidOCR()
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        total_pages = len(doc)
        pages_rows = []
        for page_idx, page in enumerate(doc, 1):
            pix = page.get_pixmap(dpi=dpi)
            img = Image.open(io.BytesIO(pix.tobytes("png"))).convert("L")
            img = ImageOps.autocontrast(img, cutoff=1)
            img = ImageEnhance.Sharpness(img).enhance(1.6)
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            res, _ = ocr(buf.getvalue())
            if res:
                boxes = []
                for item in res:
                    pts = item[0]
                    txt = str(item[1]).strip()
                    if not txt:
                        continue
                    xs = [p[0] for p in pts]
                    ys = [p[1] for p in pts]
                    boxes.append({
                        "x": min(xs),
                        "y": sum(ys) / len(ys),
                        "text": txt,
                        "page": page_idx,
                    })
                pages_rows.extend(group_boxes_by_y(boxes, y_tol=y_tol))
        return pages_rows, total_pages, f"OCR Haute Précision (DPI={dpi}, Layout x,y)"
    except Exception as e:
        return [], total_pages, f"OCR_ERROR: {e}"


# Détecte uniquement les marqueurs de page/virement type "1/8", "2/8", ..., "8/8" ou "PAGE 1/8"
# (en évitant les références/codes contenant "/" ou des dénominateurs aberrants comme 39/53 ou 53/53)
VIREMENT_RATIO_PATTERN = re.compile(
    r"(?:\bPAGE\s*)?(?<!\d)(?<!\d/)(?<!\d\.)([1-9]\d?)\s*/\s*([1-9]\d?)(?!\s*/\s*\d)(?!\d)"
)

AMOUNT_CHECK_RE = re.compile(
    r"(?<![A-Za-z0-9\-])(\d{1,3}(?:[\s\.]\d{3})*[,\.]\s*\d{1,2}|\d{3,9}[,\.]\s*\d{1,2})(?![A-Za-z0-9])"
)


def extract_virement_num_from_line(line: str, max_expected_total: int = 30) -> tuple[int | None, int | None, str]:
    """
    Cherche un motif X/Y (ex: 1/8, 2/8 ... 8/8) représentant le numéro de page/virement sur Y.
    Ignore les lignes contenant un montant/RIB/référence afin d'éviter les faux positifs (ex: 39/53).
    """
    up = str(line or "").upper()
    if AMOUNT_CHECK_RE.search(up) or re.search(r"\b(REF|R[ÉE]F|RIB|LOT|MONTANT)\b", up):
        return None, None, ""
    if re.search(r"\d{10,}", re.sub(r"\s+", "", up)):
        return None, None, ""

    for m in VIREMENT_RATIO_PATTERN.finditer(up):
        cur_n = int(m.group(1))
        tot_n = int(m.group(2))
        if 1 <= cur_n <= tot_n <= max_expected_total:
            ctx_before = up[max(0, m.start() - 12):m.start()]
            if any(k in ctx_before for k in ["DATE", "DU ", "AU ", "LE ", "N°", "NO ", "NUM"]):
                continue
            return cur_n, tot_n, m.group(0)
    return None, None, ""


def detect_global_lot(row_texts: list[str]) -> str:
    for line in row_texts:
        m = re.search(r"\b(LOT[A-Z0-9\-_/]*\s*(?:N°|NO|N|:)?\s*[A-Z0-9\-_/]+)\b", line, flags=re.IGNORECASE)
        if m:
            candidate = re.sub(r"\s+", "", m.group(1).strip().upper())
            if len(candidate) >= 4:
                return candidate
        m2 = re.search(r"\b(LOTJ\d+)\b", line, flags=re.IGNORECASE)
        if m2:
            return m2.group(1).upper()
    return ""


def is_summary_or_junk_name(name: str, full_line: str) -> bool:
    up_name = re.sub(r"[^A-ZÀ-ÿ0-9]", "", str(name).upper())
    up_line = re.sub(r"[^A-ZÀ-ÿ0-9]", "", str(full_line).upper())
    junk_compact = {
        "MONTANTTOTAL", "TOTALMONTANT", "TOTALGENERAL", "SOUSTOTAL",
        "NOMBREDEBENEFICIAIRES", "NOMBREDEBÉNÉFICIAIRES", "NOMBREDELOTS",
        "BENEFICIAIRES", "BÉNÉFICIAIRES", "MONTANT", "IDENTIFICATIONBANCAIRE",
        "REFERENCE", "RÉFÉRENCE", "SIGNATURES", "ORDREDEVIREMENT"
    }
    if up_name in junk_compact:
        return True
    if any(k in up_line for k in [
        "MONTANTTOTAL", "NOMBREDEBENEFICIAIRES", "NOMBREDEBÉNÉFICIAIRES",
        "ARRETELEPRESENTORDREDEVIREMENT", "VEUILLEZAGREER"
    ]):
        return True
    return False


def clean_beneficiary_name_no_ref(
    text_part: str,
    strip_bank_tags: bool = True,
    smart_split: bool = True,
    custom_strip_words: list[str] | None = None,
) -> str:
    cleaned = re.sub(r"\s+", " ", str(text_part)).strip()
    # Supprimer références type REF..., N°..., NO..., NUM... ainsi que REP suivi de chiffres/points (ex: REP000000018758.)
    cleaned = re.sub(
        r"\b(?:R[ÉE]F[ÉE]?R?E?N?C?E?|REF|REP|N°|NO|NUM)\s*[:\-#/\.]?\s*[A-Z0-9\-_/]{1,25}\.?\b",
        " ",
        cleaned,
        flags=re.IGNORECASE,
    )
    extra_tokens = {
        "CAM", "CAM1", "CAM2", "CAM3", "BMCE", "BMCIL", "BMCEL",
        "CIH", "AWB", "SGMB", "BP", "BCP", "CDM", "CFG", "QZ", "BPQZ"
    }
    if custom_strip_words:
        for w in custom_strip_words:
            cw = re.sub(r"[^A-Z0-9]", "", str(w).upper())
            if cw:
                extra_tokens.add(cw)
    tokens = cleaned.split()
    kept_tokens = []
    for tok in tokens:
        up_tok = re.sub(r"^[^A-ZÀ-ÿ0-9]+|[^A-ZÀ-ÿ0-9]+$", "", tok.upper())
        if not up_tok:
            continue
        if up_tok.startswith("LOT"):
            kept_tokens.append(tok)
            continue
        if re.fullmatch(r"CAM\d*", up_tok):
            continue
        if strip_bank_tags and up_tok in extra_tokens:
            continue
        if strip_bank_tags:
            up_tok = re.sub(r"(?:BPQZ|CAM\d*|AWB|BMCE|BMCIL|BMCEL)$", "", up_tok)
            if not up_tok or up_tok in extra_tokens:
                continue
        is_mixed_code = bool(re.search(r"[A-Z]", up_tok) and re.search(r"\d", up_tok) and len(up_tok) >= 4)
        is_slash_code = bool(re.match(r"^[A-Z0-9]{1,8}[\-/][A-Z0-9\-/]{2,15}$", up_tok))
        if is_mixed_code or is_slash_code:
            continue
        kept_tokens.append(up_tok)

    name_clean = normalize_text(re.sub(r"[^A-ZÀ-ÿ\s\-\.]", " ", " ".join(kept_tokens)), smart_split=smart_split)
    name_clean = re.sub(r"^\d{1,3}\s+", "", name_clean).strip()
    if strip_bank_tags:
        pattern_tail = r"(?:\s+(?:BP\s*QZ|BPQZ|QZ|CAM|TAMWILALF|SGMB|CIH|SG|CAME|BMCI|ALBARID\d*|AWB|BMCE|BMCIL|BMCEL|CIH|SGMB|BCP|CDM|CFG|REP))+$"
        name_clean = re.sub(pattern_tail, "", name_clean).strip()
    return name_clean


def extract_pdf_table_with_virement_sections(
    rows_boxes: list[list[dict]],
    strip_bank_tags: bool = True,
    smart_split: bool = True,
    custom_strip_words: list[str] | None = None,
    exclude_totals: bool = True,
) -> tuple[pd.DataFrame, list[int], str]:
    """
    Extrait les lignes du PDF en suivant les numéros de virement / page successifs (ex: 1/8, 2/8 ... 8/8),
    même si plusieurs virements se suivent dans le PDF unique.
    Retourne (df_pdf, liste_des_numeros_de_virement, lot_global).
    """
    row_texts = [" ".join(b["text"] for b in row) for row in rows_boxes]
    global_lot = detect_global_lot(row_texts)

    ignore_exact = {
        "BENEFICIAIRES", "BÉNÉFICIAIRES", "BENEFICIAIRE", "BÉNÉFICIAIRE",
        "MONTANT", "IDENTIFICATION", "BANCAIRE", "IDENTIFICATION BANCAIRE",
        "REFERENCE", "RÉFÉRENCE", "REF", "RÉF", "LOT", "MONTANT TOTAL",
        "MONTANTTOTAL", "NOMBRE DE BENEFICIAIRES", "NOMBRE DE BÉNÉFICIAIRES",
        "SIGNATURES", "MONSIEUR", "MONSIEUR LE DIRECTEUR", "OBJET",
        "ORDRE DE VIREMENT", "CREDIT AGRICOLE DU MAROC", "TAROUDANT",
        "CAM", "CAM 2", "MAD", "COOPAG", "COPAG", "COPAC", "FREIJA",
        "AIT IAZZA", "TOTAL", "ARRETE LE PRESENT ORDRE DE VIREMENT"
    }

    amount_regex = re.compile(
        r"(?<![A-Za-z0-9\-])(\d{1,3}(?:[\s\.]\d{3})*[,\.]\s*\d{1,2}|\d{3,9}[,\.]\s*\d{1,2})(?![A-Za-z0-9])"
    )

    max_pages_in_rows = max((int(r[0].get("page", 1)) for r in rows_boxes if r), default=1)
    max_expected_total = max(max_pages_in_rows + 2, 20)

    current_virement_num = 1
    detected_virement_nums = []
    current_page_tracker = None

    records = []
    for row in rows_boxes:
        page_num = int(row[0].get("page", 1))
        full_line = re.sub(r"\s+", " ", " ".join(b["text"] for b in row)).strip()
        up_line = full_line.upper()

        # Vérifier si la ligne contient un numéro de virement / page de type X/Y (ex: 1/8, 2/8 ... 8/8)
        v_num, v_tot, v_motif = extract_virement_num_from_line(full_line, max_expected_total=max_expected_total)
        if v_num is not None:
            current_virement_num = v_num
            if v_num not in detected_virement_nums:
                detected_virement_nums.append(v_num)
        elif current_page_tracker is not None and page_num != current_page_tracker and not detected_virement_nums:
            # Fallback si aucune numérotation X/Y n'est trouvée : suivre la page physique
            current_virement_num = page_num
        current_page_tracker = page_num

        if any(k in up_line for k in [
            "B.P", "BP ", "TEL", "TÉL", "FAX", "EMAIL", "WEB",
            "ICE", "PATENTE", "CNSS", "IDENT, FISCAL", "IDENT. FISCAL",
            "LE:", "RIB:", "R.I.B", "MONTANT TOTAL", "MONTANTTOTAL",
            "NOMBRE DE", "ARRETE LE PRESENT", "VEUILLEZ AGREER"
        ]):
            continue

        amt_matches = list(amount_regex.finditer(full_line))
        if not amt_matches:
            continue

        amt_match = amt_matches[-1]
        amt_val = parse_amount_to_decimal(amt_match.group(1))
        if amt_val is None:
            continue

        lot_val = global_lot
        lot_line_match = re.search(r"\b(LOT[A-Z0-9\-_/]+)\b", up_line)
        if lot_line_match:
            lot_val = lot_line_match.group(1)

        line_without_amt = (full_line[:amt_match.start()] + " " + full_line[amt_match.end():]).strip()
        rib_candidates = re.findall(r"(?:\d[\s\-]*){10,28}", line_without_amt)
        rib_digits = ""
        for rc in rib_candidates:
            d = re.sub(r"\D", "", rc)
            if len(d) >= 10:
                rib_digits = d
                break

        text_before_amt = line_without_amt
        if rib_candidates:
            for rc in rib_candidates:
                text_before_amt = text_before_amt.replace(rc, " ")
        if lot_line_match:
            text_before_amt = re.sub(re.escape(lot_line_match.group(1)), " ", text_before_amt, flags=re.IGNORECASE)

        beneficiaire_clean = clean_beneficiary_name_no_ref(
            text_before_amt,
            strip_bank_tags=strip_bank_tags,
            smart_split=smart_split,
            custom_strip_words=custom_strip_words,
        )

        if exclude_totals and is_summary_or_junk_name(beneficiaire_clean, full_line):
            continue

        if (
            len(beneficiaire_clean) >= 2
            and beneficiaire_clean not in ignore_exact
            and not beneficiaire_clean.startswith("PAGE")
            and not beneficiaire_clean.startswith("LE ")
        ):
            if current_virement_num not in detected_virement_nums:
                detected_virement_nums.append(current_virement_num)
            records.append({
                "N° Virement": current_virement_num,
                "Page PDF": page_num,
                "Bénéficiaires": beneficiaire_clean,
                "Identification Bancaire": rib_digits,
                "Montant": float(amt_val),
                "Lot": lot_val,
                "Ligne Brute PDF": full_line,
            })

    df_out = pd.DataFrame(records)
    if not df_out.empty and "N° Virement" in df_out.columns:
        populated_nums = sorted(int(x) for x in df_out["N° Virement"].dropna().unique())
        if populated_nums:
            detected_virement_nums = populated_nums

    if not detected_virement_nums:
        detected_virement_nums = [1]

    return df_out, sorted(detected_virement_nums), global_lot


def decode_txt_bytes(raw_bytes: bytes) -> str:
    for enc in ("utf-8-sig", "utf-8", "cp1256", "cp1252", "latin-1"):
        try:
            return raw_bytes.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("utf-8", errors="replace")


def parse_txt_line(line: str, smart_split_txt: bool = False) -> dict | None:
    raw = line.rstrip("\r\n")
    if not raw.strip():
        return None

    lot_val = ""
    lot_match = re.search(r"\b(LOT[A-Z0-9\-_\/]+)\b", raw, flags=re.IGNORECASE)
    work = raw
    if lot_match:
        lot_val = lot_match.group(1).upper()
        work = (work[:lot_match.start()] + " " + work[lot_match.end():]).strip()

    rib_val = ""
    rib_match = re.match(r"^\s*(\d{16,26})\s*(.*)$", work)
    if rib_match:
        rib_val = rib_match.group(1)
        body_raw = rib_match.group(2).strip()
    else:
        rib_spaced = re.match(r"^\s*((?:\d[\s\-]*){16,26})\s*(.*)$", work)
        if rib_spaced:
            rib_val = re.sub(r"\D", "", rib_spaced.group(1))
            body_raw = rib_spaced.group(2).strip()
        else:
            body_raw = work.strip()

    amt_val = None
    name_raw = body_raw

    # Règle demandée : quand une suite d'au moins 3 zéros (ex: "0000000") apparaît
    # collée/attachée dans la partie droite (ex: "TOUIJAR KHALID ET CONSORTS REP000000018758.95"),
    # on garde ce qui précède la séquence de zéros pour le champ nom/référence,
    # et on prend ce qui commence à partir de la séquence de zéros ("000000018758.95") comme montant.
    zero_run_match = re.search(r"(0{3,})([0-9.,]+)\s*$", body_raw)
    if zero_run_match:
        prefix_before_zeros = body_raw[:zero_run_match.start(1)].rstrip()
        tail_from_zeros = zero_run_match.group(1) + zero_run_match.group(2)
        parsed_tail_amt = parse_amount_to_decimal(tail_from_zeros)
        if parsed_tail_amt is not None and prefix_before_zeros:
            name_raw = prefix_before_zeros
            amt_val = parsed_tail_amt

    if amt_val is None:
        amt_match = re.search(r"(?:^|\s)(0*\d+(?:[.,]\d{1,2})?)\s*$", name_raw)
        if amt_match:
            amt_str = amt_match.group(1).strip()
            amt_val = parse_amount_to_decimal(amt_str)
            name_raw = name_raw[:amt_match.start()].strip()

    if amt_val is None:
        m_mid_amt = re.search(r"\b(0*\d{2,}(?:[.,]\d{1,2})?)\b", name_raw)
        if m_mid_amt:
            amt_val = parse_amount_to_decimal(m_mid_amt.group(1))
            name_raw = (name_raw[:m_mid_amt.start()] + " " + name_raw[m_mid_amt.end():]).strip()

    benef_clean = re.sub(r"\s+", " ", name_raw).strip().upper()
    if smart_split_txt and benef_clean:
        benef_clean = split_concatenated_name(benef_clean)

    if not benef_clean and amt_val is None and not rib_val:
        return None
    if benef_clean in {"BENEFICIAIRES", "BÉNÉFICIAIRES", "MONTANT", "LOT", "TOTAL", "MONTANT TOTAL"}:
        return None

    return {
        "Bénéficiaires": benef_clean,
        "Identification Bancaire": rib_val,
        "Montant": float(amt_val) if amt_val is not None else 0.0,
        "Lot": lot_val,
        "Ligne Brute TXT": raw,
    }


def parse_txt_file_to_df(txt_text: str, smart_split_txt: bool = False) -> pd.DataFrame:
    rows = []
    for idx, line in enumerate(txt_text.splitlines(), 1):
        parsed = parse_txt_line(line, smart_split_txt=smart_split_txt)
        if parsed is not None:
            row_dict = {"Ligne TXT": idx}
            row_dict.update(parsed)
            rows.append(row_dict)
    return pd.DataFrame(rows)


def build_strict_key(rib: str, montant_val, lot: str, beneficiaire: str) -> tuple:
    rib_k = normalize_rib_key(rib)
    amt_dec = parse_amount_to_decimal(str(montant_val)) or Decimal("0.00")
    lot_k = normalize_lot_key(lot)
    ben_k = normalize_name_key(beneficiaire)
    return (rib_k, amt_dec, lot_k, ben_k)


def run_strict_matching_per_virement(df_pdf: pd.DataFrame, df_txt: pd.DataFrame, virement_nums: list[int]) -> dict:
    """
    Rapprochement strict 100% Exact sur 4 critères :
    1) Identification Bancaire (RIB)
    2) Montant (Decimal exact)
    3) Lot (Exact)
    4) Bénéficiaires (100% caractère par caractère après suppression des espaces)
    Produit un fichier TXT brut par numéro de virement (ex: 1..8 pour 1/8..8/8).
    """
    txt_entries = []
    for idx, r in df_txt.iterrows():
        key = build_strict_key(
            r.get("Identification Bancaire", ""),
            r.get("Montant", 0.0),
            r.get("Lot", ""),
            r.get("Bénéficiaires", ""),
        )
        txt_entries.append((idx, r.to_dict(), key))

    nums_sorted = sorted(
        set(
            [int(v) for v in (virement_nums or [])]
            + ([int(v) for v in df_pdf["N° Virement"].dropna()] if not df_pdf.empty and "N° Virement" in df_pdf.columns else [])
        )
    )
    if not nums_sorted:
        nums_sorted = [1]

    per_virement_data = {}
    matched_txt_indices = set()
    all_matched_records = []

    for v_num in nums_sorted:
        sub_pdf = (
            df_pdf[df_pdf["N° Virement"].astype(int) == v_num]
            if not df_pdf.empty and "N° Virement" in df_pdf.columns
            else pd.DataFrame()
        )
        pdf_pool_v = Counter()
        for _, r in sub_pdf.iterrows():
            k = build_strict_key(
                r.get("Identification Bancaire", ""),
                r.get("Montant", 0.0),
                r.get("Lot", ""),
                r.get("Bénéficiaires", ""),
            )
            pdf_pool_v[k] += 1

        v_matched_records = []
        v_raw_lines = []
        v_amt = Decimal("0.00")

        for t_idx, t_rec, t_key in txt_entries:
            if t_idx in matched_txt_indices:
                continue
            if pdf_pool_v[t_key] > 0:
                pdf_pool_v[t_key] -= 1
                matched_txt_indices.add(t_idx)
                rec = dict(t_rec)
                rec["N° Virement"] = v_num
                rec["Statut"] = "MATCHED (100%)"
                v_matched_records.append(rec)
                all_matched_records.append(rec)
                v_raw_lines.append(str(t_rec.get("Ligne Brute TXT", "")))
                v_amt += parse_amount_to_decimal(str(t_rec.get("Montant", 0.0))) or Decimal("0.00")

        pdf_amt_v = (
            sum((parse_amount_to_decimal(str(v)) or Decimal("0.00")) for v in sub_pdf["Montant"])
            if not sub_pdf.empty else Decimal("0.00")
        )

        per_virement_data[v_num] = {
            "virement_num": v_num,
            "df_matched": pd.DataFrame(v_matched_records),
            "raw_lines": v_raw_lines,
            "count_pdf": len(sub_pdf),
            "count_matched": len(v_matched_records),
            "montant_pdf": pdf_amt_v,
            "montant_matched": v_amt,
        }

    unmatched_txt_records = []
    for t_idx, t_rec, _ in txt_entries:
        if t_idx not in matched_txt_indices:
            rec = dict(t_rec)
            rec["Statut"] = "NON MATCHED (TXT)"
            unmatched_txt_records.append(rec)

    txt_pool_check = Counter(k for _, _, k in txt_entries)
    unmatched_pdf_records = []
    if not df_pdf.empty:
        for _, r in df_pdf.iterrows():
            k = build_strict_key(
                r.get("Identification Bancaire", ""),
                r.get("Montant", 0.0),
                r.get("Lot", ""),
                r.get("Bénéficiaires", ""),
            )
            if txt_pool_check[k] > 0:
                txt_pool_check[k] -= 1
            else:
                rec = r.to_dict()
                rec["Statut"] = "NON MATCHED (PDF)"
                unmatched_pdf_records.append(rec)

    df_matched_all = pd.DataFrame(all_matched_records)
    df_unmatched_txt = pd.DataFrame(unmatched_txt_records)
    df_unmatched_pdf = pd.DataFrame(unmatched_pdf_records)

    total_pdf = sum((parse_amount_to_decimal(str(v)) or Decimal("0.00")) for v in df_pdf["Montant"]) if not df_pdf.empty else Decimal("0.00")
    total_txt = sum((parse_amount_to_decimal(str(v)) or Decimal("0.00")) for v in df_txt["Montant"]) if not df_txt.empty else Decimal("0.00")
    total_matched = sum((parse_amount_to_decimal(str(v)) or Decimal("0.00")) for v in df_matched_all["Montant"]) if not df_matched_all.empty else Decimal("0.00")
    total_unmatched_txt = sum((parse_amount_to_decimal(str(v)) or Decimal("0.00")) for v in df_unmatched_txt["Montant"]) if not df_unmatched_txt.empty else Decimal("0.00")

    return {
        "virement_nums": nums_sorted,
        "per_virement_data": per_virement_data,
        "df_matched_all": df_matched_all,
        "df_unmatched_txt": df_unmatched_txt,
        "df_unmatched_pdf": df_unmatched_pdf,
        "total_pdf": total_pdf,
        "total_txt": total_txt,
        "total_matched": total_matched,
        "total_unmatched_txt": total_unmatched_txt,
    }


def build_virement_txt_filename(base_prefix: str, date_str: str, lot_str: str, virement_num: int) -> str:
    clean_lot = re.sub(r"[^A-Za-z0-9\-_]", "", str(lot_str or "LOT00000000000").strip())
    clean_prefix = re.sub(r"[^A-Za-z0-9\-_]", "", str(base_prefix or "COOPCOPAG").strip())
    clean_date = re.sub(r"\D", "", str(date_str or datetime.now().strftime("%Y%m%d")).strip())
    return f"{clean_prefix}_{clean_date}_0{clean_lot}_{virement_num}.txt"


def build_zip_from_virements(per_virement_data: dict, base_prefix: str, date_str: str, lot_str: str) -> bytes:
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for v_num, vdata in sorted(per_virement_data.items()):
            fname = build_virement_txt_filename(base_prefix, date_str, lot_str, v_num)
            content = "\r\n".join(vdata["raw_lines"])
            if content:
                content += "\r\n"
            zf.writestr(fname, content.encode("utf-8"))
    return zip_buf.getvalue()


def style_excel_workbook(sheets_dict: dict[str, pd.DataFrame]) -> bytes:
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    excel_buf = io.BytesIO()
    with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=11)
        zebra_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
        green_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
        red_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
        thin_side = Side(style="thin", color="D9E1EC")
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        for sheet_name, df_sheet in sheets_dict.items():
            if df_sheet is None or df_sheet.empty:
                df_to_write = pd.DataFrame([{"Info": "Aucune ligne"}])
            else:
                df_to_write = df_sheet.copy()

            df_to_write.to_excel(writer, index=False, sheet_name=sheet_name[:31])
            ws = writer.sheets[sheet_name[:31]]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

            headers = [str(c.value or "") for c in ws[1]]
            statut_col_idx = headers.index("Statut") + 1 if "Statut" in headers else None

            for col_cells in ws.columns:
                col_letter = col_cells[0].column_letter
                header_val = str(col_cells[0].value or "")
                max_len = len(header_val)

                for row_idx, cell in enumerate(col_cells, 1):
                    cell.border = cell_border
                    if row_idx == 1:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    else:
                        if statut_col_idx:
                            st_val = str(ws.cell(row=row_idx, column=statut_col_idx).value or "")
                            if "MATCHED" in st_val and "NON MATCHED" not in st_val:
                                cell.fill = green_fill
                            elif "NON MATCHED" in st_val:
                                cell.fill = red_fill
                        elif row_idx % 2 == 1:
                            cell.fill = zebra_fill

                        if header_val in {"Montant", "Montant PDF", "Montant Matché"}:
                            cell.number_format = "#,##0.00"
                            cell.alignment = Alignment(horizontal="right", vertical="center")
                        elif header_val in {
                            "Identification Bancaire", "Lot", "Page PDF", "N° Virement",
                            "Ligne TXT", "Statut", "Nb Lignes PDF", "Nb Lignes Matchées"
                        }:
                            cell.alignment = Alignment(horizontal="center", vertical="center")
                        else:
                            cell.alignment = Alignment(horizontal="left", vertical="center")

                    val_len = len(str(cell.value or ""))
                    if val_len > max_len:
                        max_len = val_len

                ws.column_dimensions[col_letter].width = min(max(max_len + 5, 15), 55)

    return excel_buf.getvalue()


if "rapprochement_executed" not in st.session_state:
    st.session_state["rapprochement_executed"] = False
if "rapprochement_payload" not in st.session_state:
    st.session_state["rapprochement_payload"] = None


# Paramètres par défaut (Sidebar masquée dans l'interface)
dpi_val = 300
y_tol_val = 16
strip_bank_tags_opt = True
smart_split_opt = True
exclude_totals_opt = True
custom_words = ["BPQZ", "QZ", "AWB", "CAM"]

# ==========================================
# 1️⃣ Chargement des Fichiers & Lancement Manuel
# ==========================================
st.subheader("1️⃣ Chargement des Fichiers(PDF & TXT)")
col_u1, col_u2 = st.columns(2)
with col_u1:
    pdf_file = st.file_uploader("📄 Fichier PDF", type=["pdf"], key="pdf_in")
with col_u2:
    txt_file = st.file_uploader("📝 Fichier TXT", type=["txt"], key="txt_in")

launch_clicked = st.button(
    "🚀 Lancer le Rapprochement",
    type="primary",
    disabled=(pdf_file is None or txt_file is None),
    use_container_width=True,
)

if launch_clicked and pdf_file is not None and txt_file is not None:
    pdf_bytes = pdf_file.getvalue()
    txt_bytes = txt_file.getvalue()

    with st.spinner("Extraction des virements et rapprochement strict en cours..."):
        rows_boxes, total_pages, mode_info = extract_pdf_rows_with_layout(
            pdf_bytes, dpi=int(dpi_val), y_tol=float(y_tol_val)
        )
        if mode_info.startswith("OCR_ERROR:"):
            st.error(mode_info)
            st.stop()

        df_pdf_raw, virement_nums, detected_lot_pdf = extract_pdf_table_with_virement_sections(
            rows_boxes,
            strip_bank_tags=strip_bank_tags_opt,
            smart_split=smart_split_opt,
            custom_strip_words=custom_words,
            exclude_totals=exclude_totals_opt,
        )

        txt_content = decode_txt_bytes(txt_bytes)
        df_txt_raw = parse_txt_file_to_df(txt_content, smart_split_txt=False)

    st.session_state["rapprochement_executed"] = True
    st.session_state["rapprochement_payload"] = {
        "mode_info": mode_info,
        "total_pages": total_pages,
        "virement_nums": virement_nums,
        "detected_lot_pdf": detected_lot_pdf,
        "df_pdf_raw": df_pdf_raw,
        "df_txt_raw": df_txt_raw,
    }

if st.session_state["rapprochement_executed"] and st.session_state["rapprochement_payload"] is not None:
    payload = st.session_state["rapprochement_payload"]
    mode_info = payload["mode_info"]
    total_pages = payload["total_pages"]
    virement_nums = payload["virement_nums"]
    detected_lot_pdf = payload["detected_lot_pdf"]
    df_pdf_raw = payload["df_pdf_raw"]
    df_txt_raw = payload["df_txt_raw"]

    v_label_list = ", ".join(str(x) for x in virement_nums)

    # ==========================================
    # Zone de Contrôle & Correction avant Validation
    # ==========================================
    with st.expander("🛠️ Vérification & Correction des Tables Extraites (PDF & TXT)", expanded=False):
        t_pdf, t_txt = st.tabs(["📄 Table PDF Extraite", "📝 Table TXT Extraite"])
        with t_pdf:
            df_pdf_edited = st.data_editor(
                df_pdf_raw,
                num_rows="dynamic",
                use_container_width=True,
                key="edit_pdf_main",
                column_config={
                    "N° Virement": st.column_config.NumberColumn("N° Virement", width="small"),
                    "Page PDF": st.column_config.NumberColumn("Page PDF", width="small"),
                    "Bénéficiaires": st.column_config.TextColumn("Bénéficiaires", width="medium"),
                    "Identification Bancaire": st.column_config.TextColumn("Identification Bancaire", width="medium"),
                    "Montant": st.column_config.NumberColumn("Montant", format="%.2f", step=0.01),
                    "Lot": st.column_config.TextColumn("Lot", width="small"),
                    "Ligne Brute PDF": st.column_config.TextColumn("Ligne Brute PDF", width="large"),
                },
            )
        with t_txt:
            df_txt_edited = st.data_editor(
                df_txt_raw,
                num_rows="dynamic",
                use_container_width=True,
                key="edit_txt_main",
                column_config={
                    "Ligne TXT": st.column_config.NumberColumn("Ligne TXT", width="small"),
                    "Bénéficiaires": st.column_config.TextColumn("Bénéficiaires", width="medium"),
                    "Identification Bancaire": st.column_config.TextColumn("Identification Bancaire", width="medium"),
                    "Montant": st.column_config.NumberColumn("Montant", format="%.2f", step=0.01),
                    "Lot": st.column_config.TextColumn("Lot", width="small"),
                    "Ligne Brute TXT": st.column_config.TextColumn("Ligne Brute TXT", width="large"),
                },
            )

    clean_pdf_df = df_pdf_edited[df_pdf_edited["Bénéficiaires"].astype(str).str.strip() != ""].copy()
    clean_txt_df = df_txt_edited[
        (df_txt_edited["Bénéficiaires"].astype(str).str.strip() != "")
        | (df_txt_edited["Identification Bancaire"].astype(str).str.strip() != "")
    ].copy()

    res = run_strict_matching_per_virement(clean_pdf_df, clean_txt_df, virement_nums=virement_nums)

    # ==========================================
    # 2️⃣ Tableau de Bord Financier (Contrôle Avant Téléchargement)
    # ==========================================
    st.divider()
    st.subheader("2️⃣ Contrôle des Montants Globaux (Avant Téléchargement)")

    k1, k2, k3, k4 = st.columns(4)
    k1.metric(
        label="📄 Montant Total PDF",
        value=fmt_mad(res["total_pdf"]),
        delta=f"{len(clean_pdf_df)} lignes ({len(res['virement_nums'])} virements)",
        delta_color="off",
    )
    k2.metric(
        label="📝 Montant Total TXT",
        value=fmt_mad(res["total_txt"]),
        delta=f"{len(clean_txt_df)} lignes",
        delta_color="off",
    )
    k3.metric(
        label="✅ Montant Global Matché (Sortie TXT)",
        value=fmt_mad(res["total_matched"]),
        delta=f"{len(res['df_matched_all'])} lignes matchées",
        delta_color="normal",
    )
    k4.metric(
        label="⏳ Montant Restant dans TXT (Non Matché)",
        value=fmt_mad(res["total_unmatched_txt"]),
        delta=f"{len(res['df_unmatched_txt'])} lignes en attente",
        delta_color="inverse" if res["total_unmatched_txt"] > Decimal("0.00") else "off",
    )

    # ==========================================
    # 3️⃣ Export des Fichiers TXT par Virement (1/8 .. 8/8)
    # ==========================================
    st.divider()
    st.subheader("3️⃣ Export des Fichiers TXT")

    lot_for_filename = ""
    if not res["df_matched_all"].empty and "Lot" in res["df_matched_all"].columns:
        non_empty_lots = [x for x in res["df_matched_all"]["Lot"].astype(str).str.strip() if x]
        if non_empty_lots:
            lot_for_filename = non_empty_lots[0]
    if not lot_for_filename and not clean_txt_df.empty and "Lot" in clean_txt_df.columns:
        non_empty_lots_txt = [x for x in clean_txt_df["Lot"].astype(str).str.strip() if x]
        if non_empty_lots_txt:
            lot_for_filename = non_empty_lots_txt[0]
    if not lot_for_filename:
        lot_for_filename = detected_lot_pdf or "LOT00000000000"

    today_str = datetime.now().strftime("%Y%m%d")

    col_p1, col_p2, col_p3 = st.columns([1.2, 1.5, 1.3])
    with col_p1:
        prefix_input = st.text_input("Préfixe", value="COOPCOPAG")
    with col_p2:
        lot_input = st.text_input("Référence Lot", value=lot_for_filename)
    with col_p3:
        date_input = st.text_input("Date (YYYYMMDD)", value=today_str)

    summary_rows = []
    max_v = max(res["virement_nums"]) if res["virement_nums"] else 1
    for v_num in res["virement_nums"]:
        vdata = res["per_virement_data"][v_num]
        summary_rows.append({
            "N° Virement": v_num,
            "Repère": f"{v_num}/{max_v}",
            "Fichier TXT Généré": build_virement_txt_filename(prefix_input, date_input, lot_input, v_num),
            "Nb Lignes PDF": vdata["count_pdf"],
            "Nb Lignes Matchées": vdata["count_matched"],
            "Montant PDF": float(vdata["montant_pdf"]),
            "Montant Matché": float(vdata["montant_matched"]),
        })
    df_v_summary = pd.DataFrame(summary_rows)
    st.dataframe(
        df_v_summary.style.format({"Montant PDF": "{:,.2f}", "Montant Matché": "{:,.2f}"}),
        use_container_width=True,
    )

    col_zip, col_xlsx = st.columns(2)
    with col_zip:
        zip_bytes = build_zip_from_virements(res["per_virement_data"], prefix_input, date_input, lot_input)
        st.download_button(
            label=f"📦 Télécharger Tous les Fichiers TXT (.ZIP — {len(res['virement_nums'])} virements)",
            data=zip_bytes,
            file_name=f"{prefix_input}_{date_input}_0{lot_input}_VIREMENTS_TXT.zip",
            mime="application/zip",
            type="primary",
            disabled=(len(res["virement_nums"]) == 0),
            use_container_width=True,
        )

    with col_xlsx:
        excel_audit_bytes = style_excel_workbook({
            "Resume_Par_Virement": df_v_summary,
            "TXT_Matched_100": res["df_matched_all"].drop(columns=["Ligne Brute TXT"], errors="ignore"),
            "TXT_Non_Matched": res["df_unmatched_txt"].drop(columns=["Ligne Brute TXT"], errors="ignore"),
            "PDF_Non_Matched": res["df_unmatched_pdf"].drop(columns=["Ligne Brute PDF"], errors="ignore"),
            "Extraction_PDF": clean_pdf_df.drop(columns=["Ligne Brute PDF"], errors="ignore"),
            "Extraction_TXT": clean_txt_df.drop(columns=["Ligne Brute TXT"], errors="ignore"),
        })
        st.download_button(
            label="📊 Télécharger le Rapport Excel de Contrôle (.xlsx)",
            data=excel_audit_bytes,
            file_name=f"Controle_Rapprochement_{date_input}_{lot_input}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    st.markdown("#### Téléchargement Individuel par Virement")
    for v_num in res["virement_nums"]:
        vdata = res["per_virement_data"][v_num]
        fname_v = build_virement_txt_filename(prefix_input, date_input, lot_input, v_num)
        content_v = "\r\n".join(vdata["raw_lines"])
        if content_v:
            content_v += "\r\n"

        c_info, c_dl = st.columns([3, 1.5])
        with c_info:
            st.write(
                f"**Virement {v_num}/{max_v}** — `{fname_v}` | "
                f"**{vdata['count_matched']}** ligne(s) matchée(s) | "
                f"**Montant Matché :** `{fmt_mad(vdata['montant_matched'])}`"
            )
        with c_dl:
            st.download_button(
                label=f"⬇️ {fname_v}",
                data=content_v.encode("utf-8"),
                file_name=fname_v,
                mime="text/plain",
                key=f"dl_virement_txt_{v_num}",
                disabled=(len(vdata["raw_lines"]) == 0),
                use_container_width=True,
            )

    # ==========================================
    # 4️⃣ Détail des Lignes Matchées et Non Matchées
    # ==========================================
    st.divider()
    tab_m, tab_utxt, tab_updf, tab_raw = st.tabs([
        f"✅ Lignes Matchées ({len(res['df_matched_all'])})",
        f"⏳ Restant dans TXT ({len(res['df_unmatched_txt'])})",
        f"⚠️ Restant dans PDF ({len(res['df_unmatched_pdf'])})",
        "🔍 Aperçu TXT par Virement",
    ])

    with tab_m:
        if res["df_matched_all"].empty:
            st.warning("Aucune ligne matchée.")
        else:
            st.dataframe(
                res["df_matched_all"].drop(columns=["Ligne Brute TXT"], errors="ignore"),
                use_container_width=True,
            )

    with tab_utxt:
        if res["df_unmatched_txt"].empty:
            st.success("Toutes les lignes du fichier TXT ont été matchées.")
        else:
            st.dataframe(
                res["df_unmatched_txt"].drop(columns=["Ligne Brute TXT"], errors="ignore"),
                use_container_width=True,
            )

    with tab_updf:
        if res["df_unmatched_pdf"].empty:
            st.success("Toutes les lignes du fichier PDF ont été matchées.")
        else:
            st.dataframe(
                res["df_unmatched_pdf"].drop(columns=["Ligne Brute PDF"], errors="ignore"),
                use_container_width=True,
            )

    with tab_raw:
        if not res["virement_nums"]:
            st.info("Aucun virement détecté.")
        else:
            selected_v = st.selectbox("Choisir un virement pour aperçu", res["virement_nums"], key="preview_v_sel")
            vdata_sel = res["per_virement_data"][selected_v]
            fname_sel = build_virement_txt_filename(prefix_input, date_input, lot_input, selected_v)
            content_sel = "\r\n".join(vdata_sel["raw_lines"])
            if content_sel:
                content_sel += "\r\n"
            st.caption(f"Fichier : `{fname_sel}` ({vdata_sel['count_matched']} ligne(s))")
            if not content_sel:
                st.info("Aucune ligne matchée pour ce virement.")
            else:
                st.code(content_sel, language="text")

else:
    st.info(
        "Chargez le fichier **PDF** et le fichier **TXT**, puis cliquez sur "
        "**🚀 Lancer le Rapprochement** pour démarrer le traitement manuel."
    )
