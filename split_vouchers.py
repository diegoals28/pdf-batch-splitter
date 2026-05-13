"""
Divide un PDF de vouchers del Coliseo en archivos por reserva, usando un xlsx
con la lista de pasajeros (columnas: Booking ID, Ora, Nome, Cognome, Categoria).

Uso CLI:
  py split_vouchers.py <pdf> <xlsx> [--out CARPETA] [--ora HH:MM]

Tambien expone process_files(pdf_path, xlsx_path, out_dir, expected_ora=None)
para ser usado desde otros modulos (ej. app Flask).
"""

import argparse
import json
import os
import re
import sys
import unicodedata
import urllib.parse
import urllib.request
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from difflib import SequenceMatcher

from openpyxl import load_workbook
from pypdf import PdfReader, PdfWriter


API_BASE = "https://your-bookings-api.example.com"
NEW_API_BASE = "https://your-bookings-api-v2.example.com"
API_TIMEOUT = 30


def _load_api_key():
    """Lee la API key del nuevo endpoint desde %APPDATA%\\VoucherSplitter\\
    settings.json o, si no está, de la variable de entorno VOUCHER_API_KEY.
    Devuelve '' si no se encuentra (la integración de canceladas queda off).
    """
    if k := os.environ.get("VOUCHER_API_KEY"):
        return k.strip()
    appdata = os.environ.get("APPDATA") or os.path.expanduser("~")
    path = os.path.join(appdata, "VoucherSplitter", "settings.json")
    try:
        with open(path, "r", encoding="utf-8") as f:
            return (json.load(f).get("participants_api_key") or "").strip()
    except (OSError, ValueError):
        return ""

TOURS = {
    "100001": {"name": "coliseo", "lang": "ESP", "icon": "C"},
    "100002": {"name": "arena", "lang": "ESP", "icon": "A"},
    "100003": {"name": "basilica", "lang": "ESP", "icon": "B"},
    "100004": {"name": "pompeya", "lang": "ESP", "icon": "P"},
    "100005": {"name": "arena", "lang": "ENG", "icon": "A"},
    "100006": {"name": "basilica", "lang": "ENG", "icon": "B"},
    "100007": {"name": "coliseo ninos", "lang": "ESP", "icon": "C"},
    "100008": {"name": "col kids", "lang": "ENG", "icon": "C"},
    "100009": {"name": "col eng", "lang": "ENG", "icon": "C"},
}

# Mapeo del nombre de tour que aparece en el voucher PDF a un "tour base"
# (arena/basilica/coliseo/pompeya). Primer match gana.
TOUR_KEYWORDS = [
    (re.compile(r"\bARENA\b|FULL\s+EXPERIENCE", re.I), "arena"),
    (re.compile(r"\bBASILICA\b", re.I), "basilica"),
    (re.compile(r"\bPOMPE", re.I), "pompeya"),
    (re.compile(r"COLOSSEO|COLOSSEUM|FORO\s+ROMANO", re.I), "coliseo"),
]

# Variantes de tour_id por tour base. El primero es el default (ESP) si la
# disambiguación contra la API no puede correr (sin fecha, sin red, etc.).
TOUR_VARIANTS = {
    "arena": ["100002", "100005"],
    "basilica": ["100003", "100006"],
    "pompeya": ["100004"],
    "coliseo": ["100001", "100007", "100009", "100008"],
}


def normalize(s):
    if s is None:
        return ""
    s = str(s)
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"[^a-zA-Z0-9 ]", " ", s)
    return " ".join(s.upper().split())


def fuzzy_token_in(token, token_set, threshold=0.85):
    if token in token_set:
        return True
    for t in token_set:
        if SequenceMatcher(None, token, t).ratio() >= threshold:
            return True
    return False


def fuzzy_set_overlap(a_tokens, b_tokens, threshold=0.85):
    for ta in a_tokens:
        for tb in b_tokens:
            if SequenceMatcher(None, ta, tb).ratio() >= threshold:
                return True
    return False


def _add_pax(bookings, bid, ora, nome, cogn, categoria):
    if bid not in bookings:
        bookings[bid] = {"time": ora, "paxes": []}
    bookings[bid]["paxes"].append(
        {
            "nome": nome,
            "cognome": cogn,
            "categoria": categoria,
            "norm_nome_tokens": set(normalize(nome).split()),
            "norm_cogn_tokens": set(normalize(cogn).split()),
            "is_adulto": "adulto" in str(categoria).lower(),
        }
    )


def parse_xlsx(path):
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    headers = [h for h in rows[0]]
    idx = {h: i for i, h in enumerate(headers)}
    bookings = {}
    for row in rows[1:]:
        bid = row[idx["Booking ID"]]
        if bid is None:
            continue
        _add_pax(
            bookings,
            str(bid),
            row[idx["Ora"]],
            row[idx["Nome"]] or "",
            row[idx["Cognome"]] or "",
            row[idx["Categoria"]] or "",
        )
    return bookings


def _http_get_json(url):
    req = urllib.request.Request(url, headers={"Accept": "application/json"})
    with urllib.request.urlopen(req, timeout=API_TIMEOUT) as resp:
        return json.loads(resp.read().decode("utf-8"))


def _fetch_participants_new_api(activity_id, date, status):
    """Pega a la API nueva (con `x-api-key`) y devuelve un dict bookings
    {booking_code: {time, paxes}} para un filtro de status dado. Si no hay
    API key configurada, devuelve {}.
    """
    key = _load_api_key()
    if not key:
        return {}
    bookings = {}
    page = 1
    while True:
        url = (
            f"{NEW_API_BASE}/api/participants"
            f"?activity_id={urllib.parse.quote(str(activity_id))}"
            f"&date={urllib.parse.quote(date)}"
            f"&status={urllib.parse.quote(status)}"
            f"&page={page}&pageSize=100"
        )
        req = urllib.request.Request(
            url, headers={"x-api-key": key, "Accept": "application/json"}
        )
        try:
            with urllib.request.urlopen(req, timeout=API_TIMEOUT) as resp:
                data = json.loads(resp.read().decode("utf-8"))
        except Exception:
            return bookings
        for p in data.get("data") or []:
            ab = p.get("activity_bookings") or {}
            code = ab.get("product_confirmation_code")
            bid = (
                str(code)
                if code
                else f"NOCODE-{p.get('pricing_category_booking_id')}"
            )
            _add_pax(
                bookings,
                bid,
                ab.get("start_time", "") or "",
                p.get("passenger_first_name", "") or "",
                p.get("passenger_last_name", "") or "",
                p.get("booked_title", "") or "",
            )
        if page >= (data.get("totalPages") or 1):
            break
        page += 1
    return bookings


def _fetch_bookings_old_api(tour_id, date):
    """Fallback al endpoint viejo cuando no hay API key. Ojo: el endpoint
    viejo mezcla activas y canceladas (devuelve participantes de un slot sin
    filtrar por status), así que las canceladas aparecerán como si fueran
    activas. Solo se usa si _load_api_key() devolvió ''.
    """
    slots_url = f"{API_BASE}/api/tour/{tour_id}/slots?date={urllib.parse.quote(date)}"
    slots = _http_get_json(slots_url)
    bookings = {}
    for slot in slots:
        start = slot.get("start_time", "")
        url = (
            f"{API_BASE}/api/tour/{tour_id}/participants"
            f"?date={urllib.parse.quote(date)}&time={urllib.parse.quote(start)}"
        )
        paxes = _http_get_json(url)
        for i, p in enumerate(paxes):
            code = p.get("booking_code")
            bid = (
                str(code)
                if code
                else f"NOCODE-{start}-{p.get('nombre','')}-{p.get('apellido','')}-{i}"
            )
            _add_pax(
                bookings,
                bid,
                start,
                p.get("nombre", "") or "",
                p.get("apellido", "") or "",
                p.get("categoria", "") or "",
            )
    return bookings


def fetch_bookings_from_api(tour_id, date):
    """Trae las reservas ACTIVAS (status=CONFIRMED) desde la API nueva. Si no
    hay API key configurada, cae a la API vieja (que mezcla activas con
    canceladas, peor pero funciona sin auth)."""
    if _load_api_key():
        return _fetch_participants_new_api(tour_id, date, "CONFIRMED")
    return _fetch_bookings_old_api(tour_id, date)


def detect_pdf_metadata(path, max_pages=10):
    """Lee las primeras `max_pages` páginas del PDF y deduce fecha, horario y
    tour_id sin tocar el xlsx. Si el tour base tiene varias variantes
    (ESP/ENG/Kids), pide a la API la lista de pasajeros de cada candidato en
    paralelo y se queda con la variante que más nombres matchee. Devuelve:
        {date: 'YYYY-MM-DD', time: 'HH:MM', tour_id: '<id>',
         tour_label: '<texto>', total_pages: N, tour_candidates: [...]}
    """
    reader = PdfReader(path)
    dates, times, tour_texts = [], [], []
    for page in reader.pages[:max_pages]:
        text = page.extract_text() or ""
        m = re.search(
            r"(\d{2}/\d{2}/\d{4})\s*-\s*(\d{2}:\d{2})\s*\n([^\n]+)", text
        )
        if m:
            dates.append(m.group(1))
            times.append(m.group(2))
            tour_texts.append(m.group(3).strip())

    def _mode(lst):
        return Counter(lst).most_common(1)[0][0] if lst else ""

    date_dmy = _mode(dates)
    date_iso = ""
    if date_dmy:
        try:
            date_iso = datetime.strptime(date_dmy, "%d/%m/%Y").strftime("%Y-%m-%d")
        except ValueError:
            pass

    tour_label = _mode(tour_texts)
    combined = " ".join(tour_texts)
    base_tour = ""
    for pattern, base in TOUR_KEYWORDS:
        if pattern.search(combined):
            base_tour = base
            break

    candidates = TOUR_VARIANTS.get(base_tour, [])
    tour_id = candidates[0] if candidates else ""

    # Disambiguación: si hay 2+ variantes y tenemos fecha, probar cada una
    # contra la API y quedarse con la que matchee más nombres del PDF.
    if len(candidates) > 1 and date_iso:
        pages, _, _ = parse_pdf(path)
        # Para no gastar mucho tiempo en PDFs grandes, usar a lo sumo las
        # primeras 15 páginas como muestra (suficiente para distinguir).
        sample = pages[:15]

        def _count_matches(tid):
            try:
                b = fetch_bookings_from_api(tid, date_iso)
            except Exception:
                return tid, -1
            count = sum(1 for p in sample if match_page_to_booking(p, b))
            return tid, count

        best_id, best_count = tour_id, -1
        with ThreadPoolExecutor(max_workers=len(candidates)) as ex:
            for tid, count in ex.map(_count_matches, candidates):
                if count > best_count:
                    best_id, best_count = tid, count
        tour_id = best_id

    return {
        "date": date_iso,
        "time": _mode(times),
        "tour_id": tour_id,
        "tour_label": tour_label,
        "total_pages": len(reader.pages),
        "tour_candidates": candidates,
    }


def fetch_canceled_bookings_from_api(activity_id, date):
    """Trae las reservas con status=CANCELLED desde la API nueva. Si no hay
    API key configurada devuelve {} (la auto-detección queda off y el
    usuario marca a mano vía dropdown)."""
    return _fetch_participants_new_api(activity_id, date, "CANCELLED")


def parse_pdf(path):
    reader = PdfReader(path)
    pages = []
    parse_issues = []
    for i, page in enumerate(reader.pages):
        text = page.extract_text() or ""
        if not text.strip():
            parse_issues.append(
                f"Página {i+1}: el PDF no tiene texto extraíble (¿escaneado o corrupto?)"
            )
        m_name = re.search(r"BIGLIETTO ELETTRONICO\s*\n([^\n]+)", text)
        name = m_name.group(1).strip() if m_name else ""
        m_date = re.search(r"(\d{2}/\d{2}/\d{4})\s*-\s*(\d{2}:\d{2})", text)
        time = m_date.group(2) if m_date else ""
        is_guide = "Pass Guide" in text or "Pass Guida" in text
        is_grat = (not is_guide) and "Gratuito" in text
        is_intero = (not is_guide) and "Intero" in text
        if text.strip() and not name:
            parse_issues.append(
                f"Página {i+1}: no se reconoce el formato de voucher (sin línea BIGLIETTO ELETTRONICO)"
            )
        if text.strip() and not time:
            parse_issues.append(f"Página {i+1}: no se pudo extraer el horario")
        pages.append(
            {
                "index": i,
                "name": name,
                "norm_tokens": set(normalize(name).split()),
                "time": time,
                "is_grat": is_grat,
                "is_intero": is_intero,
                "is_guide": is_guide,
            }
        )
    return pages, reader, parse_issues


def match_page_to_booking(page, bookings):
    page_tokens = page["norm_tokens"]
    if not page_tokens:
        return None
    best = None
    for bid, b in bookings.items():
        for pax_i, pax in enumerate(b["paxes"]):
            nome_ok = fuzzy_set_overlap(pax["norm_nome_tokens"], page_tokens)
            cogn_ok = fuzzy_set_overlap(pax["norm_cogn_tokens"], page_tokens)
            if not (nome_ok and cogn_ok):
                continue
            pax_all = pax["norm_nome_tokens"] | pax["norm_cogn_tokens"]
            score = sum(1 for t in pax_all if fuzzy_token_in(t, page_tokens))
            if best is None or score > best[0]:
                best = (score, bid, pax_i)
    return best


def sanitize_filename(s):
    s = re.sub(r"[<>:\"/\\|?*]", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def principal_pax(paxes):
    """El pasajero principal/titular es siempre el primero de la reserva."""
    return paxes[0]


def fmt_time(t):
    if not t:
        return ""
    t = str(t).strip()
    if ":" in t:
        h, m = t.split(":")
        return f"{int(h)}.{m}"
    return t.replace(":", ".")


def build_filename(booking, n_int, n_grat, expected_time):
    head = principal_pax(booking["paxes"])
    name_part = sanitize_filename(
        f"{normalize(head['nome'])} {normalize(head['cognome'])}"
    )
    parts = [name_part]
    if n_int and n_grat:
        parts.append(f"{n_int} INT + {n_grat} GRAT")
    elif n_int:
        parts.append(f"{n_int} INT")
    elif n_grat:
        parts.append(f"{n_grat} GRAT")
    b_time = str(booking["time"]) if booking["time"] else ""
    if expected_time and b_time and b_time != expected_time:
        parts.append(fmt_time(b_time))
    return " ".join(parts) + ".pdf"


def process_files(
    pdf_path,
    xlsx_path,
    out_dir,
    expected_ora=None,
    dry_run=False,
    manual_assignments=None,
    canceled_assignments=None,
    canceled_bookings=None,
):
    """Wrapper: carga el xlsx y delega en process_with_bookings."""
    bookings = parse_xlsx(xlsx_path)
    result = process_with_bookings(
        pdf_path,
        bookings,
        out_dir,
        expected_ora,
        dry_run=dry_run,
        manual_assignments=manual_assignments,
        canceled_assignments=canceled_assignments,
        canceled_bookings=canceled_bookings,
    )
    result["xlsx"] = xlsx_path
    return result


def process_with_bookings(
    pdf_path,
    bookings,
    out_dir,
    expected_ora=None,
    dry_run=False,
    manual_assignments=None,
    canceled_assignments=None,
    canceled_bookings=None,
):
    """Procesa un PDF usando un dict de bookings ya construido (xlsx o API).

    Si dry_run=True, no escribe archivos: devuelve la misma info de preview
    (matches, horario detectado, lista de horarios disponibles, avisos) sin
    tocar el filesystem.
    """
    pages, reader, parse_issues = parse_pdf(pdf_path)

    manual_assignments = manual_assignments or {}
    canceled_assignments = dict(canceled_assignments or {})  # mutable copy
    canceled_bookings = canceled_bookings or {}
    matches = []
    for p in pages:
        idx = p["index"]
        if idx in canceled_assignments:
            # Páginas marcadas como canceladas (manual o auto): no van a
            # ningún booking ni a no_match; se procesan aparte más abajo.
            matches.append(None)
            continue
        if idx in manual_assignments:
            bid_override = manual_assignments[idx]
            matches.append(bid_override if bid_override in bookings else None)
            continue
        m_a = match_page_to_booking(p, bookings)
        m_c = (
            match_page_to_booking(p, canceled_bookings)
            if canceled_bookings
            else None
        )
        # Comparar scores. La de mayor score gana, sin importar si está en
        # activas o canceladas. Empate → activa (asumimos que la persona
        # confirmada es más probable que la cancelada del mismo nombre).
        use_canceled = m_c is not None and (m_a is None or m_c[0] > m_a[0])
        if use_canceled:
            head = principal_pax(canceled_bookings[m_c[1]]["paxes"])
            label = f"{head['nome']} {head['cognome']}".strip() or m_c[1]
            canceled_assignments[idx] = label
            matches.append(None)
        elif m_a:
            matches.append(m_a[1])
        else:
            matches.append(None)

    if expected_ora:
        expected_time = expected_ora
    else:
        # Horario del TOUR (meeting point del guía) = horario de las reservas
        # matcheadas. NO confundir con el horario impreso en el voucher, que
        # es la entrada al Coliseo y suele diferir del tour time.
        time_counts = Counter(
            str(bookings[bid]["time"]) for bid in matches if bid
        )
        expected_time = (
            time_counts.most_common(1)[0][0] if time_counts else ""
        )

    available_times = sorted(
        {str(b["time"]) for b in bookings.values() if b["time"]}
    )

    by_booking = defaultdict(list)
    no_match = []
    canceled_groups = defaultdict(list)
    for p, bid in zip(pages, matches):
        idx = p["index"]
        if idx in canceled_assignments:
            label = (canceled_assignments[idx] or "").strip() or (
                p["name"] or f"PAGE {idx+1}"
            )
            canceled_groups[label].append(p)
        elif bid is None:
            no_match.append(p)
        else:
            by_booking[bid].append(p)

    if not dry_run:
        os.makedirs(out_dir, exist_ok=True)

    result_files = []
    for bid, group in by_booking.items():
        booking = bookings[bid]
        n_int = sum(1 for p in group if p["is_intero"])
        n_grat = sum(1 for p in group if p["is_grat"])
        filename = build_filename(booking, n_int, n_grat, expected_time)
        if not dry_run:
            out_path = os.path.join(out_dir, filename)
            writer = PdfWriter()
            for p in sorted(group, key=lambda x: x["index"]):
                writer.add_page(reader.pages[p["index"]])
            with open(out_path, "wb") as f:
                writer.write(f)
        head = principal_pax(booking["paxes"])
        diff_time = (
            bool(expected_time)
            and bool(booking["time"])
            and str(booking["time"]) != expected_time
        )
        result_files.append(
            {
                "filename": filename,
                "pages": len(group),
                "bid": bid,
                "booking_time": str(booking["time"]) if booking["time"] else "",
                "head_name": f"{head['nome']} {head['cognome']}".strip(),
                "diff_time": diff_time,
                "pax_count": len(booking["paxes"]),
                "count_mismatch": len(group) != len(booking["paxes"]),
            }
        )

    no_match_files = []
    for p in no_match:
        nm = sanitize_filename(normalize(p["name"]) or f"PAGE {p['index']+1}")
        suffix = "GUIA" if p.get("is_guide") else "SIN MATCH"
        filename = f"{nm} {suffix}.pdf"
        if not dry_run:
            out_path = os.path.join(out_dir, filename)
            writer = PdfWriter()
            writer.add_page(reader.pages[p["index"]])
            with open(out_path, "wb") as f:
                writer.write(f)
        no_match_files.append(
            {
                "filename": filename,
                "page_index": p["index"],
                "name": p["name"],
                "is_guide": p.get("is_guide", False),
            }
        )

    canceled_files = []
    for label, group in canceled_groups.items():
        n_int = sum(1 for p in group if p["is_intero"])
        n_grat = sum(1 for p in group if p["is_grat"])
        parts = [sanitize_filename(normalize(label)) or "CANCELADA"]
        if n_int and n_grat:
            parts.append(f"{n_int} INT + {n_grat} GRAT")
        elif n_int:
            parts.append(f"{n_int} INT")
        elif n_grat:
            parts.append(f"{n_grat} GRAT")
        parts.append("CANCELADA")
        filename = " ".join(parts) + ".pdf"
        if not dry_run:
            out_path = os.path.join(out_dir, filename)
            writer = PdfWriter()
            for p in sorted(group, key=lambda x: x["index"]):
                writer.add_page(reader.pages[p["index"]])
            with open(out_path, "wb") as f:
                writer.write(f)
        canceled_files.append(
            {
                "filename": filename,
                "pages": len(group),
                "label": label,
                "page_indexes": [p["index"] for p in group],
            }
        )

    pdf_warnings = list(parse_issues)
    for bid, booking in bookings.items():
        booking_time = str(booking["time"]) if booking["time"] else ""
        if expected_time and booking_time and booking_time != expected_time:
            continue
        pax_count = len(booking["paxes"])
        group = by_booking.get(bid, [])
        page_count = len(group)
        head = principal_pax(booking["paxes"])
        who = f"{head['nome']} {head['cognome']}".strip() or "(sin nombre)"
        if page_count == 0:
            paxes_list = ", ".join(
                f"{p['nome']} {p['cognome']}".strip() for p in booking["paxes"]
            )
            pdf_warnings.append(
                f"Reserva {bid} ({who}): {pax_count} pax pero NINGUNA página"
                f" en el PDF. Faltan: {paxes_list}"
            )
        elif page_count != pax_count:
            missing = []
            for pax in booking["paxes"]:
                covered = any(
                    fuzzy_set_overlap(pax["norm_nome_tokens"], p["norm_tokens"])
                    and fuzzy_set_overlap(
                        pax["norm_cogn_tokens"], p["norm_tokens"]
                    )
                    for p in group
                )
                if not covered:
                    missing.append(f"{pax['nome']} {pax['cognome']}".strip())
            msg = (
                f"Reserva {bid} ({who}): {pax_count} pax pero {page_count} "
                f"página(s) en el PDF"
            )
            if missing:
                msg += f". Falta{'n' if len(missing) > 1 else ''}: {', '.join(missing)}"
            pdf_warnings.append(msg)

    # Lista de reservas asignables manualmente desde el preview.
    # Solo se incluyen las del expected_time (las demás no son del grupo).
    # Se ordenan poniendo primero las incompletas (donde más probable falte
    # una asignación manual), después las completas, por nombre del titular.
    assignable_bookings = []
    for bid, booking in bookings.items():
        b_time = str(booking["time"]) if booking["time"] else ""
        if expected_time and b_time and b_time != expected_time:
            continue
        head = principal_pax(booking["paxes"])
        pax_count = len(booking["paxes"])
        page_count = len(by_booking.get(bid, []))
        assignable_bookings.append(
            {
                "bid": bid,
                "head_name": f"{head['nome']} {head['cognome']}".strip(),
                "pax_count": pax_count,
                "page_count": page_count,
                "incomplete": page_count < pax_count,
            }
        )
    assignable_bookings.sort(
        key=lambda b: (not b["incomplete"], b["head_name"].upper())
    )

    return {
        "pdf": pdf_path,
        "out_dir": out_dir,
        "expected_time": expected_time,
        "available_times": available_times,
        "total_pages": len(pages),
        "total_bookings": len(by_booking),
        "total_no_match": len(no_match),
        "total_canceled": len(canceled_files),
        "files": result_files,
        "no_match_files": no_match_files,
        "canceled_files": canceled_files,
        "pdf_warnings": pdf_warnings,
        "assignable_bookings": assignable_bookings,
        "dry_run": dry_run,
    }


def _print_report(r):
    sys.stdout.reconfigure(encoding="utf-8")
    print(f"PDF: {r['pdf']}")
    print(f"XLSX: {r['xlsx']}")
    print(f"Salida: {r['out_dir']}")
    print(f"Horario esperado: {r['expected_time'] or '(no detectado)'}")
    print(
        f"Páginas: {r['total_pages']} | Reservas: {r['total_bookings']} | Sin match: {r['total_no_match']}"
    )
    print()
    for f in r["files"]:
        diff = (
            f" [HORARIO DIFERENTE: xlsx={f['booking_time']} vs esperado={r['expected_time']}]"
            if f["diff_time"]
            else ""
        )
        print(f"  [OK] {f['filename']} (pages={f['pages']}, bid={f['bid']}){diff}")
    for f in r["no_match_files"]:
        print(f"  [SIN MATCH] {f['filename']} (page {f['page_index']+1})")
    diffs = [f for f in r["files"] if f["diff_time"]]
    if diffs:
        print()
        print("AVISO - Reservas con horario diferente al esperado:")
        for f in diffs:
            print(
                f"  - {f['bid']}: {f['head_name']} -> xlsx {f['booking_time']} (esperado {r['expected_time']})"
            )


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("pdf")
    parser.add_argument("xlsx")
    parser.add_argument("--out", default=None)
    parser.add_argument("--ora", default=None)
    args = parser.parse_args()

    out_dir = args.out or os.path.join(
        os.path.dirname(os.path.abspath(args.pdf)), "voucher diviso"
    )
    r = process_files(args.pdf, args.xlsx, out_dir, expected_ora=args.ora)
    _print_report(r)


if __name__ == "__main__":
    main()
