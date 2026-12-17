#!/usr/bin/env python3
"""Buduje plan 12-tygodniowego roku: Excel (z szablonu) i PDF.

Użycie:
    python zbuduj_plan.py plan.json --out KATALOG [--szablon PLIK.xlsx]

Format plan.json (wszystkie teksty po polsku):
{
  "imie": "Ola",                       # opcjonalnie
  "start": "2027-01-04",               # poniedziałek pierwszego tygodnia
  "cele": [                            # 1–3 cele
    {"nazwa": "...", "dlaczego": "...", "mierniki": ["...", "..."]}
  ],
  "wydarzenia": {"1": "Ferie", "5": "Wyjazd 3 dni"},   # klucz = numer tygodnia 1–12 (przyjmie też "T5")
  "czas_tygodniowo_min": 300,          # opcjonalnie: realnie dostępny czas na cele w tygodniu
  "obciazone": [1, 5],                 # opcjonalnie: tygodnie obciążone (wyjazdy, święta itp.)
  "taktyki": [
    {"cel": 1, "opis": "...", "minuty": 60, "tygodnie": [1, 2, 3]}
  ],                                   # tygodnie: [1,2,3] albo "2-8"; cel: 1 albo "C1"
  "trudnosci": "...",                  # opcjonalnie: arkusz Analiza
  "radzenie": "..."                    # opcjonalnie: arkusz Analiza
}
"""
import argparse
import datetime as dt
import json
import os
import re
import sys

import openpyxl

TYGODNIE = 12
WIERSZ_START = 10
MAKS_TAKTYK = 22  # wiersze 10–31 w szablonie
ARKUSZ_PLANU = "Plan na 12 tygodni"
TU = os.path.dirname(os.path.abspath(__file__))
SZABLON = os.path.join(TU, "..", "assets", "szablon-12-tygodniowy-rok.xlsx")


# ---------- wczytanie, normalizacja i sprawdzenie ----------

MAKS_OPIS = 50      # tyle mieści się w komórce taktyki w Excelu
MAKS_WYDARZENIE = 60


def _nr(wartosc, prefiks):
    """'C1' / 'T3' / '3' / 3 -> 3; inaczej ValueError."""
    if isinstance(wartosc, bool):
        raise ValueError
    if isinstance(wartosc, (int, float)) and int(wartosc) == wartosc:
        return int(wartosc)
    s = str(wartosc).strip()
    s = re.sub(rf"^[{prefiks.upper()}{prefiks.lower()}]\s*", "", s)
    return int(s)


def _tygodnie(wartosc):
    """Lista int z: 5 | [1,2] | ['T1','T2'] | '2-8' | 'T2–T8' | '1,3,5'."""
    if isinstance(wartosc, (int, float, str)) and not isinstance(wartosc, bool):
        czesci = [wartosc] if not isinstance(wartosc, str) else re.split(r"[,;\s]+", wartosc.strip())
    else:
        czesci = list(wartosc or [])
    wynik = []
    for c in czesci:
        if isinstance(c, str) and re.search(r"[-–]", c):
            a, b = re.split(r"\s*[-–]\s*", c, maxsplit=1)
            wynik += list(range(_nr(a, "T"), _nr(b, "T") + 1))
        elif c != "":
            wynik.append(_nr(c, "T"))
    return sorted(set(wynik))


def _minuty(wartosc):
    if isinstance(wartosc, bool) or wartosc is None:
        raise ValueError
    if isinstance(wartosc, (int, float)):
        return int(wartosc)
    s = str(wartosc).lower().replace(",", ".")
    h = re.search(r"(\d+(?:\.\d+)?)\s*h", s)
    m = re.search(r"(\d+)\s*m", s)
    if h or m:
        return int(float(h.group(1)) * 60 if h else 0) + int(m.group(1) if m else 0)
    return int(re.search(r"\d+", s).group(0))


def wczytaj(sciezka):
    bledy, uwagi = [], []
    try:
        with open(sciezka, encoding="utf-8") as f:
            plan = json.load(f)
    except json.JSONDecodeError as e:
        sys.exit(f"BŁĄD: niepoprawny JSON (linia {e.lineno}, kolumna {e.colno}): {e.msg}")

    try:
        start = dt.date.fromisoformat(str(plan.get("start", "")))
    except ValueError:
        bledy.append("Pole 'start' musi być datą RRRR-MM-DD.")
        start = None
    if start and start.weekday() != 0:
        uwagi.append(f"Start {start} to nie poniedziałek — tygodnie liczą się od tego dnia.")
    if start and start < dt.date.today() - dt.timedelta(days=7):
        uwagi.append(f"Start {start} jest w przeszłości.")

    cele = plan.get("cele") or []
    if not 1 <= len(cele) <= 3:
        bledy.append(f"Potrzebne są 1–3 cele (jest {len(cele)}).")
    for i, c in enumerate(cele, 1):
        if not str(c.get("nazwa", "")).strip():
            bledy.append(f"Cel {i} nie ma nazwy.")
        m = c.get("mierniki") or []
        c["mierniki"] = [m] if isinstance(m, str) else [str(x) for x in m]
        if not c["mierniki"]:
            uwagi.append(f"Cel {i} nie ma mierników.")

    wyd = plan.get("wydarzenia") or {}
    if isinstance(wyd, list):  # lista 12 pozycji albo [{"tydzien":..,"opis":..}]
        if wyd and isinstance(wyd[0], dict):
            wyd = {str(d.get("tydzien")): d.get("opis", "") for d in wyd}
        else:
            wyd = {str(i): v for i, v in enumerate(wyd, 1) if v}
    norm = {}
    for k, v in wyd.items():
        try:
            n = _nr(k, "T")
            assert 1 <= n <= TYGODNIE
        except Exception:
            bledy.append(f"Zły klucz w 'wydarzenia': '{k}' (użyj numeru tygodnia 1–12).")
            continue
        if v:
            norm[str(n)] = str(v)
            if len(str(v)) > MAKS_WYDARZENIE:
                uwagi.append(f"Wydarzenie T{n} ma {len(str(v))} znaków — w Excelu może się nie zmieścić (do ok. {MAKS_WYDARZENIE}).")
    plan["wydarzenia"] = norm

    for i, t in enumerate(plan.get("taktyki") or [], 1):
        opis = str(t.get("opis", "")).strip()
        nazwa = f"Taktyka {i} ('{opis[:40]}')"
        if not opis:
            bledy.append(f"Taktyka {i} nie ma opisu.")
        t["opis"] = opis
        try:
            t["cel"] = _nr(t.get("cel", 1 if len(cele) == 1 else None), "C")
            assert 1 <= t["cel"] <= len(cele)
        except Exception:
            bledy.append(f"{nazwa}: zły numer celu ('{t.get('cel')}'; dozwolone 1–{len(cele)}).")
            t["cel"] = 1
        try:
            t["tygodnie"] = _tygodnie(t.get("tygodnie"))
            assert t["tygodnie"] and all(1 <= w <= TYGODNIE for w in t["tygodnie"])
        except Exception:
            bledy.append(f"{nazwa}: złe tygodnie ('{t.get('tygodnie')}'; dozwolone 1–12, np. [1,2] albo '2-8').")
            t["tygodnie"] = []
        try:
            t["minuty"] = _minuty(t.get("minuty"))
            assert t["minuty"] > 0
        except Exception:
            bledy.append(f"{nazwa}: brak lub zły czas ('{t.get('minuty')}'; podaj minuty > 0).")
            t["minuty"] = 0
        if len(opis) > MAKS_OPIS:
            uwagi.append(f"{nazwa}: opis ma {len(opis)} znaków — w Excelu zmieści się ok. {MAKS_OPIS}.")

    for w in range(1, TYGODNIE + 1):
        n = len(taktyki_tygodnia(plan, w))
        if n > MAKS_TAKTYK:
            bledy.append(f"Tydzień {w} ma {n} taktyk, szablon mieści {MAKS_TAKTYK}.")
    if bledy:
        sys.exit("BŁĘDY:\n- " + "\n- ".join(bledy))

    # kontrola jakości planu (uwagi, nie błędy)
    limit = plan.get("czas_tygodniowo_min")
    obc = [int(x) for x in (plan.get("obciazone") or [])]
    for w in range(1, TYGODNIE + 1):
        m = minuty_tygodnia(plan, w)
        if not taktyki_tygodnia(plan, w):
            uwagi.append(f"T{w} nie ma żadnej taktyki.")
        if limit and m > int(limit):
            uwagi.append(f"T{w}: {hm(m)} przekracza dostępny czas {hm(int(limit))}.")
        elif limit and w in obc and m > 0.8 * int(limit):
            uwagi.append(f"T{w} jest obciążony, a ma {hm(m)} z {hm(int(limit))}.")
    for i in range(1, len(cele) + 1):
        tyg = {w for t in plan["taktyki"] if t["cel"] == i for w in t["tygodnie"]}
        if not tyg:
            uwagi.append(f"Cel {i} nie ma żadnej taktyki.")
        elif len(tyg) < 6:
            uwagi.append(f"Cel {i} ma taktyki tylko w {len(tyg)} tygodniach.")
    if not taktyki_tygodnia(plan, TYGODNIE):
        uwagi.append("Brak taktyki w T12 (np. podsumowanie 12 tygodni).")
    return plan, start, uwagi


def taktyki_tygodnia(plan, w):
    lista = [t for t in plan.get("taktyki", []) if w in t.get("tygodnie", [])]
    return sorted(lista, key=lambda t: t["cel"])


def minuty_tygodnia(plan, w):
    return sum(int(t.get("minuty") or 0) for t in taktyki_tygodnia(plan, w))


def hm(minuty):
    return f"{minuty // 60}h {minuty % 60:02d}m" if minuty else "—"


def tekst_celow(plan):
    czesci = []
    for i, c in enumerate(plan["cele"], 1):
        s = f"Cel {i}: {c['nazwa']}"
        if c.get("dlaczego"):
            s += "\nDlaczego: " + c["dlaczego"]
        if c.get("mierniki"):
            s += "\nMierniki: " + "; ".join(c["mierniki"])
        czesci.append(s)
    return "\n\n".join(czesci)


# ---------- Excel ----------

def kolumna_tygodnia(w):
    return 7 + 4 * (w - 1)  # G=7, K=11, ...


def wypelnij_arkusz(ws, plan, start):
    ws["E5"] = dt.datetime.combine(start, dt.time())
    wyd = plan.get("wydarzenia") or {}
    for w in range(1, TYGODNIE + 1):
        ws.cell(WIERSZ_START + w - 1, 3).value = wyd.get(str(w)) or None
    ws["D10"] = tekst_celow(plan)
    for w in range(1, TYGODNIE + 1):
        k = kolumna_tygodnia(w)
        lista = taktyki_tygodnia(plan, w)
        for i in range(MAKS_TAKTYK):
            r = WIERSZ_START + i
            if i < len(lista):
                t = lista[i]
                ws.cell(r, k).value = f"Cel {t['cel']} · {t['opis']}"
                ws.cell(r, k + 1).value = 0
                ws.cell(r, k + 2).value = int(t.get("minuty") or 0) or None
            else:
                ws.cell(r, k).value = None
                ws.cell(r, k + 1).value = 0
                ws.cell(r, k + 2).value = None
            ws.cell(r, k + 3).value = None


def zbuduj_xlsx(plan, start, szablon, wyjscie):
    wb = openpyxl.load_workbook(szablon)
    wypelnij_arkusz(wb[ARKUSZ_PLANU], plan, start)
    if "Analiza" in wb.sheetnames:
        a = wb["Analiza"]
        if plan.get("trudnosci"):
            a["A2"] = plan["trudnosci"]
        if plan.get("radzenie"):
            a["H2"] = plan["radzenie"]
    wb.active = wb.sheetnames.index(ARKUSZ_PLANU)
    wb.save(wyjscie)


# ---------- PDF ----------

def czcionki():
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    kandydaci = [
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        (os.path.join(TU, "..", "assets", "fonts", "DejaVuSans.ttf"),
         os.path.join(TU, "..", "assets", "fonts", "DejaVuSans-Bold.ttf")),
        ("/Library/Fonts/Arial Unicode.ttf", "/Library/Fonts/Arial Unicode.ttf"),
    ]
    for zw, gr in kandydaci:
        if os.path.exists(zw) and os.path.exists(gr):
            pdfmetrics.registerFont(TTFont("PL", zw))
            pdfmetrics.registerFont(TTFont("PL-B", gr))
            pdfmetrics.registerFontFamily("PL", normal="PL", bold="PL-B", italic="PL", boldItalic="PL-B")
            return "PL", "PL-B"
    sys.exit("Brak czcionki z polskimi znakami (DejaVuSans).")


def zbuduj_pdf(plan, start, wyjscie):
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_LEFT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import (KeepTogether, Paragraph, SimpleDocTemplate,
                                    Spacer, Table, TableStyle)
    from xml.sax.saxutils import escape as esc

    zw, gr = czcionki()
    ink = colors.HexColor("#1F2933")
    szary = colors.HexColor("#616E7C")
    akcent = colors.HexColor("#2F6F5E")
    tlo = colors.HexColor("#EEF4F1")
    linia = colors.HexColor("#CBD2D9")

    st = {
        "tytul": ParagraphStyle("t", fontName=gr, fontSize=20, leading=24, textColor=ink),
        "pod": ParagraphStyle("p", fontName=zw, fontSize=10.5, leading=14, textColor=szary),
        "h2": ParagraphStyle("h2", fontName=gr, fontSize=13, leading=17, textColor=akcent, spaceBefore=10, spaceAfter=4),
        "txt": ParagraphStyle("x", fontName=zw, fontSize=9.5, leading=12.5, textColor=ink, alignment=TA_LEFT),
        "maly": ParagraphStyle("m", fontName=zw, fontSize=8.5, leading=11, textColor=ink),
        "malyszary": ParagraphStyle("ms", fontName=zw, fontSize=8.5, leading=11, textColor=szary),
        "nag": ParagraphStyle("n", fontName=gr, fontSize=8.5, leading=11, textColor=colors.white),
        "celnag": ParagraphStyle("cn", fontName=gr, fontSize=10.5, leading=13.5, textColor=ink),
    }
    koniec = start + dt.timedelta(days=7 * TYGODNIE - 1)
    doc = SimpleDocTemplate(wyjscie, pagesize=landscape(A4), leftMargin=14 * mm, rightMargin=14 * mm,
                            topMargin=12 * mm, bottomMargin=12 * mm,
                            title="Plan 12-tygodniowego roku", author=plan.get("imie", ""))
    s = []
    kto = f" — {esc(plan['imie'])}" if plan.get("imie") else ""
    s.append(Paragraph(f"Plan 12-tygodniowego roku{kto}", st["tytul"]))
    suma = sum(minuty_tygodnia(plan, w) for w in range(1, TYGODNIE + 1))
    limit = int(plan["czas_tygodniowo_min"]) if plan.get("czas_tygodniowo_min") else None
    obc = {int(x) for x in (plan.get("obciazone") or [])}
    dop = f" · dostępny czas w tygodniu: {hm(limit)}" if limit else ""
    s.append(Paragraph(f"{start:%d.%m.%Y} – {koniec:%d.%m.%Y} · 12 tygodni · zaplanowany czas na taktyki: {hm(suma)}{dop}", st["pod"]))
    s.append(Spacer(1, 6))

    # Cele
    s.append(Paragraph("Cele", st["h2"]))
    karty = []
    for i, c in enumerate(plan["cele"], 1):
        el = [Paragraph(f"Cel {i}: {esc(c['nazwa'])}", st["celnag"])]
        if c.get("dlaczego"):
            el.append(Paragraph(f"<b>Dlaczego:</b> {esc(c['dlaczego'])}", st["txt"]))
        if c.get("mierniki"):
            el.append(Paragraph("<b>Mierniki:</b> " + " · ".join(esc(m) for m in c["mierniki"]), st["txt"]))
        karty.append(el)
    szer = (doc.width - 6 * (len(karty) - 1)) / len(karty)
    t = Table([karty], colWidths=[szer] * len(karty))
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), tlo), ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 8), ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 7), ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("LINEAFTER", (0, 0), (-2, -1), 6, colors.white),
    ]))
    s.append(t)

    # Zasady
    s.append(Paragraph("Jak prowadzić plan", st["h2"]))
    zasady = [
        "<b>Co tydzień</b> zaznacz w Excelu status każdej taktyki (1 = zrobione, 0 = nie) i wpisz faktyczny czas.",
        "<b>85% i więcej</b> zrealizowanych taktyk w tygodniu: jesteś na dobrej drodze. <b>Poniżej 85%</b>: zatrzymaj się i zmień coś w planie albo w sposobie pracy.",
        "<b>Każdy tydzień się liczy</b> — 12 tygodni to Twój „rok”. Nie odkładaj na później tego, co zaplanowane na teraz.",
        "<b>Rób to ze społecznością.</b> Pokaż plan i co tydzień raportuj wynik. Kilkanaście par oczu, które Cię pilnują, robi różnicę.",
    ]
    s.append(Table([[Paragraph("•", st["txt"]), Paragraph(z, st["txt"])] for z in zasady],
                   colWidths=[5 * mm, doc.width - 5 * mm],
                   style=[("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                          ("BOTTOMPADDING", (0, 0), (-1, -1), 2), ("TOPPADDING", (0, 0), (-1, -1), 1)]))

    # Tygodnie
    s.append(Paragraph("Plan tydzień po tygodniu", st["h2"]))
    wyd = plan.get("wydarzenia") or {}
    naglowek = [Paragraph(x, st["nag"]) for x in ["Tydz.", "Daty", "Co już się dzieje", "Taktyki", "Czas"]]
    wiersze = [naglowek]
    wyroznij = []  # (wiersz, kolor)
    for w in range(1, TYGODNIE + 1):
        od = start + dt.timedelta(days=7 * (w - 1))
        do = od + dt.timedelta(days=6)
        lista = taktyki_tygodnia(plan, w)
        m = minuty_tygodnia(plan, w)
        ponad = bool(limit and m > limit)
        paczki = [lista[i:i + 8] for i in range(0, len(lista), 8)] or [[]]
        for j, pk in enumerate(paczki):
            tk = "<br/>".join(
                f"<font color='#2F6F5E'><b>C{x['cel']}</b></font> {esc(x['opis'])} "
                f"<font color='#616E7C'>({x['minuty']} min)</font>" for x in pk) or "—"
            czas = f"<b>{hm(m)}</b>" + (f"<br/><font color='#B42318'>ponad {hm(limit)}</font>" if ponad else "")
            nota = esc(wyd.get(str(w), "")) or "—"
            if w in obc:
                nota = "<b>Obciążony.</b> " + (nota if nota != "—" else "")
            wiersze.append([
                Paragraph(f"<b>T{w}</b>" + (" (cd.)" if j else ""), st["maly"]),
                Paragraph(f"{od:%d.%m}–{do:%d.%m}" if not j else "", st["maly"]),
                Paragraph(nota if not j else "", st["malyszary"]),
                Paragraph(tk, st["maly"]),
                Paragraph(czas if not j else "", st["maly"]),
            ])
            if ponad:
                wyroznij.append((len(wiersze) - 1, colors.HexColor("#FDECEA")))
            elif w in obc:
                wyroznij.append((len(wiersze) - 1, colors.HexColor("#FFF7E6")))
    sz = [15 * mm, 26 * mm, 55 * mm, None, 18 * mm]
    sz[3] = doc.width - sum(x for x in sz if x)
    tab = Table(wiersze, colWidths=sz, repeatRows=1)
    styl = [
        ("BACKGROUND", (0, 0), (-1, 0), akcent), ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LINEBELOW", (0, 1), (-1, -1), 0.5, linia),
        ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]
    for r, kolor in wyroznij:
        styl.append(("BACKGROUND", (0, r), (-1, r), kolor))
    tab.setStyle(TableStyle(styl))
    s.append(tab)

    if plan.get("trudnosci") or plan.get("radzenie"):
        el = [Paragraph("Trudności i plan na nie", st["h2"])]
        if plan.get("trudnosci"):
            el.append(Paragraph(f"<b>Co może być trudne:</b> {esc(plan['trudnosci'])}", st["txt"]))
        if plan.get("radzenie"):
            el.append(Paragraph(f"<b>Co zrobię:</b> {esc(plan['radzenie'])}", st["txt"]))
        s.append(KeepTogether(el))

    def stopka(canvas, d):
        canvas.saveState()
        canvas.setFont(zw, 7.5)
        canvas.setFillColor(szary)
        canvas.drawString(14 * mm, 7 * mm, "Plan 12-tygodniowego roku · intencjonalnie.pl")
        canvas.drawRightString(d.pagesize[0] - 14 * mm, 7 * mm, f"Strona {d.page}")
        canvas.restoreState()

    doc.build(s, onFirstPage=stopka, onLaterPages=stopka)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("plan")
    ap.add_argument("--out", default=".")
    ap.add_argument("--szablon", default=SZABLON)
    a = ap.parse_args()
    try:
        import reportlab  # noqa: F401
    except ImportError:
        sys.exit("BŁĄD: brak biblioteki reportlab. Zainstaluj: pip install openpyxl reportlab")
    plan, start, uwagi = wczytaj(a.plan)
    os.makedirs(a.out, exist_ok=True)
    baza = os.path.join(a.out, f"plan-12-tygodni-{start:%Y-%m-%d}")
    zbuduj_pdf(plan, start, baza + ".pdf")
    zbuduj_xlsx(plan, start, a.szablon, baza + ".xlsx")
    with open(baza + ".json", "w", encoding="utf-8") as f:
        json.dump(plan, f, ensure_ascii=False, indent=2)
    print("OK")
    print(baza + ".xlsx")
    print(baza + ".pdf")
    print(baza + ".json")
    for w in range(1, TYGODNIE + 1):
        print(f"T{w}: {len(taktyki_tygodnia(plan, w))} taktyk, {hm(minuty_tygodnia(plan, w))}")
    for u in uwagi:
        print("UWAGA:", u)


if __name__ == "__main__":
    main()
