import pyvisa
from datetime import datetime
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo

import time
import math
import cmath
import re
import threading
import queue
import tkinter as tk
from tkinter import ttk, messagebox
from messmodi import MODES


# ----------------------------------------------------
# EINSTELLUNGEN
# ----------------------------------------------------


class MB_4263B(object):

    def __init__(self, visa_adress):

        rm = pyvisa.ResourceManager(
            r"C:\Windows\System32\visa64.dll"
        )

        print("Verfügbare VISA-Geräte:")
        print(rm.list_resources())
        print()

        self.dev = rm.open_resource(visa_adress)

        # wird in mess_prep() gesetzt
        self.avg = 1

    # ----------------------------------------------------
    # QUERYS
    # ----------------------------------------------------

    def name(self):
        return self.dev.query("*IDN?")

    def query(self, cmd):
        return self.dev.query(cmd)

    def warten_bis_fertig(self):
        return self.dev.query("*OPC?")

    # ----------------------------------------------------
    # INTERNALS
    # ----------------------------------------------------

    def cls(self):
        self.dev.write("*CLS")

    def beep(self):
        self.dev.write(":SYST:BEEP")

    def beep_on(self):
        self.dev.write(":SYST:BEEP:STATE ON")
        self.dev.write(":CALC1:LIM:BEEP:COND FAIL")

    def beep_off(self):
        self.dev.write(":SYST:BEEP:STATE OFF")

    def reset(self):
        self.dev.write("*RST")

    def conc_OFF(self):
        self.dev.write(":SENS:FUNC:CONC OFF")

    def Lock_keys(self):
        self.dev.write(":SYST:KLOC ON")

    def trig_source_bus(self):
        self.dev.write(":INIT:CONT ON")
        self.dev.write(":TRIG:SOUR BUS")

    def trigger_and_read(self):
        self.dev.write("*TRG")

    def trigger_only(self):
        self.dev.write(":TRIG")

    def fetch(self):
        # liefert den zuletzt fertigen Messwert (Status, Wert1, Wert2)
        return self.dev.query_ascii_values(":FETC?")

    # ----------------------------------------------------
    # MESSEINSTELLUNGEN
    # ----------------------------------------------------

    def set_freq(self, freq):
        self.dev.write(f":SOUR:FREQ {freq}")

    def set_volt(self, volt):
        self.dev.write(f":SOUR:VOLT {volt}")

    def set_Meas_time(self, length):

        if length == "short":
            time = 0.025

        elif length == "mid":
            time = 0.065

        elif length == "long":
            time = 0.5

        else:
            raise ValueError(
                "Ungültige Messzeit. Verwende 'short', 'mid' oder 'long'."
            )

        self.dev.write(f":SENS:FIMP:APER {time}")

    def set_avg_rate(self, cnt):
        self.dev.write(f":SENS:AVER:COUN {cnt}")

    def set_offset(self, lvl):
        self.dev.write(":SOUR:VOLT:OFFS:SOUR INT")
        self.dev.write(f":SOUR:VOLT:OFFS {lvl}")
        self.dev.write(":SOUR:VOLT:OFFS:STAT ON")

    def set_offset_off(self):
        self.dev.write(":SOUR:VOLT:OFFS:STAT OFF")

    def range(self, p):
        self.dev.write(":SENS:FIMP:RANG:AUTO OFF")
        self.dev.write(f":SENS:FIMP:RANG 1E{p}")

    def range_auto(self):
        self.dev.write(":SENS:FIMP:RANG:AUTO ON")

    # ----------------------------------------------------
    # MESSMODI
    # ----------------------------------------------------

    def set_mode(self, mode):
        try:
            m = MODES[mode]
        except KeyError:
            raise ValueError(f"Unbekannter Modus '{mode}'. Verfügbar: {list(MODES)}")

        self.dev.write(f":SENS:FUNC '{m.func}'")
        self.dev.write(f":CALC1:FORM {m.calc1}")
        self.dev.write(f":CALC2:FORM {m.calc2}")

    # ----------------------------------------------------
    # MESSUNG
    # ----------------------------------------------------

    def mess_prep(self, mode, volt, avg, meas_time):
        """Gerät zurücksetzen und für die Messung einstellen (Bus-Trigger)."""
        self.avg = avg

        # :FETC? kann blockieren, bis die (gemittelte) Messung fertig ist.
        # Default-Timeout von 2 s reicht dafür nicht (25 Avg, long ~ 15 s).
        self.dev.timeout = int((0.6 * avg + 5) * 1000)

        self.reset()
        self.set_avg_rate(avg)
        self.set_Meas_time(meas_time)
        self.set_mode(mode)
        self.set_volt(volt)
        self.trig_source_bus()


# ----------------------------------------------------
# UMRECHNUNG DER MESSMODI IN KOMPLEXE IMPEDANZ
# ----------------------------------------------------
#
# Die Open/Short-Korrektur rechnet mit komplexen Impedanzen. Jeder Messmodus
# wird deshalb zuerst in Z = Re + j*Im umgerechnet (Spalte "Z_komplex").
# Das Gerät liefert SI-Einheiten (F, S, Ohm), Phase in Grad.
#
#   a = Frequenz (Spalte A), b = Messwert 1 (Spalte B), c = Messwert 2 (Spalte C)
#   w = 2*PI()*a

def _w(r):
    return f"2*PI()*A{r}"


UMRECHNUNG = {
    "ZP": {
        "namen": ("Z [Ω]", "φ [°]"),
        "formel": lambda r: f'=COMPLEX(B{r}*COS(RADIANS(C{r})),B{r}*SIN(RADIANS(C{r})),"i")',
        "text": [
            "Z = |Z| * (cos(φ) + j*sin(φ))",
            "Messwert 1 = |Z| in Ohm, Messwert 2 = φ in Grad (Umrechnung in Radiant per RADIANS)",
        ],
    },
    "RX": {
        "namen": ("R [Ω]", "X [Ω]"),
        "formel": lambda r: f'=COMPLEX(B{r},C{r},"i")',
        "text": [
            "Z = R + j*X",
            "Keine Umrechnung nötig, die Werte sind bereits Real- und Imaginärteil.",
        ],
    },
    "CsD": {
        "namen": ("Cs [F]", "D"),
        "formel": lambda r: f'=COMPLEX(C{r}/({_w(r)}*B{r}),-1/({_w(r)}*B{r}),"i")',
        "text": [
            "Serienersatzschaltung: Z = Rs - j/(w*Cs)",
            "Rs = D / (w*Cs)   (aus D = w*Cs*Rs)",
        ],
    },
    "CsQ": {
        "namen": ("Cs [F]", "Q"),
        "formel": lambda r: f'=COMPLEX(1/(C{r}*{_w(r)}*B{r}),-1/({_w(r)}*B{r}),"i")',
        "text": [
            "Serienersatzschaltung: Z = Rs - j/(w*Cs)",
            "Rs = 1 / (Q*w*Cs)   (aus D = 1/Q = w*Cs*Rs)",
        ],
    },
    "CsRs": {
        "namen": ("Cs [F]", "Rs [Ω]"),
        "formel": lambda r: f'=COMPLEX(C{r},-1/({_w(r)}*B{r}),"i")',
        "text": [
            "Serienersatzschaltung: Z = Rs - j/(w*Cs)",
            "Rs wird direkt vom Gerät geliefert.",
        ],
    },
    "CpD": {
        "namen": ("Cp [F]", "D"),
        "formel": lambda r: f'=IMDIV(1,COMPLEX({_w(r)}*B{r}*C{r},{_w(r)}*B{r},"i"))',
        "text": [
            "Parallelersatzschaltung: Y = G + j*w*Cp, Z = 1/Y",
            "G = w*Cp*D   (aus D = G/(w*Cp))",
        ],
    },
    "CpQ": {
        "namen": ("Cp [F]", "Q"),
        "formel": lambda r: f'=IMDIV(1,COMPLEX({_w(r)}*B{r}/C{r},{_w(r)}*B{r},"i"))',
        "text": [
            "Parallelersatzschaltung: Y = G + j*w*Cp, Z = 1/Y",
            "G = w*Cp / Q   (aus D = 1/Q = G/(w*Cp))",
        ],
    },
    "CpG": {
        "namen": ("Cp [F]", "G [S]"),
        "formel": lambda r: f'=IMDIV(1,COMPLEX(C{r},{_w(r)}*B{r},"i"))',
        "text": [
            "Parallelersatzschaltung: Y = G + j*w*Cp, Z = 1/Y",
            "G wird direkt vom Gerät geliefert.",
        ],
    },
    "CpRp": {
        "namen": ("Cp [F]", "Rp [Ω]"),
        "formel": lambda r: f'=IMDIV(1,COMPLEX(1/C{r},{_w(r)}*B{r},"i"))',
        "text": [
            "Parallelersatzschaltung: Y = G + j*w*Cp, Z = 1/Y",
            "G = 1 / Rp",
        ],
    },
}


# ----------------------------------------------------
# EXCEL-HILFSFUNKTIONEN
# ----------------------------------------------------

def text_zelle(cell, text, umbruch=True):
    """Schreibt Text; beginnt er mit '=', wird er trotzdem als Text (keine Formel) gespeichert."""
    cell.value = text
    if isinstance(text, str) and text.startswith("="):
        cell.data_type = "s"
    if umbruch:
        cell.alignment = Alignment(wrap_text=True, vertical="top")


def excel_header(ws, titel):

    ws["A1"] = titel
    ws["A1"].font = Font(
        size=18,
        bold=True
    )

    ws["A1"].alignment = Alignment(
        horizontal="center"
    )

    ws.merge_cells("A1:D1")


def schreibe_header(ws, daten):

    zeile = 3

    for name, wert in daten.items():

        ws.cell(row=zeile, column=1, value=name)
        text_zelle(ws.cell(row=zeile, column=2), wert)
        ws.cell(row=zeile, column=1).font = Font(bold=True)
        ws.cell(row=zeile, column=1).alignment = Alignment(vertical="top")

        zeile += 1

    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 50


def schreibe_umrechnung(ws, mode, korrektur=True):
    """Dokumentationsblatt: welche Umrechnungen und Formeln verwendet werden."""

    excel_header(ws, "UMRECHNUNG & KORREKTUR")

    u = UMRECHNUNG[mode]
    fett = Font(bold=True)

    zeilen = [
        ("Verwendeter Messmodus", mode, True),
        ("", "", False),
        ("1) EINHEITEN / ANNAHMEN", "", True),
        ("Messwerte", "Das Gerät liefert SI-Einheiten: F, S, Ohm, Phase in Grad. D und Q sind dimensionslos.", False),
        ("Kreisfrequenz", "w = 2*PI*f   (f = Spalte Frequenz)", False),
        ("", "", False),
        (f"2) UMRECHNUNG {mode} -> komplexe Impedanz Z (Spalte Z_komplex)", "", True),
    ]
    for t in u["text"]:
        zeilen.append(("", t, False))

    if korrektur:
        zeilen += [
            ("", "", False),
            ("3) OPEN/SHORT-KORREKTUR (Spalte ZDUT)", "", True),
            ("Formel", "Z_DUT = 1 / ( 1/(Z_m - Z_s) - 1/(Z_o - Z_s) )", False),
            ("Z_m", "gemessene Impedanz der Messreihe (komplex)", False),
            ("Z_s", "SHORT-Messung: Serienimpedanz von Kabel, Nadeln, Kontakt (wird abgezogen)", False),
            ("Z_o", "OPEN-Messung: 1/(Z_o - Z_s) ist die Paralleladmittanz (Streukapazität, Leckleitwert)", False),
            ("Rechnung", "Excel-Funktionen IMSUB / IMDIV, jeweils pro Frequenz in derselben Zeile", False),
            ("", "", False),
            ("4) KAPAZITÄT (Spalte C korr. [nF])", "", True),
            ("Formel", "C = -1 / ( w * Im(Z_DUT) ) * 10^9", False),
            ("Hinweis", "Aus dem Imaginärteil, nicht aus |Z|: ESR (Realteil) verfälscht das Ergebnis dadurch nicht.", False),
            ("ESR (Spalte ESR [Ω])", "ESR = Re(Z_DUT), Serienwiderstand der Probe (z. B. dünne Elektrode, Kontakt)", False),
            ("Hinweis", "Das Ergebnis ist die Serienkapazität Cs. Bei großem D weicht sie von Cp um den Faktor (1+D²) ab.", False),
            ("", "", False),
            ("5) BLÄTTER", "", True),
            ("OPEN / SHORT", "Rohwerte und Z_komplex (nicht korrigiert).", False),
            ("M1, M2, ...", "Rohwerte, C korr. [nF], ESR [Ω], Z_komplex, ZDUT.", False),
        ]
    else:
        zeilen += [
            ("", "", False),
            ("3) OPEN/SHORT-KORREKTUR", "", True),
            ("Status", "AUSGESCHALTET: Es wurde nichts abgezogen, Z_DUT = Z_m (gemessene Impedanz).", False),
            ("Hinweis", "Kabel-/Kontaktwiderstand und Streukapazität sind in den Werten enthalten.", False),
            ("", "", False),
            ("4) KAPAZITÄT (Spalte C [nF])", "", True),
            ("Formel", "C = -1 / ( w * Im(Z_m) ) * 10^9", False),
            ("Hinweis", "Aus dem Imaginärteil, nicht aus |Z|: ESR (Realteil) verfälscht das Ergebnis dadurch nicht.", False),
            ("ESR (Spalte ESR [Ω])", "ESR = Re(Z_m)", False),
            ("Hinweis", "Das Ergebnis ist die Serienkapazität Cs. Bei großem D weicht sie von Cp um den Faktor (1+D²) ab.", False),
            ("", "", False),
            ("5) BLÄTTER", "", True),
            ("M1, M2, ...", "Rohwerte, C [nF], ESR [Ω], Z_komplex (keine OPEN/SHORT-Blätter).", False),
        ]

    for i, (a, b, ist_fett) in enumerate(zeilen, start=3):
        ws.cell(row=i, column=1, value=a)
        ws.cell(row=i, column=2, value=b)
        if ist_fett:
            ws.cell(row=i, column=1).font = fett
            if a and not b:
                ws.cell(row=i, column=1).font = Font(bold=True, size=12)
        ws.cell(row=i, column=2).alignment = Alignment(wrap_text=True, vertical="top")
        ws.cell(row=i, column=1).alignment = Alignment(vertical="top")

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 100


def schreibe_messung(ws, messwerte, titel, mode, korrektur=False, notizen="", messreihe=None):
    """
    Schreibt eine Messreihe in ein Arbeitsblatt.

    Spalten OPEN/SHORT:
        Frequenz | Messwert 1 | Messwert 2 | Z_komplex

    Spalten Messreihe mit Korrektur (korrektur=True):
        Frequenz | Messwert 1 | Messwert 2 | C korr. [nF] | ESR [Ω] | Z_komplex | ZDUT

    Spalten Messreihe ohne Korrektur (messreihe=True, korrektur=False):
        Frequenz | Messwert 1 | Messwert 2 | C [nF] | ESR [Ω] | Z_komplex

    Z_komplex: Umrechnung des Messmodus in komplexe Impedanz (siehe Blatt "Umrechnung").
    ZDUT     : Open/Short-korrigierte Impedanz.
    C korr.  : -1 / (w * Im(ZDUT)) in nF.
    ESR      : Re(ZDUT) in Ohm.
    """

    excel_header(ws, titel)

    if messreihe is None:
        messreihe = korrektur       # bisheriges Verhalten

    u = UMRECHNUNG[mode]

    # Tabellenüberschriften
    ueberschriften = ["Frequenz", u["namen"][0], u["namen"][1]]

    if korrektur:
        ueberschriften += ["C korr. [nF]", "ESR [Ω]", "Z_komplex", "ZDUT"]
    elif messreihe:
        ueberschriften += ["C [nF]", "ESR [Ω]", "Z_komplex"]
    else:
        ueberschriften += ["Z_komplex"]

    for spalte, text in enumerate(ueberschriften, start=1):
        ws.cell(row=3, column=spalte, value=text)

    anzahl_spalten = len(ueberschriften)

    header_fill = PatternFill(
        fill_type="solid",
        fgColor="1F4E78"
    )

    header_font = Font(
        color="FFFFFF",
        bold=True
    )

    for cell in ws[3]:

        if cell.column <= anzahl_spalten:

            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

    # ------------------------------------------------
    # MESSWERTE + FORMELN SCHREIBEN
    # ------------------------------------------------

    tabellenname = "Tabelle_" + ws.title.replace(" ", "_")

    # Spaltenpositionen
    if korrektur:
        sp_c, sp_esr, sp_z, sp_zdut = 4, 5, 6, 7
    elif messreihe:
        sp_c, sp_esr, sp_z, sp_zdut = 4, 5, 6, None
    else:
        sp_c, sp_esr, sp_z, sp_zdut = None, None, 4, None

    for i, messung in enumerate(messwerte, start=4):

        ws.cell(row=i, column=1, value=messung["Frequenz"])
        ws.cell(row=i, column=2, value=messung["R"])
        ws.cell(row=i, column=3, value=messung["X"])

        # Z_komplex aus dem jeweiligen Messmodus
        ws.cell(row=i, column=sp_z, value=u["formel"](i))

        if korrektur:

            z = f"{tabellenname}[[#This Row],[Z_komplex]]"
            z_short = "Tabelle_SHORT[[#This Row],[Z_komplex]]"
            z_open = "Tabelle_OPEN[[#This Row],[Z_komplex]]"

            # ZDUT = 1 / ( 1/(Zm - Zs) - 1/(Zo - Zs) )
            ws.cell(
                row=i,
                column=sp_zdut,
                value=(
                    f"=IMDIV(1,IMSUB("
                    f"IMDIV(1,IMSUB({z},{z_short})),"
                    f"IMDIV(1,IMSUB({z_open},{z_short}))))"
                )
            )

        if messreihe:

            # mit Korrektur aus ZDUT, ohne Korrektur direkt aus der gemessenen Impedanz
            ref = f"{tabellenname}[[#This Row],[{'ZDUT' if korrektur else 'Z_komplex'}]]"

            # ESR = Re(Z)
            ws.cell(row=i, column=sp_esr, value=f"=IMREAL({ref})")

            # C = -1 / (w * Im(Z)) in nF
            ws.cell(
                row=i,
                column=sp_c,
                value=(
                    f"=-1/(2*PI()*{tabellenname}[[#This Row],[Frequenz]]"
                    f"*IMAGINARY({ref}))*10^9"
                )
            )

    # ------------------------------------------------
    # EXCEL-TABELLE
    # ------------------------------------------------

    letzte_zeile = 3 + len(messwerte)
    letzte_spalte = ws.cell(row=3, column=anzahl_spalten).column_letter

    tab = Table(
        displayName=tabellenname,
        ref=f"A3:{letzte_spalte}{letzte_zeile}"
    )

    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )

    ws.add_table(tab)

    # ------------------------------------------------
    # FORMATIERUNG
    # ------------------------------------------------

    for spalte in range(1, anzahl_spalten + 1):
        ws.column_dimensions[
            ws.cell(row=3, column=spalte).column_letter
        ].width = 18

    ws.column_dimensions[ws.cell(row=3, column=sp_z).column_letter].width = 40
    if korrektur:
        ws.column_dimensions[ws.cell(row=3, column=sp_zdut).column_letter].width = 40

    for row in range(4, letzte_zeile + 1):
        for spalte in (1, 2, 3):
            ws.cell(row=row, column=spalte).number_format = "0.############"

        if messreihe:
            ws.cell(row=row, column=sp_c).number_format = "0.######"
            ws.cell(row=row, column=sp_c).font = Font(bold=True)
            ws.cell(row=row, column=sp_esr).number_format = "0.####"

    # ------------------------------------------------
    # NOTIZEN ZUR MESSREIHE (unter der Tabelle)
    # ------------------------------------------------

    if notizen and notizen.strip():
        zeile = letzte_zeile + 2
        ws.cell(row=zeile, column=1, value="Notizen:").font = Font(bold=True)
        ws.cell(row=zeile, column=1).alignment = Alignment(vertical="top")
        text_zelle(ws.cell(row=zeile, column=2), notizen.strip())
        ws.merge_cells(
            start_row=zeile, start_column=2, end_row=zeile, end_column=anzahl_spalten
        )
        zeilen = sum(max(1, -(-len(z) // 70)) for z in notizen.strip().split("\n"))
        ws.row_dimensions[zeile].height = 15 * zeilen

    ws.freeze_panes = "A4"


# ----------------------------------------------------
# GUI
# ----------------------------------------------------

VISA_ADRESSE = "GPIB0::17::INSTR"

SPEICHERORDNER = (
    r"C:\Users\Mensch\Proton Drive\johannespreuss (1)"
    r"\My files\Bachelor\Python\ba_py\Messungen"
)

STANDARD_FREQ = "100, 120, 1000, 10000, 100000"
OVERLOAD = 9.9e37          # Overload-Wert des Geräts
SHORT_WARN_OHM = 5.0       # SHORT darüber gilt als auffällig
REAL_TOL = 1e-2            # Re(Z) < -1 % von |Z| gilt als Warnung (≈ 0,6° Phase)
OPEN_HOCHOHMIG_OHM = 1e7   # OPEN über 10 MΩ: Phase unzuverlässig, nur Info


class Abgebrochen(Exception):
    pass


# ---------- Rechenfunktionen (spiegeln die Excel-Formeln) ----------

def zu_komplex(mode, w1, w2, f):
    """Messwerte eines Modus -> komplexe Impedanz (gleiche Formeln wie im Excel)."""
    try:
        w = 2 * math.pi * f
        if mode == "ZP":
            return cmath.rect(w1, math.radians(w2))
        if mode == "RX":
            return complex(w1, w2)
        if mode.startswith("Cs"):
            if mode == "CsD":
                rs = w2 / (w * w1)
            elif mode == "CsQ":
                rs = 1 / (w2 * w * w1)
            else:                                  # CsRs
                rs = w2
            return complex(rs, -1 / (w * w1))
        if mode == "CpD":
            g = w * w1 * w2
        elif mode == "CpQ":
            g = w * w1 / w2
        elif mode == "CpG":
            g = w2
        else:                                      # CpRp
            g = 1 / w2
        return 1 / complex(g, w * w1)
    except (ZeroDivisionError, OverflowError, ValueError):
        return None


def korrigiere(zm, zs, zo):
    """Z_DUT = 1 / ( 1/(Zm-Zs) - 1/(Zo-Zs) )"""
    try:
        return 1 / (1 / (zm - zs) - 1 / (zo - zs))
    except ZeroDivisionError:
        return None


def kapazitaet_nF(z, f):
    """C = -1 / (w * Im(Z)) in nF"""
    if z is None or z.imag == 0:
        return None
    return -1 / (2 * math.pi * f * z.imag) * 1e9


def fmt(v):
    return f"{v:.6g}"


# ---------- Oberfläche ----------

class App:

    def __init__(self, root):
        self.root = root
        root.title("LCR-Messung HP 4263B")

        self.q = queue.Queue()
        self.mb = None
        self.geraete_id = "Nicht verfügbar"
        self.prepared = False        # Gerät für diesen Durchlauf eingestellt?
        self.run_aktiv = False       # Einstellungen gesperrt?
        self.laeuft = False          # Messung läuft gerade
        self.stop_event = threading.Event()
        self.serien = {}             # "OPEN" / "SHORT" / Nummer -> {"daten", "notizen"}
        self.cfg = None
        self.run_datum = None
        self.einstell = []
        self.anzeige_map = {}
        self.rb_art = {}

        self._build_ui()
        self._korr_geaendert()
        self._setze_buttons()
        root.protocol("WM_DELETE_WINDOW", self._beenden)
        self._poll()

    # ------------------------------------------------
    # AUFBAU
    # ------------------------------------------------

    def _build_ui(self):
        main = ttk.Frame(self.root, padding=8)
        main.pack(fill="both", expand=True)
        main.columnconfigure(1, weight=1)
        main.rowconfigure(0, weight=1)

        links = ttk.Frame(main)
        links.grid(row=0, column=0, sticky="ns", padx=(0, 10))
        rechts = ttk.Frame(main)
        rechts.grid(row=0, column=1, sticky="nsew")
        rechts.columnconfigure(0, weight=1)
        rechts.rowconfigure(0, weight=3)

        self.v_mode = tk.StringVar(value="CsRs")
        self.v_volt = tk.StringVar(value="0.200")
        self.v_zeit = tk.StringVar(value="long")
        self.v_avg = tk.StringVar(value="25")
        self.v_freq = tk.StringVar(value=STANDARD_FREQ)
        self.v_korr = tk.BooleanVar(value=True)
        self.v_art = tk.StringVar(value="OPEN")
        self.v_nr = tk.StringVar(value="1")

        # ---------- Einstellungen (untereinander) ----------
        ef = ttk.LabelFrame(links, text="Einstellungen", padding=8)
        ef.pack(fill="x")
        ef.columnconfigure(1, weight=1)

        ttk.Label(ef, text="Modus").grid(row=0, column=0, sticky="w", pady=3)
        self.cb_mode = ttk.Combobox(
            ef, textvariable=self.v_mode, state="readonly", width=12,
            values=[m for m in MODES if m in UMRECHNUNG] or list(UMRECHNUNG)
        )
        self.cb_mode.grid(row=0, column=1, sticky="w")
        self.einstell.append(self.cb_mode)

        ttk.Label(ef, text="Spannung").grid(row=1, column=0, sticky="w", pady=3)
        fv = ttk.Frame(ef)
        fv.grid(row=1, column=1, sticky="w")
        e_volt = ttk.Entry(fv, textvariable=self.v_volt, width=10)
        e_volt.pack(side="left")
        ttk.Label(fv, text="V  (0.010 - 1.000)").pack(side="left", padx=4)
        self.einstell.append(e_volt)

        ttk.Label(ef, text="Messzeit").grid(row=2, column=0, sticky="w", pady=3)
        fz = ttk.Frame(ef)
        fz.grid(row=2, column=1, sticky="w")
        for t in ("short", "mid", "long"):
            b = ttk.Radiobutton(fz, text=t, value=t, variable=self.v_zeit, style="Toolbutton")
            b.pack(side="left", padx=(0, 4))
            self.einstell.append(b)

        ttk.Label(ef, text="Mittelungen").grid(row=3, column=0, sticky="w", pady=3)
        e_avg = ttk.Entry(ef, textvariable=self.v_avg, width=10)
        e_avg.grid(row=3, column=1, sticky="w")
        self.einstell.append(e_avg)

        ttk.Label(ef, text="Frequenzen [Hz]").grid(row=4, column=0, sticky="w", pady=3)
        e_freq = ttk.Entry(ef, textvariable=self.v_freq, width=34)
        e_freq.grid(row=4, column=1, sticky="ew")
        self.einstell.append(e_freq)

        cb_korr = ttk.Checkbutton(ef, text="Open/Short-Korrektur anwenden",
                                  variable=self.v_korr, command=self._korr_geaendert)
        cb_korr.grid(row=5, column=0, columnspan=2, sticky="w", pady=3)
        self.einstell.append(cb_korr)

        for e in (e_volt, e_avg, e_freq):
            self._kontextmenue(e)

        # ---------- Messung ----------
        mf = ttk.LabelFrame(links, text="Messung", padding=8)
        mf.pack(fill="x", pady=(8, 0))

        fr = ttk.Frame(mf)
        fr.pack(fill="x")
        for text, wert in (("OPEN", "OPEN"), ("SHORT", "SHORT"), ("Messreihe", "MESS")):
            rb = ttk.Radiobutton(fr, text=text, value=wert, variable=self.v_art,
                                 style="Toolbutton", command=self._art_geaendert)
            rb.pack(side="left", padx=(0, 4))
            self.rb_art[wert] = rb
        ttk.Label(fr, text="Nr.").pack(side="left", padx=(10, 2))
        self.e_nr = ttk.Entry(fr, textvariable=self.v_nr, width=5, state="disabled")
        self.e_nr.pack(side="left")

        fb = ttk.Frame(mf)
        fb.pack(fill="x", pady=(8, 0))
        self.b_start = ttk.Button(fb, text="▶ Start", command=self._start)
        self.b_start.pack(side="left")
        self.b_stop = ttk.Button(fb, text="Abbrechen", command=self._abbrechen,
                                 state="disabled")
        self.b_stop.pack(side="left", padx=4)
        self.b_verwerfen = tk.Button(
            fb, text="Verwerfen", command=self._verwerfen,
            bg="#c0392b", fg="white", activebackground="#e74c3c",
            activeforeground="white", relief="flat", font=("Segoe UI", 8), padx=8
        )
        self.b_verwerfen.pack(side="right")

        self.l_status = ttk.Label(mf, text="Bereit.", wraplength=430, justify="left")
        self.l_status.pack(fill="x", pady=(8, 2))
        self.progress = ttk.Progressbar(mf, mode="determinate", maximum=1, value=0)
        self.progress.pack(fill="x")

        self.b_save = ttk.Button(mf, text="Speichern & Beenden", command=self._speichern)
        self.b_save.pack(fill="x", pady=(8, 0))

        # ---------- Ergebnisse ----------
        rf = ttk.LabelFrame(rechts, text="Ergebnisse (Kapazitäten in nF)", padding=8)
        rf.grid(row=0, column=0, sticky="nsew")
        rf.columnconfigure(0, weight=1)
        rf.rowconfigure(1, weight=1)

        kopf = ttk.Frame(rf)
        kopf.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        ttk.Label(kopf, text="Anzeigen:").pack(side="left")
        self.v_anzeige = tk.StringVar()
        self.cb_anzeige = ttk.Combobox(kopf, textvariable=self.v_anzeige,
                                       state="readonly", width=16)
        self.cb_anzeige.pack(side="left", padx=4)
        self.cb_anzeige.bind("<<ComboboxSelected>>", self._anzeige_gewaehlt)

        self.tree = ttk.Treeview(rf, show="headings", height=8)
        self.tree.grid(row=1, column=0, sticky="nsew")
        sb = ttk.Scrollbar(rf, orient="vertical", command=self.tree.yview)
        sb.grid(row=1, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.tag_configure("warn", background="#fbdcdc")
        self.tree.tag_configure("ok", background="#e6f4e6")
        self.tree.tag_configure("info", background="#fff4cc")

        self.l_summe = ttk.Label(rf, text="Noch keine Messung.")
        self.l_summe.grid(row=2, column=0, columnspan=2, sticky="w", pady=(4, 0))

        # ---------- Notizen ----------
        nf = ttk.LabelFrame(rechts, text="Notizen zur Messreihe (kommen auf deren Excel-Blatt)",
                            padding=6)
        nf.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        self.txt_serie = tk.Text(nf, height=4, width=60, wrap="word")
        self.txt_serie.pack(fill="x")

        gf = ttk.LabelFrame(rechts, text="Notizen zum gesamten Ablauf (kommen auf das Blatt „Header“)",
                            padding=6)
        gf.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        self.txt_gesamt = tk.Text(gf, height=4, width=60, wrap="word")
        self.txt_gesamt.pack(fill="x")

        for t in (self.txt_serie, self.txt_gesamt):
            self._kontextmenue(t)

    def _kontextmenue(self, widget):
        """Rechtsklick-Menü (Einfügen etc.); Strg+V funktioniert ohnehin."""
        menue = tk.Menu(widget, tearoff=0)
        menue.add_command(label="Ausschneiden", command=lambda: widget.event_generate("<<Cut>>"))
        menue.add_command(label="Kopieren", command=lambda: widget.event_generate("<<Copy>>"))
        menue.add_command(label="Einfügen", command=lambda: widget.event_generate("<<Paste>>"))
        widget.bind("<Button-3>", lambda e: menue.tk_popup(e.x_root, e.y_root))

    # ------------------------------------------------
    # ZUSTAND DER BEDIENELEMENTE
    # ------------------------------------------------

    def _sperre(self, gesperrt):
        for w in self.einstell:
            if isinstance(w, ttk.Combobox):
                w.configure(state="disabled" if gesperrt else "readonly")
            else:
                w.configure(state="disabled" if gesperrt else "normal")

    def _korr_geaendert(self):
        """OPEN/SHORT sind nur bei eingeschalteter Korrektur nötig und wählbar."""
        an = self.v_korr.get()
        for k in ("OPEN", "SHORT"):
            self.rb_art[k].configure(state="normal" if an else "disabled")
        self.v_art.set("OPEN" if an else "MESS")
        self._art_geaendert()

    def _art_geaendert(self):
        self.e_nr.configure(
            state="normal" if (self.v_art.get() == "MESS" and not self.laeuft) else "disabled"
        )

    def _setze_buttons(self):
        if self.laeuft:
            self.b_start.configure(state="disabled")
            self.b_stop.configure(state="normal")
            self.b_verwerfen.configure(state="disabled")
            self.b_save.configure(state="disabled")
        else:
            self.b_start.configure(state="normal")
            self.b_stop.configure(state="disabled")
            self.b_verwerfen.configure(state="normal" if self.run_aktiv else "disabled")
            self.b_save.configure(state="normal" if self.serien else "disabled")
        self._art_geaendert()

    def _status(self, text, farbe=None):
        self.l_status.configure(text=text, foreground=farbe or "")

    # ------------------------------------------------
    # EINGABEN
    # ------------------------------------------------

    def _lese_einstellungen(self):
        try:
            volt = float(self.v_volt.get().replace(",", "."))
            if not 0.010 <= volt <= 1.000:
                raise ValueError
        except ValueError:
            raise ValueError("Spannung: bitte eine Zahl zwischen 0.010 und 1.000 V eingeben.")

        try:
            avg = int(float(self.v_avg.get().replace(",", ".")))
            if avg < 1:
                raise ValueError
        except ValueError:
            raise ValueError("Mittelungen: bitte eine ganze Zahl ≥ 1 eingeben.")

        freqs = []
        try:
            for t in re.split(r"[;,\s]+", self.v_freq.get().strip()):
                if not t:
                    continue
                x = float(t)
                if x <= 0:
                    raise ValueError
                freqs.append(int(x) if x == int(x) else x)
        except ValueError:
            raise ValueError("Frequenzen: Zahlen > 0, getrennt durch Komma (z. B. 120, 1000, 10000).")
        if not freqs:
            raise ValueError("Frequenzen: mindestens eine Frequenz eingeben.")

        mode = self.v_mode.get()
        if mode not in UMRECHNUNG:
            raise ValueError(f"Für Modus '{mode}' ist keine Umrechnung hinterlegt.")

        return {
            "korrektur": bool(self.v_korr.get()),
            "mode": mode,
            "volt": volt,
            "meas_time": self.v_zeit.get(),
            "avg": avg,
            "freqs": freqs,
        }

    # ------------------------------------------------
    # MESSUNG STARTEN / STEUERN
    # ------------------------------------------------

    def _start(self):
        if self.laeuft:
            return

        try:
            cfg = self.cfg if self.run_aktiv else self._lese_einstellungen()
        except ValueError as e:
            messagebox.showerror("Eingabe", str(e))
            return

        art = self.v_art.get()
        if art == "MESS":
            try:
                nr = int(self.v_nr.get())
                if nr < 1:
                    raise ValueError
            except ValueError:
                messagebox.showerror("Eingabe", "Nummer der Messreihe: ganze Zahl ≥ 1.")
                return
            if cfg["korrektur"] and ("OPEN" not in self.serien or "SHORT" not in self.serien):
                messagebox.showwarning(
                    "OPEN/SHORT fehlt",
                    "Für die Korrektur zuerst OPEN und SHORT messen."
                )
                return
            key, label = nr, f"Messreihe {nr}"
        else:
            if not cfg["korrektur"]:
                return                  # OPEN/SHORT gibt es ohne Korrektur nicht
            key, label = art, art

        if key in self.serien and not messagebox.askyesno(
            "Überschreiben", f"{label} gibt es schon. Neu messen und überschreiben?"
        ):
            return

        if not self.run_aktiv:
            self.cfg = cfg
            self.run_aktiv = True
            self.run_datum = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
            self._sperre(True)

        self.laeuft = True
        self.stop_event.clear()
        self._setze_buttons()
        self._status(f"{label}: starte ...")
        threading.Thread(target=self._worker, args=(key, label, self.cfg), daemon=True).start()

    def _abbrechen(self):
        self.stop_event.set()
        self._status("Breche ab ...")

    def _verwerfen(self):
        if self.laeuft:
            return
        if not messagebox.askyesno(
            "Verwerfen",
            "Alle Messdaten dieses Durchlaufs verwerfen? Es wird nichts gespeichert."
        ):
            return
        self._reset_durchlauf()
        self._status("Messdaten verworfen.")

    def _reset_durchlauf(self):
        self.serien = {}
        self.run_aktiv = False
        self.prepared = False
        self.cfg = None
        self._sperre(False)
        self.v_nr.set("1")
        self._korr_geaendert()
        self.progress.configure(value=0)
        self._aktualisiere_anzeige_liste()
        self.tree.delete(*self.tree.get_children())
        self.l_summe.configure(text="Noch keine Messung.", foreground="")
        self._setze_buttons()

    # ------------------------------------------------
    # MESS-THREAD (nur hier wird das Gerät angesprochen)
    # ------------------------------------------------

    def _warte(self, sekunden, text):
        ende = time.time() + sekunden
        letzte = None
        while True:
            rest = ende - time.time()
            if rest <= 0:
                return
            if self.stop_event.is_set():
                raise Abgebrochen()
            if int(rest) != letzte:
                letzte = int(rest)
                self.q.put(("status", f"{text} – warte auf Gerät, noch {int(rest) + 1} s"))
            time.sleep(min(0.2, rest))

    def _worker(self, key, label, cfg):
        q = self.q
        freqs = cfg["freqs"]
        n = len(freqs)
        try:
            if self.mb is None:
                q.put(("status", "Verbinde mit Gerät ..."))
                self.mb = MB_4263B(VISA_ADRESSE)
                try:
                    self.geraete_id = self.mb.name().strip()
                except Exception:
                    self.geraete_id = "Nicht verfügbar"

            if not self.prepared:
                q.put(("status", "Gerät wird eingestellt ..."))
                self.mb.mess_prep(cfg["mode"], cfg["volt"], cfg["avg"], cfg["meas_time"])
                self.prepared = True

            daten = []
            for idx, f in enumerate(freqs, start=1):
                if self.stop_event.is_set():
                    raise Abgebrochen()
                text = f"{label}: Messpunkt {idx}/{n} ({f} Hz)"
                q.put(("fortschritt", idx - 1, n))
                q.put(("status", text))

                self.mb.set_freq(f)

                self.mb.trigger_only()
                self._warte(0.6 * cfg["avg"], text)

                __, w1, w2 = self.mb.fetch()
                daten.append({"Frequenz": f, "R": w1, "X": w2})
                q.put(("fortschritt", idx, n))

            self.mb.beep()
            q.put(("fertig", key, label, daten))

        except Abgebrochen:
            q.put(("abgebrochen", label))
        except Exception as e:
            q.put(("fehler", f"{type(e).__name__}: {e}"))

    # ------------------------------------------------
    # NACHRICHTEN AUS DEM THREAD
    # ------------------------------------------------

    def _poll(self):
        try:
            while True:
                self._verarbeite(self.q.get_nowait())
        except queue.Empty:
            pass
        self.root.after(100, self._poll)

    def _verarbeite(self, msg):
        art = msg[0]

        if art == "status":
            self._status(msg[1])

        elif art == "fortschritt":
            self.progress.configure(maximum=msg[2], value=msg[1])

        elif art == "fertig":
            __, key, label, daten = msg
            notizen = self.txt_serie.get("1.0", "end").strip()
            self.txt_serie.delete("1.0", "end")
            self.serien[key] = {"daten": daten, "notizen": notizen}
            self.laeuft = False

            # nächster Schritt vorschlagen
            if key == "OPEN":
                self.v_art.set("SHORT")
            elif key == "SHORT":
                self.v_art.set("MESS")
            else:
                self.v_nr.set(str(key + 1))

            self._aktualisiere_anzeige_liste(auswahl=key)
            self._zeige_serie(key)
            self._setze_buttons()
            self._status(f"{label} fertig.", "#1a7f37")

        elif art == "abgebrochen":
            self.laeuft = False
            self.progress.configure(value=0)
            if not self.serien:
                self.run_aktiv = False
                self.prepared = False
                self._sperre(False)
            self._setze_buttons()
            self._status(f"{msg[1]} abgebrochen (nicht gespeichert).", "#b35900")

        elif art == "fehler":
            self.laeuft = False
            if not self.prepared and not self.serien:
                self.run_aktiv = False
                self._sperre(False)
            self._setze_buttons()
            self._status(f"Fehler: {msg[1]}", "#c0392b")
            messagebox.showerror("Fehler bei der Messung", msg[1])

    # ------------------------------------------------
    # ERGEBNISANZEIGE
    # ------------------------------------------------

    def _name(self, key):
        return key if isinstance(key, str) else f"Messreihe {key}"

    def _aktualisiere_anzeige_liste(self, auswahl=None):
        keys = [k for k in ("OPEN", "SHORT") if k in self.serien]
        keys += sorted(k for k in self.serien if isinstance(k, int))
        self.anzeige_map = {self._name(k): k for k in keys}
        self.cb_anzeige.configure(values=list(self.anzeige_map))
        if auswahl is not None:
            self.v_anzeige.set(self._name(auswahl))
        elif not keys:
            self.v_anzeige.set("")

    def _anzeige_gewaehlt(self, __event=None):
        key = self.anzeige_map.get(self.v_anzeige.get())
        if key is not None:
            self._zeige_serie(key)

    def _z_von(self, key, i):
        s = self.serien.get(key)
        if not s or i >= len(s["daten"]):
            return None
        m = s["daten"][i]
        if abs(m["R"]) >= OVERLOAD or abs(m["X"]) >= OVERLOAD:
            return None
        return zu_komplex(self.cfg["mode"], m["R"], m["X"], m["Frequenz"])

    def _zeige_serie(self, key):
        if key not in self.serien or self.cfg is None:
            return
        mode = self.cfg["mode"]
        korr = self.cfg.get("korrektur", True)
        n1, n2 = UMRECHNUNG[mode]["namen"]
        kap = n1.startswith("C")                  # Cs/Cp: F -> nF
        if kap:
            n1 = n1.replace("[F]", "[nF]")
        ist_messreihe = isinstance(key, int)

        if ist_messreihe:
            cols = ("Frequenz [Hz]", n1, n2, "C korr. [nF]" if korr else "C [nF]",
                    "ESR [Ω]", "Hinweis")
        else:
            cols = ("Frequenz [Hz]", n1, n2, "|Z| [Ω]", "C äquiv. [nF]", "Hinweis")
        breiten = (95, 100, 100, 110, 110, 260)

        self.tree.delete(*self.tree.get_children())
        self.tree.configure(columns=cols)
        for c, b in zip(cols, breiten):
            self.tree.heading(c, text=c)
            self.tree.column(c, width=b, anchor="center", stretch=(c == "Hinweis"))

        daten = self.serien[key]["daten"]
        auffaellig = 0
        hinweise = 0

        for i, m in enumerate(daten):
            f, w1, w2 = m["Frequenz"], m["R"], m["X"]
            hin = []      # Warnungen (rot)
            info = []     # nur Hinweise (gelb)
            ovl = abs(w1) >= OVERLOAD or abs(w2) >= OVERLOAD
            z = None if ovl else zu_komplex(mode, w1, w2, f)

            # OPEN mit sehr hohem |Z|: Phase unzuverlässig, für die Korrektur unkritisch
            hochohmig = (key == "OPEN" and z is not None and abs(z) > OPEN_HOCHOHMIG_OHM)

            if ovl:
                hin.append("OVERLOAD")
            elif z is None:
                hin.append("nicht berechenbar")
            elif hochohmig:
                info.append("sehr hochohmig (> 10 MΩ): Phase unzuverlässig, für die Korrektur unkritisch")
            elif z.real < -REAL_TOL * abs(z):
                hin.append("Re(Z) < 0: Messwert unzuverlässig")

            a1 = "OVL" if ovl else fmt(w1 * 1e9 if kap else w1)
            a2 = "OVL" if ovl else fmt(w2)

            if ist_messreihe:
                c_txt = esr_txt = "–"
                if korr:
                    zo, zs = self._z_von("OPEN", i), self._z_von("SHORT", i)
                    if z is not None and zo is not None and zs is not None:
                        zd = korrigiere(z, zs, zo)
                    else:
                        zd = None
                        if not ovl:
                            hin.append("OPEN/SHORT ungültig")
                else:
                    zd = z                      # ohne Korrektur: gemessene Impedanz
                if zd is not None:
                    c = kapazitaet_nF(zd, f)
                    c_txt = fmt(c) if c is not None else "–"
                    esr_txt = fmt(zd.real)
                    if c is None or c <= 0:
                        hin.append("C ≤ 0")
                    if korr and zd.real < -REAL_TOL * abs(zd):
                        hin.append("ESR < 0")
                extra = (c_txt, esr_txt)
            else:
                # C-Äquivalent nur sinnvoll, wenn kapazitiv (Im(Z) < 0)
                ceq = kapazitaet_nF(z, f) if (z is not None and z.imag < 0) else None
                extra = (fmt(abs(z)) if z is not None else "–",
                         fmt(ceq) if ceq is not None else "–")
                if key == "SHORT" and z is not None and abs(z) > SHORT_WARN_OHM:
                    hin.append(f"|Z| > {SHORT_WARN_OHM:g} Ω (Kontakt?)")
                if key == "OPEN" and z is not None and z.imag >= 0 and not hochohmig:
                    hin.append("nicht kapazitiv")

            if hin:
                auffaellig += 1
            elif info:
                hinweise += 1
            self.tree.insert(
                "", "end",
                values=(f, a1, a2, extra[0], extra[1],
                        "; ".join(hin) if hin else ("; ".join(info) if info else "ok")),
                tags=("warn" if hin else ("info" if info else "ok"),)
            )

        if auffaellig:
            self.l_summe.configure(
                text=f"{self._name(key)}: {auffaellig} von {len(daten)} Messpunkten auffällig, Werte prüfen.",
                foreground="#c0392b")
        else:
            text = f"{self._name(key)}: keine Auffälligkeiten."
            if hinweise:
                text += f" ({hinweise} Messpunkt(e) sehr hochohmig, unkritisch)"
            self.l_summe.configure(text=text, foreground="#1a7f37")

    # ------------------------------------------------
    # SPEICHERN
    # ------------------------------------------------

    def _speichern(self):
        if self.laeuft or not self.serien:
            return
        try:
            pfad = self._schreibe_excel()
        except Exception as e:
            messagebox.showerror("Speichern fehlgeschlagen", f"{type(e).__name__}: {e}")
            return

        messagebox.showinfo("Gespeichert", f"Excel-Datei gespeichert unter:\n{pfad}")
        self.txt_gesamt.delete("1.0", "end")
        self.txt_serie.delete("1.0", "end")
        self._reset_durchlauf()
        self._status(f"Gespeichert: {pfad}", "#1a7f37")

    def _schreibe_excel(self):
        cfg = self.cfg
        mode = cfg["mode"]

        os.makedirs(SPEICHERORDNER, exist_ok=True)
        pfad = os.path.join(SPEICHERORDNER, f"Messung_{self.run_datum}_{mode}.xlsx")

        wb = Workbook()
        ws_header = wb.active
        ws_header.title = "Header"
        excel_header(ws_header, "MESSUNG")

        schreibe_header(ws_header, {
            "Datum/Uhrzeit": self.run_datum,
            "Gerät": self.geraete_id,
            "VISA-Adresse": VISA_ADRESSE,
            "Modus": mode,
            "Spannung": f"{cfg['volt']} V",
            "Avg": f"{cfg['avg']}",
            "Meastime": cfg["meas_time"],
            "Frequenzen": ", ".join(str(x) for x in cfg["freqs"]),
            "Open/Short-Korrektur": "an" if cfg["korrektur"] else "aus",
            "Notizen:": self.txt_gesamt.get("1.0", "end").strip(),
        })

        schreibe_umrechnung(wb.create_sheet("Umrechnung"), mode, cfg["korrektur"])

        for key, titel in (("OPEN", "OPEN-Messung"), ("SHORT", "SHORT-Messung")):
            if key in self.serien:
                s = self.serien[key]
                schreibe_messung(wb.create_sheet(key), s["daten"], titel, mode,
                                 notizen=s["notizen"])

        for nr in sorted(k for k in self.serien if isinstance(k, int)):
            s = self.serien[nr]
            schreibe_messung(wb.create_sheet(f"M{nr}"), s["daten"], f"Messreihe {nr}",
                             mode, korrektur=cfg["korrektur"], messreihe=True,
                             notizen=s["notizen"])

        wb.save(pfad)
        return pfad

    # ------------------------------------------------
    # BEENDEN
    # ------------------------------------------------

    def _beenden(self):
        if self.laeuft:
            if not messagebox.askyesno("Beenden", "Es läuft noch eine Messung. Trotzdem beenden?"):
                return
            self.stop_event.set()
        elif self.serien:
            antwort = messagebox.askyesnocancel(
                "Beenden", "Es gibt ungespeicherte Messdaten.\nJetzt speichern?"
            )
            if antwort is None:
                return
            if antwort:
                try:
                    self._schreibe_excel()
                except Exception as e:
                    messagebox.showerror("Speichern fehlgeschlagen", f"{type(e).__name__}: {e}")
                    return
        self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    root.minsize(1000, 640)
    App(root)
    root.mainloop()