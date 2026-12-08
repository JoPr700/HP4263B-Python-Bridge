from dataclasses import dataclass

@dataclass(frozen=True)
class Mode:
    name: str
    func: str      # :SENS:FUNC
    calc1: str     # :CALC1:FORM  (Messwert 1)
    calc2: str     # :CALC2:FORM  (Messwert 2)

MODES = {m.name: m for m in [
    Mode("ZP",   "FIMP", "MLIN", "PHAS"),
    Mode("RX",   "FIMP", "REAL", "IMAG"),
    Mode("CpD",  "FADM", "CP",   "D"),
    Mode("CpQ",  "FADM", "CP",   "Q"),
    Mode("CpG",  "FADM", "CP",   "REAL"),
    Mode("CpRp", "FADM", "CP",   "RP"),
    Mode("CsD",  "FIMP", "CS",   "D"),
    Mode("CsQ",  "FIMP", "CS",   "Q"),
    Mode("CsRs", "FIMP", "CS",   "REAL"),
]}