"""
radiologie_lesen.py <datei.pdf>

Hilfsprogramm fuer BMP-Scanner.ps1 (Ordner %userprofile%\\Radiologie): liest aus einem PDF mit
Radiologie-Zugangsdaten
  - alle QR-/Barcodes (Seiten als Bild, zxing-cpp),
  - Internetadressen aus dem Text,
  - den Text selbst (fuer die Suche nach dem Patientennamen).
Ausgabe: JSON auf stdout {"qr": [...], "text_urls": [...], "text": "...", "fehler": "..."}.
Benoetigt: pip install pymupdf zxing-cpp numpy
"""
import sys, json, re

MAX_SEITEN = 12      # Zugangsschreiben stehen vorne; lange Arztbriefe nicht komplett rendern
DPI = 200


def main():
    erg = {"qr": [], "text_urls": [], "text": "", "fehler": ""}
    try:
        import pymupdf, zxingcpp, numpy as np
        doc = pymupdf.open(sys.argv[1])
        texte = []
        for nr, seite in enumerate(doc):
            if nr >= MAX_SEITEN:
                break
            texte.append(seite.get_text())
            pix = seite.get_pixmap(dpi=DPI, colorspace=pymupdf.csGRAY)
            bild = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width)
            for r in zxingcpp.read_barcodes(bild):
                if r.text and r.text not in erg["qr"]:
                    erg["qr"].append(r.text)
        erg["text"] = "\n".join(texte)
        for u in re.findall(r'https?://[^\s<>"\')]+', erg["text"]):
            u = u.rstrip('.,;:')
            if u not in erg["text_urls"]:
                erg["text_urls"].append(u)
    except Exception as e:
        erg["fehler"] = f"{type(e).__name__}: {e}"
    sys.stdout.buffer.write(json.dumps(erg, ensure_ascii=True).encode("ascii"))


if __name__ == "__main__":
    main()
