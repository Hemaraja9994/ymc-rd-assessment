"""
Builds fillable + printable PDF assessment forms (HOD and TEAM for every department + BLANK).
Usage: python3 tools/build_forms_pdf.py
Each answer box is a PDF form field named with its code (A01, D01_2025, J03 …) so the website
reads a filled PDF exactly. Printed and hand-filled copies are read by OCR using the printed codes
and the 2024/2025/2026 column headers, which repeat on every page.
"""
import json, os, glob
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor, white, black
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.graphics.barcode import qr
from reportlab.graphics.shapes import Drawing
from reportlab.graphics import renderPDF
from reportlab.lib.utils import simpleSplit

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
SCH = json.load(open(os.path.join(ROOT, "config/schema.json")))
INST = json.load(open(os.path.join(ROOT, "config/institution.json")))
LOGO = os.path.join(ROOT, INST["logo"])
def font(name):
    for p in glob.glob(f"/usr/share/fonts/**/{name}", recursive=True): return p
pdfmetrics.registerFont(TTFont("DV", font("DejaVuSans.ttf")))
pdfmetrics.registerFont(TTFont("DVB", font("DejaVuSans-Bold.ttf")))
pdfmetrics.registerFont(TTFont("DVI", font("DejaVuSans-Oblique.ttf") or font("DejaVuSans.ttf")))
NAVY, TEAL, ORANGE, SOFT, GREY, LINE = HexColor("#1B2A4A"), HexColor("#0E5F73"), HexColor("#F5A318"), HexColor("#EEF2F6"), HexColor("#5B6578"), HexColor("#9AA4B5")
PW, PH = A4; ML = MR = 14 * mm; MT = 14 * mm; MB = 16 * mm; W = PW - ML - MR
YEARS = SCH["years"]

class Form:
    def __init__(self, path, dept, ft):
        self.c = canvas.Canvas(path, pagesize=A4, pageCompression=1); self.dept = dept; self.ft = ft
        self.code = dept["code"] if dept else "BLANK"; self.fid = f"YMCRD-{ft}-{self.code}"
        self.page = 1; self.y = PH - MT
        self.c.setTitle(f"{'HOD self-assessment' if ft=='HOD' else 'Visiting team assessment'} — {dept['name'] if dept else 'Blank'}")
        self.c.setAuthor(f"{INST['committee']}, {INST['name']}")
        self.hdr = None  # (kind, sec) to repeat table header after page break
    def footer(self):
        c = self.c; c.setFont("DV", 7); c.setFillColor(GREY)
        c.drawCentredString(PW / 2, 8 * mm, f"{self.fid} · {INST['shortName']} R&D Committee · page {self.page}")
        c.setFillColor(black)
    def newpage(self):
        self.footer(); self.c.showPage(); self.page += 1; self.y = PH - MT
        self.c.setFont("DVB", 8); self.c.setFillColor(GREY)
        self.c.drawString(ML, self.y - 2 * mm, f"{self.fid}   ·   {self.dept['name'] if self.dept else 'Department: ____________________'}")
        self.c.setFillColor(black); self.y -= 7 * mm
        if self.hdr: self.table_header(*self.hdr)
    def need(self, h):
        if self.y - h < MB: self.newpage()
    def text(self, s, x, y, f="DV", size=8.5, color=black, maxw=None):
        c = self.c; c.setFont(f, size); c.setFillColor(color)
        if maxw:
            lines = simpleSplit(s, f, size, maxw)
            for i, l in enumerate(lines): c.drawString(x, y - i * (size + 1.6), l)
            c.setFillColor(black); return len(lines)
        c.drawString(x, y, s); c.setFillColor(black); return 1
    def field(self, name, x, y, w, h, multiline=False, value="", ro=False):
        flags = "multiline" if multiline else ""
        if ro: flags = (flags + " readOnly").strip()
        self.c.acroForm.textfield(name=name, x=x, y=y, width=w, height=h, borderWidth=0.6, borderColor=LINE, fillColor=white,
                                  textColor=black, fontName="Helvetica", fontSize=0 if multiline else 9, value=value, fieldFlags=flags, forceBorder=True)
    def checkbox(self, name, x, y, s):
        self.c.acroForm.checkbox(name=name, x=x, y=y, size=s, borderWidth=0.8, borderColor=NAVY, fillColor=white, buttonStyle="check", forceBorder=True)
    # column layouts
    def cols(self, kind):
        if kind == "year": return [14*mm, W - 14*mm - 3*24*mm, 24*mm, 24*mm, 24*mm]
        if kind == "tick": return [14*mm, W - 14*mm - 52*mm - 18*mm, 52*mm, 18*mm]
        if kind == "text": return [14*mm, 42*mm, W - 56*mm]
        return [14*mm, W - 14*mm - 34*mm, 34*mm]
    def table_header(self, kind, sec):
        labels = {"year": ["Code", "Indicator", *map(str, YEARS)], "tick": ["Code", "Support needed", "Usual channel", "Tick ✓"],
                  "text": ["Code", "Item", "Response (one point per line)"]}.get(kind)
        if not labels:
            opt = "1 – 5" if kind == "rate" else "Y / P / N" if kind == "verify" else "Y/P/N/NA" if kind == "chk" else "Value"
            labels = ["Code", "Item", opt]
        cw = self.cols(kind); h = 6 * mm; c = self.c
        c.setFillColor(SOFT); c.setStrokeColor(LINE); c.rect(ML, self.y - h, W, h, fill=1, stroke=1); x = ML
        for i, l in enumerate(labels):
            self.text(l, x + 1.5*mm if i < 2 else x + cw[i]/2 - pdfmetrics.stringWidth(l, "DVB", 8)/2, self.y - h + 2*mm, "DVB", 8, NAVY); x += cw[i]
        self.y -= h
    def section(self, sec):
        fields = [f for f in SCH["fields"] if f["sec"] == sec["id"] and self.ft in f["forms"]]
        if not fields: return
        kind = sec["kind"]; self.hdr = None
        title = f"{sec['id']}. {sec['title']}" + (" — self-rating" if sec["id"] == "K" and self.ft == "HOD" else "")
        self.need(22 * mm); self.y -= 3 * mm
        self.text(title, ML, self.y - 4 * mm, "DVB", 11, NAVY); self.y -= 6 * mm
        if sec.get("note"): self.text(sec["note"], ML, self.y - 3 * mm, "DVI", 7.5, GREY); self.y -= 5 * mm
        self.table_header(kind, sec); self.hdr = (kind, sec)
        cw = self.cols(kind)
        for f in fields:
            fk = f["kind"]
            label = f["label"] + (f" ({f['unit']})" if f.get("unit") and f["unit"] != "number" and kind != "tick" else "")
            if fk == "text":
                big = f["code"] not in ("L06",)
                h = (26 if big else 9) * mm
                if kind != "text":  # N10 inside verify table — full width box
                    self.need(h + 6*mm)
                    self.c.setStrokeColor(LINE); self.c.rect(ML, self.y - h - 5*mm, W, h + 5*mm)
                    self.text(f["code"], ML + 1.5*mm, self.y - 4*mm, "DVB", 9, TEAL); self.text(label, ML + cw[0] + 1.5*mm, self.y - 4*mm, "DVB", 8.5)
                    self.field(f["code"], ML + cw[0], self.y - h - 4*mm, W - cw[0] - 1.5*mm, h - 1*mm, multiline=True); self.y -= h + 5*mm; continue
                self.need(h)
                self.c.setStrokeColor(LINE); self.c.rect(ML, self.y - h, W, h)
                self.text(f["code"], ML + 1.5*mm, self.y - 4.5*mm, "DVB", 9, TEAL)
                self.text(label, ML + cw[0] + 1.5*mm, self.y - 4.5*mm, "DVB", 8.5, maxw=cw[1] - 3*mm)
                self.field(f["code"], ML + cw[0] + cw[1], self.y - h + 0.8*mm, cw[2] - 0.8*mm, h - 1.6*mm, multiline=True)
                self.y -= h; continue
            lines = simpleSplit(label, "DV", 8.5, cw[1] - 3*mm); h = max(7.5*mm, (len(lines) * 10.5 + 8))
            self.need(h)
            self.c.setStrokeColor(LINE); self.c.rect(ML, self.y - h, W, h)
            self.text(f["code"], ML + 1.5*mm, self.y - h/2 - 1.2*mm, "DVB", 9.5, TEAL)
            self.text(label, ML + cw[0] + 1.5*mm, self.y - h/2 + (len(lines)-1)*5.2 - 1.2*mm, "DV", 8.5, maxw=cw[1] - 3*mm)
            x = ML + cw[0] + cw[1]; fh = h - 1.8*mm
            if kind == "year":
                for i, yr in enumerate(YEARS):
                    self.field(f"{f['code']}_{yr}", x + 1*mm, self.y - h + 0.9*mm, cw[2+i] - 2*mm, fh); x += cw[2+i]
            elif kind == "tick":
                self.text(f.get("help", ""), x + 1.5*mm, self.y - h/2 - 1*mm, "DV", 6.8, GREY, maxw=cw[2] - 3*mm); x += cw[2]
                s = 5 * mm; self.checkbox(f["code"], x + cw[3]/2 - s/2, self.y - h/2 - s/2, s)
            else:
                self.field(f["code"], x + 1*mm, self.y - h + 0.9*mm, cw[-1] - 2*mm, fh)
            self.y -= h
        self.hdr = None
    def build(self):
        c = self.c; isHod = self.ft == "HOD"; d = self.dept
        # header block
        top = PH - MT; x0 = ML
        if os.path.exists(LOGO):
            c.drawImage(LOGO, ML, top - 22*mm, width=22*mm, height=22*mm, preserveAspectRatio=True, mask="auto"); x0 = ML + 25*mm
        self.text(INST["name"], x0, top - 7*mm, "DVB", 15, NAVY)
        self.text(INST["parent"], x0, top - 12*mm, "DV", 8, GREY)
        self.text(f"{INST['office']} · {INST['committee']}", x0, top - 16*mm, "DV", 8, GREY)
        q = qr.QrCodeWidget(f"YMCRD|2|{self.ft}|{self.code}"); b = q.getBounds(); s = 22*mm
        dr = Drawing(s, s, transform=[s/(b[2]-b[0]), 0, 0, s/(b[3]-b[1]), 0, 0]); dr.add(q); renderPDF.draw(dr, c, PW - MR - s, top - s)
        self.y = top - 25*mm
        title = "HOD SELF-ASSESSMENT FORM" if isHod else "VISITING R&D TEAM ASSESSMENT FORM"
        c.setFillColor(NAVY); c.rect(ML, self.y - 8*mm, W, 8*mm, fill=1, stroke=0)
        c.setFillColor(white); c.setFont("DVB", 12.5); c.drawCentredString(PW/2, self.y - 5.6*mm, title)
        c.setFillColor(ORANGE); c.rect(ML, self.y - 13*mm, W, 5*mm, fill=1, stroke=0)
        c.setFillColor(NAVY); c.setFont("DV", 8); c.drawCentredString(PW/2, self.y - 11.6*mm, f"{INST['exercise']} · {INST['reference']}")
        self.y -= 20*mm
        self.text("Department:", ML, self.y, "DVB", 11.5)
        dx = ML + pdfmetrics.stringWidth("Department:", "DVB", 11.5) + 2.5*mm
        if d: self.text(d["name"], dx, self.y, "DVB", 11.5, TEAL); d["group"] != d["name"] and self.text(f"({d['group']})", dx + 2*mm + pdfmetrics.stringWidth(d["name"], "DVB", 11.5), self.y, "DV", 8, GREY)
        else: self.field("deptName", dx, self.y - 2*mm, 110*mm, 6.5*mm)
        self.y -= 5*mm
        meta = [("X01", "Form ID", self.fid), ("X02", "Completed by (HOD name)" if isHod else "Completed by (team convenor)", ""),
                ("X03", "Designation / role", ""), ("X04", "Date of completion" if isHod else "Date of visit", ""), ("X05", "Visiting team no.", "")]
        for code, l, v in meta:
            h = 7*mm; c.setStrokeColor(LINE); c.rect(ML, self.y - h, W, h)
            self.text(code, ML + 1.5*mm, self.y - 4.7*mm, "DVB", 9.5, TEAL); self.text(l, ML + 15.5*mm, self.y - 4.7*mm, "DVB", 8.5)
            self.field(code, ML + 72*mm, self.y - h + 0.8*mm, W - 73*mm, h - 1.6*mm, value=v, ro=bool(v)); self.y -= h
        self.y -= 4*mm; self.text("How to complete this form", ML, self.y, "DVB", 10, NAVY); self.y -= 4.5*mm
        for s in [f"Report figures for the calendar years {', '.join(map(str, YEARS))}, and keep the supporting documents ready.",
                  "Type in the boxes on screen, or print and write clearly in BLOCK CAPITALS / digits inside the boxes.",
                  "Do not alter the codes (A01, D01 …) or the Form ID / QR code. The portal uses them to read the form.",
                  "Leave unknown figures blank. Write 0 only for a true zero. Amounts are in ₹ lakh.",
                  "Upload the completed PDF, a scan or clear photos at the R&D portal (Upload forms)."]:
            n = self.text("•  " + s, ML + 2*mm, self.y, "DV", 8, maxw=W - 4*mm); self.y -= n * 10 + 1
        for sec in SCH["sections"]: self.section(sec)
        # signatures
        self.need(40*mm); self.y -= 4*mm
        self.text("Declaration and signatures", ML, self.y - 4*mm, "DVB", 11, NAVY); self.y -= 8*mm
        decl = ("I certify that the information given above is correct to the best of my knowledge and is supported by departmental records." if isHod
                else "We certify that the information above was reviewed with the department and verified against the documents produced (Section N).")
        n = self.text(decl, ML, self.y, "DV", 8.5, maxw=W); self.y -= n * 11 + 16*mm
        sigs = ["Head of Department (signature & seal)", "Date"] if isHod else ["Chairperson", "Convenor", "Member", "Member"]
        sw = W / len(sigs)
        for i, s in enumerate(sigs):
            c.setStrokeColor(NAVY); c.line(ML + i*sw + 3*mm, self.y, ML + (i+1)*sw - 3*mm, self.y)
            self.text(s, ML + i*sw + 3*mm, self.y - 4*mm, "DV", 7.5, GREY)
        self.footer(); c.save()

if __name__ == "__main__":
    n = 0
    for ft in ("HOD", "TEAM"):
        out = os.path.join(ROOT, "forms/pdf", ft); os.makedirs(out, exist_ok=True)
        for d in INST["departments"] + [None]:
            Form(os.path.join(out, f"YMCRD_{ft}_{d['code'] if d else 'BLANK'}.pdf"), d, ft).build(); n += 1
    print(n, "PDF forms written; logo", "embedded" if os.path.exists(LOGO) else "not found (text header)")
