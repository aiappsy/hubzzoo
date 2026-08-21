import os
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

def set_cell_background(cell, hex_color):
    shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading_elm)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
    tcPr.append(tcMar)

def create_hubzzoo_business_plan_docx(filename):
    doc = Document()
    
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)
        
    navy = RGBColor(15, 23, 42)
    purple = RGBColor(147, 51, 234)
    dark_gray = RGBColor(51, 65, 85)
    emerald = RGBColor(16, 185, 129)
    
    # Title
    p_title = doc.add_paragraph()
    r_title = p_title.add_run("FORRETNINGSPLAN")
    r_title.bold = True
    r_title.font.size = Pt(26)
    r_title.font.color.rgb = navy
    p_title.paragraph_format.space_after = Pt(2)

    p_sub = doc.add_paragraph()
    r_sub = p_sub.add_run("Hubzzoo — The Unified AI App & SaaS Marketplace Ecosystem")
    r_sub.bold = True
    r_sub.font.size = Pt(15)
    r_sub.font.color.rgb = purple
    p_sub.paragraph_format.space_after = Pt(14)
    
    # Metadata Table
    meta_table = doc.add_table(rows=4, cols=2)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_data = [
        ("Dokumentversjon:", "1.0 (Offisiell lanseringsplan)"),
        ("Selskap:", "Hubzzoo / aiappsy"),
        ("Forfatter / Eier:", "Pål Alexander Juritzen"),
        ("Dato:", "August 2026")
    ]
    for i, (k, v) in enumerate(meta_data):
        row = meta_table.rows[i]
        c1, c2 = row.cells[0], row.cells[1]
        c1.text = k
        c2.text = v
        c1.paragraphs[0].runs[0].bold = True
        c1.paragraphs[0].runs[0].font.size = Pt(9.5)
        c2.paragraphs[0].runs[0].font.size = Pt(9.5)
        set_cell_background(c1, "F1F5F9")
        set_cell_background(c2, "F8FAFC")
        set_cell_margins(c1, top=60, bottom=60, left=100, right=100)
        set_cell_margins(c2, top=60, bottom=60, left=100, right=100)
        c1.width = Inches(2.0)
        c2.width = Inches(4.5)
    
    doc.add_paragraph().paragraph_format.space_after = Pt(8)
    
    def add_h1(text):
        h = doc.add_paragraph()
        r = h.add_run(text)
        r.bold = True
        r.font.size = Pt(16)
        r.font.color.rgb = navy
        h.paragraph_format.space_before = Pt(16)
        h.paragraph_format.space_after = Pt(6)
        return h

    def add_h2(text):
        h = doc.add_paragraph()
        r = h.add_run(text)
        r.bold = True
        r.font.size = Pt(12.5)
        r.font.color.rgb = purple
        h.paragraph_format.space_before = Pt(10)
        h.paragraph_format.space_after = Pt(4)
        return h

    def add_body(text, bold=False):
        p = doc.add_paragraph()
        r = p.add_run(text)
        r.bold = bold
        r.font.size = Pt(10.5)
        r.font.color.rgb = dark_gray
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.15
        return p

    def add_bullet(text, bold_prefix=""):
        p = doc.add_paragraph(style='List Bullet')
        if bold_prefix:
            r1 = p.add_run(bold_prefix)
            r1.bold = True
            r1.font.size = Pt(10)
            r1.font.color.rgb = navy
        r2 = p.add_run(text)
        r2.font.size = Pt(10)
        r2.font.color.rgb = dark_gray
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.15

    # 1. Executive Summary
    add_h1("1. Sammendrag (Executive Summary)")
    add_body("Hubzzoo er en komplett, neste-generasjons markedsplass og samleplattform for AI-applikasjoner, nettleserutvidelser, automatiseringsverktøy og moderne SaaS-tjenester.")
    add_body("Plattformen kobler skapere, bedrifter og utviklere med de mest effektive AI-verktøyene i markedet, og tilbyr integrert abonnementsstyring, verifiserte rabatter og 1-klikks integrasjon via en sentral skyportal.")

    add_h2("1.1 Visjon & Hovedmålsetting")
    add_bullet(" Etablere 40 000 månedlige aktive brukere og 500+ kuraterte AI-verktøy i katalogen.", "År 1:")
    add_bullet(" Nå 150 000 aktive brukere og bli den foretrukne markedsplassen for uavhengige AI-utviklere.", "År 2:")
    add_bullet(" Skalere til 500 000 brukere med en årlig omsetning (ARR) på over $3,1 millioner og 94 % driftsmargin.", "År 3:")

    # 2. Markedsanalyse
    add_h1("2. Markedsanalyse & Mulighetsrom")
    add_body("Med over 15 000 nye AI-verktøy lansert årlig, sliter forbrukere og bedrifter med 'AI fatigue' – det er umulig å vite hvilke verktøy som faktisk fungerer, og hvilke som er overpriset.")
    add_h2("2.1 Hubzzoos Løsning:")
    add_bullet(" Hubzzoo tester, vurderer og kuraterer kun de 10 % beste AI-verktøyene i hver kategori.", "Kuratering fremfor støy:")
    add_bullet(" Sømløs integrasjon med SubSentry og SaaS Coupon Spy for automatiske rabatter og overvåking.", "Integrert Økosystem:")
    add_bullet(" AI-utviklere betaler for premium oppføring for å nå et kjøpeklart publikum på sekunder.", "Direkte Distribusjon for Utviklere:")

    # 3. Inntektsmodell
    add_h1("3. Inntektsmodell & Monetiseringsstrategi")
    
    t_rev = doc.add_table(rows=5, cols=3)
    t_rev.alignment = WD_TABLE_ALIGNMENT.CENTER
    rev_headers = ["Inntektskilde", "Beskrivelse", "Gjennomsnittlig Inntekt"]
    for j, h_text in enumerate(rev_headers):
        c = t_rev.rows[0].cells[j]
        c.text = h_text
        c.paragraphs[0].runs[0].bold = True
        c.paragraphs[0].runs[0].font.color.rgb = navy
        c.paragraphs[0].runs[0].font.size = Pt(9.5)
        set_cell_background(c, "E2E8F0")
        set_cell_margins(c, top=80, bottom=80, left=120, right=120)
        
    rev_rows = [
        ("1. 'Featured Listing' for AI-verktøy", "Utviklere betaler månedlig for topplassering i kategorier og nyhetsbrev.", "$299 – $1 490 / mnd per tool"),
        ("2. High-Ticket Affiliate Provisjon", "Provisjonsdeling på alle AI-kjøp og registreringer via markedsplassen.", "25 % – 50 % revshare"),
        ("3. Hubzzoo All-Access Pass (PRO)", "Samlet tilgang til eksklusive AI-modeller, API-kvoter og VIP-avtaler.", "$9.99 / mnd eller $89 / år"),
        ("4. B2B Bedriftspakker", "Bedrifter kjøper skreddersydde AI-verktøypakker for sine ansatte.", "$49 / mnd per organisasjon")
    ]
    for i, (k1, k2, k3) in enumerate(rev_rows):
        row = t_rev.rows[i+1]
        for idx, val in enumerate([k1, k2, k3]):
            cell = row.cells[idx]
            cell.text = val
            cell.paragraphs[0].runs[0].font.size = Pt(9)
            if idx == 0: cell.paragraphs[0].runs[0].bold = True
            if idx == 2: 
                cell.paragraphs[0].runs[0].bold = True
                cell.paragraphs[0].runs[0].font.color.rgb = purple
            set_cell_background(cell, "FFFFFF" if i%2==0 else "F8FAFC")
            set_cell_margins(cell, top=60, bottom=60, left=100, right=100)

    # 4. Finansielle Projeksjoner (Tabell)
    add_h1("4. Finansielle Projeksjoner (3 År)")
    
    t_fin = doc.add_table(rows=8, cols=4)
    t_fin.alignment = WD_TABLE_ALIGNMENT.CENTER
    fin_headers = ["Nøkkeltall / Metrikk", "År 1", "År 2", "År 3"]
    for j, h_text in enumerate(fin_headers):
        c = t_fin.rows[0].cells[j]
        c.text = h_text
        c.paragraphs[0].runs[0].bold = True
        c.paragraphs[0].runs[0].font.color.rgb = navy
        c.paragraphs[0].runs[0].font.size = Pt(9.5)
        set_cell_background(c, "E2E8F0")
        set_cell_margins(c, top=80, bottom=80, left=120, right=120)

    fin_rows = [
        ("Månedlige Aktive Besøkende (MAU)", "40 000", "150 000", "500 000"),
        ("Betalende AI-oppføringer (Listing)", "85 verktøy", "320 verktøy", "950 verktøy"),
        ("Listing-inntekter (SaaS Sponsors)", "$64 000", "$310 000", "$1 150 000"),
        ("Affiliate & Markedsplass-salg", "$52 000", "$280 000", "$1 280 000"),
        ("Hubzzoo PRO Medlemskap", "$18 000", "$145 000", "$690 000"),
        ("Totale Bruttoinntekter", "$134 000", "$735 000", "$3 120 000"),
        ("Netto Driftsresultat (EBITDA)", "$124 500", "$688 000", "$2 980 000")
    ]
    for i, row_data in enumerate(fin_rows):
        row = t_fin.rows[i+1]
        for idx, val in enumerate(row_data):
            cell = row.cells[idx]
            cell.text = val
            cell.paragraphs[0].runs[0].font.size = Pt(9)
            if idx == 0: cell.paragraphs[0].runs[0].bold = True
            if idx > 0 and i in [5, 6]: 
                cell.paragraphs[0].runs[0].bold = True
                cell.paragraphs[0].runs[0].font.color.rgb = purple if i==5 else emerald
            set_cell_background(cell, "FFFFFF" if i%2==0 else "F8FAFC")
            set_cell_margins(cell, top=60, bottom=60, left=100, right=100)

    doc.save(filename)
    print(f"Created: {filename}")

def create_hubzzoo_sales_listing_docx(filename):
    doc = Document()
    
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)
        
    navy = RGBColor(15, 23, 42)
    purple = RGBColor(147, 51, 234)
    emerald = RGBColor(16, 185, 129)
    dark_gray = RGBColor(51, 65, 85)

    # Title
    p_title = doc.add_paragraph()
    r_title = p_title.add_run("SALGSPROSPEKT & ANNONSE")
    r_title.bold = True
    r_title.font.size = Pt(24)
    r_title.font.color.rgb = navy
    p_title.paragraph_format.space_after = Pt(2)

    p_sub = doc.add_paragraph()
    r_sub = p_sub.add_run("Hubzzoo — AI App & SaaS Hub [Nøkkelferdig Digital Markedsplass]")
    r_sub.bold = True
    r_sub.font.size = Pt(14)
    r_sub.font.color.rgb = purple
    p_sub.paragraph_format.space_after = Pt(14)

    def add_h1(text):
        h = doc.add_paragraph()
        r = h.add_run(text)
        r.bold = True
        r.font.size = Pt(15)
        r.font.color.rgb = navy
        h.paragraph_format.space_before = Pt(14)
        h.paragraph_format.space_after = Pt(4)
        return h

    def add_body(text, bold=False):
        p = doc.add_paragraph()
        r = p.add_run(text)
        r.bold = bold
        r.font.size = Pt(10.5)
        r.font.color.rgb = dark_gray
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.15
        return p

    def add_bullet(text, bold_prefix=""):
        p = doc.add_paragraph(style='List Bullet')
        if bold_prefix:
            r1 = p.add_run(bold_prefix)
            r1.bold = True
            r1.font.size = Pt(10)
            r1.font.color.rgb = navy
        r2 = p.add_run(text)
        r2.font.size = Pt(10)
        r2.font.color.rgb = dark_gray
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.15

    add_body("Er du på utkikk etter å eie en toppmoderne, sentral markedsplass og økosystem for AI-apper, nettleserutvidelser og SaaS-abonnementer?")
    add_body("Nå er Hubzzoo til salgs som en komplett, nøkkelferdig (turnkey) digital virksomhet. Hubzzoo samler de heteste AI- og produktivitetsverktøyene i en felles skyportal med integrert provisjonsmotor, utvikler-oppføring (paid listings) og medlemskapsportal.")

    # Pricing Box Table
    add_h1("Finansielle Betingelser & Prissetting")
    
    t_price = doc.add_table(rows=3, cols=3)
    t_price.alignment = WD_TABLE_ALIGNMENT.CENTER
    p_headers = ["Element", "Anbefalt Pris", "Hva Kjøper Får"]
    for j, h_text in enumerate(p_headers):
        c = t_price.rows[0].cells[j]
        c.text = h_text
        c.paragraphs[0].runs[0].bold = True
        c.paragraphs[0].runs[0].font.color.rgb = navy
        c.paragraphs[0].runs[0].font.size = Pt(9.5)
        set_cell_background(c, "E2E8F0")
        set_cell_margins(c, top=80, bottom=80, left=120, right=120)

    p_rows = [
        ("1. Kjøpesum for Virksomheten (Engangsbeløp)", "kr 95 000,- NOK\n($9 500 USD)", "100 % full eiendomsrett til Hubzzoo markedsplattform, Next.js portal, AI-katalog, affiliate-motor, medlemskapsløsning og 3-års forretningsplan."),
        ("2. Månedlig Drifts- & Supportavtale (SLA)", "kr 3 490,- / mnd\n($340 USD/mnd)", "Google Cloud Run hosting, databaseovervåking, oppdatering av AI-katalogen, teknisk feilretting og prioritert support.")
    ]
    for i, row_data in enumerate(p_rows):
        row = t_price.rows[i+1]
        for idx, val in enumerate(row_data):
            cell = row.cells[idx]
            cell.text = val
            cell.paragraphs[0].runs[0].font.size = Pt(9)
            if idx == 0: cell.paragraphs[0].runs[0].bold = True
            if idx == 1: 
                cell.paragraphs[0].runs[0].bold = True
                cell.paragraphs[0].runs[0].font.color.rgb = purple if i==0 else emerald
            set_cell_background(cell, "FFFFFF" if i%2==0 else "F8FAFC")
            set_cell_margins(cell, top=60, bottom=60, left=100, right=100)

    add_h1("Hva Følger Med i Kjøpet (100 % Full Eiendomsrett):")
    add_bullet(" Komplett Next.js 14 markedsportal med kuratert AI-database, kategorier, søkemotor og vurderingssystem.", "1. Hubzzoo Cloud Portal:")
    add_bullet(" Automatisk system hvor AI-utviklere kan søke om oppføring og betale for 'Featured Deal'-plassering.", "2. B2B Developer Listing Engine:")
    add_bullet(" Full integrasjon med PartnerStack, Impact.com og ShareASale for 25–50 % provisjon på alle verktøy.", "3. Affiliate & Provisjonsmotor:")
    add_bullet(" Full 3-års forretningsplan, Go-To-Market plan og finansielle modeller.", "4. Dokumentasjon & Forretningsplan:")

    add_h1("Kontakt & Overdragelse:")
    add_bullet(" Signering av kjøpekontrakt og overdragelsesavtale.", "1. Avtale:")
    add_bullet(" Overføring av GitHub-kildekode, tilganger og domener.", "2. Overføring:")
    add_bullet(" 1-til-1 digital onboarding (1 time) for full innføring i systemet.", "3. Onboarding:")
    add_body("\nKontakt for demo og oversendelse av fullt prospekt:\nE-post: paljuritzen@gmail.com | GitHub: github.com/aiappsy/hubzzoo", bold=True)

    doc.save(filename)
    print(f"Created: {filename}")

if __name__ == "__main__":
    out_dir = r"C:\Users\paul\.gemini\antigravity\scratch\hubzzoo"
    os.makedirs(out_dir, exist_ok=True)
    bp_path = os.path.join(out_dir, "Forretningsplan_Hubzzoo.docx")
    sales_path = os.path.join(out_dir, "Salgsannonse_Hubzzoo.docx")
    
    create_hubzzoo_business_plan_docx(bp_path)
    create_hubzzoo_sales_listing_docx(sales_path)
