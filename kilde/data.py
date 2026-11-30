"""Første datasett for veikartet, transkribert fra skissen. Bygger veikart.xlsx og data.json."""
import json, sys
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

OMRADER = ["Formidling", "Datafangst", "Statistikker på DAPLA", "DAPLA", "Styring og støtte"]
HORISONTER = ["2026", "2027", "Etter 2027"]
STATUS = ["Planlagt", "Pågår", "Ferdig"]

R = [
 # Formidling
 ("Formidling","2026","Nytt grensesnitt Statistikkbanken","Møte brukerbehov"),
 ("Formidling","2026","Statistikkregisteret på Dapla","Register over statistikker og publiseringer"),
 ("Formidling","2026","Nytt søk på ssb.no","Bedre søkeopplevelse"),
 ("Formidling","2026","Nytt designsystem","Innføring av DigDir sitt designsystem i SSB"),
 ("Formidling","2026","Lage PX-filer","Lage PX-filer til Statistikkbanken"),
 ("Formidling","2027","FHI i Microdata.no","FHI publiserer helsedata for forskning gjennom microdata.no"),
 ("Formidling","2027","Støtte for skylagring i Statistikkbanken","Lagre nødvendig data og metadata for banken i Dapla"),
 ("Formidling","2027","SSB for KI","SSBs tjenester er tilrettelagt for bruk av KI-modeller"),
 ("Formidling","Etter 2027","Visuell Statistikkbank",""),
 ("Formidling","Etter 2027","Mitt Norge",""),
 ("Formidling","Etter 2027","Publisering av PX-filer i Statistikkbanken",""),
 ("Formidling","Etter 2027","Dapla & Microdata",""),
 ("Formidling","Etter 2027","Statistikkbanken som nasjonal felleskomponent",""),
 ("Formidling","Etter 2027","Felles metadata",""),
 ("Formidling","Etter 2027","SSB-assistenten",""),
 # Datafangst
 ("Datafangst","2026","Etablering av AORD på Dapla","Mottak, tilrettelegging og lagring av data fra AORD på Dapla"),
 ("Datafangst","2026","Kilde- og utvalgsdokumentasjon","Metadata om innsamlinger"),
 ("Datafangst","2026","Datainnsamling","Initiering, overvåking, purring, tvangsmulkt, innkvittering og lagring i kildebøtte"),
 ("Datafangst","2026","Innsamlingsmetode","Metode/instrument for å sette opp og utføre datainnsamling"),
 ("Datafangst","2027","Respondentregister","Personer og enheter som skal avgi data"),
 ("Datafangst","2027","Etablering av Grunnboka på Dapla","Datafangst Kartverket, strukturering og deling"),
 ("Datafangst","2027","Prosessdata-innsamling","Samles og lagres"),
 ("Datafangst","Etter 2027","Matrikkelen på Dapla",""),
 ("Datafangst","Etter 2027","BoF på Dapla",""),
 # Statistikker på DAPLA
 ("Statistikker på DAPLA","2026","Statistikker 2026","Statistikker ferdigstilt i 2026"),
 ("Statistikker på DAPLA","2027","Statistikker 2027","Statistikker ferdigstilt i 2027"),
 ("Statistikker på DAPLA","Etter 2027","Statistikker 2028 eller senere",""),
 ("Statistikker på DAPLA","Etter 2027","Forskningsproduktene",""),
 # DAPLA
 ("DAPLA","2026","Informasjonssikkerhet – plattform","Backup, teamstruktur, tilgang, pseudo, logging"),
 ("DAPLA","2026","Automatisere","Skedulering og hendelser"),
 ("DAPLA","2026","Metadata","Datakatalog og videreutvikling av tjenester"),
 ("DAPLA","2026","KI-verktøy","Kodeassistanse"),
 ("DAPLA","2026","Editering","Klargjøre"),
 ("DAPLA","2027","Prosess- og kvalitetsdata","Beskrivelser og indikatorer"),
 ("DAPLA","2027","Analyse","Funksjoner som benyttes for å tolke og forklare analysegrunnlaget"),
 ("DAPLA","2027","Tidsserier","Rammeverk"),
 ("DAPLA","2027","GIS-verktøy","Behandling og analyse av geografiske data med kode"),
 ("DAPLA","2027","Klassifikasjoner og kodelister","Backend og KLASS-administrasjon"),
 # Styring og støtte
 ("Styring og støtte","2027","Statistikkprogrammet 2027",""),
 ("Styring og støtte","2027","Plan for avslutning og opprydding etter avslutning","Retningslinjer og sjekklister"),
 ("Styring og støtte","2026","Plan for nedstenging av bakkesystem","Planlegge for å styre nedstengingen av bakkesystemene"),
 ("Styring og støtte","2026","Analyse og utredning av komplekse statistikker","Utarbeide planer for komplekse statistikkprodukter"),
 ("Styring og støtte","2026","Nødvendig kompetanse i statistikkteam","Sikre nødvendig kompetanse for ulike målgrupper"),
 ("Styring og støtte","2026","Statistiske metoder","Metodebibliotek"),
 ("Styring og støtte","2026","Informasjonssikkerhet – prosess","Pseudonymisering, logging og sårbarheter"),
 ("Styring og støtte","Etter 2027","Statistikkprogrammet 2028–2031",""),
 ("Styring og støtte","Etter 2027","Styre overgang",""),
 ("Styring og støtte","Etter 2027","Styre nedstenging av bakkesystem",""),
 ("Styring og støtte","Etter 2027","FinOps",""),
]

COLS = ["ID","Område","Tidshorisont","Tittel","Beskrivelse","Status","Ansvarlig","Lenke","X","Y","Sist endret"]
today = date.today().isoformat()
POS = {'Nytt grensesnitt Statistikkbanken': (47, 48), 'Statistikkregisteret på Dapla': (66, 122), 'Nytt søk på ssb.no': (53, 218), 'Nytt designsystem': (76, 291), 'Lage PX-filer': (57, 350), 'FHI i Microdata.no': (342, 54), 'Støtte for skylagring i Statistikkbanken': (499, 152), 'SSB for KI': (339, 240), 'Visuell Statistikkbank': (720, 47), 'Mitt Norge': (929, 68), 'Publisering av PX-filer i Statistikkbanken': (1057, 76), 'Dapla & Microdata': (776, 105), 'Statistikkbanken som nasjonal felleskomponent': (956, 126), 'Felles metadata': (778, 172), 'SSB-assistenten': (813, 208), 'Etablering av AORD på Dapla': (124, 454), 'Kilde- og utvalgsdokumentasjon': (61, 541), 'Datainnsamling': (125, 604), 'Innsamlingsmetode': (50, 701), 'Respondentregister': (436, 386), 'Etablering av Grunnboka på Dapla': (655, 320), 'Prosessdata-innsamling': (533, 460), 'Matrikkelen på Dapla': (968, 253), 'BoF på Dapla': (1121, 268), 'Statistikker 2026': (480, 710), 'Statistikker 2027': (797, 537), 'Statistikker 2028 eller senere': (1238, 306), 'Forskningsproduktene': (1360, 246), 'Informasjonssikkerhet – plattform': (858, 767), 'Automatisere': (725, 858), 'Metadata': (810, 910), 'KI-verktøy': (963, 870), 'Editering': (1060, 945), 'Prosess- og kvalitetsdata': (1225, 483), 'Analyse': (1131, 552), 'Tidsserier': (1035, 606), 'GIS-verktøy': (975, 672), 'Klassifikasjoner og kodelister': (1196, 623), 'Statistikkprogrammet 2027': (1435, 610), 'Plan for avslutning og opprydding etter avslutning': (1395, 700), 'Plan for nedstenging av bakkesystem': (1290, 815), 'Analyse og utredning av komplekse statistikker': (1545, 860), 'Nødvendig kompetanse i statistikkteam': (1217, 912), 'Statistiske metoder': (1462, 948), 'Informasjonssikkerhet – prosess': (1645, 945), 'Statistikkprogrammet 2028–2031': (1655, 262), 'Styre overgang': (1679, 370), 'Styre nedstenging av bakkesystem': (1545, 450), 'FinOps': (1738, 455)}
items = [dict(zip(COLS, [f"V-{i+1:03d}", o, h, t, b, "Planlagt", "", "", POS[t][0], POS[t][1], today]))
         for i, (o, h, t, b) in enumerate(R)]

out = sys.argv[1]
json.dump(items, open(f"{out}/data.json", "w"), ensure_ascii=False)

wb = Workbook()
ws = wb.active; ws.title = "Veikart"
F = "Arial"
head_fill = PatternFill("solid", fgColor="24444B")
thin = Side(style="thin", color="D5E1E2")
ws.append(COLS)
for c in ws[1]:
    c.font = Font(name=F, bold=True, color="FFFFFF"); c.fill = head_fill
    c.alignment = Alignment(vertical="center")
for it in items:
    ws.append([it[c] for c in COLS])
widths = [9, 22, 13, 40, 60, 11, 18, 32, 7, 7, 12]
for i, w in enumerate(widths):
    ws.column_dimensions[chr(65+i)].width = w
for row in ws.iter_rows(min_row=2):
    for c in row:
        c.font = Font(name=F); c.border = Border(bottom=thin)
        c.alignment = Alignment(vertical="top", wrap_text=(c.column_letter in "DE"))
ws.freeze_panes = "B2"
ws.auto_filter.ref = f"A1:K{len(items)+1}"
ws.row_dimensions[1].height = 22

lv = wb.create_sheet("Verdilister")
lv.append(["Område", "Tidshorisont", "Status"])
for i in range(max(len(OMRADER), len(HORISONTER), len(STATUS))):
    lv.append([OMRADER[i] if i < len(OMRADER) else None,
               HORISONTER[i] if i < len(HORISONTER) else None,
               STATUS[i] if i < len(STATUS) else None])
for c in lv[1]:
    c.font = Font(name=F, bold=True, color="FFFFFF"); c.fill = head_fill
for row in lv.iter_rows(min_row=2):
    for c in row: c.font = Font(name=F)
for col in "ABC": lv.column_dimensions[col].width = 24

N = 500
for rng, src in [(f"B2:B{N}", f"=Verdilister!$A$2:$A${len(OMRADER)+1}"),
                 (f"C2:C{N}", f"=Verdilister!$B$2:$B${len(HORISONTER)+1}"),
                 (f"F2:F{N}", f"=Verdilister!$C$2:$C${len(STATUS)+1}")]:
    dv = DataValidation(type="list", formula1=src, allow_blank=True,
                        showErrorMessage=True, errorTitle="Ugyldig verdi",
                        error="Velg en verdi fra listen (se arket Verdilister).")
    ws.add_data_validation(dv); dv.add(rng)

g = wb.create_sheet("Veiledning")
rows = [
 ("Veikart for utvikling i SSB – datasett", True),
 ("", False),
 ("Hver rad i arket Veikart er én pin i solstrålen.", False),
 ("Område og Tidshorisont plasserer pinen i riktig felt. Bruk verdiene i nedtrekkslistene (arket Verdilister).", False),
 ("Tittel vises i fet skrift ved pinen. Beskrivelse vises under (kort er best – én til to linjer).", False),
 ("Status: Planlagt = åpen pin, Pågår = pin med prikk, Ferdig = fylt pin.", False),
 ("X og Y er koordinater i tegneflaten (1845 × 1030, origo øverst til venstre). La dem stå tomme, så plasserer appen pinen automatisk.", False),
 ("Når du drar en pin i appen og laster ned Excel, fylles X og Y inn. Slett verdiene for å be om ny automatisk plassering.", False),
 ("ID må være unik. Nye rader kan få neste ledige nummer (V-050, V-051 …).", False),
 ("", False),
 ("Eksempel på en utfylt rad:", True),
 ("V-050 | DAPLA | 2027 | Ny tjeneste for X | Kort beskrivelse | Planlagt | Team Y | https://… | (tom) | (tom) | 2026-12-01", False),
]
for txt, b in rows:
    g.append([txt]); g.cell(g.max_row, 1).font = Font(name=F, bold=b, size=13 if g.max_row == 1 else 11)
g.column_dimensions["A"].width = 120
wb.save(f"{out}/veikart.xlsx")
print(len(items), "rader")
