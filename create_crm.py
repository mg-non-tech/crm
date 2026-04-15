from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
from openpyxl.utils import get_column_letter

wb = Workbook()
wb.remove(wb.active)  # remove default sheet

# ── Sheet definitions ──────────────────────────────────────────────────────────
sheets_config = [
    ("Dashboard - Martin", "FF8802C9"),
    ("Dashboard - Dana",   "FF8802C9"),
    ("Firmy",              "FF0870F7"),
    ("Kontakty",           "FF0870F7"),
    ("Členství",           "FF2E7D32"),
    ("Dealy",              "FF2E7D32"),
    ("Target List",        "FFD32F2F"),
    ("Úkoly",              "FF757575"),
    ("Eventy",             "FFEF6C00"),
    ("Event Checklist",    "FFEF6C00"),
    ("Event Timeline",     "FFEF6C00"),
]

sheets = {}
for name, color in sheets_config:
    ws = wb.create_sheet(name)
    ws.sheet_properties.tabColor = color
    sheets[name] = ws

# ── Global style objects ───────────────────────────────────────────────────────
HEADER_FILL   = PatternFill(fill_type="solid", fgColor="1A1A2E")
HEADER_FONT   = Font(name="Arial", size=9, bold=True, color="FFFFFF")
ALT_FILL      = PatternFill(fill_type="solid", fgColor="F8F4FF")
THIN_SIDE     = Side(style="thin", color="DDDDDD")
THIN_BORDER   = Border(left=THIN_SIDE, right=THIN_SIDE,
                       top=THIN_SIDE,  bottom=THIN_SIDE)
CENTER_ALIGN  = Alignment(vertical="center")


def apply_header(ws, headers):
    for col, text in enumerate(headers, 1):
        c = ws.cell(row=1, column=col, value=text)
        c.fill      = HEADER_FILL
        c.font      = HEADER_FONT
        c.border    = THIN_BORDER
        c.alignment = Alignment(vertical="center")


def apply_rows(ws, rows, start=2):
    for r, row in enumerate(rows, start):
        for col, val in enumerate(row, 1):
            c = ws.cell(row=r, column=col, value=val)
            if r % 2 == 0:
                c.fill = ALT_FILL
            c.border    = THIN_BORDER
            c.alignment = CENTER_ALIGN


def set_widths(ws, widths):
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w


def freeze(ws):
    ws.freeze_panes = "A2"


# ═══════════════════════════════════════════════════════════════════════════════
# FIRMY
# ═══════════════════════════════════════════════════════════════════════════════
ws = sheets["Firmy"]
freeze(ws)
apply_header(ws, [
    "Company ID", "Název firmy", "Segment", "Web", "LinkedIn URL",
    "Vztah k ČIP", "Owner", "Poznámky", "Počet kontaktů",
    "Aktivní dealy", "Je člen?", "Poslední aktivita",
])
set_widths(ws, [10, 25, 15, 25, 25, 18, 12, 30, 14, 13, 10, 16])
apply_rows(ws, [
    ["CO-001", "Škoda Auto",   "Korporát", "skoda-auto.com",  "linkedin.com/company/skoda-auto",   "Partner",          "Martin",   "Klíčový partner MF 2026",      "", "", "", ""],
    ["CO-002", "Productboard", "Startup",  "productboard.com","linkedin.com/company/productboard",  "Člen",             "Dana",     "SaaS, product management",     "", "", "", ""],
    ["CO-003", "ČSOB",         "Korporát", "csob.cz",         "linkedin.com/company/csob",          "Sponzor",          "Martin",   "Finanční sektor",              "", "", "", ""],
    ["CO-004", "Resistant AI", "Startup",  "resistant.ai",    "linkedin.com/company/resistant-ai",  "Člen",             "Veronika", "AI/ML fintech startup",        "", "", "", ""],
    ["CO-005", "Médiář",       "Média",    "mediar.cz",       "linkedin.com/company/mediar",        "Mediální partner", "Dana",     "Mediální partner akcí",        "", "", "", ""],
])

# ═══════════════════════════════════════════════════════════════════════════════
# KONTAKTY
# ═══════════════════════════════════════════════════════════════════════════════
ws = sheets["Kontakty"]
freeze(ws)
apply_header(ws, [
    "Contact ID", "Jméno", "Příjmení", "Firma", "Company ID",
    "Role / Pozice", "Email", "Telefon", "LinkedIn URL",
    "Typ kontaktu", "Je člen?", "Owner", "Eventy",
    "Poslední kontakt", "Kdo kontaktoval",
    "Poznámky / Kontext", "LinkedIn poznámky",
])
set_widths(ws, [10, 14, 14, 20, 12, 22, 28, 14, 28, 20, 10, 12, 25, 14, 16, 35, 30])
apply_rows(ws, [
    ["CT-001", "Jan",      "Novák",       "Škoda Auto",   "CO-001", "Head of Innovation",          "jan.novak@skoda.cz",        "+420 731 000 001", "linkedin.com/in/jannovak",          "Partnership kontakt", "Ne",  "Martin",   "Manufacturing Forum 2026",        "01.04.2026", "Martin",   "Klíčový rozhodovatel pro MF partnerství",                "Aktivní na LI, sdílí obsah o automotive inovacích"],
    ["CT-002", "Petra",    "Svobodová",   "Productboard", "CO-002", "CEO",                         "petra@productboard.com",    "+420 731 000 002", "linkedin.com/in/petrasvo",          "Člen",                "Ano", "Dana",     "Inno Lab AI, Inno Mixer",         "10.04.2026", "Dana",     "Zakladatelka, velmi aktivní ve startup komunitě",        ""],
    ["CT-003", "Tomáš",    "Kovář",       "ČSOB",         "CO-003", "Innovation Manager",          "tomas.kovar@csob.cz",       "+420 731 000 003", "linkedin.com/in/tomaskovar",        "Partnership kontakt", "Ne",  "Martin",   "DFA 2026, Manufacturing Forum 2026","28.03.2026", "Martin",   "Rozhoduje o sponzoringu, potřebuje schválení od nadřízeného",""],
    ["CT-004", "Eva",      "Marková",     "Resistant AI", "CO-004", "Founder & CTO",               "eva@resistant.ai",          "+420 731 000 004", "linkedin.com/in/evamarkova",        "Speaker",             "Ano", "Veronika", "Inno Lab AI",                      "05.04.2026", "Veronika", "Skvělá speakerka, téma AI fraud detection",              ""],
    ["CT-005", "Ondřej",   "Beneš",       "Médiář",       "CO-005", "Šéfredaktor",                 "ondrej@mediar.cz",          "+420 731 000 005", "linkedin.com/in/ondrejbenes",       "Partnership kontakt", "Ne",  "Dana",     "Inno Mixer Q1 2026",               "02.04.2026", "Dana",     "Mediální spolupráce, zájem o co-branding",               ""],
    ["CT-006", "Lucie",    "Horáková",    "Škoda Auto",   "CO-001", "Digital Transformation Lead", "lucie.horakova@skoda.cz",   "+420 731 000 006", "linkedin.com/in/luciehorakova",     "VIP",                 "Ne",  "Martin",   "Manufacturing Forum 2026",        "25.03.2026", "Martin",   "Sekundární kontakt u Škody, technický profil",           ""],
    ["CT-007", "Michal",   "Dvořák",      "Productboard", "CO-002", "Head of Partnerships",        "michal@productboard.com",   "+420 731 000 007", "linkedin.com/in/michaldvorak",      "Partnership kontakt", "Ne",  "Dana",     "Inno Lab HR",                      "08.04.2026", "Dana",     "Koordinuje partnerské aktivity",                         ""],
    ["CT-008", "Karolína", "Procházková", "Resistant AI", "CO-004", "Marketing Lead",              "karolina@resistant.ai",     "+420 731 000 008", "linkedin.com/in/karolinaprochazka","Kombinace",           "Ano", "Veronika", "Inno Lab AI, DFA 2026",            "01.04.2026", "Veronika", "Zajímá se o DFA nominaci",                               ""],
])

# ═══════════════════════════════════════════════════════════════════════════════
# ČLENSTVÍ
# ═══════════════════════════════════════════════════════════════════════════════
ws = sheets["Členství"]
freeze(ws)
apply_header(ws, [
    "Membership ID", "Firma", "Company ID", "Typ členství", "Status",
    "Datum od", "Datum do", "Cena (CZK)", "Zaplaceno?", "Datum platby",
    "Kontaktní osoba", "Email", "Telefon",
    "Popis firmy", "Co hledají", "Témata zájmu",
    "Dní do expirace", "Poznámky",
])
set_widths(ws, [13, 20, 12, 15, 12, 12, 12, 14, 12, 13, 22, 26, 14, 35, 35, 30, 15, 30])
apply_rows(ws, [
    ["MB-001", "Productboard", "CO-002", "Startup", "Aktivní", "01.01.2026", "31.12.2026", 25000, "Ano", "15.01.2026", "Petra Svobodová", "petra@productboard.com", "+420 731 000 002",
     "SaaS platforma pro product management",
     "Matchmaking s korporáty, expozice na akcích",
     "AI, Product, SaaS, HR tech", "", ""],
    ["MB-002", "Resistant AI", "CO-004", "Startup", "Aktivní", "01.03.2026", "28.02.2027", 25000, "Ne",  "",           "Eva Marková",     "eva@resistant.ai",        "+420 731 000 004",
     "AI platforma pro detekci podvodů ve finančním sektoru",
     "Speaker příležitosti, propojení s bankami",
     "AI, Fintech, Cybersecurity", "", "Faktura odeslána 1.3., čeká na úhradu"],
])

# ═══════════════════════════════════════════════════════════════════════════════
# DEALY
# ═══════════════════════════════════════════════════════════════════════════════
ws = sheets["Dealy"]
freeze(ws)
apply_header(ws, [
    "Deal ID", "Název dealu", "Company ID", "Firma", "Primární kontakt",
    "Event", "Typ", "Status", "Hodnota (CZK)", "Pravděpodobnost (%)",
    "Weighted value", "Owner", "Datum vytvoření", "Last Contact Date",
    "Kdo kontaktoval naposledy", "Next Action", "Next Action Datum",
    "Historie / Poznámky", "Důvod Lost", "Dní bez aktivity",
])
set_widths(ws, [10, 30, 12, 20, 22, 25, 16, 18, 16, 18, 16, 12, 14, 16, 20, 30, 16, 40, 25, 16])
apply_rows(ws, [
    ["DL-001", "Škoda Auto – MF 2026 Partner",          "CO-001", "Škoda Auto",   "Jan Novák",       "Manufacturing Forum 2026", "Partner",          "📄 Nabídka",      150000, 70,  "", "Martin",   "15.02.2026", "01.04.2026", "Martin",   "Follow-up na nabídku, čeká na interní schválení",  "20.04.2026", "15.2 úvodní call, 1.3 zaslána nabídka, 1.4 follow-up", "",                     ""],
    ["DL-002", "ČSOB – DFA 2026 Sponzor",               "CO-003", "ČSOB",         "Tomáš Kovář",     "DFA 2026",                 "Sponzor",          "💬 Jednání",      200000, 50,  "", "Martin",   "01.03.2026", "28.03.2026", "Martin",   "Připravit tailored nabídku s VIP místy",            "18.04.2026", "Zájem potvrzen, čeká na konkrétní podmínky",           "",                     ""],
    ["DL-003", "Productboard – Inno Lab AI Speaker",    "CO-002", "Productboard", "Petra Svobodová", "Inno Lab AI",              "Speaker",          "✅ Podpis",            0, 100, "", "Dana",     "01.03.2026", "10.04.2026", "Dana",     "Potvrdit téma přednášky a technické požadavky",    "22.04.2026", "Domluveno, smlouva podepsána 5.4.",                    "",                     ""],
    ["DL-004", "Médiář – Inno Mixer Mediální partner",  "CO-005", "Médiář",       "Ondřej Beneš",    "Inno Mixer Q1 2026",       "Mediální partner", "💰 Closed Won",        0, 100, "", "Dana",     "10.01.2026", "02.04.2026", "Dana",     "Zaslat post-event report",                         "30.04.2026", "Spolupráce proběhla skvěle, zájem o další akce",      "",                     ""],
    ["DL-005", "Resistant AI – Inno Lab AI Speaker",    "CO-004", "Resistant AI", "Eva Marková",     "Inno Lab AI",              "Speaker",          "📞 První kontakt",     0, 60,  "", "Veronika", "20.03.2026", "05.04.2026", "Veronika", "Zaslat brief o eventu a očekáváních",              "16.04.2026", "První kontakt 20.3, zájem potvrzen",                  "",                     ""],
    ["DL-006", "TechCorp – MF 2026 Partner",            "CO-001", "Škoda Auto",   "Jan Novák",       "Manufacturing Forum 2026", "Partner",          "❌ Closed Lost",  100000, 0,   "", "Martin",   "01.01.2026", "15.02.2026", "Martin",   "",                                                 "",           "Budget frozen pro 2026",                              "Interní budget freeze", ""],
])

# ═══════════════════════════════════════════════════════════════════════════════
# TARGET LIST
# ═══════════════════════════════════════════════════════════════════════════════
ws = sheets["Target List"]
freeze(ws)
apply_header(ws, [
    "Target ID", "Název firmy", "Segment", "Web", "LinkedIn URL",
    "Kontaktní osoba", "Email kontaktu", "Relevantní pro člena/partnera",
    "Téma / Důvod relevance", "Vhodné eventy", "Status oslovení",
    "Osloven kým", "Datum oslovení", "Výsledek / Poznámky",
    "Priorita", "Přidat do CRM?",
])
set_widths(ws, [10, 22, 14, 22, 24, 20, 26, 28, 30, 22, 16, 14, 14, 30, 12, 14])
apply_rows(ws, [
    ["TG-001", "Komerční banka",  "Korporát", "kb.cz",          "linkedin.com/company/komercni-banka",  "", "", "Resistant AI",     "Potenciální zákazník pro AI fraud detection",    "Inno Lab AI",          "Neosloven", "",       "",           "",                                                "🔴 Vysoká", "Zatím ne"],
    ["TG-002", "GoodData",        "Startup",  "gooddata.com",   "linkedin.com/company/gooddata",        "", "", "Productboard",     "SaaS partner, podobné ICP",                      "Inno Mixer",           "Neosloven", "",       "",           "",                                                "🟡 Střední", "Zatím ne"],
    ["TG-003", "Česká spořitelna","Korporát", "csas.cz",        "linkedin.com/company/ceska-sporitelna","", "", "Resistant AI",     "Velký potenciál pro fintech AI řešení",          "Manufacturing Forum",  "Osloven",   "Martin", "01.03.2026", "Zatím bez odpovědi",                              "🔴 Vysoká", "Zatím ne"],
    ["TG-004", "Avast",           "Korporát", "avast.com",      "linkedin.com/company/avast",           "", "", "Všichni členové",  "Cybersec lídr, skvělý pro Inno Lab Cybersec",   "Inno Lab Cybersec",    "Reagoval",  "Dana",   "20.03.2026", "Zájem o spolupráci, čeká na konkrétní nabídku",   "🔴 Vysoká", "Ano"],
    ["TG-005", "Livesport",       "Startup",  "livesport.eu",   "linkedin.com/company/livesport",       "", "", "Productboard",     "Tech-driven, zajímavý pro product komunitu",     "Inno Lab AI",          "Neosloven", "",       "",           "",                                                "🟢 Nízká",  "Zatím ne"],
])

# ═══════════════════════════════════════════════════════════════════════════════
# ÚKOLY
# ═══════════════════════════════════════════════════════════════════════════════
ws = sheets["Úkoly"]
freeze(ws)
apply_header(ws, [
    "Task ID", "Popis úkolu", "Deal ID", "Event ID", "Contact ID",
    "Firma / Kontext", "Owner", "Priorita", "Deadline", "Status",
    "Poznámky", "Vytvořeno",
])
set_widths(ws, [10, 35, 10, 10, 12, 22, 12, 12, 12, 14, 30, 12])
apply_rows(ws, [
    ["TK-001", "Follow-up email – Škoda Auto nabídka MF 2026", "DL-001", "EV-001", "CT-001", "Škoda Auto",  "Martin",   "🔴 Vysoká", "20.04.2026", "Open", "Čeká na interní schválení", "10.04.2026"],
    ["TK-002", "Připravit tailored nabídku pro ČSOB",          "DL-002", "",       "CT-003", "ČSOB",        "Martin",   "🔴 Vysoká", "10.04.2026", "Open", "Zahrnout VIP místa a branding", "05.04.2026"],
    ["TK-003", "Potvrdit téma Productboard přednášky",         "DL-003", "",       "CT-002", "Productboard","Dana",     "🟡 Střední","22.04.2026", "Open", "Potřeba slide deck briefing",   "12.04.2026"],
    ["TK-004", "Zaslat brief Resistant AI – Inno Lab AI",      "DL-005", "",       "CT-004", "Resistant AI","Veronika", "🟡 Střední","16.04.2026", "Open", "",                              "13.04.2026"],
    ["TK-005", "Aktualizovat databázi po Inno Mixer",          "",       "",       "",       "Interní",     "Dana",     "🟢 Nízká",  "05.04.2026", "Open", "Doplnit nové kontakty",         "20.03.2026"],
])

# ═══════════════════════════════════════════════════════════════════════════════
# EVENTY
# ═══════════════════════════════════════════════════════════════════════════════
ws = sheets["Eventy"]
freeze(ws)
apply_header(ws, [
    "Event ID", "Název eventu", "Typ", "Datum", "Místo",
    "Téma / Popis", "Status", "Owner",
    "Počet partnerů", "Počet speakerů", "Celková hodnota",
    "Poznámky", "Checklist ref",
])
set_widths(ws, [10, 28, 20, 12, 22, 35, 14, 12, 14, 15, 16, 30, 14])
apply_rows(ws, [
    ["EV-001", "Manufacturing Forum 2026", "Manufacturing Forum", "15.10.2026", "Prague Congress Centre", "Budoucnost výroby v digitální éře",      "Potvrzený", "Martin",   "", "", "", "Vlajková loď 2026",      ""],
    ["EV-002", "Digital Future Awards 2025","DFA",                "18.03.2025", "ČSOB SHQ Praha",         "Digitální hrdinové Česka",                "Proběhl",   "Dana",     "", "", "", "Rekordní ročník",        ""],
    ["EV-003", "Digital Future Awards 2026","DFA",                "01.01.2026", "TBD",                    "",                                        "Plánovaný", "Dana",     "", "", "", "Datum TBD",              ""],
    ["EV-004", "Inno Lab AI",              "Inno Lab",            "22.05.2026", "Praha – TBD",            "AI v byznysu: od pilotů k produkci",      "Potvrzený", "Veronika", "", "", "", "Confirmed speakers TBD", ""],
    ["EV-005", "Inno Lab HR",              "Inno Lab",            "18.06.2026", "Praha – TBD",            "HR tech a budoucnost práce",               "Plánovaný", "Dana",     "", "", "", "",                       ""],
    ["EV-006", "Inno Lab Cybersec",        "Inno Lab",            "10.09.2026", "Praha – TBD",            "Kybernetická bezpečnost v praxi",          "Plánovaný", "Martin",   "", "", "", "",                       ""],
    ["EV-007", "Inno Lab Cloud",           "Inno Lab",            "05.11.2026", "Praha – TBD",            "Cloud strategie pro enterprise",           "Plánovaný", "Veronika", "", "", "", "",                       ""],
    ["EV-008", "Inno Mixer Q1 2026",       "Inno Mixer",          "25.03.2026", "Praha – Impact Hub",     "Networking + startup showcase",            "Proběhl",   "Dana",     "", "", "", "Proběhlo úspěšně",       ""],
])

# ── Save ───────────────────────────────────────────────────────────────────────
out = "/home/user/crm/CIP_CRM_v1.xlsx"
wb.save(out)
print(f"Saved: {out}")
