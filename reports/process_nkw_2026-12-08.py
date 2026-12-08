#!/usr/bin/env python3
"""Weekly Negative Keyword Analysis — 2026-12-08 (data window: Dec 1–7, 2026).

Input : data/search-terms-2026-12-08.json  (per-client search terms, already
        de-duplicated across campaigns and filtered to clicks >= 1 OR spend >= $1)
Output: negative-keyword-report-2026-12-08.xlsx
"""
import json, os, re, sys
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
REPORT_DATE = "2026-12-08"
DATE_RANGE = "Dec 1–7, 2026"
DATA = json.load(open(os.path.join(HERE, "data", f"search-terms-{REPORT_DATE}.json")))

TAB_ORDER = ["ASRV", "Griffin", "Velo", "Sunrise", "TriActive", "LEARN", "Eurolog", "Spotlight",
             "CQC", "EcoPeaCo CA", "EcoPeaCo US", "GoGather", "RCM", "Ripco", "We Buy"]
DISPLAY = {"ASRV": "ASRV", "Griffin": "Griffin Funding", "Velo": "Velo Property Solutions",
           "Sunrise": "Sunrise Yacht Products", "TriActive": "TriActiveUSA", "LEARN": "LEARN Behavioral",
           "Eurolog": "Eurolog Packing Group", "Spotlight": "Spotlight.Vegas", "CQC": "Custom Quality Covers",
           "EcoPeaCo CA": "EcoPeaCo Canada", "EcoPeaCo US": "EcoPeaCo USA", "GoGather": "GoGather",
           "RCM": "Renewable Credit Management", "Ripco": "Ripco Products", "We Buy": "We Buy Exotics"}

# Accounts with nothing to analyse this week, and why.
NO_DATA = {
    "Velo": "No data returned — skipping (account 135-061-8133 is not connected in Windsor.ai)",
    "CQC": "No data returned — skipping (no impressions in the last 7 days; account is paused)",
    "RCM": "No data returned — skipping (no impressions in the last 7 days — check account status)",
}

# Estimated CPA used for the spend tests (zero-conversion spend at 1x-3x CPA -> Consider).
# Source: client CLAUDE.md target where one exists; observed CPA this week for Griffin and
# We Buy Exotics (no target on file and the $50 default is below a single click's cost there);
# otherwise the $50 default.
CPA = {"ASRV": 50, "Griffin": 1318, "Sunrise": 150, "TriActive": 150, "LEARN": 200, "Eurolog": 500,
       "Spotlight": 33.44, "EcoPeaCo CA": 50, "EcoPeaCo US": 50, "GoGather": 50, "Ripco": 50, "We Buy": 217}
CPA_SRC = {"ASRV": "$50 default (account is ROAS-managed)", "Griffin": "observed CPA this week (no target on file)",
           "Sunrise": "CLAUDE.md lead target", "TriActive": "CLAUDE.md upper target", "LEARN": "CLAUDE.md target",
           "Eurolog": "CLAUDE.md historic lead cost (low end)", "Spotlight": "CLAUDE.md benchmark CPA",
           "EcoPeaCo CA": "$50 default", "EcoPeaCo US": "$50 default", "GoGather": "$50 default",
           "Ripco": "$50 default", "We Buy": "observed CPA this week (no target on file)"}

BRAND = {
    "ASRV": r"asrv|aesthetic revolution|\b(arsv|asvr|asrb|avsr|arvs|rsva|rvsr|asru|arsrv|asr clothing|arv clothing|asv clothes|vsrl|as revival)\b",
    "Griffin": r"griffin|griffith funding",
    "LEARN": r"learn behavioral|little lea(f|ves)|sparks|total spectrum|behavioral concept",
    "Spotlight": r"spotlight",
    "TriActive": r"tri ?active",
    "Sunrise": r"sunrise",
    "Eurolog": r"eurolog|epgna|hybag|hyblanket|hypad|temcore",
    "EcoPeaCo CA": r"eco ?pea", "EcoPeaCo US": r"eco ?pea",
    "GoGather": r"go ?gather",
    "We Buy": r"we ?buy ?exotic",
    "Ripco": r"ripco",
}

E, C, K = "ELIMINATE", "CONSIDER", "COMPETITOR"
COMP_NOTE = " — review only; may be intentional conquesting"


def alt(names):
    return r"\b(" + "|".join(names) + r")\b"


# ───────────────────────────── per-client rules ─────────────────────────────
# Ordered (category, regex, reason). First match wins.
RULES = {}

RULES["ASRV"] = [
    (E, r"laptop backpack|i ?phone holder|phone holder|phone belt holder|knee protection|padded biking|can you wear a hat|^(running|shop|with shorts|front bag|currently running)$",
        "Not an apparel-purchase query for ASRV's range (accessory/informational/too generic)"),
    (C, r"asrv (sizing|phone number|clothing meaning|reviews)",
        "Brand + informational modifier — existing-customer/support intent rather than a new purchase"),
    (K, alt(["gym ?shark", "alphalete", "vuori", "bylt", "ten ?thousand", "rhone", "sweaty ?betty", "alo", "fabletics",
             "lululemon", "lulu", "nike", "jordan", "adidas", "adizero", "acg", "young ?la", "tlf", "legends apparel",
             "equinox", "rvca", "fila", "salomon", "kith", "new era", "59fifty", "9forty", "north face", "tumi",
             "louis vuitton", "yeti", "nobull", "pacsafe", "2xu", "zanerobe", "represent", "inaka", "gymreapers",
             "cbum", "raw clothing", "rawgear", "hvyd", "satisfy", "tracksmith", "bandit", "on cloud", "on running",
             "on clothing", "on weather", "on mens", "puma", "umbro", "under armou?r", "patagonia", "hurley",
             "reigning champ", "squatwolf", "aybl", "oner active", "set active", "free people", "abercrombie",
             "all saints", "fog essentials", "amiri", "melin", "malbon", "manors", "florence marine", "peak designs?",
             "rogue", "y ?3", "clot brand", "roots", "axxa", "dicks sporting", "costco", "sam'?s club", "rei",
             "sierra trading", "govx", "getsprints", "unrl", "2tall", "everyday better", "every day better",
             "demand greatness", "lyft", "gym wolf", "dead ?last", "weasie", "q36 5", "uvu", "orserio",
             "barbell apparel", "astoria activewear", "live fit", "vrst", "koru", "atlas apparel", "vaga clothing",
             "minted running", "soar", "econuvo", "haven athletic", "6 pack fitness", "raverunner", "kng",
             "805 hats", "gallo fino", "raskol", "activebyteal", "runyon", "terignota", "slunks", "cuts",
             "acta wear", "7 pacific", "stacking days", "go one more", "lone wolf", "sam sulek", "jay cutler",
             "david laid", "resilience clothing", "velocity workout", "wolves workout", "ascend gym", "csb workout",
             "soma hoodie", "vq tracksuit", "rlx", "dragon ball", "is aha selected"]),
        "Contains another apparel brand/retailer name" + COMP_NOTE),
    (C, r"^haus$", "Single ambiguous word — unclear what the searcher wanted"),
    (C, r"reddit|popular clothing brands gen z|joggers with loafers|gifts? for|guy gifts|fitness gifts",
        "Research/gift-browsing query — weaker purchase intent, review"),
    (C, r"\b(cycling shorts|bike shorts|biker shorts|biking shorts|swim trunks|board ?shorts|swim shorts|golf|tennis|climbing pants|lycra shorts)\b",
        "Adjacent sport category (cycling/swim/golf) — may not match ASRV's training range"),
]

GRIFFIN_COMP = ["freedom mortgage", "first carolina", "betterlife", "federal savings bank", "libutti", "mission loans",
    "smartfi", "tomo mortgage", "splitero", "oaktree funding", "churchill mortgage", "fortitude mortgage", "flyhomes",
    "loanguys", "usaa", "green tree lending", "lakeview mortgage", "aurora financial", "fidelity", "first security bank",
    "viking capital", "waterstone", "oceana bansemer", "continuity financing", "amerisave", "us bank", "harpoon capital",
    "neo home loans", "clear choice mortgage", "growth funding solutions", "coast to coast lending", "surepath",
    "ralo mortgage", "afc mortgage", "wells fargo", "equity trust company", "backflip", "creed mortgage", "hail funding",
    "gershman", "home american mortgage", "medallion bank", "manufactured nationwide", "morgan stanley",
    "united mortgage lending", "better mortgage", "wild cat lending", "united federal credit union",
    "citizens bank", "vanderbilt", "great plains mortgage", "chase bank", "flagstar", "haffner team",
    "first freedom bank", "supreme lending", "upright lending", "haven home equity", "magnolia bank", "harvey capital",
    "miller lending", "royal united", "midland mortgage", "bond street mortgage", "mortgage financial solutions",
    "maine mortgage solutions", "straight deal mortgage", "acg funding", "sbcs financial", "oxford mortgage",
    "digital lending innovation", "birchwood", "goldwater bank", "neighbors bank", "mortgage solutions financial",
    "first southwest bank", "ameritrust", "walleye lending", "navy federal", "easy street lending", "grand bank",
    "modern mortgage financial", "american eagle credit union", "brent nardecchia", "assurance mortgage", "alta loan",
    "west capital", "nbkc", "cmg mortgage", "mega capital", "home mortgage solutions inc", "lima financial",
    "team mortgage company", "specialty lending group", "red tower capital", "adaxa", "foundation mortgage",
    "cfg financial", "muletown", "triad financial", "independent bank", "rei capital", "cornerstone mortgage",
    "state exchange bank", "direct mortgage investors", "starburst lending", "evolution mortgage", "om mortgage",
    "servion", "lgi mortgage", "us mortgage corporation", "fairway", "absolute (home )?mortgage",
    "coastal mortgage company", "1st community mortgage", "cpc mortgage", "my community mortgage",
    "red white & blue lending", "fund com", "american liberty mortgage", "goodman mortgage", "vdt mortgage",
    "valor mortgage", "m ?&? ?t bank", "bmo", "alliance mortgage", "central lending", "lakeshore loan",
    "cherry creek mortgage", "planet (home lending|mortgage)", "smartly loans", "american mortgage service",
    "mecca mortgage", "21st mortgage", "capital mortgage", "contour mortgage", "general mortgage capital",
    "green leaf lending", "dhi mortgage", "habtex", "gmfs", "willow finance", "world acceptance", "quickcredit",
    "rocket mortgage", "quicken", "loan ?depot", "pennymac", "newrez", "crexi", "zillow"]

RULES["Griffin"] = [
    (C, r"griffin capital funding", "Similar-name different company (Griffin Capital Funding) — brand-adjacent, check match type"),
    (E, r"\bnaca\b|habitat homeowner|usda rural|trump new housing|first home buyer education|\bcdfi\b",
        "Low-income/assistance housing program query — not a Non-QM/DSCR borrower"),
    (E, r"for sale|homes? (with|for) (seller|owner)|owner financ|owner carry|seller financ(ed|ing) homes|rent to own|lease (option|purchase)|bond for deed|contract for deed|^(georgia|long island) investment properties$|multi family nyc|turnkey rental|houses for sale",
        "Property-listing / seller-finance search — looking for homes to buy, not a mortgage lender"),
    (E, r"housing market|real estate market|rise in foreclosures|landlords facing|real estate clubs|opportunity zone map|excel template|deal analyzer|property analyzer|financial calculator|cap rate|1031 exchange|investment trust|joint venture|^joint property$|^purchase contract$|proof of funds example|title company|protection insurance|debt restructuring|debt advisory|cash advance|^funding$|real estate or stock market|investor websites|best cities to buy|section 8|off market real estate|property deals|buy a house now or wait|rent to own is bad|how much land|land with no money|pay taxes on refinance|land banks|do i need a realtor|while selling mine|^international lenders$|overseas property|private investors for small business",
        "Informational / non-lending query — no mortgage-application intent"),
    (E, r"万|贷款", "Foreign-language query outside campaign targeting"),
    (E, r"business mortgage|for business use|mobile home park|cash out refinance for business|business purpose loans",
        "Commercial/business lending intent — Griffin does not offer commercial loans"),
    (K, alt(GRIFFIN_COMP), "Contains another lender/bank or platform name" + COMP_NOTE),
    (K, r"\breviews?\b|legit", "Reputation search for another lender" + COMP_NOTE),
    (C, r"halal", "Islamic-finance mortgage query — confirm Griffin has a matching product"),
    (C, r"mobile home|manufactured|modular", "Manufactured/mobile-home financing — confirm eligibility before keeping"),
    (C, r"\bfha\b|construction|home building loans|renovation loan|\bland\b|native american", "Adjacent loan product not in Griffin's core set (DSCR / bank statement / Non-QM / HELOC)"),
    (C, r"credit unions?|^community bank$|financial institutions|bank lenders near me", "Searcher appears to want a bank/credit union rather than a Non-QM lender"),
    (C, r"apartment loans|dscr business loan|private investors|property investors|realty investment|property investment company|real estate investing|home equity (sharing|investment)|shared equity|equity sharing",
        "Adjacent investor/equity-sharing query — unclear fit with Griffin's loan products"),
    (C, r"^(what|how|why|can|do|does|should|is)\b|\bwhat is\b|meaning|stands for|pros and cons|calculator|example|closing on a house process|income needed|payment$",
        "Informational 'what is / how to' modifier — early-research intent, review"),
    (C, r"guaranteed (approval|mortgage)|no income|without proof of income|no proof income|loan for no income", "Guaranteed-approval / no-income wording — likely low-quality lead"),
    (C, r"prestamo", "Spanish-language query — confirm landing page/sales coverage"),
    (C, r"\b(drc|dcrs|drcs|dsr|dsrc|dsct|drsc|drca|dstr|dcr|bscr)\b|^mortage$|private landers", "Misspelling of a core term — relevant, but check it is mapped to the right ad group"),
]

LEARN_COMP = ["ally (behavior|aba)", "hope ?bridge", "soar (autism|aba)", "steps behavioral", "all together autism",
    "brighter strides", "circle city aba", "verbal beginnings", "embark behavioral", "proud moments",
    "community autism services", "vcu autism", "action behavior", "compass fredericksburg", "golden steps",
    "above and beyond aba", "acorn ?health", "acorn therapy", "life strategies", "proven behavior solutions",
    "give a voice", "kinfolk aba", "compassionate aba", "believing is achieving", "beacon aba", "total care aba",
    "gifted futures", "logan center", "lighthouse", "kaleidoscope aba", "helping hands", "attain aba",
    "athena behavioral", "big dreamers", "key autism services", "grateful care", "dominion care",
    "behavioral connections", "perfect child aba", "cortica", "optimal beginnings", "roots to blooms", "team pbs",
    "gbc autism", "youth for tomorrow", "learning tree aba", "breakthru", "get set aba", "inspire behavioral",
    "beautiful minds", "aces aba", "family insight", "sos autism", "boston behavior learning", "majestic aba",
    "yellow bus aba", "children'?s national", "kennedy krieger", "centria", "lurie center", "magnet aba",
    "behavioral innovations", "bressler", "flywheel", "constellations aba", "autism reimagined", "b above",
    "blue gems", "answers now", "abi bedford", "achieve behavior alliance", "butterfly effects",
    "central mass clinical", "connection therapy", "abc kids therapy", "fresh start learning",
    "health services for children with special needs", "pediatric development(al)? center", "csaac",
    "boston children'?s hospital", "behavioral analysis center for autism", "pediatric associates",
    "autism speaks", "infant and toddler connection"]

RULES["LEARN"] = [
    (C, r"learn behavioral sharepoint", "Brand + 'sharepoint' — likely a team member looking for an internal resource, not a family seeking care"),
    (E, r"montessori|^parenting$|daycares? near me|head start|preschools columbia|^social services$|fairfax county social services|^disabled help$",
        "Family appears to be looking for general childcare, schooling or public services rather than ABA therapy"),
    (E, r"\baac\b|\bapp\b|stacking toys|games or toys|books for kids|gift card program|^add$|^child development$",
        "Searching for products, apps or general information rather than a therapy provider"),
    (E, r"babysitter|group homes", "Seeking respite/residential care, which is outside the ABA services LEARN provides"),
    (E, r"working with autistic children", "Likely career/training interest rather than a family seeking services"),
    (K, alt(LEARN_COMP), "Names another provider, hospital or organization" + COMP_NOTE),
    (C, r"speech (therapy|pathologist)|occupational therapy|music therapy|food therapy|family therapy|therapy for siblings",
        "Adjacent therapy type (speech/OT/other) — the family may still benefit from ABA, worth a human review"),
    (C, r"waiver|grant|\bdda\b|advocates|support groups?|parent support", "Funding or support-resource search — adjacent to care-seeking, review"),
    (C, r"what (is|does)|meaning|stand for|full form|how to discipline|como hacer|quiz|telefone|clínica",
        "Early-research or non-English query — family may be at the start of their journey; review landing-page fit"),
    (C, r"schools?|preschool|daycare|camps?\b|aba education center|autism learning center|special needs", "School/camp/daycare-style search — adjacent to center-based ABA, review"),
    (C, r"adhd|pediatrician|asd specialist|behaviorist|^aba$|^autism help$|autism programs", "Broad or adjacent query — intent to seek ABA services is unclear"),
]

RULES["Eurolog"] = [
    (E, r"foam insulation|insulation kit|home|house|diy|residential", "Building-insulation / DIY container-conversion intent — B2C, not export cargo protection"),
    (K, r"super ?dry|absorgel|clariant|container dri|minipax", "Competitor desiccant brand" + COMP_NOTE),
    (C, r"heating blanket|electric", "Powered heating blankets — adjacent to passive thermal blankets, likely not EPGNA's product"),
    (C, r"(container|conex|connex).*insulat|insulat.*(container|conex|connex)", "Container-insulation wording overlaps with container-home/DIY traffic — low volume, review before excluding"),
]
RULES["Sunrise"] = [
    (E, r"\bdiy\b|how to make", "DIY intent — not a buyer of custom-made nets"),
]
RULES["TriActive"] = [
    (C, r"outdoor fitness (center|facility)|exercise bars in park|exercise park$", "Looks like someone seeking a place to work out, not an equipment buyer"),
    (C, r"elliptical|sets for adults|patio|yard|for kids|diy", "Consumer/residential-leaning wording in a B2B/B2G account"),
    (C, r"outdoor fitness usa|outdoor fitness com", "Possibly navigational for another outdoor-fitness supplier — unclear"),
    (K, r"thrive 900|corocord|technogym|hags|helios", "Competitor product/brand" + COMP_NOTE),
]
RULES["Spotlight"] = [
    (E, r"\b(jobs?|careers?|hiring|salary|audition)\b", "Job-seeking query — no ticket-purchase intent"),
    (K, r"vegas ?\.? ?com\b|tix ?4|tix for tonight|ticketmaster|stubhub|groupon|viator|vivid ?seats|seatgeek|expedia|tripadvisor|travelzoo|klook|getyourguide|todaytix|best of vegas",
        "Competing ticket seller / marketplace" + COMP_NOTE),
    (C, r"seating chart|view from my seat", "Seating-chart lookup — often post-purchase research"),
    (C, r"\breviews?\b|^what is|^who is|dress code|how long is|age limit|\bcast\b", "Informational modifier — research rather than purchase intent"),
    (C, r"promo code|coupon|discount code", "Coupon-hunting modifier — may convert given discount positioning, but zero conversions this week"),
    (C, r"\bhotels?\b(?!.*show)|\bresort\b(?!.*show)", "Hotel/resort navigational query without clear show intent"),
    (C, r"^(las vegas|vegas|x country|shows near me)$", "Very broad/ambiguous query — unclear ticket intent"),
    (C, r"residency|concert", "Concert/residency query — confirm the act is in Spotlight's inventory"),
]
ECO = [
    (C, r"eco ?pea(co)? .*(discount|coupon|promo|reviews?)", "Brand + coupon/review modifier — existing-shopper research"),
    (E, r"\bcloth\b|reusable|prefold|gauze", "Reusable/cloth diaper intent — EcoPeaCo sells disposables"),
    (E, r"disinfecting|body wipes", "Non-baby wipes product"),
    (K, alt(["huggies", "royale?", "water ?wipes", "dyper", "dryper", "hello bello", "peejamas", "upairy", "honest",
             "coterie", "kiddicare", "pampers?", "rascals", "alvababy", "amore", "everylife", "judes", "esembly",
             "kirkland", "costco", "snuggle bugz", "kiddo", "cloud skin", "naty", "hoppi", "beaming baby",
             "millie moon", "lunapaca", "mushroom"]),
        "Contains another diaper/wipes brand or retailer" + COMP_NOTE),
    (E, r"^how many|^when (do|does|to)|\bvs\b|^diaper yellow$|^kids butt$|^change diapers$", "Informational / unrelated query — no purchase intent"),
    (C, r"youth|incontinence|older kids|pee pants", "Older-child/incontinence product intent — adjacent to baby diapers"),
    (C, r"potty training|training pants|underwear", "Potty-training product query — adjacent category"),
    (C, r"wholesale|bulk|preemie", "Bulk/wholesale or preemie sizing — confirm it is offered"),
    (C, r"[가-힣]", "Foreign-language query outside expected targeting"),
]
RULES["EcoPeaCo CA"] = ECO
RULES["EcoPeaCo US"] = ECO
RULES["GoGather"] = [
    (K, r"bishop mccann|brightspot|cvents?|cadmium|kenzler|encore|peerspace|fourwaves|shift alt|harris house|the mezz|gaylord",
        "Names another event company, platform or venue" + COMP_NOTE),
    (C, r"venues?|event center|conference cent(er|re)s?|auditorium|room rental", "Venue-search query — adjacent to event-management services, may be a venue shopper"),
    (C, r"event planner (conference|meetings)", "Looks like an event professional seeking industry conferences, not a client"),
]
RULES["Ripco"] = [
    (K, r"pineapple", "Competitor furniture brand" + COMP_NOTE),
    (C, r"size$", "Informational spec lookup — unclear buyer intent"),
]
RULES["We Buy"] = [
    (C, r"calle recodo|legit", "Brand/navigational or trust-check query — not wasted, but review match type"),
    (K, r"il+us+o|autohaus|auto haus|exotic (car )?trader|hagerty", "Names another dealer/marketplace" + COMP_NOTE),
    (E, r"vehicle price|aston martin sale|austin martin", "Car-buyer / price-research intent — client buys cars from sellers"),
    (C, r"dealers?( near me)?$|worth$|consignment|broker|privately", "Buyer-side, valuation or consignment/private-sale intent — may not be a ready seller"),
]


def categorize(client, r):
    st = r["search_term"].lower().strip()
    spend, conv = r["spend"], r["conversions"]
    cpa = CPA[client]
    is_brand = bool(re.search(BRAND[client], st))
    cat = reason = None
    for c, pat, why in RULES.get(client, []):
        if re.search(pat, st):
            cat, reason = c, why
            break
    # own-brand terms are never competitor terms
    if is_brand and cat == K:
        cat = reason = None
    # brand guard
    if is_brand and cat == E:
        cat, reason = C, reason + " (contains client brand — Consider at most)"
    # conversion guard
    if conv > 0:
        if cat == E:
            cat, reason = C, reason + f" (drove {conv:.1f} conv. — cannot be Eliminate; review intent)"
        elif cat == C:
            cat = reason = None          # converting + merely ambiguous → leave alone
    # spend tests for otherwise-unflagged, zero-conversion terms
    if cat is None and conv == 0 and spend >= cpa:
        mult = spend / cpa
        tag = "brand term — " if is_brand else ""
        if mult > 3:
            cat, reason = C, f"{tag}${spend:,.0f} spend ({mult:.1f}x est. CPA) with zero conversions; intent looks relevant so not Eliminate — review bids/match type"
        else:
            cat, reason = C, f"{tag}Zero conversions at ${spend:,.0f} ({mult:.1f}x est. CPA ${cpa:,.0f}) — low-conversion, moderate spend"
    elif cat == E and conv == 0 and spend > 3 * cpa:
        reason += f"; ${spend:,.0f} is >3x est. CPA with zero conversions"
    return cat, reason


FILL = {E: ("C00000", "FFFFFF"), C: ("FFD966", "000000"), K: ("ED7D31", "FFFFFF")}
ORDER = {E: 0, C: 1, K: 2}
HEAD = ["Category", "Search Term", "Matched Campaigns", "Impressions", "Clicks", "Spend", "Conversions", "Conv. Value", "Reason"]
WIDTHS = [14, 46, 48, 12, 9, 12, 13, 13, 90]


def write_sheet(ws, client, flagged, total):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(HEAD))
    ws["A1"] = f"{DISPLAY[client]} — Negative Keyword Report | Last 7 Days: {DATE_RANGE}"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].alignment = Alignment(horizontal="left")
    counts = {k: sum(1 for f in flagged if f["category"] == k) for k in (E, C, K)}
    rows = [("Total Search Terms Analyzed", total), ("Terms to Eliminate", counts[E]),
            ("Terms to Consider", counts[C]), ("Competitor Terms", counts[K])]
    for i, (m, v) in enumerate(rows):
        ws.cell(row=3 + i, column=1, value=m).font = Font(bold=True)
        ws.merge_cells(start_row=3 + i, start_column=1, end_row=3 + i, end_column=2)
        ws.cell(row=3 + i, column=3, value=v).alignment = Alignment(horizontal="left")
    note = NO_DATA.get(client)
    if note is None and client in CPA:
        note = f"Est. CPA used for spend tests: ${CPA[client]:,.2f} — {CPA_SRC[client]}."
        if client == "LEARN":
            note += " Flags describe search intent only and are written with care for the families behind these searches."
    if note:
        ws.cell(row=3, column=5, value=note).font = Font(italic=True, color="595959")
    for j, h in enumerate(HEAD, 1):
        c = ws.cell(row=8, column=j, value=h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color="404040")
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A9"
    if not flagged:
        ws.cell(row=9, column=1, value="No terms flagged this week.").font = Font(italic=True)
    flagged.sort(key=lambda f: (ORDER[f["category"]], -f["spend"]))
    for i, f in enumerate(flagged):
        row = 9 + i
        vals = [f["category"], f["search_term"], f["campaigns"], f["impressions"], f["clicks"],
                round(f["spend"], 2), round(f["conversions"], 2), round(f["conversion_value"], 2), f["reason"]]
        for j, v in enumerate(vals, 1):
            ws.cell(row=row, column=j, value=v)
        bg, fg = FILL[f["category"]]
        c = ws.cell(row=row, column=1)
        c.fill = PatternFill("solid", start_color=bg)
        c.font = Font(bold=True, color=fg)
        c.alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=4).number_format = "#,##0"
        ws.cell(row=row, column=5).number_format = "#,##0"
        ws.cell(row=row, column=6).number_format = '"$"#,##0.00'
        ws.cell(row=row, column=7).number_format = "0.0#"
        ws.cell(row=row, column=8).number_format = '"$"#,##0.00'
    for j, w in enumerate(WIDTHS, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    if flagged:
        ws.auto_filter.ref = f"A8:{get_column_letter(len(HEAD))}{8 + len(flagged)}"
    return counts


def main():
    wb = Workbook()
    wb.remove(wb.active)
    summary, all_flagged = {}, {}
    for client in TAB_ORDER:
        rows = [] if client in NO_DATA else DATA.get(client, [])
        flagged = []
        for r in rows:
            cat, reason = categorize(client, r)
            if cat:
                flagged.append({**r, "category": cat, "reason": reason})
        ws = wb.create_sheet(client)
        summary[client] = write_sheet(ws, client, flagged, len(rows))
        summary[client]["total"] = len(rows)
        all_flagged[client] = flagged
    out = os.path.join(HERE, f"negative-keyword-report-{REPORT_DATE}.xlsx")
    wb.save(out)
    if "--dump" in sys.argv:  # optional: write flagged rows as JSON to the path after --dump
        json.dump({"summary": summary, "flagged": all_flagged}, open(sys.argv[sys.argv.index("--dump") + 1], "w"))
    for c in TAB_ORDER:
        s = summary[c]
        print(f"{c:12s} total={s['total']:5d} E={s[E]:3d} C={s[C]:3d} K={s[K]:3d}")
    print("Saved", out)
    return all_flagged


if __name__ == "__main__":
    main()
