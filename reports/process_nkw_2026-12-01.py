#!/usr/bin/env python3
"""Weekly Negative Keyword Analysis - 2026-12-01 (data window Nov 24-30, 2026).

Input: agg.json = per-account search terms already aggregated across campaigns and
threshold-filtered (clicks >= 1 OR spend >= $1), produced from Windsor.ai pulls.
Small accounts whose Windsor results came back inline are embedded below.
"""
import json, re, sys
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

AGG = sys.argv[1]
OUT = sys.argv[2]
DATE_RANGE = "Nov 24–30, 2026"
E, C, K = "ELIMINATE", "CONSIDER", "COMPETITOR"

def T(term, camps, imp, clk, spend, conv=0, val=0):
    return {"term": term, "camps": camps if isinstance(camps, list) else [camps],
            "imp": imp, "clk": clk, "spend": spend, "conv": conv, "val": val}

# ---------------- inline accounts (threshold-passing rows only) ----------------
EP, EM = "BFD_NB_Products", "BFD_NB_Products _MC _Test"
INLINE = {
"Eurolog": [T("tote liners",EP,3,1,4.14), T("thermal pallet covers",[EP,EM],7,1,4.62),
  T("connex insulation",EP,1,1,1.94), T("conex insulation panels",EM,8,2,9.15),
  T("shipping container insulation panels",EM,2,1,3.26), T("decadent bags for moisture",EM,2,1,6.5203),
  T("insulate shipping container",EM,2,1,5.70), T("container insulation liner",EP,2,1,2.06)],
"Sunrise": [T(t,"SMM_NBS_Catamaran",i,c,s) for t,i,c,s in [
  ("multihull nets",5,3,7.35),("catamaran trampoline replacement",1,1,7.1721),("catamaran trampolines",4,1,1.88),
  ("catamaran trampoline mesh",2,1,2.9),("trampoline for catamaran",3,1,3.03),("catamaran netting",4,1,3.4),
  ("multihullnets",1,1,0.07)]],
"TriActive": [T(t,"SMM_NBS_Primary_KWs",i,c,s,cv) for t,i,c,s,cv in [
  ("adult outdoor gym",3,1,1.26,0),("best outdoor gym equipment",4,1,2.92,0),
  ("best weatherproof outdoor gym equipment",10,2,2.7757,0),("outdoor exercise equipment for elderly",2,1,2.73,0),
  ("outdoor fitness equipment",34,1,1.2875,0),("outdoor fitness equipment manufacturers",2,2,15.85,0),
  ("outdoor gym",31,1,2.55,0),("outdoor gym equipment",118,8,15.0237,0),("outdoor gym equipment for sale",2,1,1.91,0),
  ("outdoor multi gym",3,1,1.8503,0),("outside workout equipment",8,2,5.98,0),("park exercise equipment",18,1,7.9851,0),
  ("weatherproof outdoor gym equipment",18,2,3.5557,0),("park workout equipment",4,1,15.7,1),
  ("calisthenic outdoor gym",4,1,1.57,0),("garden training equipment",1,1,1.1,0)]] +
  [T(t,"SMM_BS_TriActiveUSA",i,c,s,cv) for t,i,c,s,cv in [("triactive",14,2,3.93,0),("triactive usa",10,6,6.36,1),("tri active",6,3,5.55,0)]],
"Ripco": [T("detention furniture","RipCo Products",2,1,2.48), T("jail bunk beds for sale","RipCo Products",2,1,3.22),
  T("behavioral health bed","RipCo Products",2,1,4.71)],
"We Buy": (
  [T(t,"SMM_BS_We_Buy_Exotics",i,c,s,cv,v) for t,i,c,s,cv,v in [
   ("we buy exotics",158,41,627.54,2,1000),("we buy exotics 1040 calle recodo san clemente ca 92673",18,3,41.01,0,0),
   ("is we buy exotics legit",12,1,26.99,0,0),("we buy exotic cars",4,2,59.38,0,0),("we buy exotics reviews",19,4,66.94,0,0),
   ("webuyexotics",21,8,77.05,0,0),("webuyexotics com",6,2,21.32,0,0),("we buy exotics llc",6,2,25.31,0,0)]] +
  [T(t,"SMM_NBS_Exotic_Cars",i,c,s,cv,v) for t,i,c,s,cv,v in [
   ("exotic car buyers",8,3,149.32,0,0),("sell exotic cars",6,4,226.41,1,200),("sell my supercar",2,1,67.8846,0,0),
   ("sports car buyers",2,1,41.14,1,300),("911 buyers",43,2,78.07,0,0),("best place to sell a used porsche",2,1,66.0422,0,0),
   ("best place to sell porsche",4,2,137.58,0,0),("porsche consignment",5,3,25.7787,0,0),("sell my porsche",57,5,335.31,1,1000),
   ("sell my porsche 911",23,4,191.15,0,0),("sell my porsche online",10,2,109.93,0,0),("sell porsche",17,1,69.99,1,800),
   ("porsche sell",11,2,31.64,0,0),("how much are mclarens worth",3,1,5.1,0,0),("sell my g wagon",4,1,68.45,0,0),
   ("sell my bentley",7,1,69.77,0,0),("sell my bentley continental gt",2,1,69.34,0,0),("sell my porsche 911 turbo",2,1,67.88,1,900),
   ("where can i sell my porsche",4,1,67.83,0,0),("sell rolls royce",2,1,59.29,0,0),("price aston martin",4,1,2.6075,0,0),
   ("sell my aston martin",6,1,66.35,0,0),("sell my ferrari",4,1,47.36,0,0),("cars austin martin",2,1,4.3,0,0),
   ("who buys exotic cars",4,1,27.08,0,0),("porsche sell my car",2,1,67.74,0,0),("where to sell a porsche",2,1,67.99,0,0),
   ("who can buy a rolls royce",2,1,68.53,0,0),("aston martin sale price",2,1,7.26,0,0),("sell your sports car",10,1,67,0,0),
   ("how to sell a lamborghini",6,1,49.17,0,0),("where can i sell my lamborghini",3,1,49.65,0,0),
   ("best way to sell a porsche",6,1,52.69,0,0),("porsche buyer",4,1,69.46,0,0),("how to sell expensive cars",6,1,30.16,0,0),
   ("ferrari f40 sell",2,1,30.16,0,0),("lamborghini gallardo sell",2,1,12.75,0,0),("buy my porsche 911",2,1,68.08,1,700),
   ("aston martin cars prices",2,1,2.24,0,0),("sell my mercedes amg",2,2,134.86,0,0),("sell my austin healey",2,1,9.98,0,0),
   ("sell my sports car",2,1,48.39,0,0),("sell porsche cayenne",3,1,68.34,0,0),("high end car buyers",3,1,68.17,0,0)]] +
  [T(t,"SMM_NBS_Exotic_Cars_Low tCPA",i,c,s) for t,i,c,s in [
   ("luxury car buyers near me",4,1,23.83),("exotic cars dealer",2,1,2.65),("exotic dealers",2,1,73.2),
   ("supercar dealers near me",1,1,1.66),("best way to sell luxury car",2,1,13.06)]] +
  [T(t,"SMM_NBS_Competitors",i,c,s,cv,v) for t,i,c,s,cv,v in [
   ("illusso",30,2,9.62,0,0),("ilusso",327,32,297.2261,2,2000),("ilusso cars",110,10,140.5962,0,0),("ilusso palm beach",35,1,8.79,0,0),
   ("ilussooc",11,1,4.99,0,0),("illuso",46,6,50.3439,0,0),("ilusso scottsdale",36,2,22.9408,0,0),("exotic car trader",268,5,45.4571,0,0),
   ("j & s autohaus",22,2,13.2051,0,0),("j&s autohaus",163,8,33.5572,0,0),("j&s autohaus group",31,3,25.65,0,0),
   ("illusso cars",18,1,8.24,0,0),("ilusso exotic cars",9,1,7.83,0,0),("j&j autohaus new jersey",2,1,3.65,0,0),("j&s auto",10,1,7.67,0,0),
   ("j and s autohaus",51,10,43.7758,0,0),("jns auto haus",5,2,20.09,0,0),("jsautohaus",26,2,8.2143,0,0),("lusso car",2,1,11.62,0,0),
   ("illusso palm beach",9,1,5.69,0,0),("i lusso",4,1,12.36,0,0),("ilusso com",1,1,11.98,0,0),("j s auto haus",1,1,5.89,0,0)]]),
}

# ---------------- rule engine ----------------
def rx(p): return re.compile(p, re.I)
CONQ = "Competitor brand term — review only; may be intentional conquesting."

def classify(term, a, rules, brand=None, mod_lo=None, mod_hi=None, mod_note=""):
    cat = reason = None
    for pat, c, r in rules:
        if pat.search(term):
            if r.startswith("Hotel/venue") and a["conv"] > 0: continue
            cat, reason = c, r; break
    isbrand = bool(brand and brand.search(term))
    if cat == E and isbrand:
        cat, reason = C, "Contains client brand — " + reason[0].lower() + reason[1:] + " Review match type rather than excluding."
    if cat == K and isbrand:
        cat, reason = None, None
    if cat == E and a["conv"] > 0:
        cat, reason = C, "Drove a conversion this week, but intent looks misaligned: " + reason[0].lower() + reason[1:]
    if cat is None and not isbrand and mod_lo and a["conv"] == 0 and a["spend"] >= mod_lo:
        band = "above 3x" if (mod_hi and a["spend"] > mod_hi) else "1x–3x"
        cat = C
        reason = "On-target term but $%.0f spend with zero conversions (%s CPA benchmark). %s" % (a["spend"], band, mod_note)
    return cat, reason

RULES = {}; CFG = {}

# ---- ASRV ----
asrv_comp = (r"ten thousand|vuori|gym ?shark|\bhaus\b|darc sport|dead ?last|vanquish|\bbandit\b|young ?la\b|gymreapers|gym reaper|"
 r"\balo\b|legends|golden era|rhone|equinox|recgen|culto|minted new york|skins compression|janji|h&m|boxraw|rose running|"
 r"\bon performance|\brepresent\b|sugoi|mirrorless|lskd|aur apparel|jordan|weylyn|ryker|under armou?r|kit and ace|lululemon|"
 r"bamboo ave|oner active|aesene|247 running|project rock|\bnike\b|reigning champ|\buvu\b|patencials|bucked up|malbon|"
 r"everyday better|roark|currently running|dyfne|ebc running|hylete|velisense|new era|dicks sporting|vsrl|adidas|\bpuma\b|"
 r"fabletics|nobull|born primitive|tracksmith|\bbylt\b|true classic|public rec|alphalete|raw gear|fear of god|carhartt|"
 r"patagonia|arc'?teryx|north face|\bhoka\b|\bbrooks\b|asics|salomon|2xu|satisfy running|buffbunny|cole buxton")
RULES["ASRV"] = [
 (rx(r"asmr|\blogo\b|\bjobs?\b|careers?|salary|hiring|wallpaper|\bpng\b|\bfont\b"), E, "No purchase intent (logo/ASMR/job-type query) — unrelated to buying activewear."),
 (rx(r"asrv.*(amazon|discount|promo|coupon|code|size chart|stores?|customer service|stand for|reddit|reviews?|returns?|wiki|login)|"
     r"(amazon|discount|promo|coupon|reddit|reviews?).*asrv"), C, "Brand + non-buyer/third-party modifier (coupon, Amazon, support, sizing) — review whether paid clicks are needed here."),
 (rx(asrv_comp), K, CONQ),
 (rx(r"^(?!.*(asrv|workout|gym|running|cloth|streetwear|athlet|jogger|short|hoodie|jacket)).*(black friday|cyber monday)"), C, "Generic deal-seeker query with no apparel/product intent."),
 (rx(r"gifts? for|tactical|reddit"), C, "Adjacent category / non-product modifier — may not be a buyer of technical activewear."),
]
CFG["ASRV"] = dict(brand=rx(r"\basrv\b|arsv|asvr|asrw|asrcv|asdrv|\bvsrv\b|asr clothing|as revival|ars clothing|rsrv clothing"),
 mod_lo=50, mod_hi=150, mod_note="No target CPA (ROAS account) so $50 default used; conversion data lags — re-check before acting.")

# ---- Spotlight ----
hotels = (r"excalibur|mgm grand|luxor|flamingo|rio|harrah'?s|planet hollywood|treasure island|stratosphere|the strat|wynn|bellagio|"
 r"caesars palace|mandalay bay|new york new york|horseshoe|west ?gate|sahara|paris|venetian|palazzo|aria|cosmopolitan|mirage|"
 r"tropicana|linq|bally'?s|resorts world|circa|cesar")
RULES["Spotlight"] = [
 (rx(r"vegas ?\.?com\b|tix ?4|tix4|groupon|ticketmaster|stubhub|vivid ?seats|seatgeek|viator|trip ?advisor|expedia|costco|travelzoo|"
     r"klook|get ?your ?guide|\baxs\b|goldstar|todaytix|best ?of ?vegas|ticketsatwork|undercover tourist|tiqets|gametime"), K,
  "Competing ticket seller/marketplace term — review only; may be intentional conquesting."),
 (rx(r"\bjobs?\b|careers?|hiring|audition|salary|reddit|restaurants?|buffet|lyrics|youtube|netflix|\bcast\b|wiki|parking|"
     r"weather|strip club|gentlemen'?s club|escort"), E, "No ticket-purchase intent (dining, research, jobs or unrelated venue query)."),
 (rx(r"seating chart|view from my seat"), C, "Seating-chart lookup — informational; may be pre-purchase research or an existing ticket holder."),
 (rx(r"^(detail|identify|recommend|suggest|outline|explain|list|compare|summarize)\b"), C, "Long AI-style informational prompt — unclear purchase intent."),
 (rx(r"^(the )?(%s)( hotel| casino| resort| and casino)*( in)?( las)?( vegas)?( hotel| casino| nevada| nv)?$" % hotels), C,
  "Hotel/venue name only — may be room or property navigation rather than show-ticket intent."),
 (rx(r"\btour( dates)?( 20\d\d)?( tickets)?$"), C, "Touring-act query — may not relate to a Las Vegas show Spotlight sells."),
]
CFG["Spotlight"] = dict(brand=rx(r"spotlight"), mod_lo=33.44, mod_hi=100.32,
 mod_note="Benchmark = $33.44 account CPA from CLAUDE.md; value is profit, so check ROAS before acting.")

# ---- Griffin ----
grif_comp = (r"freedom ?mortgage|cornerstone mortgage|capitalfund|citadel mortgage|tomo mortgage|zegacy|first community mortgage|"
 r"nationwide 99|countrywide|amerisave|acc mortgage|21 ?st ?(century )?mortgage|21 mortage|homefront|sistar|midland mortgage|annie mac|"
 r"vanderbilt|schwab|navy federal|wells fargo|\bpnc\b|m&t|waterstone|optimum first|modern mortgage financial|americanfinancing|"
 r"bright shore|nada home|luxe lending|georgetown mortgage|crosby lending|stonebridge|victory mortgage|mutual of omaha|greco mortgage|"
 r"lakeview|adaxa|\bcmg|wall street funding|equity max|dominion loan|clear mortgage capital|bear creek|7th level|sirva|tristate lending|"
 r"suncoast|equinox mortgage|citizens bank|cross county|veritas lending|msa mortgage|capital city home loans|click and close|all western|"
 r"better ?life real estate|i fund cities|dohardmoney|g lending|seaside capital|viking capital|jdm capital|faircrest|alpha investments|"
 r"the mortgage house|fms investor|tranchi|cashflow finder|creative listing|soil to sold|rym live|us bank|axos|river bank|morgan stanley|"
 r"foundation mortgage|fairway|campion|securitas|\buif\b|gold star mortgage|quad cities financial|mariner finance|fidelity|triad financial|"
 r"full spectrum lending|ashcom|silverton|dhi mortgage|chase bank|first capital group|first washington|balance homes|magnolia bank|"
 r"walleye|instamortgage|first world mortgage|freeman mortgage|starburst lending|lending force|td bank|canopy mortgage|"
 r"landmark professional|revolution mortgage|cenlar|fnbo|summit financial|desert ridge|mountain financial|mmc mortgage|success mortgage|"
 r"fynn|ameris|good energy|purpose financial|champion mortgage|prime home lending|assurance financial|stockton mortgage|onyx financial|"
 r"palatine|bluetrust|newrez|third federal|sterling financial|thrive lending|coastal lending|village capital|planet mortgage|"
 r"united funds|lendumo|\bnexa\b|ace lending|green leaf lending|essex mortgage|plains capital|evergreen mortgage|coast 2 coast|"
 r"carrollton bank|tule river|stonecrest|parklane|tech credit union|rocket mortgage|quicken|loandepot|\bsofi\b")
RULES["Griffin"] = [
 (rx(grif_comp), K, "Other lender/financial brand name — review only; may be intentional conquesting."),
 (rx(r"login|^https|^www "), E, "Navigational login/URL query for another company's site — existing customer of someone else."),
 (rx(r"\bnaca\b|section 8|\bcdfi\b|\bihda\b|calhfa|housing finance|home program|down payment assistance|affordable housing"), E,
  "Government/non-profit housing-assistance program query — not a Griffin loan product."),
 (rx(r"owner.financ|seller.financ|seller carry|owner finance|financed by owner|take over (my )?house payments|buying subject to|"
     r"lease to own|rent to own|bond for deed|on contract|for sale|foreclosed homes|bank owned|bank foreclosures|off market deals|"
     r"assumable mortgage listings|fsbo|seized property|investment properties$|property buyers|craigslist"), E,
  "Property-seeker / seller-financing intent — looking for homes or owner-financed deals, not a lender."),
 (rx(r"predictions|vs buying|why is buying|truth lending|^define |what is cap rate|\breit\b|velocity banking|flip analysis|rental yield|"
     r"real estate empire|buy and hold|chart$|graph$|12 ways|wall street journal|tax deductible|types of loans in real estate|"
     r"financial advisor|emergency fund|^mortgage market$"), E, "Informational/research query with no loan-application intent."),
 (rx(r"startups?|cash advance|net credit|high interest funds|venture capital|^ez loan$|^open loans$|^loans$|give anyone a loan|"
     r"business loan|proof of funds letter|title companies|payment service|rent a bank|bit for assets|buyout payment"), E,
  "Wrong product — non-mortgage or small personal/business financing, outside Griffin's loan types and $100K minimum."),
 (rx(r"griffin.*(reviews?|login|legit|complaints?)|reviews? griffin"), C, "Brand + reviews/login modifier — reputation research or existing borrower, not necessarily a new applicant."),
 (rx(r"sherina pate|jennifer beeston|herb lessmiller|shawn kaplan|lee whitman"), C, "Appears to be a person's name — likely navigational to a specific loan officer."),
 (rx(r"\bfha\b|\busda\b|203k|reverse mortgage|mobile home|manufactured home|barndominium|construction|building a house|land (loan|financ|purchase)|"
     r"financing land|acreage|prefab|spec home|multi ?family|\bcmbs\b|islamic|christian"), C,
  "Loan type not in Griffin's listed set (DSCR / HELOC / Non-QM / Bank Statement) — confirm whether it is serviceable."),
 (rx(r"bankruptcy|chapter 13|foreclosure|owe back taxes|haven t filed taxes|no income|without proof of income|proof of income|"
     r"without job|without check stubs|guaranteed approval|no proof"), C,
  "Credit- or income-challenged borrower signal — may not meet 680+ credit / documentation requirements."),
 (rx(r"calculat|payment on|mortgage payment|payment for|\d+k mortgage"), C, "Calculator / payment-estimate query — early research stage."),
 (rx(r"^(what|how|can|are|is|does|why|explain|outline|cual)\b|pros and cons|a good idea|scam"), C, "Question-style informational query ('what is', 'how to') — may or may not be a ready applicant."),
 (rx(r"credit unions?$|neighborhood bank|[^\x00-\x7f]"), C, "Generic bank/credit-union or non-English query — unclear fit for Griffin's products."),
]
CFG["Griffin"] = dict(brand=rx(r"griffin"), mod_lo=50, mod_hi=150,
 mod_note="No target CPA in CLAUDE.md so $50 default used; allow 5+ days of funnel lag before judging.")

# ---- LEARN ---- (empathetic, non-stigmatizing wording)
learn_comp = (r"circle city|ally behavior|brighter strides|mosaic pediatric|karter|life strategies|behavioral connections|safe harbor|"
 r"helping hands|soar autism|key autism|hope ?bridge|proud moments|butterfly effects|above and beyond|lurie center|proven behavior|"
 r"circle care|kind behavioral|adapt for life|ready set connect|cortica|action behavior|abc berlin|learning tree|autism learning partners|"
 r"majestic|all points aba|south shore autism|abilitations|supportive care|acorn health|cross river|autism care partners|bierman|"
 r"verbal beginnings|behavior associates|centria|golden steps|anna autism|crushing it|achieve behavior|all star aba|childwise|"
 r"wellesley aba|boston children|mgh aspire|unc teach|autism learning center|pbs autism")
RULES["LEARN"] = [
 (rx(r"grant|foundation|autismfaithnetwork"), E, "Family appears to be looking for grant/foundation resources or another organization, rather than ABA therapy services."),
 (rx(r"residential|respite care|service dogs?|dda services"), E, "Family is seeking a different kind of support (respite, residential or service-animal resources) that LEARN does not provide."),
 (rx(r"^daycare$|early childhood education|childcare network"), E, "General childcare/education query with no indication the family is seeking autism or ABA services."),
 (rx(learn_comp), K, "Another provider's name — review only; may be intentional conquesting."),
 (rx(r"daycare|schools? for"), C, "Family is seeking daycare or school placement for their child — adjacent to center-based ABA; review fit."),
 (rx(r"speech therapy|occupational therapy|toddler therapy|^therapy$|pediatricians|adhd"), C, "Adjacent service (speech/OT/ADHD/general therapy) rather than ABA specifically — review relevance."),
 (rx(r"teens?\b|online assessment|official autism test|day program|activities for|positive behavior supports|give a voice"), C,
  "May fall outside LEARN's early-intervention focus (ages 3–8) or core ABA services — worth a human review."),
]
CFG["LEARN"] = dict(brand=rx(r"learn behavioral|little leaves|sparks|total spectrum"), mod_lo=200, mod_hi=600, mod_note="Benchmark = $200 target CPA.")

# ---- GoGather ----
RULES["GoGather"] = [
 (rx(r"login"), E, "Login query for another platform — existing user of a different product, not an event-planning prospect."),
 (rx(r"royal business center|empire room|blanc event center|disney yacht|las vegas convention center"), E,
  "Navigational query for one specific venue — not seeking an event-planning/management company."),
 (rx(r"bishop mccann|brightspot|fourwaves|funktionality|hello florida|stova|convention management resources|horton events"), K, CONQ),
 (rx(r"\bvenues?\b|\bhalls?\b|event spaces|conference room|private events"), C, "Venue-seeker query — may be a small/private event rather than corporate event management."),
]
CFG["GoGather"] = dict(brand=rx(r"go ?gather"), mod_lo=50, mod_hi=150, mod_note="Basic tier: $50 default CPA benchmark.")

# ---- EcoPeaCo (US + CA) ----
eco_comp = (r"esembly|\bpura\b|parasol|pampers?\b|mother ease|sandy'?s|aleva|earth eden|costco|kirkland|superstore|water wipes|bambo nature|"
 r"huggies|honest company|rascals|love and green|kiddicare|kit & kin|coterie|snuggle bugz|applecheeks|freestyle|royal baby|bummis|"
 r"ninjamas|johnson|petit ours")
eco_rules = [
 (rx(r"^how many|^when do|upairy|diaper service"), E, "Informational or unrelated-service query (diaper counts, potty-training timing, diaper laundering service) — no product purchase intent."),
 (rx(r"cloth|reusable|prefolds"), E, "Cloth/reusable diaper intent — client sells disposable bamboo diapers."),
 (rx(eco_comp), K, CONQ),
 (rx(r"(eco ?pea|ecopeaco).*(discount|promo|coupon|code|reviews?)"), C, "Brand + coupon/reviews modifier — review whether paid clicks are needed."),
 (rx(r"gift card|for adults|underwear|changing pads|healthy baby"), C, "Adjacent product or ambiguous intent (gift cards, adult wipes, underwear, possible 'Healthybaby' brand) — review."),
]
for k in ("EcoPeaCo CA", "EcoPeaCo US"):
    RULES[k] = eco_rules
    CFG[k] = dict(brand=rx(r"eco ?pea|ecopea|evopea|ecopico"), mod_lo=50, mod_hi=150, mod_note="Basic tier: $50 default CPA benchmark.")

# ---- We Buy Exotics ----
RULES["We Buy"] = [
 (rx(r"ilusso|illus+o|iluso|\blusso\b|i lusso|exotic car trader|autohaus|auto haus|j&s auto|j&j"), K, CONQ),
 (rx(r"we buy exotics.*(legit|reviews?|\d{3,})|is we buy"), C, "Brand + legitimacy/reviews/address modifier — reputation research or navigation, not necessarily a new seller lead."),
 (rx(r"aston martin.*(price|prices|pricing)|price aston|cars austin martin|who can buy"), E, "Buyer-side / price-research query — client purchases cars from sellers, not a seller-intent term."),
 (rx(r"dealers?\b"), C, "Dealer-seeker query — may be someone looking to buy a car rather than sell one."),
 (rx(r"consignment|worth|austin healey"), C, "Adjacent intent (consignment, valuation, classic car) — may not be an outright exotic-car seller."),
]
CFG["We Buy"] = dict(brand=rx(r"we ?buy ?exotic"), mod_lo=100, mod_hi=150,
 mod_note="Basic tier $50 default CPA; floor raised to $100 because one click here costs ~$68.")

# ---- TriActive / Sunrise / Eurolog / Ripco ----
RULES["TriActive"] = [
 (rx(r"garden training"), E, "Residential/consumer query unrelated to commercial outdoor fitness equipment (B2B/B2G account)."),
 (rx(r"calisthenic|for sale$|^best outdoor gym equipment$"), C, "Possible home/consumer buyer in a B2B/B2G account — low spend, review only."),
]
CFG["TriActive"] = dict(brand=rx(r"tri ?active"), mod_lo=150, mod_hi=450, mod_note="Benchmark = $150 target CPA.")
RULES["Sunrise"] = [(rx(r"multihull ?nets"), C, "Brand term (multihullnets.com) leaking into a Non-Brand campaign — data-hygiene check per CLAUDE.md; not wasted spend.")]
CFG["Sunrise"] = dict(brand=None, mod_lo=150, mod_hi=450, mod_note="Benchmark = $150 target CPA.")
RULES["Eurolog"] = [
 (rx(r"insulation panels|^connex insulation$|^insulate shipping container$"), C,
  "Container-insulation build-out query — matches the 'container home/DIY' pitfall in CLAUDE.md; kept at Consider because volume is too low to be sure."),
 (rx(r"decadent bags"), C, "Garbled 'desiccant' query with no shipping/container context — possibly consumer intent."),
 (rx(r"tote liners"), C, "Adjacent product (tote liners vs. container liners) — confirm EPGNA supplies it."),
]
CFG["Eurolog"] = dict(brand=None, mod_lo=500, mod_hi=1500, mod_note="")
RULES["Ripco"] = []; CFG["Ripco"] = dict(brand=rx(r"ripco"))

# ---------------- build ----------------
agg = json.load(open(AGG)); agg.update(INLINE)
TABS = [("ASRV","ASRV"),("Griffin","Griffin Funding"),("Velo","Velo Property Solutions"),("Sunrise","Sunrise Yacht Products"),
 ("TriActive","TriActiveUSA"),("LEARN","LEARN Behavioral"),("Eurolog","Eurolog Packing Group"),("Spotlight","Spotlight.Vegas"),
 ("CQC","Custom Quality Covers"),("EcoPeaCo CA","EcoPeaCo Canada"),("EcoPeaCo US","EcoPeaCo USA"),("GoGather","GoGather"),
 ("RCM","Renewable Credit Management"),("Ripco","Ripco Products"),("We Buy","We Buy Exotics")]
NODATA = {"Velo": "No data returned — skipping. Windsor.ai lists this Google Ads account (135-061-8133) as inactive: the connection needs to be signed in again.",
          "CQC": "No data returned — skipping. Windsor.ai returned zero rows (no impressions in the window; budget sheet lists this account as paused).",
          "RCM": "No data returned — skipping. Windsor.ai returned zero rows (no Google Ads impressions recorded in the window)."}
TABNOTE = {"ASRV": "Impressions on this tab count only the days on which the term had a click or $1+ spend (the full pull exceeded the connector's size limit).",
           "Spotlight": "Impressions on this tab count only the days on which the term had a click or $1+ spend (the full pull exceeded the connector's size limit)."}
FILL = {E: ("C00000","FFFFFF"), C: ("FFD966","000000"), K: ("ED7D31","FFFFFF")}
ORDER = {E:0, C:1, K:2}
HDR = ["Category","Search Term","Matched Campaigns","Impressions","Clicks","Spend","Conversions","Conv. Value","Reason"]
W = [14,44,48,12,9,12,13,13,90]
F = "Arial"
wb = Workbook(); wb.remove(wb.active); summary = {}
for tab, name in TABS:
    ws = wb.create_sheet(tab)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
    ws["A1"] = "%s — Negative Keyword Report | Last 7 Days: %s" % (name, DATE_RANGE)
    ws["A1"].font = Font(name=F, bold=True, size=13)
    rows = []
    terms = agg.get(tab, [])
    for a in terms:
        cat, reason = classify(a["term"], a, RULES[tab], **CFG[tab])
        if cat: rows.append((cat, a, reason))
    rows.sort(key=lambda r: (ORDER[r[0]], -r[1]["spend"]))
    last = 8 + max(len(rows), 1)
    ws["A3"], ws["B3"] = "Metric", "Value"
    ws["A4"], ws["B4"] = "Total Search Terms Analyzed", len(terms)
    for i, (lab, cat) in enumerate([("Terms to Eliminate",E),("Terms to Consider",C),("Competitor Terms",K)]):
        ws.cell(5+i, 1, lab); ws.cell(5+i, 2, '=COUNTIF($A$9:$A$%d,"%s")' % (last, cat))
    for r in range(3, 8):
        for c in (1, 2): ws.cell(r, c).font = Font(name=F, bold=(r == 3))
    note = NODATA.get(tab) or TABNOTE.get(tab)
    if note:
        ws["D3"] = note; ws["D3"].font = Font(name=F, italic=True)
    for c, h in enumerate(HDR, 1):
        x = ws.cell(8, c, h); x.font = Font(name=F, bold=True); x.fill = PatternFill("solid", start_color="D9D9D9")
    if not rows:
        ws["A9"] = NODATA[tab] if tab in NODATA else "No terms flagged this week."
        ws["A9"].font = Font(name=F, italic=True)
    for i, (cat, a, reason) in enumerate(rows):
        r = 9 + i
        vals = [cat, a["term"], ", ".join(a["camps"]), a["imp"], a["clk"], round(a["spend"], 2), round(a["conv"], 2), round(a["val"], 2), reason]
        for c, v in enumerate(vals, 1):
            x = ws.cell(r, c, v); x.font = Font(name=F)
        bg, fg = FILL[cat]
        ws.cell(r, 1).fill = PatternFill("solid", start_color=bg); ws.cell(r, 1).font = Font(name=F, bold=True, color=fg)
        ws.cell(r, 6).number_format = '$#,##0.00'; ws.cell(r, 8).number_format = '$#,##0.00'
    for c, w in enumerate(W, 1): ws.column_dimensions[get_column_letter(c)].width = w
    ws.column_dimensions["A"].width = 30
    ws.freeze_panes = "A9"
    n = {k: sum(1 for r in rows if r[0] == k) for k in (E, C, K)}
    summary[tab] = {"name": name, "total": len(terms), "E": n[E], "C": n[C], "K": n[K], "nodata": tab in NODATA,
                    "elim": [(a["term"], round(a["spend"], 2), reason) for cat, a, reason in rows if cat == E][:8]}
wb.save(OUT)
json.dump(summary, open(OUT.replace(".xlsx", ".summary.json"), "w"), indent=1)
for t, s in summary.items(): print(t, s["total"], s["E"], s["C"], s["K"])
