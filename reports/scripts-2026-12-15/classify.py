import json, re, os
S=os.path.dirname(os.path.abspath(__file__))
d=json.load(open(f'{S}/agg.json'))
E,C,K='ELIMINATE','CONSIDER','COMPETITOR'
CONQ="may be intentional conquesting; review only"
BRAND={
 'ASRV':r'a\s?s\s?r\s?v|arsv|asvr|avsr|arvs|astrv|asrb|arsrv|vsrv|aesthetics? revolution|relentless pursuit|as revival|asru|arsu|asr (clothing|workout)|vsr clothing|vrsa|avsr',
 'Griffin':r'griffin|griffith',
 'Sunrise':r'sunrise',
 'TriActive':r'tri ?active',
 'LEARN':r'learn behavioral|little leaves|sparks aba|total spectrum|behaviou?r(al)? analysis center for autism|\bbci\b',
 'Eurolog':r'eurolog|epgna|hybag|hyblanket|hypad|temcore',
 'Spotlight':r'spotlight',
 'EcoPeaCo CA':r'eco ?pea|ecopeco|evopea','EcoPeaCo US':r'eco ?pea|ecopeco|evopea',
 'GoGather':r'go ?gather','Ripco':r'ripco','We Buy':r'we ?buy ?exotic',
}
CPA={'ASRV':None,'Griffin':50,'Sunrise':150,'TriActive':150,'LEARN':200,'Eurolog':500,'Spotlight':33,'EcoPeaCo CA':50,'EcoPeaCo US':50,'GoGather':50,'Ripco':50,'We Buy':50}
LOWVOL={'Eurolog'}
R={}
R['ASRV']=[
 (C,r'asrv.*(coupon|discount|promo|code)|(coupon|discount|promo|code).*asrv',"Brand + coupon/discount modifier — deal-seeking brand traffic; review whether paid clicks are needed here"),
 (C,r'asrv (returns|support)|what is asrv|is asrv a good brand|asrv gift card',"Brand + support/research modifier — likely an existing customer or researcher, not a new buyer"),
 (E,r'heated rivalry',"TV-show merchandise query — unrelated to ASRV product"),
 (E,r'rain poncho|laptop bag|ipad mini sling|work and travel backpack',"Unrelated product category — not technical activewear"),
 (E,r'concealed carry|pistol cross',"Firearm-carry gear query — wrong product and audience"),
 (E,r'gifts for ravers|gifts for a 23 year old|festival bags',"Generic gift/festival query — no activewear purchase intent"),
 (E,r'is h&m move good|uniqlo shirt back|dicks sporting goods|athleisure near me',"Other-retailer navigational/research query — not shopping ASRV"),
 (E,r'hsa workout clothes',"HSA-eligibility query — ASRV apparel is not HSA eligible"),
 (C,r'best (way|place).*phone|phone holder|phone chest|armband|vest for phone|chest strap',"Phone-carry accessory/informational query — adjacent to chest packs but weak apparel intent"),
 (C,r'swim trunks|board ?shorts|rash guard|cycling shorts|bike shorts|jacked jeans|booty shorts|pickleball|tennis wear|golf',"Adjacent apparel category ASRV does not focus on (swim/cycling/racquet/golf/denim)"),
 (C,r'chamarras|gorras marcas|musculosa|short con licra|끊임',"Non-English query — verify language targeting and landing-page fit"),
 (C,r'new era|59 ?fifty|9forty|trucker hat|snapback|real ?tree|camo womens hat|baseball hat|mens hats|caps for men|white hats|black hats|full black hat|black cream hat|plain hats|fashion baseball cap|skull|beanie',"Generic headwear query — fashion-hat shopper, low fit with performance apparel"),
 (K,r'gymshark|ten thousand|vuori|alphalete|young ?la\b|rhone|bandit|deadlast|lululemon|\bnike|\balo\b|represent|\b247\b|24 7|rvca|darc ?sport|lskd|on running|on cloud|adidas|under armour|tracksmith|castore|birddogs|\bgasp\b|gym ?reaper|cbum|aybl|oner active|set active|athleta|mack weldon|wolaco|ciele|saysky|satisfy|asics|oakley|melin|chrome (industries|micro)|tomtoc|zara|stussy|arcteryx|malbon|quicksilver|tb12|rogue gym|bylt|nomatic|alpaka|pakt|hillpeoplegear|\by3\b|soar shorts|path projects|legends? (apparel|brand|joggers|shorts)|koru athletics|uvu running|lvft|veynd|vnv activewear|everyday ?better ?club|ebc running|thenx|rsrv|r a d superweave|tonal merch|christian guzman|publish brand|minted running|lievre|patencials|ase?s?ene|newline halo|voit shorts|carnival running|tmrw project|hstl made|fpa clothing|sparx clothing|yiwo|suxxus|ackavesport|npc active|sr sportswear|gnuhr|solbiato|bareen|mori shorts|toshi sling|cinomadist|\bacg\b|acta workout|haus\b|haven gym bag|vrst|polartec|alter ego hats|forty five hats|kinetic shorts|rendezvous shorts|quest crossbody|apex workout|asmr clothing',"Competing apparel/gear brand term — "+CONQ),
]
GC=r'rocket|quicken|fidelity|blaze credit union|longhorn lending|equitymax|united mortgage lending|tomo|cmg|navy federal|bankrate|churchill|cap ?center|cardinal financial|guardhill|united faith|edward jones|first citizens|chase|liberty bank|america.s credit union|axos|royal united|flagstar|backflip|guidance residential|magnolia bank|lantzman|investor funding group|1st signature|medallion gold|richmond mortgage|guarantee rate|northstar financial|us bank|legacy capital|society mortgage|sunflower bank|fairview lending|zillow home lending|sofi|clarity capital|my community mortgage|truist|investors edge|nbkc|rocket city|bmc keystone|merrill lynch|maximus mortgage|dcu mortgages|arete mortgage|bell bank|fairway|triad financial|wells fargo|phd financial|nexa|phoenix financial|divvy|lending tree|franklin direct|allegiant|yale capital|fmc lending|american federal mortgage|atomic mortgage|optimum mortgage|prosperity bank|amerisave|grand bank|reit empify|grace home lending|everyday path|surf harbour|ccf mortgage|usa mortgage|the loan exchange|first home mortgage|first trust bank|bismarck mortgage|citizens bank|c2 mortgage|american new funding|community enterprise investments|gfs mortgage|iowa bankers|city capital|harrison financial|huntington bank|aj capital|td bank|lake sunapee|nonstop mortgage|manasquan|1st american financial|foundation mortgage|gmcc|associates home loan|thatmortgageguy|waterstone|federal savings bank|maverick capital|cap fed|walleye lending|american heritage lending|adaxa|stride mortgage|american pacific mortgage|21 mortgage|max capital lending|essex mortgage|home partners of america|renasant|midland mortgage|keystone mortgage solutions|countryplace|morningstar loans|finn financial|christian funding center|real lending|blue ridge lending|pinnacle bank|mortgage solutions financial|home loan investment bank|first fidelity|first federal credit union|self help credit union|lending home services|homelendingadvisor'
R['Griffin']=[
 (None,r'dscr loan 30 year fixed|dscr.*rates?|rates?.*dscr|jumbo.*rates?|investment.*rates?|how (to|do i) get|where (can|to)',''),
 (C,r'griff.*(login|phone number)',"Brand + login/phone modifier — likely an existing borrower, not a new applicant"),
 (C,r'griffin capital funding|griffith',"Near-brand variant — may be a different company; verify before keeping in Brand"),
 (K,GC,"Names another lender, bank, or mortgage brand — "+CONQ),
 (C,r'debbie marcoux|brenden kardash',"Individual's name — probably a specific loan officer at another firm; verify"),
 (E,r'for sale|auction homes|rent to own|lease with option|assumable mortgage listings|zillow austell|real estate for investment|texas investment properties|seller financing listings',"Property-listing search — shopper is browsing homes, not applying for a loan"),
 (E,r'owner financ|owners financing|seller financ|in house financing homes|buy a house without a bank|land contract',"Seeking seller/owner-carried financing — explicitly avoiding a lender"),
 (E,r'naca|section 8|homeowner relief|foreclosure prevention|housing counselor|mortgage assistance program|department of housing|cdfi|first time home (buyer|builder) programs|land banks|cra program|refinance before foreclosure',"Government/assistance-program query — outside Griffin's non-QM/DSCR product set"),
 (E,r'mobile home|manufactured home|modular homes|land (lenders|financing)|garage condo|apartment loan|construction to permanent',"Property type Griffin does not finance per account notes (manufactured/land/commercial/construction)"),
 (E,r'fed rate decision|federal reserve|whats prime|will home prices|is buying a home worth it',"Macro news/opinion query — no loan-application intent"),
 (E,r'equal housing lender|^banking$|^mortgagee$|mortgage handbook|^earnest money$|proof of funds|double closing|loan on my 401k|cosigner|criminal record|unemployment insurance|how do underwriters|^interest rates$|^best rates$|tranchi|cheap land',"Informational or unrelated finance query — not a mortgage applicant"),
 (E,r'investors association|investor association|lenders association|investor network|independent investors|^private investors|private land investors|private real estate investors|real estate investors near me|where to find investors|how to build a real estate portfolio',"Looking for private investors/networking — not a loan applicant"),
 (E,r'credit unions?( in indiana)?$|^federal credit union$|^chicago credit union$|^central credit union$|^community bank$|loan companies near me|short term financing|foreign lenders|^lenders$|^lending companies$',"Generic bank/credit-union/loan-company search — too broad, not mortgage-specific"),
 (C,r'what is|what are|what does|what.s a|how does|means|stands for|tell me about|que es|pros and cons|is it better|are dscr loans a good idea|what do|types of|vs ',"Informational/educational query — early research, low application readiness"),
 (C,r'calculat',"Calculator/research query — early-funnel, lower application readiness"),
 (C,r'halal|christian based|guidance',"Faith-based financing query — specialised product Griffin may not offer"),
 (C,r'guaranteed|easiest|high risk|subprime|don t check income|no income check|less than 6 months|without 2 years',"Credit/eligibility-stretch modifier — may not meet Griffin's 680+ credit, $100K+ profile"),
 (C,r'\bfha\b|usda|fannie mae|first time',"Government/agency loan query — outside the DSCR/bank-statement/non-QM focus"),
 (C,r'when will|what will mortgage rates|mortgage rates after fed|rates post fed|current interest rates on a 30|30 year mortgage rate|30 year fixed|30 yr|mortgage interest rate|interest rates current|new interest rates|daily mortgage rates|latest mortgage rates|lowest mortgage rates|home mortgage rates|^best mortgage rates$|15 years? mortgage rate|30 year mtg|^30 year mortgage$|current mortgage',"Generic rate-shopping/rate-news query — conventional borrower intent, weak non-QM fit"),
 (C,r'home equity invest|brrrr strategy|creative ?financ|portfolio lender|non recourse|gap funding|third mortgage|3 mortgages|international home loan|cema loans|loan for closing costs|deferred payment',"Adjacent financing concept — unclear fit with Griffin's loan types"),
]
LC=r'hopebridge|hope bridge|brighter strides|golden steps|circle city|achievers aba|verbal beginnings|behavioral innovations|attain|acorn|ally behavior|proud moments|action behavior|kids club aba|tree top|blue aba|adapt for life|step ahead|key autism|helping hands|applied abc|autism care partners|appleseeds|breakthru|advanceable|centria|cortica|lighthouse autism|autism learning partners|compass aba|futures aba|majestic care|perfect child|neurosprout|exceptional connections|grateful care|total care aba|all about aba|soar autism|prosper health|logan center|aces for autism|autism behavioral center berlin|westside children|kennedy krieger|children.s national|lurie center|aspire program|sheppard pratt|necc|gigi.s|expressable|lifestance|allied behavioral|achieving true self|all together autism|autism center for enrichment|early autism services|give a voice|rebound therapies|life strategies|minds in motion|wellthy|constellations|amego|children making strides|circle care|tibs for kids|parenting plus|pediatric associates|pediatric development center|autism therapeutic services|columbia mental health|bright horizons|the autism learning center|autism learning center|applied behavioral health services|aba health services|positive behavior supports'
R['LEARN']=[
 (K,LC,"Names another care provider or organization — "+CONQ),
 (E,r'elementary|montessori|daycare|childcare|headstart|ymca|\bsacc\b|winwood|creative world learning|inclusive preschool',"School/childcare search — family is looking for a different kind of service than ABA therapy"),
 (E,r'dhs |department of human services|social services|health and human services|family services loudoun',"Government agency navigational search — not seeking an ABA provider"),
 (E,r'^rbt|^bcba$',"Practitioner-credential term — most likely a professional or job seeker rather than a family seeking care"),
 (E,r'coding for autistic kids|toys for autistic|therapy dogs',"Looking for products/activities for an autistic child — not therapy services"),
 (C,r'16 year|teens',"Family seeking support for a teen — outside the 3–8 early-intervention focus; review fit"),
 (C,r'grants|government (help|assistance)|waiver|does insurance cover',"Family researching funding/coverage — supportive-content intent rather than enrollment"),
 (C,r'speech|occupational therapy|\bot\b|play therapy|psychiatrist|neurologist|psychologist|child therapist|kids therapist|pediatric therapy|^therapy$|in home therapy|^behavioral health$|behavioral therapy services|developmental pediatrician|feeding|\baba pt\b|pediatric frederick|down syndrome',"Adjacent pediatric/therapy service — family may need a different specialty than ABA"),
 (C,r'checklist|pda burnout|destructive|discipline|summer camp|^autismo?$|explain how|what is aba|what does aba|cost per hour|autistic programs|schools for autistic|special schools|aba schools|indiana learning center',"Family in an early research/learning stage — informational intent; consider supportive content rather than a negative"),
]
HOT=r'mgm grand|mgm|excalibur|luxor|caesars?( palace)?|planet hollywood|flamingo|harrah.?s|linq|venetian|bellagio|paris|treasure island|fontainebleau|westgate|mandalay bay|palazzo|rio|strat|stratosphere|circus circus|horseshoe|wynn|alexis resort|mgm resorts'
R['Spotlight']=[
 (C,r'spotlight.*(review|confiable)',"Brand + trust/review modifier — researcher validating the brand; keep but watch conversion"),
 (K,r'vegas ?\.? ?com\b|las vegas com\b|tix ?4|4tix|tix42nite|tix for tonight|tkts|ticketmaster|stubhub|groupon|todaytix|costco|\baxs\b|sin city seats|^fever|big ?bus|half price tickets|cirquedusoleil com|minus5experience com',"Competing ticket seller/marketplace term — "+CONQ),
 (E,r'monorail|taxi|uber|tram\b|airport|transportation|getting around|get around|downtown loop',"Transportation query — no show/attraction ticket intent"),
 (E,r'ice skat|ice rink|skating|pista de hielo',"Ice-skating query — not a ticketed show Spotlight sells"),
 (E,r'luke combs.*(bar|restaurant)|category 10|restaurant|buffet|steakhouse|places to eat|^excalibur menu$|sunday brunches|bottomless brunch|^brunch$|^ice cream (place in vegas|in las vegas|las vegas|factory las vegas)$|beer festival',"Dining/bar query — not show or attraction tickets"),
 (E,r'gratis|actividades gratis',"'Free things to do' query — no purchase intent"),
 (E,r'las vegas golf|pole dancing classes|shoes in vegas|wrestlemania|hustler club|omnia|xs nightclub|dj diesel|machine guns|bellagio fountain schedule|layout of hotels|what is the ball in vegas|^new kids$|th8ngs|^azul$|azul fontainebleau|las vegas playground|^zip line$|^ice skating$|^area 51 las vegas$',"Unrelated activity or venue query — outside Spotlight's ticket inventory"),
 (C,r'seating chart|seating|view from my seat|best seats',"Seating-chart lookup — usually an existing ticket holder, low purchase intent"),
 (C,r'how long|what time|hours$|ride time|when does|dress code|reviews?$|reviews |reddit|how much is',"Informational/logistics query — research stage, weak ticket-purchase intent"),
 (C,r'^(the )?('+HOT+r')( hotel| las vegas| vegas| in vegas| in las vegas| hotel in las vegas| website| today)*$|^(las vegas |vegas )('+HOT+r')$',"Hotel/venue navigational query with no show term — may be intentional via Venue campaign; review ROAS"),
 (C,r'^las ?vegas$|^vegas$|^vegas today$|^las vegas today$|^vegas deals$|sightseeing|what not to miss',"Very broad Las Vegas query — unclear ticket intent"),
]
DC=r'alppi|coterie|cotterie|ecoriginals|rebel diapers|millie|pampers|eco boom|green mountain|huggies|kirkland|costco|honest company|rudie|big dreams|judes|bumby|sloomb|amore|upairy|goodnites|royale|hello bello|healthy baby|water wipes|mother ease'
eco=[
 (C,r'eco ?pea.*review',"Brand + review modifier — shopper validating the brand; keep but watch"),
 (K,DC,"Competing diaper/baby brand term — "+CONQ),
 (E,r'wipes warmer',"Wipe-warmer appliance query — product EcoPeaCo does not sell"),
 (E,r'walmart',"Retailer navigational query — not shopping EcoPeaCo"),
 (E,r'^when (to|do)|how many pounds|ingredients of baby wipes|what diaper holds|types of diapers|blowout',"Informational parenting question — no purchase intent"),
 (E,r'incontinence|bedwetter',"Adult/older-child incontinence product — wrong product"),
 (C,r'manufacturer',"Manufacturer/B2B sourcing query — not a DTC shopper"),
 (C,r'reusable|cloth|insert|booster pads|liners|lavables|reutilisable|wool',"Cloth/reusable diapering query — confirm EcoPeaCo sells no cloth products; if not, add as negative"),
 (C,r'training (pants|underwear)|potty training|underwear',"Cloth training pants/underwear query — adjacent to pull-ups, unclear fit"),
]
R['EcoPeaCo CA']=eco
R['EcoPeaCo US']=eco+[(C,r'canada',"Canada-specific query in the US account — geo mismatch; review")]
R['GoGather']=[
 (K,r'bishop mccann|brightspot',"Competing event agency term — "+CONQ),
 (E,r'conference management system',"Software query — searcher wants a conference-management platform, not an event agency"),
 (E,r'convention bureau',"Convention & visitors bureau navigational query — not seeking an event planner"),
 (E,r'marriott banquet hall',"Hotel banquet-hall rental query — venue seeker, not agency buyer"),
 (C,r'marina village|conference room|meeting rooms?|venues? near me|event venue|rooftop venues',"Venue/meeting-room rental query — may want a room, not full-service event planning"),
 (C,r'event planning conferences|go gather it',"Ambiguous intent — could be industry-conference or unrelated-brand searcher"),
]
R['We Buy']=[
 (C,r'we buy exotics reviews',"Brand + review modifier — seller validating the brand; keep but watch"),
 (K,r'il+us+o|j ?(&|and|s)? ?s? ?auto|jsautohaus|jands|exotic car traders?|hagerty|sellyoursportscar',"Competing exotic-car dealer/buyer term — "+CONQ),
 (E,r'aston mart|austin martin|price for|super car shop',"Car-shopping/price query — searcher wants to buy or price a car, opposite of sell-my-car intent"),
 (C,r'exotic (car )?dealer|exotic dealerships|exotic car broker',"Dealer/broker search — could be a buyer rather than a seller"),
 (C,r'audi',"Non-exotic make — may fall below We Buy Exotics' vehicle criteria"),
 (C,r'can you sell|how much is a',"Informational/valuation query — early research, unclear readiness to sell"),
]
R['TriActive']=[
 (C,r'triactive america',"Brand variant 'TriActive America' — may be a different entity; verify"),
 (K,r'xorbars|steel ?shack|outdoor fit exercise',"Competing outdoor-fitness brand term — "+CONQ),
]
R['Eurolog']=[
 (C,r'conex|container insulation|insulation for sea containers',"Container-insulation query — common container-home/DIY crossover; verify B2B freight intent (low volume, review only)"),
 (C,r'dehumidifier|how to keep',"Could be a static storage-container owner rather than an exporter — ambiguous B2B intent"),
]
R['Sunrise']=[(C,r'material',"Material query — may be a DIY builder rather than a net buyer")]
R['Ripco']=[]
out={}
for k,L in d.items():
    res=[]; brand=re.compile(BRAND[k]); cpa=CPA[k]
    for a in L:
        st=a['search_term'].lower(); cat=None; why=None
        for c,rx,w in R[k]:
            if re.search(rx,st): cat,why=c,(w or None); break
        isb=bool(brand.search(st))
        if cat==K and isb: cat,why=None,None
        if cat==E and isb: cat,why=C,"Contains client brand — "+why[0].lower()+why[1:]+" (brand terms are never Eliminate)"
        if cat==E and a['conversions']>0: cat,why=C,why+" — but it converted this week, so review rather than exclude"
        if cat is None and cpa and not isb and a['conversions']==0 and a['spend']>3*cpa and k not in LOWVOL:
            cat,why=C,f"Zero conversions on ${a['spend']:.0f} spend (over 3x ~${cpa} CPA) but intent looks on-target — review match type/landing page, allow for conversion lag"
        if cat: res.append(dict(a,category=cat,reason=why))
    order={E:0,C:1,K:2}
    res.sort(key=lambda r:(order[r['category']],-r['spend']))
    out[k]={'total':len(L),'flagged':res}
json.dump(out,open(f'{S}/flagged.json','w'))
if __name__=='__main__':
    import sys
    for k,v in out.items():
        n={c:sum(1 for r in v['flagged'] if r['category']==c) for c in (E,C,K)}
        print(k,v['total'],n,{c:round(sum(r['spend'] for r in v['flagged'] if r['category']==c)) for c in (E,C,K)})
    for k in sys.argv[1:]:
        for r in out[k]['flagged']: print(k,r['category'][:4],r['search_term'],f"{r['spend']:.1f}",r['conversions'],sep='|')
