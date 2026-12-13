import pandas as pd

import numpy as np

import yfinance as yf

from datetime import datetime, timedelta

import logging

import os



# ==========================================

# 1. SCANNER SETTINGS

# ==========================================

logging.basicConfig(level=logging.INFO, format='%(message)s')

OUTPUT_FILE = r"E:\PY SPRIT\NSE_Smart_Breakout_Dashboard.xlsx"



# The master list of NSE stocks to scan (Replace with your full Nifty list)

NSE_SYMBOLS = [ "20MICRONS", "3IINFOLTD", "3MINDIA", "63MOONS", "A2ZINFRA", "AAATECH", "AARNAV", 

    "AARON", "AARTECH", "AARTIDRUGS", "AARTIIND", "AARTIPHARM", "AARTISURF", "AARVI", 

    "ABB", "ABBOTINDIA", "ABCAPITAL", "ABCOTS", "ABDL", "ABFRL", "ABINFRA", "ABLBL", 

    "ABMINTLLTD", "ABREL", "ACC", "ACCELYA", "ACCURACY", "ACE", "ACEINTEG", "ACI", 

    "ACL", "ACMESOLAR", "ACUTAAS", "ADANIENSOL", "ADANIENT", "ADANIGREEN", "ADANIPORTS", 

    "ADANIPOWER", "ADFFOODS", "ADL", "ADOR", "ADROITINFO", "ADSL", "ADVAIT", "ADVANCE", 

    "ADVANIHOTR", "ADVENTHTL", "ADVENZYMES", "AEGISLOG", "AEGISVOPAK", "AEQUS", "AEROENTER", 

    "AEROFLEX", "AERONEU", "AETHER", "AFCONS", "AFFLE", "AGARIND", "AGARWALEYE", "AGI", 

    "AGIIL", "AGRITECH", "AGROPHOS", "AHCL", "AHLADA", "AHLEAST", "AHLUCONT", "AIAENG", 

    "AIRAN", "AIROLAM", "AJANTPHARM", "AJAXENGG", "AJMERA", "AJOONI", "AKASH", "AKG", 

    "AKI", "AKSHAR", "AKSHARCHEM", "AKUMS", "ALANKIT", "ALBERTDAVD", "ALEMBICLTD", 

    "ALGOQUANT", "ALICON", "ALIVUS", "ALKALI", "ALKEM", "ALKYLAMINE", "ALLCARGO", 

    "ALLDIGI", "ALLTIME", "ALOKINDS", "ALPA", "ALPHAGEO", "AMAGI", "AMANTA", "AMBER", 

    "AMBICAAGAR", "AMBIKCO", "AMBUJACEM", "AMDIND", "AMJLAND", "AMNPLST", "AMRUTANJAN", 

    "ANANTRAJ", "ANDHRAPAP", "ANDHRSUGAR", "ANMOL", "ANTELOPUS", "ANTGRAPHIC", "ANTHEM", 

    "ANUHPHR", "ANUP", "ANURAS", "APARINDS", "APCL", "APCOTEXIND", "APEX", "APLAPOLLO", 

    "APLLTD", "APOLLO", "APOLLOHOSP", "APOLLOPIPE", "APOLLOTYRE", "APOLSINHOT", 

    "APTECHT", "AQYLON", "ARCHIDPLY", "ARCHIES", "ARE&M", "ARENTERP", "ARFIN", "ARIES", 

    "ARIHANTSUP", "ARIS", "ARKADE", "AROGRANITE", "ARROWGREEN", "ARTEMISMED", "ARTNIRMAN", 

    "ARVEE", "ARVIND", "ARVINDFASN", "ARVSMART", "ASAHIINDIA", "ASAHISONG", "ASAL", 

    "ASALCBR", "ASHAPURMIN", "ASHIANA", "ASHIMASYN", "ASHOKA", "ASHOKAMET", "ASHOKLEY", 

    "ASIANENE", "ASIANHOTNR", "ASIANPAINT", "ASIANTILES", "ASKAUTOLTD", "ASMS", 

    "ASPINWALL", "ASTEC", "ASTERDM", "ASTRAL", "ASTRAMICRO", "ASTRAZEN", "ATALREAL", 

    "ATAM", "ATGL", "ATHERENERG", "ATL", "ATLANTAA", "ATLANTAELE", "ATLASCYCLE", 

    "ATUL", "ATULAUTO", "AURIGROW", "AURIONPRO", "AUROPHARMA", "AURUM", "AUTOAXLES", 

    "AUTOIND", "AVALON", "AVANTEL", "AVANTIFEED", "AVG", "AVL", "AVROIND", "AVTNPL", 

    "AWFIS", "AWHCL", "AWL", "AXISCADES", "AXITA", "AYMSYNTEX", "AZAD", "BAFNAPH", 

    "BAGFILMS", "BAJAJ-AUTO", "BAJAJCON", "BAJAJELEC", "BAJAJHCARE", "BAJAJHIND", 

    "BAJAJHLDNG", "BAJAJINDEF", "BAJEL", "BALAJEE", "BALAJITELE", "BALAMINES", 

    "BALKRISHNA", "BALKRISIND", "BALMLAWRIE", "BALPHARMA", "BALRAMCHIN", "BALUFORGE", 

    "BANARBEADS", "BANARISUG", "BANCOINDIA", "BANG", "BANSALWIRE", "BANSWRAS", "BASF", 

    "BASML", "BATAINDIA", "BAYERCROP", "BBL", "BBOX", "BBTC", "BBTCL", "BCG", "BCLIND", 

    "BCONCEPTS", "BDL", "BEARDSELL", "BECTORFOOD", "BEDMUTHA", "BEL", "BELLACASA", 

    "BELRISE", "BEML", "BEPL", "BERGEPAINT", "BESTAGRO", "BETA", "BFUTILITIE", 

    "BHAGCHEM", "BHAGERIA", "BHANDARI", "BHARATCOAL", "BHARATFORG", "BHARATGEAR", 

    "BHARATRAS", "BHARATSE", "BHARATWIRE", "BHARTIARTL", "BHARTIHEXA", "BHEL", 

    "BIGBLOC", "BIKAJI", "BIL", "BIOCON", "BIOFILCHEM", "BIRLACORPN", "BIRLANU", 

    "BLACKBUCK", "BLAL", "BLISSGVS", "BLKASHYAP", "BLS", "BLSE", "BLUEDART", "BLUEJET", 

    "BLUESTARCO", "BLUESTONE", "BLUSPRING", "BMWVENTLTD", "BODALCHEM", "BOMDYEING", 

    "BONLON", "BORANA", "BOROLTD", "BORORENEW", "BOROSCI", "BOSCH-HCIL", "BOSCHLTD", 

    "BPCL", "BPL", "BRIGADE", "BRIGHOTEL", "BRITANNIA", "BRNL", "BSHSL", "BSL", "BSOFT", 

    "BTML", "BUILDPRO", "BUTTERFLY", "BVCL", "BYKE", "CALSOFT", "CAMLINFINE", "CAMPUS", 

    "CAMS", "CANHLIFE", "CANTABIL", "CAPACITE", "CAPILLARY", "CAPLIPOINT", "CARBORUNIV", 

    "CARERATING", "CARRARO", "CARTRADE", "CARYSIL", "CASTROLIND", "CCAVENUE", "CCCL", 

    "CCHHL", "CCL", "CEATLTD", "CEIGALL", "CEINSYS", "CELEBRITY", "CELLO", "CEMPRO", 

    "CENTENKA", "CENTEXT", "CENTUM", "CENTURYPLY", "CERA", "CESC", "CEWATER", "CGPOWER", 

    "CHALET", "CHAMBLFERT", "CHEMBOND", "CHEMBONDCH", "CHEMCON", "CHEMFAB", "CHEMPLASTS", 

    "CHENNPETRO", "CHEVIOT", "CIEINDIA", "CIGNITITEC", "CINELINE", "CINEVISTA", "CIPLA", 

    "CLEAN", "CLEANMAX", "CLEDUCATE", "CLSEL", "CMSINFO", "CNL", "COALINDIA", "COASTCORP", 

    "COCHINSHIP", "COFFEEDAY", "COFORGE", "COHANCE", "COLPAL", "COMPUSOFT", "COMSYN", 

    "CONCOR", "CONCORDBIO", "CONFIPET", "CONTROLPR", "CORALFINAC", "CORDSCABLE", 

    "COROMANDEL", "CORONA", "COSMOFIRST", "COUNCODOS", "CPCAP", "CPEDU", "CPPLUS", 

    "CRAFTSMAN", "CREATIVEYE", "CRISIL", "CRIZAC", "CROMPTON", "CROWN", "CTE", "CUBEXTUB", 

    "CUMMINSIND", "CUPID", "CYBERMEDIA", "CYBERTECH", "CYIENT", "CYIENTDLM", "DABUR", 

    "DALBHARAT", "DALMIASUG", "DAMODARIND", "DANGEE", "DATAMATICS", "DATAPATTNS", 

    "DAVANGERE", "DBCORP", "DBEIL", "DBL", "DBREALTY", "DCAL", "DCM", "DCMNVL", 

    "DCMSHRIRAM", "DCMSRIND", "DCW", "DCXINDIA", "DDEVPLSTIK", "DECCANCE", "DEEDEV", 

    "DEEPAKFERT", "DEEPAKNTR", "DEEPINDS", "DELHIVERY", "DELTACORP", "DELTAMAGNT", 

    "DEN", "DENORA", "DENTA", "DEVIT", "DEVX", "DEVYANI", "DGCONTENT", "DHAMPURSUG", 

    "DHANUKA", "DHARMAJ", "DHRUV", "DHUNINV", "DIACABS", "DIAMINESQ", "DIAMONDYD", 

    "DICIND", "DIFFNKG", "DIGIDRIVE", "DIGITIDE", "DIGJAMLMTD", "DIVGIITTS", "DIVISLAB", 

    "DIXON", "DJML", "DLF", "DLINKINDIA", "DMART", "DMCC", "DNAMEDIA", "DODLA", "DOLLAR", 

    "DOLPHIN", "DOLPHIN", "DOMS", "DONEAR", "DPABHUSHAN", "DPSCLTD", "DPWIRES", 

    "DRCSYSTEMS", "DREAMFOLKS", "DREDGECORP", "DRREDDY", "DSSL", "DTIL", "DVL", 

    "DWARKESH", "DYCL", "DYNAMATECH", "DYNPRO", "E2E", "EASEMYTRIP", "EBGNG", "ECLERX", 

    "ECOSMOBLTY", "EFCIL", "EICHERMOT", "EIDPARRY", "EIEL", "EIFFL", "EIHAHOTELS", 

    "EIHOTEL", "EIMCOELECO", "EKC", "ELDEHSG", "ELECON", "ELECTCAST", "ELECTHERM", 

    "ELGIEQUIP", "ELGIRUBCO", "ELIN", "ELLEN", "EMAMILTD", "EMAMIPAP", "EMBDL", 

    "EMCURE", "EMIL", "EMMBI", "EMMVEE", "EMSLIMITED", "EMUDHRA", "ENDURANCE", 

    "ENERGYDEV", "ENGINERSIN", "ENIL", "ENRIN", "ENTERO", "EPACK", "EPACKPEB", 

    "EPIGRAL", "EPL", "ERIS", "ESABINDIA", "ESCORTS", "ESSARSHPNG", "ESSENTIA", 

    "ESTER", "ETERNAL", "ETHOSLTD", "EUREKAFORB", "EUROBOND", "EUROPRATIK", "EUROTEXIND", 

    "EVEREADY", "EVERESTIND", "EXCELINDUS", "EXCELSOFT", "EXICOM", "EXIDEIND", 

    "EXPLEOSOL", "EXXARO", "FABTECH", "FACT", "FAIRCHEMOR", "FAZE3Q", "FCL", "FDC", 

    "FIBERWEB", "FIEMIND", "FILATEX", "FINCABLES", "FINEORG", "FINPIPE", "FIRSTCRY", 

    "FISCHER", "FLAIR", "FLEXITUFF", "FLUOROCHEM", "FMGOETZE", "FMNL", "FOCUS", 

    "FOODSIN", "FORCEMOT", "FORTIS", "FOSECOIND", "FRACTAL", "FSL", "GABRIEL", 

    "GAEL", "GAIL", "GALAPREC", "GALAXYSURF", "GALLANTT", "GANDHAR", "GANDHITUBE", 

    "GANECOS", "GANESHBE", "GANESHCP", "GANESHHOU", "GANGAFORGE", "GARFIBRES", 

    "GARUDA", "GATECH", "GATECHDVR", "GATEWAY", "GAYAHWS", "GEECEE", "GEEKAYWIRE", 

    "GENCON", "GENESYS", "GENUSPAPER", "GENUSPOWER", "GESHIP", "GFLLIMITED", "GHCL", 

    "GHCLTEXTIL", "GICL", "GICRE", "GILLANDERS", "GILLETTE", "GINNIFILA", "GIPCL", 

    "GKENERGY", "GKSL", "GKWLIMITED", "GLAND", "GLAXO", "GLENMARK", "GLOBAL", 

    "GLOBALVECT", "GLOBE", "GLOBUSSPR", "GLOSTERLTD", "GLOTTIS", "GMBREW", "GMDCLTD", 

    "GMMPFAUDLR", "GMRAIRPORT", "GMRP&UI", "GNA", "GNFC", "GOACARBON", "GOCLCORP", 

    "GOCOLORS", "GODAVARIB", "GODFRYPHLP", "GODIGIT", "GODREJAGRO", "GODREJCP", 

    "GODREJIND", "GODREJPROP", "GOKEX", "GOKUL", "GOKULAGRO", "GOLDIAM", "GOLDTECH", 

    "GOODLUCK", "GOPAL", "GOYALALUM", "GPIL", "GPPL", "GPTHEALTH", "GPTINFRA", 

    "GRANULES", "GRAPHITE", "GRASIM", "GRAVITA", "GREAVESCOT", "GREENLAM", "GREENPANEL", 

    "GREENPLY", "GREENPOWER", "GRINDWELL", "GRINFRA", "GRMOVER", "GROBTEA", "GROWW", 

    "GRPLTD", "GRSE", "GRWRHITECH", "GSFC", "GSLSU", "GSPL", "GTECJAINX", "GTL", 

    "GTLINFRA", "GTPL", "GUFICBIO", "GUJALKALI", "GUJAPOLLO", "GUJGASLTD", "GUJRAFFIA", 

    "GUJTHEM", "GULFOILLUB", "GULFPETRO", "GULPOLY", "GVPIL", "GVPTECH", "GVT&D", 

    "HAL", "HALDER", "HALEOSLABS", "HAPPSTMNDS", "HAPPYFORGE", "HARDWYN", "HARIOMPIPE", 

    "HARRMALAYA", "HARSHA", "HATHWAY", "HATSUN", "HAVELLS", "HAVISHA", "HBLENGINE", 

    "HCC", "HCG", "HCL-INSYS", "HCLTECH", "HDFCLIFE", "HEADSUP", "HECPROJECT", 

    "HEG", "HEIDELBERG", "HEMIPROP", "HERANBA", "HERITGFOOD", "HEROMOTOCO", 

    "HESTERBIO", "HEXATRADEX", "HEXT", "HFCL", "HGINFRA", "HGM", "HGS", "HIKAL", 

    "HILTON", "HIMATSEIDE", "HINDALCO", "HINDCOMPOS", "HINDCOPPER", "HINDOILEXP", 

    "HINDPETRO", "HINDUNILVR", "HINDWAREAP", "HINDZINC", "HIRECT", "HISARMETAL", 

    "HITECH", "HITECHCORP", "HLEGLAS", "HLVLTD", "HMAAGRO", "HMVL", "HNDFDS", 

    "HONASA", "HONAUT", "HONDAPOWER", "HPAL", "HPIL", "HPL", "HSCL", "HTMEDIA", 

    "HUBTOWN", "HUHTAMAKI", "HYBRIDFIN", "HYUNDAI", "IBULLSLTD", "ICDSLTD", "ICEMAKE", 

    "ICICIGI", "ICICIPRULI", "ICIL", "ICRA", "IDEA", "IDEAFORGE", "IFBAGRO", "IFBIND", 

    "IFGLEXPOR", "IGARASHI", "IGCL", "IGIL", "IGL", "IGPL", "IKIO", "IKS", "IMAGICAA", 

    "IMFA", "IMPAL", "INCREDIBLE", "INDGN", "INDHOTEL", "INDIACEM", "INDIAGLYCO", 

    "INDIAMART", "INDIANCARD", "INDIANHUME", "INDIGO", "INDIGOPNTS", "INDIQUBE", 

    "INDNIPPON", "INDOAMIN", "INDOBORAX", "INDOCO", "INDOFARM", "INDORAMA", 

    "INDOTECH", "INDOUS", "INDOWIND", "INDRAMEDCO", "INDSWFTLAB", "INDTERRAIN", 

    "INDUSTOWER", "INFOBEAN", "INFOMEDIA", "INFY", "INGERRAND", "INNOVACAP", 

    "INNOVANA", "INOXGREEN", "INOXINDIA", "INOXWIND", "INSECTICID", "INSPIRISYS", 

    "INTELLECT", "INTENTECH", "INTERARCH", "INTLCONV", "IOC", "IOLCP", "IONEXCHANG", 

    "IPCALAB", "IPL", "IRB", "IRCON", "IRCTC", "IRIS", "IRISDOREME", "IRMENERGY", 

    "ISFT", "ISGEC", "ISHANCH", "ITC", "ITCHOTELS", "ITDC", "ITI", "IVALUE", "IVP", 

    "IXIGO", "IZMO", "JAGRAN", "JAGSNPHARM", "JAIBALAJI", "JAICORPLTD", "JAINREC", 

    "JAIPURKURT", "JAMNAAUTO", "JARO", "JASH", "JAYAGROGN", "JAYBARMARU", "JAYKAY", 

    "JAYNECOIND", "JAYSREETEA", "JBCHEPHARM", "JBMA", "JETFREIGHT", "JGCHEM", "JHS", 

    "JINDALPOLY", "JINDALSAW", "JINDALSTEL", "JINDRILL", "JINDWORLD", "JISLDVREQS", 

    "JISLJALEQS", "JKCEMENT", "JKIL", "JKLAKSHMI", "JKPAPER", "JKTYRE", "JLHL", "JMA", 

    "JNKINDIA", "JOCIL", "JPPOWER", "JSL", "JSLL", "JSWCEMENT", "JSWENERGY", "JSWINFRA", 

    "JSWSTEEL", "JTEKTINDIA", "JTLIND", "JUBLCPL", "JUBLFOOD", "JUBLINGREA", 

    "JUBLPHARMA", "JUNIPER", "JUSTDIAL", "JWL", "JYOTHYLAB", "JYOTICNC", "JYOTISTRUC", 

    "KABRAEXTRU", "KAJARIACER", "KALAMANDIR", "KALPATARU", "KALYANIFRG", "KALYANKJIL", 

    "KAMATHOTEL", "KAMDHENU", "KAMOPAINTS", "KANANIIND", "KANORICHEM", "KANPRPLA", 

    "KANSAINER", "KAPSTON", "KARMAENG", "KAUSHALYA", "KAVDEFENCE", "KAYA", "KAYNES", 

    "KCP", "KCPSUGIND", "KDDL", "KEC", "KEEPLEARN", "KEI", "KELLTONTEC", "KERNEX", 

    "KESORAMIND", "KFINTECH", "KHADIM", "KILITCH", "KIMS", "KINGFA", "KIOCL", "KIRIINDUS", 

    "KIRLOSBROS", "KIRLOSENG", "KIRLOSIND", "KIRLPNU", "KITEX", "KKCL", "KMEW", "KMSUGAR", 

    "KNAGRI", "KNRCON", "KOHINOOR", "KOKUYOCMLN", "KOLTEPATIL", "KOPRAN", "KOTARISUG", 

    "KOTHARIPET", "KOTHARIPRO", "KOTYARK", "KPEL", "KPIGREEN", "KPIL", "KPITTECH", 

    "KPRMILL", "KRBL", "KREBSBIO", "KRIDHANINF", "KRISHANA", "KRISHIVAL", "KRISHNADEF", 

    "KRITI", "KRITIKA", "KRN", "KRONOX", "KROSS", "KRSNAA", "KRYSTAL", "KSB", "KSCL", 

    "KSHINTL", "KSL", "KSOLVES", "KUANTUM", "KWIL", "LAGNAM", "LAL", "LALPATHLAB", 

    "LAMBODHARA", "LANCORHOL", "LANDMARK", "LAOPALA", "LASA", "LATENTVIEW", "LATTEYS", 

    "LAURUSLABS", "LAXMICOT", "LAXMIDENTL", "LCCINFOTEC", "LEMERITE", "LEMONTREE", 

    "LENSKART", "LEXUS", "LGBBROSLTD", "LGEINDIA", "LGHL", "LIBAS", "LIBERTSHOE", 

    "LICI", "LINC", "LINCOLN", "LINDEINDIA", "LLOYDSENGG", "LLOYDSENT", "LLOYDSME", 

    "LMW", "LODHA", "LORDSCHLO", "LOTUSDEV", "LOTUSEYE", "LOVABLE", "LPDC", "LT", 

    "LTFOODS", "LTM", "LTTS", "LUMAXIND", "LUMAXTECH", "LUPIN", "LUXIND", "LXCHEM", 

    "LYKALABS", "LYPSAGEMS", "M&M", "MAANALU", "MACPOWER", "MADHAV", "MADHUCON", 

    "MADRASFERT", "MAGADSUGAR", "MAGNUM", "MAHEPC", "MAHESHWARI", "MAHLIFE", "MAHLOG", 

    "MAHSCOOTER", "MAHSEAMLES", "MAITHANALL", "MALLCOM", "MALUPAPER", "MAMATA", 

    "MANAKALUCO", "MANAKCOAT", "MANAKSIA", "MANALIPETC", "MANGLMCEM", "MANINDS", 

    "MANINFRA", "MANKIND", "MANOMAY", "MANORAMA", "MANORG", "MANUGRAPH", "MANYAVAR", 

    "MAPMYINDIA", "MARALOVER", "MARATHON", "MARICO", "MARINE", "MARKOLINES", 

    "MARKSANS", "MARUTI", "MASTEK", "MATRIMONY", "MAWANASUG", "MAXESTATES", 

    "MAXHEALTH", "MAXIND", "MAYURUNIQ", "MAZDA", "MAZDOCK", "MBAPL", "MBEL", 

    "MBLINFRA", "MCLOUD", "MEDANTA", "MEDIASSIST", "MEDICAMEQ", "MEDICO", "MEDPLUS", 

    "MEESHO", "MEGASTAR", "MENONBE", "METROBRAND", "METROPOLIS", "MFML", "MFSL", 

    "MGEL", "MGL", "MHLXMIRU", "MHRIL", "MICEL", "MIDHANI", "MIDWESTLTD", "MINDACORP", 

    "MINDTECK", "MIRCELECTR", "MIRZAINT", "MITCON", "MITTAL", "MKPL", "MMFL", "MMP", 

    "MMTC", "MOBIKWIK", "MODINATUR", "MODIRUBBER", "MODIS", "MODISONLTD", "MODTHREAD", 

    "MOHITIND", "MOIL", "MOKSH", "MOL", "MOLDTECH", "MOLDTKPAC", "MONTECARLO", 

    "MOREPENLAB", "MOSCHIP", "MOTHERSON", "MOTISONS", "MOTOGENFIN", "MPHASIS", 

    "MPSLTD", "MRF", "MRPL", "MSPL", "MSTCLTD", "MSUMI", "MTARTECH", "MTNL", "MUFTI", 

    "MUKANDLTD", "MUKKA", "MUKTAARTS", "MUNJALAU", "MUNJALSHOW", "MURUDCERA", 

    "MVGJL", "MWL", "NACLIND", "NAGREEKEXP", "NAHARINDUS", "NAHARPOLY", "NARMADA", 

    "NATCAPSUQ", "NATCOPHARM", "NATHBIOGEN", "NATIONALUM", "NAUKRI", "NAVA", 

    "NAVINFLUOR", "NAVKARCORP", "NAVKARURB", "NAVNETEDUL", "NAZARA", "NBCC", "NCC", 

    "NCLIND", "NDL", "NDLVENTURE", "NDRAUTO", "NDTV", "NECCLTD", "NECLIFE", "NELCAST", 

    "NELCO", "NEOGEN", "NEPHROPLUS", "NESCO", "NESTLEIND", "NETWEB", "NETWORK18", 

    "NEULANDLAB", "NEWGEN", "NEXTMEDIA", "NFL", "NGIL", "NGLFINE", "NH", "NHPC", 

    "NIACL", "NIBE", "NIBL", "NIITLTD", "NIITMTS", "NILAINFRA", "NILASPACES", 

    "NILKAMAL", "NIPPOBATRY", "NIRAJ", "NIRAJISPAT", "NITCO", "NITINSPIN", "NITIRAJ", 

    "NIVABUPA", "NKIND", "NLCINDIA", "NMDC", "NOCIL", "NOIDATOLL", "NORBTEAEXP", 

    "NOVAAGRI", "NPST", "NRAIL", "NRBBEARING", "NRL", "NSLNISP", "NTPC", "NTPCGREEN", 

    "NUCLEUS", "NURECA", "NUVOCO", "NYKAA", "OAL", "OBCL", "OBEROIRLTY", "OCCLLTD", 

    "ODIGMA", "OFSS", "OIL", "OLAELEC", "OLECTRA", "OMAXAUTO", "OMAXE", "OMFREIGHT", 

    "OMINFRAL", "ONEPOINT", "ONESOURCE", "ONGC", "ONMOBILE", "ONWARDTEC", "OPTIEMUS", 

    "ORBTEXP", "ORCHASP", "ORCHPHARMA", "ORICONENT", "ORIENTALTL", "ORIENTBELL", 

    "ORIENTCEM", "ORIENTCER", "ORIENTELEC", "ORIENTHOT", "ORIENTLTD", "ORIENTPPR", 

    "ORIENTTECH", "ORISSAMINE", "ORKLAINDIA", "ORTINGLOBE", "OSIAHYPER", "OSWALGREEN", 

    "OSWALPUMPS", "OSWALSEEDS", "PACEDIGITK", "PAGEIND", "PAKKA", "PANACEABIO", 

    "PANACHE", "PANAMAPET", "PANSARI", "PAR", "PARACABLES", "PARADEEP", "PARAGMILK", 

    "PARAS", "PARASPETRO", "PARKHOSPS", "PARKHOTELS", "PASHUPATI", "PASUPTAC", 

    "PATANJALI", "PATELENG", "PATELRMART", "PATINTLOG", "PAUSHAKLTD", "PAYTM", "PCBL", 

    "PCJEWELLER", "PDMJEPAPER", "PDSL", "PENIND", "PERSISTENT", "PETRONET", "PFIZER", 

    "PFOCUS", "PGEL", "PGHH", "PGHL", "PGIL", "PHOENIXLTD", "PICCADIL", "PIDILITIND", 

    "PIGL", "PIIND", "PILANIINVS", "PILITA", "PINELABS", "PIONEEREMB", "PITTIENG", 

    "PIXTRANS", "PKTEA", "PLASTIBLEN", "PLATIND", "PLAZACABLE", "PNC", "PNCINFRA", 

    "PNGJL", "POCL", "PODDARMENT", "POKARNA", "POLICYBZR", "POLYCAB", "POLYMED", 

    "POLYPLEX", "PONNIERODE", "POWERGRID", "POWERINDIA", "POWERMECH", "PPAP", "PPL", 

    "PPLPHARMA", "PRABHA", "PRAENG", "PRAJIND", "PRAKASH", "PRAKASHSTL", "PRECAM", 

    "PRECOT", "PRECWIRE", "PREMEXPLN", "PREMIERENE", "PRESTIGE", "PRICOLLTD", 

    "PRIMO", "PRINCEPIPE", "PRITI", "PRITIKAUTO", "PRIVISCL", "PROSTARM", "PROTEAN", 

    "PROZONER", "PRSMJOHNSN", "PRUDMOULI", "PSPPROJECT", "PTC", "PTCIL", "PTL", 

    "PUNJABCHEM", "PURVA", "PVP", "PVRINOX", "PVSL", "PWL", "PYRAMID", "QPOWER", 

    "QUADFUTURE", "QUESS", "QUICKHEAL", "RACLGEAR", "RADAAN", "RADHIKAJWE", 

    "RADIANTCMS", "RADICO", "RADIOCITY", "RAILTEL", "RAIN", "RAINBOW", "RAJMET", 

    "RAJOOENG", "RAJRATAN", "RAJSREESUG", "RAJTV", "RALLIS", "RAMANEWS", "RAMAPHO", 

    "RAMASTEEL", "RAMCOCEM", "RAMCOIND", "RAMCOSYS", "RAMKY", "RAMRAT", "RANASUG", 

    "RANEHOLDIN", "RATEGAIN", "RATNAMANI", "RATNAVEER", "RAYMOND", "RAYMONDLSL", 

    "RAYMONDREL", "RBA", "RBZJEWEL", "RCF", "REDINGTON", "REDTAPE", "REFEX", "REGAAL", 

    "REGENCERAM", "RELAXO", "RELCHEMQ", "RELIABLE", "RELIANCE", "RELIGARE", "RELTD", 

    "REMSONSIND", "RENUKA", "REPL", "REPRO", "RESPONIND", "RETAIL", "RGL", "RHETAN", 

    "RHIM", "RHL", "RICOAUTO", "RIIL", "RISHABH", "RITCO", "RITES", "RKDL", "RKEC", 

    "RKFORGE", "RKSWAMY", "RMDRIP", "RML", "RNBDENIMS", "ROHLTD", "ROLEXRINGS", 

    "ROLLT", "ROML", "ROSSARI", "ROSSELLIND", "ROSSTECH", "ROTO", "ROUTE", "RPEL", 

    "RPGLIFE", "RPOWER", "RPPINFRA", "RPPL", "RPSGVENT", "RPTECH", "RRKABEL", "RSWM", 

    "RSYSTEMS", "RTNINDIA", "RTNPOWER", "RUBFILA", "RUBICON", "RUBYMILLS", "RUCHINFRA", 

    "RUCHIRA", "RUPA", "RUSHIL", "RUSTOMJEE", "RVHL", "RVNL", "RVTH", "SAATVIKGL", 

    "SADBHIN", "SAFARI", "SAGARDEEP", "SAGCEM", "SAGILITY", "SAHYADRI", "SAIL", 

    "SAILIFE", "SAKAR", "SAKHTISUG", "SAKSOFT", "SALASAR", "SALONA", "SALZERELEC", 

    "SAMBHAAV", "SAMBHV", "SAMHI", "SAMPANN", "SANATHAN", "SANDESH", "SANDHAR", 

    "SANDUMA", "SANGAMIND", "SANGHVIMOV", "SANOFI", "SANOFICONR", "SANSERA", 

    "SANSTAR", "SAPPHIRE", "SARDAEN", "SAREGAMA", "SARLAPOLY", "SASKEN", "SATIA", 

    "SAURASHCEM", "SBC", "SBCL", "SBGLP", "SBILIFE", "SCHAEFFLER", "SCHAND", 

    "SCHNEIDER", "SCI", "SCILAL", "SCODATUBES", "SDBL", "SEAMECLTD", "SECMARK", 

    "SECURKLOUD", "SELMC", "SEMAC", "SENCO", "SENORES", "SEPC", "SERVOTECH", 

    "SESHAPAPER", "SETL", "SFL", "SGIL", "SGL", "SGMART", "SHADOWFAX", "SHAH", 

    "SHAHALLOYS", "SHAILY", "SHAKTIPUMP", "SHALBY", "SHALPAINTS", "SHANTI", 

    "SHANTIGEAR", "SHANTIGOLD", "SHARDACROP", "SHARDAMOTR", "SHEMAROO", "SHILCTECH", 

    "SHILPAMED", "SHIVALIK", "SHIVAMILLS", "SHIVATEX", "SHIVAUM", "SHK", "SHOPERSTOP", 

    "SHRADHA", "SHREDIGCEM", "SHREECEM", "SHREEJISPG", "SHREEPUSHK", "SHREERAMA", 

    "SHREYANIND", "SHRINGARMS", "SHRIPISTON", "SHRIRAMPPS", "SHYAMCENT", "SHYAMMETL", 

    "SIEMENS", "SIGIND", "SIGMA", "SIGMAADV", "SIGNATURE", "SIGNPOST", "SIKKO", 

    "SIL", "SILGO", "SILLYMONKS", "SILVERTUC", "SIMPLEXINF", "SINCLAIR", "SINDHUTRAD", 

    "SINTERCOM", "SIRCA", "SIS", "SIYSIL", "SJS", "SJVN", "SKFINDIA", "SKFINDUS", 

    "SKIPPER", "SKMEGGPROD", "SKYGOLD", "SMARTLINK", "SMARTWORKS", "SMLMAH", "SMLT", 

    "SMSPHARMA", "SNOWMAN", "SOBHA", "SOLARA", "SOLARINDS", "SOLARWORLD", "SOLEX", 

    "SOMANYCERA", "SOMATEX", "SOMICONVEY", "SONACOMS", "SONAMLTD", "SONATSOFTW", 

    "SOTL", "SOUTHWEST", "SPAL", "SPARC", "SPECIALITY", "SPECTRUM", "SPENCERS", 

    "SPIC", "SPLIL", "SPLPETRO", "SPMLINFRA", "SPORTKING", "SRD", "SREEL", "SRF", 

    "SRHHYPOLTD", "SRM", "SRTL", "SSDL", "SSWL", "STALLION", "STANLEY", "STAR", 

    "STARCEMENT", "STARHEALTH", "STARPAPER", "STCINDIA", "STEELCAS", "STEELXIND", 

    "STEL", "STERTOOLS", "STLNETWORK", "STLTECH", "STOVEKRAFT", "STUDDS", "STYL", 

    "STYLAMIND", "STYLEBAAZA", "STYRENIX", "SUBEXLTD", "SUBROS", "SUDARCOLOR", 

    "SUDARSCHEM", "SUDEEPPHRM", "SUKHJITS", "SULA", "SUMEETINDS", "SUMICHEM", 

    "SUNCLAY", "SUNDARAM", "SUNDRMBRAK", "SUNDRMFAST", "SUNDROP", "SUNFLAG", 

    "SUNPHARMA", "SUNTECK", "SUNTV", "SUPERHOUSE", "SUPERSPIN", "SUPRAJIT", "SUPREME", 

    "SUPREMEIND", "SUPREMEINF", "SUPRIYA", "SURAJEST", "SURAJLTD", "SURAKSHA", 

    "SURANASOL", "SURANAT&P", "SURYALAXMI", "SURYAROSNI", "SUTLEJTEX", "SUVEN", 

    "SUVIDHAA", "SUYOG", "SUZLON", "SVLL", "SVPGLOB", "SWANCORP", "SWARAJENG", 

    "SWELECTES", "SWIGGY", "SWSOLAR", "SYMPHONY", "SYNCOMF", "SYNGENE", "SYRMA", 

    "TAINWALCHM", "TAJGVK", "TALBROAUTO", "TANLA", "TARACHAND", "TARAPUR", "TARC", 

    "TARIL", "TARMAT", "TARSONS", "TASTYBITE", "TATACHEM", "TATACOMM", "TATACONSUM", 

    "TATAELXSI", "TATAPOWER", "TATASTEEL", "TATATECH", "TATVA", "TBOTEK", "TBZ", 

    "TCC", "TCI", "TCIEXP", "TCPLPACK", "TCS", "TDPOWERSYS", "TEAMLEASE", "TECHM", 

    "TECHNOE", "TECILCHEM", "TEGA", "TEJASNET", "TEMBO", "TENNIND", "TERASOFT", 

    "TEXINFRA", "TEXMOPIPES", "TEXRAIL", "TGBHOTELS", "THANGAMAYL", "THEJO", 

    "THELEELA", "THEMISMED", "THERMAX", "THOMASCOOK", "THOMASCOTT", "THYROCARE", 

    "TI", "TICL", "TIGERLOGS", "TIIL", "TIINDIA", "TIL", "TIMETECHNO", "TIMKEN", 

    "TINNARUBR", "TIPSFILMS", "TIPSMUSIC", "TIRUMALCHM", "TITAGARH", "TITAN", "TMCV", 

    "TMPV", "TNPETRO", "TNPL", "TNTELE", "TOLINS", "TORNTPHARM", "TORNTPOWER", 

    "TOTAL", "TOUCHWOOD", "TPHQ", "TPLPLASTEH", "TRACXN", "TRANSRAILL", "TRANSWORLD", 

    "TRAVELFOOD", "TREEHOUSE", "TREJHARA", "TREL", "TRENT", "TRF", "TRIDENT", 

    "TRIGYN", "TRITURBINE", "TRIVENI", "TRUALT", "TTKHLTCARE", "TTKPRESTIG", "TTL", 

    "TTML", "TVSELECT", "TVSHLTD", "TVSMOTOR", "TVSSCS", "TVSSRICHAK", "TVTODAY", 

    "TVVISION", "UBL", "UCAL", "UDS", "UEL", "UFBL", "UFLEX", "UFO", "UGARSUGAR", 

    "ULTRACEMCO", "UMAEXPORTS", "UMIYA-MRO", "UNICHEMLAB", "UNIDT", "UNIECOM", 

    "UNIENTER", "UNIMECH", "UNIPARTS", "UNITDSPR", "UNITECH", "UNITEDPOLY", 

    "UNITEDTEA", "UNIVASTU", "UNIVCABLES", "UNOMINDA", "UPL", "URAVIDEF", "URBANCO", 

    "URJA", "USHAMART", "USK", "UTLSOLAR", "UTTAMSUGAR", "V2RETAIL", "VADILALIND", 

    "VAIBHAVGBL", "VAKRANGEE", "VALIANTORG", "VARDHACRLC", "VARROC", "VASCONEQ", 

    "VASWANI", "VBL", "VCL", "VEDL", "VEEDOL", "VENKEYS", "VENTIVE", "VENUSPIPES", 

    "VENUSREM", "VERANDA", "VERTOZ", "VESUVIUS", "VETO", "VGL", "VGUARD", "VIDHIING", 

    "VIDYAWIRES", "VIJAYA", "VIKASECO", "VIKASLIFE", "VIKRAMSOLR", "VIKRAN", 

    "VIMTALABS", "VINATIORGA", "VINCOFE", "VINDHYATEL", "VINNY", "VINYLINDIA", 

    "VIPCLOTHNG", "VIPIND", "VIPULLTD", "VIRINCHI", "VISAKAIND", "VISHNU", "VISHWARAJ", 

    "VIVIDHA", "VIYASH", "VMART", "VMM", "VMSTMT", "VOLTAMP", "VOLTAS", "VRAJ", 

    "VRLLOG", "VSSL", "VSTIND", "VSTL", "VSTTILLERS", "VTL", "WAAREEENER", "WAAREERTL", 

    "WABAG", "WAKEFIT", "WALCHANNAG", "WCIL", "WEBELSOLAR", "WEIZMANIND", "WEL", 

    "WELCORP", "WELENT", "WELSPUNLIV", "WENDT", "WESTLIFE", "WEWIN", "WEWORK", 

    "WHEELS", "WHIRLPOOL", "WINDLAS", "WINDMACHIN", "WIPL", "WIPRO", "WOCKPHARMA", 

    "WONDERLA", "WORTHPERI", "WSI", "WSTCSTPAPR", "XCHANGING", "XELPMOC", "XPROINDIA", 

    "XTGLOBAL", "YASHO", "YATHARTH", "YATRA", "YUKEN", "ZAGGLE", "ZEEL", "ZEELEARN", 

    "ZEEMEDIA", "ZENITHEXPO", "ZENITHSTL", "ZENSARTECH", "ZENTEC", "ZFCVINDIA", 

    "ZIMLAB", "ZODIACLOTH", "ZOTA", "ZUARI", "ZUARIIND", "ZYDUSLIFE", "ZYDUSWELL",

    "PNGSREVA", "OMNI", "INA", "SEDEMAC", "AEPL", "MARSONS", "RSL", "SINGERIND", 

    "INNOVISION", "GSPCROP", "BCPL", "CMPDI"]



# # Sector Mapping extracted 

SECTORS = {

    "20MICRONS": "Chemicals", "3IINFOLTD": "Software & IT Services", "3MINDIA": "Consumer Goods",

    "63MOONS": "Software & IT Services", "A2ZINFRA": "Construction & Engineering",

    "AAATECH": "Software & IT Services", "ABB": "Machinery", "ABBOTINDIA": "Pharmaceuticals",

    "ACC": "Construction Materials", "ADANIENT": "Diversified Wholesale",

    "ADANIPORTS": "Transport Infrastructure", "ASHOKLEY": "Machinery", "ASIANPAINT": "Chemicals",

    "BAJAJ-AUTO": "Automobiles", "BHARTIARTL": "Telecommunications", "CIPLA": "Pharmaceuticals",

    "COALINDIA": "Coal", "HCLTECH": "Software & IT Services", "HDFCLIFE": "Insurance",

    "HINDALCO": "Metals & Mining", "HINDUNILVR": "Personal Products", "INFY": "Software & IT Services",

    "ITC": "Food & Tobacco", "JSWSTEEL": "Metals & Mining", "LT": "Construction & Engineering",

    "MARUTI": "Automobiles", "NESTLEIND": "Food & Tobacco", "NTPC": "Electrical Utilities",

    "ONGC": "Oil & Gas", "POWERGRID": "Electrical Utilities", "RELIANCE": "Oil & Gas",

    "SBILIFE": "Insurance", "SUNPHARMA": "Pharmaceuticals", "TATASTEEL": "Metals & Mining",

    "TCS": "Software & IT Services", "TECHM": "Software & IT Services", "TITAN": "Textiles & Apparel",

    "ULTRACEMCO": "Construction Materials", "WIPRO": "Software & IT Services","AARNAV": "Textiles & Apparel", "AARON": "Machinery", "AARTECH": "Machinery",

    "AARTIDRUGS": "Pharmaceuticals", "AARTIIND": "Chemicals", "AARTIPHARM": "Pharmaceuticals",

    "AARTISURF": "Chemicals", "AARVI": "Professional Services", "ABCAPITAL": "Insurance",

    "ABCOTS": "Textiles & Apparel", "ABDL": "Beverages", "ABFRL": "Specialty Retailers",

    "ABINFRA": "Construction & Engineering", "ABLBL": "Specialty Retailers", "ABMINTLLTD": "Chemicals",

    "ABREL": "Paper & Forest Products", "ACCELYA": "Software & IT Services", 

    "ACCURACY": "Logistics", "ACE": "Machinery", "ACEINTEG": "Professional Services",

    "ACI": "Chemicals", "ACL": "Construction Materials", "ACMESOLAR": "Electrical Utilities",

    "ACUTAAS": "Chemicals", "ADANIENSOL": "Electrical Utilities", "ADANIGREEN": "Electrical Utilities",

    "ADANIPOWER": "Electrical Utilities", "ADFFOODS": "Food & Tobacco", "ADL": "Paper & Forest Products",

    "ADOR": "Machinery", "ADROITINFO": "Software & IT Services", "ADSL": "Software & IT Services",

    "ADVAIT": "Machinery", "ADVANCE": "Chemicals", "ADVANIHOTR": "Hotels & Entertainment",

    "ADVENTHTL": "Hotels & Entertainment", "ADVENZYMES": "Chemicals", "AEGISLOG": "Oil & Gas Services",

    "AEGISVOPAK": "Logistics", "AEQUS": "Defense", "AEROENTER": "Metals & Mining",

    "AEROFLEX": "Metals & Mining", "AERONEU": "Chemicals", "AETHER": "Chemicals",

    "AFCONS": "Construction & Engineering", "AFFLE": "Media & Publishing", "AGARIND": "Chemicals",

    "AGARWALEYE": "Healthcare Services", "AGI": "Containers & Packaging", "AGIIL": "Real Estate",

    "AGRITECH": "Food & Tobacco", "AGROPHOS": "Chemicals", "AHCL": "Pharmaceuticals",

    "AHLADA": "Construction Supplies", "AHLEAST": "Hotels & Entertainment", "AHLUCONT": "Construction & Engineering",

    "AIAENG": "Machinery", "AIRAN": "Software & IT Services", "AIROLAM": "Paper & Forest Products",

    "AJANTPHARM": "Pharmaceuticals", "AJAXENGG": "Machinery", "AJMERA": "Real Estate",

    "AJOONI": "Food & Tobacco", "AKASH": "Construction & Engineering", "AKG": "Food & Drug Retailing",

    "AKI": "Textiles & Apparel", "AKSHAR": "Textiles & Apparel", "AKSHARCHEM": "Chemicals",

    "AKUMS": "Pharmaceuticals", "ALANKIT": "Software & IT Services", "ALBERTDAVD": "Pharmaceuticals",

    "ALEMBICLTD": "Real Estate", "ALGOQUANT": "Fintech", "ALICON": "Metals & Mining",

    "ALIVUS": "Pharmaceuticals", "ALKALI": "Chemicals", "ALKEM": "Pharmaceuticals",

    "ALKYLAMINE": "Chemicals", "ALLCARGO": "Logistics", "ALLDIGI": "Software & IT Services",

    "ALLTIME": "Chemicals", "ALOKINDS": "Textiles & Apparel", "ALPA": "Pharmaceuticals",

    "ALPHAGEO": "Metals & Mining", "AMAGI": "Software & IT Services", "AMANTA": "Pharmaceuticals",

    "AMBER": "Machinery", "AMBICAAGAR": "Personal Products", "AMBIKCO": "Textiles & Apparel",

    "AMBUJACEM": "Construction Materials", "AMDIND": "Containers & Packaging", "AMJLAND": "Real Estate",

    "AMNPLST": "Chemicals", "AMRUTANJAN": "Pharmaceuticals", "ANANTRAJ": "Real Estate",

    "ANDHRAPAP": "Paper & Forest Products", "ANDHRSUGAR": "Chemicals", "ANMOL": "Coal",

    "ANTELOPUS": "Oil & Gas", "ANTGRAPHIC": "Containers & Packaging", "ANTHEM": "Pharmaceuticals",

    "ANUHPHR": "Pharmaceuticals", "ANUP": "Machinery", "ANURAS": "Chemicals",

    "APARINDS": "Machinery", "APCL": "Construction Materials", "APCOTEXIND": "Chemicals",

    "APEX": "Food & Tobacco", "APLAPOLLO": "Metals & Mining", "APLLTD": "Pharmaceuticals",

    "APOLLO": "Defense", "APOLLOHOSP": "Healthcare Services", "APOLLOPIPE": "Construction Supplies",

    "APOLLOTYRE": "Auto Parts", "APOLSINHOT": "Hotels & Entertainment", "APTECHT": "Education Services",

    "AQYLON": "Media & Publishing", "ARCHIDPLY": "Paper & Forest Products", "ARCHIES": "Specialty Retailers",

    "ARE&M": "Machinery", "ARENTERP": "Professional Services", "ARFIN": "Metals & Mining",

    "ARIES": "Chemicals", "ARIHANTSUP": "Real Estate", "ARIS": "Software & IT Services",

    "ARKADE": "Real Estate", "AROGRANITE": "Construction Materials", "ARROWGREEN": "Containers & Packaging",

    "ARTEMISMED": "Healthcare Services", "ARTNIRMAN": "Real Estate", "ARVEE": "Chemicals",

    "ARVIND": "Textiles & Apparel", "ARVINDFASN": "Specialty Retailers", "ARVSMART": "Real Estate",

    "ASAHIINDIA": "Auto Parts", "ASAHISONG": "Chemicals", "ASAL": "Auto Parts",

    "ASALCBR": "Beverages", "ASHAPURMIN": "Metals & Mining", "ASHIANA": "Real Estate",

    "ASHIMASYN": "Real Estate", "ASHOKA": "Construction & Engineering", "ASHOKAMET": "Metals & Mining",

    "ASIANENE": "Oil & Gas Services", "ASIANHOTNR": "Hotels & Entertainment", "ASIANTILES": "Construction Supplies",

    "ASKAUTOLTD": "Auto Parts", "ASMS": "Software & IT Services", "ASPINWALL": "Logistics",

    "ASTEC": "Chemicals", "ASTERDM": "Healthcare Services", "ASTRAL": "Construction Supplies",

    "ASTRAMICRO": "Electronic Parts", "ASTRAZEN": "Pharmaceuticals", "ATALREAL": "Construction & Engineering",

    "ATAM": "Machinery", "ATGL": "Gas Utilities", "ATHERENERG": "Leisure Products",

    "ATL": "Transport Infrastructure", "ATLANTAA": "Construction & Engineering", "ATLANTAELE": "Machinery",

    "ATLASCYCLE": "Leisure Products", "ATUL": "Chemicals", "ATULAUTO": "Automobiles",

    "AURIGROW": "Machinery", "AURIONPRO": "Software & IT Services", "AUROPHARMA": "Pharmaceuticals",

    "AURUM": "Real Estate", "AUTOAXLES": "Auto Parts", "AUTOIND": "Auto Parts",

    "AVALON": "Electronic Parts", "AVANTEL": "Communications", "AVANTIFEED": "Food & Tobacco",

    "AVG": "Logistics", "AVL": "Specialty Retailers", "AVROIND": "Household Goods",

    "AVTNPL": "Food & Tobacco", "AWFIS": "Real Estate", "AWHCL": "Professional Services",

    "AWL": "Food & Tobacco", "AXISCADES": "Professional Services", "AXITA": "Textiles & Apparel",

    "AYMSYNTEX": "Textiles & Apparel", "AZAD": "Machinery", "BAFNAPH": "Pharmaceuticals",

    "BAGFILMS": "Media & Publishing", "BAJAJCON": "Personal Products", "BAJAJELEC": "Household Goods",

    "BAJAJHCARE": "Pharmaceuticals", "BAJAJHIND": "Food & Tobacco", "BAJAJHLDNG": "Holding Companies",

    "BAJAJINDEF": "Machinery", "BAJEL": "Construction & Engineering", "BALAJEE": "Containers & Packaging",

    "BALAJITELE": "Media & Publishing", "BALAMINES": "Chemicals", "BALKRISHNA": "Paper & Forest Products",

    "BALKRISIND": "Auto Parts", "BALMLAWRIE": "Consumer Goods", "BALPHARMA": "Pharmaceuticals",

    "BALRAMCHIN": "Food & Tobacco", "BALUFORGE": "Machinery", "BANARBEADS": "Textiles & Apparel",

    "BANARISUG": "Food & Tobacco", "BANCOINDIA": "Auto Parts", "BANG": "Textiles & Apparel",

    "BANSALWIRE": "Metals & Mining", "BANSWRAS": "Textiles & Apparel", "BASF": "Chemicals",

    "BASML": "Textiles & Apparel", "BATAINDIA": "Textiles & Apparel", "BAYERCROP": "Chemicals",

    "BBL": "Machinery", "BBOX": "Software & IT Services", "BBTC": "Food & Tobacco",

    "BBTCL": "Containers & Packaging", "BCG": "Media & Publishing", "BCLIND": "Food & Tobacco",

    "BCONCEPTS": "Textiles & Apparel", "BDL": "Defense", "BEARDSELL": "Construction Supplies",

    "BECTORFOOD": "Food & Tobacco", "BEDMUTHA": "Metals & Mining", "BEL": "Defense",

    "BELLACASA": "Household Goods", "BELRISE": "Auto Parts", "BEML": "Machinery",

    "BEPL": "Chemicals", "BERGEPAINT": "Chemicals", "BESTAGRO": "Chemicals",

    "BETA": "Pharmaceuticals", "BFUTILITIE": "Construction & Engineering", "BHAGCHEM": "Chemicals",

    "BHAGERIA": "Chemicals", "BHANDARI": "Textiles & Apparel", "BHARATCOAL": "Metals & Mining",

    "BHARATFORG": "Metals & Mining", "BHARATGEAR": "Auto Parts", "BHARATRAS": "Chemicals",

    "BHARATSE": "Auto Parts", "BHARATWIRE": "Metals & Mining", "BHARTIHEXA": "Telecom",

    "BHEL": "Machinery", "BIGBLOC": "Construction Materials", "BIKAJI": "Food & Tobacco",

    "BIL": "Textiles & Apparel", "BIOCON": "Biotechnology", "BIOFILCHEM": "Pharmaceuticals",

    "BIRLACORPN": "Construction Materials", "BIRLANU": "Construction Supplies", "BLACKBUCK": "Software & IT Services",

    "BLAL": "Holding Companies", "BLISSGVS": "Pharmaceuticals", "BLKASHYAP": "Construction & Engineering",

    "BLS": "Professional Services", "BLSE": "Software & IT Services", "BLUEDART": "Logistics",

    "BLUEJET": "Pharmaceuticals", "BLUESTARCO": "Machinery", "BLUESTONE": "Textiles & Apparel",

    "BLUSPRING": "Professional Services", "BMWVENTLTD": "Metals & Mining", "BODALCHEM": "Chemicals",

    "BOMDYEING": "Textiles & Apparel", "BONLON": "Metals & Mining", "BORANA": "Textiles & Apparel",

    "BOROLTD": "Household Goods", "BORORENEW": "Renewable Energy", "BOROSCI": "Healthcare Equipment",

    "BOSCH-HCIL": "Household Goods", "BOSCHLTD": "Auto Parts", "BPCL": "Oil & Gas",

    "BPL": "Consumer Electronics", "BRIGADE": "Real Estate", "BRIGHOTEL": "Hotels & Entertainment",

    "BRNL": "Construction & Engineering", "BSHSL": "Food & Tobacco", "BSL": "Textiles & Apparel",

    "BSOFT": "Software & IT Services", "BTML": "Media & Publishing", "BUILDPRO": "Construction Supplies",

    "BUTTERFLY": "Household Goods", "BVCL": "Construction Materials", "BYKE": "Hotels & Entertainment",

    "CALSOFT": "Software & IT Services", "CAMLINFINE": "Chemicals", "CAMPUS": "Textiles & Apparel",

    "CAMS": "Professional Services", "CANHLIFE": "Insurance", "CANTABIL": "Textiles & Apparel",

    "CAPACITE": "Construction & Engineering", "CAPILLARY": "Software & IT Services", "CAPLIPOINT": "Pharmaceuticals",

    "CARBORUNIV": "Construction Materials", "CARERATING": "Professional Services", "CARRARO": "Auto Parts",

    "CARTRADE": "Software & IT Services", "CARYSIL": "Construction Supplies", "CASTROLIND": "Oil & Gas",

    "CCAVENUE": "Fintech", "CCCL": "Construction & Engineering", "CCHHL": "Hotels & Entertainment",

    "CCL": "Food & Tobacco", "CEATLTD": "Auto Parts", "CEIGALL": "Construction & Engineering",

    "CEINSYS": "Software & IT Services", "CELEBRITY": "Textiles & Apparel", "CELLO": "Household Goods",

    "CEMPRO": "Construction & Engineering", "CENTENKA": "Textiles & Apparel", "CENTEXT": "Metals & Mining",

    "CENTUM": "Machinery", "CENTURYPLY": "Paper & Forest Products", "CERA": "Construction Supplies",

    "CESC": "Electrical Utilities", "CEWATER": "Water Utilities", "CGPOWER": "Machinery",

    "CHALET": "Hotels & Entertainment", "CHAMBLFERT": "Chemicals", "CHEMBOND": "Chemicals",

    "CHEMBONDCH": "Chemicals", "CHEMCON": "Chemicals", "CHEMFAB": "Chemicals",

    "CHEMPLASTS": "Chemicals", "CHENNPETRO": "Oil & Gas", "CHEVIOT": "Textiles & Apparel",

    "CIEINDIA": "Auto Parts", "CIGNITITEC": "Software & IT Services", "CINELINE": "Hotels & Entertainment",

    "CINEVISTA": "Media & Publishing", "CLEAN": "Chemicals", "CLEANMAX": "Electrical Utilities",

    "CLEDUCATE": "Personal Products", "CLSEL": "Food & Tobacco", "CMSINFO": "Professional Services",

    "CNL": "Professional Services", "COASTCORP": "Food & Tobacco", "COCHINSHIP": "Machinery",

    "COFFEEDAY": "Hotels & Entertainment", "COHANCE": "Pharmaceuticals", "COMPUSOFT": "Software & IT Services",

    "COMSYN": "Containers & Packaging", "CONCORDBIO": "Pharmaceuticals", "CONFIPET": "Oil & Gas",

    "CONTROLPR": "Machinery", "CORALFINAC": "Construction & Engineering", "CORDSCABLE": "Machinery",

    "COROMANDEL": "Chemicals", "CORONA": "Pharmaceuticals", "COSMOFIRST": "Containers & Packaging",

    "COUNCODOS": "Construction & Engineering", "CPCAP": "Education Services", "CPEDU": "Education Services",

    "CPPLUS": "Professional Services", "CRAFTSMAN": "Machinery", "CREATIVEYE": "Media & Publishing",

    "CRISIL": "Professional Services", "CRIZAC": "Education Services", "CROMPTON": "Household Goods",

    "CROWN": "Professional Services", "CTE": "Software & IT Services", "CUBEXTUB": "Metals & Mining",

    "CUMMINSIND": "Auto Parts", "CUPID": "Personal Products", "CYBERMEDIA": "Media & Publishing",

    "CYBERTECH": "Software & IT Services", "CYIENT": "Software & IT Services", "CYIENTDLM": "Machinery",

    "DABUR": "Personal Products", "DALBHARAT": "Construction Materials", "DALMIASUG": "Food & Tobacco",

    "DAMODARIND": "Textiles & Apparel", "DANGEE": "Food & Tobacco", "DATAMATICS": "Software & IT Services",

    "DATAPATTNS": "Defense", "DAVANGERE": "Food & Tobacco", "DBCORP": "Media & Publishing",

    "DBEIL": "Construction & Engineering", "DBL": "Construction & Engineering", "DBREALTY": "Real Estate",

    "DCAL": "Pharmaceuticals", "DCM": "Metals & Mining", "DCMNVL": "Textiles & Apparel",

    "DCMSHRIRAM": "Chemicals", "DCMSRIND": "Food & Tobacco", "DCW": "Chemicals",

    "DCXINDIA": "Defense", "DDEVPLSTIK": "Chemicals", "DECCANCE": "Construction Materials",

    "DEEDEV": "Construction Supplies", "DEEPAKFERT": "Chemicals", "DEEPAKNTR": "Chemicals",

    "DEEPINDS": "Oil & Gas Services", "DELHIVERY": "Logistics", "DELTACORP": "Hotels & Entertainment",

    "DELTAMAGNT": "Machinery", "DEN": "Media & Publishing", "DENORA": "Machinery",

    "DENTA": "Construction & Engineering", "DEVIT": "Software & IT Services", "DEVX": "Professional Services",

    "DEVYANI": "Hotels & Entertainment", "DGCONTENT": "Media & Publishing", "DHAMPURSUG": "Food & Tobacco",

    "DHANUKA": "Chemicals", "DHARMAJ": "Chemicals", "DHRUV": "Construction & Engineering",

    "DHUNINV": "Chemicals", "DIACABS": "Machinery", "DIAMINESQ": "Chemicals",

    "DIAMONDYD": "Food & Tobacco", "DICIND": "Chemicals", "DIFFNKG": "Machinery",

    "DIGIDRIVE": "Software & IT Services", "DIGITIDE": "Software & IT Services", "DIGJAMLMTD": "Textiles & Apparel",

    "DIVGIITTS": "Auto Parts", "DIXON": "Consumer Electronics", "DJML": "Professional Services",

    "DLF": "Real Estate", "DLINKINDIA": "Communications", "DMART": "Food & Drug Retailing",

    "DMCC": "Chemicals", "DNAMEDIA": "Media & Publishing", "DODLA": "Food & Tobacco",

    "DOLLAR": "Textiles & Apparel", "DOLPHIN": "Oil & Gas Services", "DOMS": "Professional Services",

    "DONEAR": "Textiles & Apparel", "DPABHUSHAN": "Specialty Retailers", "DPSCLTD": "Electrical Utilities",

    "DPWIRES": "Metals & Mining", "DRCSYSTEMS": "Software & IT Services", "DREAMFOLKS": "Transport Infrastructure",

    "DREDGECORP": "Transport Infrastructure", "DSSL": "Software & IT Services", "DTIL": "Food & Tobacco",

    "DVL": "Chemicals", "DWARKESH": "Food & Tobacco", "DYCL": "Machinery",

    "DYNAMATECH": "Auto Parts", "DYNPRO": "Chemicals", "E2E": "Software & IT Services",

    "EASEMYTRIP": "Hotels & Entertainment", "EBGNG": "Consumer Electronics", "ECLERX": "Professional Services",

    "ECOSMOBLTY": "Passenger Transportation", "EFCIL": "Real Estate", "EIDPARRY": "Chemicals",

    "EIEL": "Water Utilities", "EIFFL": "Food & Tobacco", "EIHAHOTELS": "Hotels & Entertainment",

    "EIHOTEL": "Hotels & Entertainment", "EIMCOELECO": "Metals & Mining", "EKC": "Machinery",

    "ELDEHSG": "Real Estate", "ELECON": "Machinery", "ELECTCAST": "Metals & Mining",

    "ELECTHERM": "Metals & Mining", "ELGIEQUIP": "Machinery", "ELGIRUBCO": "Auto Parts",

    "ELIN": "Machinery", "ELLEN": "Renewable Energy", "EMAMIPAP": "Paper & Forest Products",

    "EMBDL": "Real Estate", "EMCURE": "Pharmaceuticals", "EMIL": "Specialty Retailers",

    "EMMBI": "Containers & Packaging", "EMMVEE": "Renewable Energy", "EMSLIMITED": "Construction & Engineering",

    "EMUDHRA": "Software & IT Services", "ENDURANCE": "Auto Parts", "ENERGYDEV": "Electrical Utilities",

    "ENGINERSIN": "Construction & Engineering", "ENIL": "Media & Publishing", "ENRIN": "Electrical Utilities",

    "ENTERO": "Healthcare Equipment", "EPACK": "Household Goods", "EPACKPEB": "Construction & Engineering",

    "EPIGRAL": "Chemicals", "EPL": "Containers & Packaging", "ERIS": "Pharmaceuticals",

    "ESABINDIA": "Machinery", "ESCORTS": "Machinery", "ESSARSHPNG": "Logistics",

    "ESSENTIA": "Textiles & Apparel", "ESTER": "Chemicals", "ETERNAL": "Software & IT Services",

    "ETHOSLTD": "Specialty Retailers", "EUREKAFORB": "Professional Services", "EUROBOND": "Metals & Mining",

    "EUROPRATIK": "Specialty Retailers", "EUROTEXIND": "Textiles & Apparel", "EVEREADY": "Machinery",

    "EVERESTIND": "Construction Supplies", "EXCELINDUS": "Chemicals", "EXCELSOFT": "Software & IT Services",

    "EXICOM": "Machinery", "EXIDEIND": "Auto Parts", "EXPLEOSOL": "Software & IT Services",

    "EXXARO": "Construction Supplies", "FABTECH": "Pharmaceuticals", "FACT": "Chemicals",

    "FAIRCHEMOR": "Chemicals", "FAZE3Q": "Household Goods", "FCL": "Chemicals",

    "FDC": "Pharmaceuticals", "FIBERWEB": "Textiles & Apparel", "FIEMIND": "Auto Parts",

    "FILATEX": "Textiles & Apparel", "FINCABLES": "Machinery", "FINEORG": "Chemicals",

    "FINPIPE": "Construction Supplies", "FIRSTCRY": "Specialty Retailers", "FISCHER": "Healthcare Equipment",

    "FLAIR": "Professional Services", "FLEXITUFF": "Containers & Packaging", "FLUOROCHEM": "Chemicals",

    "FMGOETZE": "Auto Parts", "FMNL": "Real Estate", "FOCUS": "Construction Supplies",

    "FOODSIN": "Food & Tobacco", "FORCEMOT": "Auto Parts", "FORTIS": "Healthcare Services",

    "FOSECOIND": "Chemicals", "FRACTAL": "Software & IT Services", "FSL": "Professional Services",

    "GABRIEL": "Auto Parts", "GAEL": "Food & Tobacco", "GAIL": "Gas Utilities",

    "GALAPREC": "Machinery", "GALAXYSURF": "Chemicals", "GALLANTT": "Metals & Mining",

    "GANDHAR": "Oil & Gas", "GANDHITUBE": "Metals & Mining", "GANECOS": "Textiles & Apparel",

    "GANESHBE": "Chemicals", "GANESHCP": "Food & Tobacco", "GANESHHOU": "Real Estate",

    "GANGAFORGE": "Metals & Mining", "GARFIBRES": "Textiles & Apparel", "GARUDA": "Construction & Engineering",

    "GATECH": "Professional Services", "GATECHDVR": "Professional Services", "GATEWAY": "Logistics",

    "GAYAHWS": "Construction & Engineering", "GEECEE": "Real Estate", "GEEKAYWIRE": "Machinery",

    "GENCON": "Construction & Engineering", "GENESYS": "Software & IT Services", "GENUSPAPER": "Paper & Forest Products",

    "GENUSPOWER": "Machinery", "GESHIP": "Oil & Gas Services", "GFLLIMITED": "Hotels & Entertainment",

    "GHCL": "Chemicals", "GHCLTEXTIL": "Textiles & Apparel", "GICL": "Logistics",

    "GICRE": "Insurance", "GILLANDERS": "Textiles & Apparel", "GILLETTE": "Personal Products",

    "GINNIFILA": "Textiles & Apparel", "GIPCL": "Electrical Utilities", "GKENERGY": "Construction & Engineering",

    "GKSL": "Healthcare Services", "GKWLIMITED": "Real Estate", "GLAND": "Pharmaceuticals",

    "GLAXO": "Pharmaceuticals", "GLENMARK": "Pharmaceuticals", "GLOBAL": "Education Services",

    "GLOBALVECT": "Oil & Gas Services", "GLOBE": "Textiles & Apparel", "GLOBUSSPR": "Beverages",

    "GLOSTERLTD": "Textiles & Apparel", "GLOTTIS": "Logistics", "GMBREW": "Beverages",

    "GMDCLTD": "Coal", "GMMPFAUDLR": "Machinery", "GMRAIRPORT": "Transport Infrastructure",

    "GMRP&UI": "Electrical Utilities", "GNA": "Auto Parts", "GNFC": "Chemicals",

    "GOACARBON": "Oil & Gas", "GOCLCORP": "Chemicals", "GOCOLORS": "Specialty Retailers",

    "GODAVARIB": "Chemicals", "GODFRYPHLP": "Food & Tobacco", "GODIGIT": "Insurance",

    "GODREJAGRO": "Food & Tobacco", "GODREJCP": "Personal Products", "GODREJIND": "Consumer Goods",

    "GODREJPROP": "Real Estate", "GOKEX": "Textiles & Apparel", "GOKUL": "Food & Tobacco",

    "GOKULAGRO": "Food & Tobacco", "GOLDIAM": "Textiles & Apparel", "GOLDTECH": "Software & IT Services",

    "GOODLUCK": "Metals & Mining", "GOPAL": "Food & Tobacco", "GOYALALUM": "Metals & Mining",

    "GPIL": "Metals & Mining", "GPPL": "Transport Infrastructure", "GPTHEALTH": "Healthcare Services",

    "GPTINFRA": "Construction & Engineering", "GRANULES": "Pharmaceuticals", "GRAPHITE": "Machinery",

    "GRAVITA": "Metals & Mining", "GREAVESCOT": "Machinery", "GREENLAM": "Paper & Forest Products",

    "GREENPANEL": "Paper & Forest Products", "GREENPLY": "Paper & Forest Products", "GREENPOWER": "Electrical Utilities",

    "GRINDWELL": "Machinery", "GRINFRA": "Construction & Engineering", "GRMOVER": "Food & Tobacco",

    "GROBTEA": "Food & Tobacco", "GROWW": "Fintech", "GRPLTD": "Auto Parts",

    "GRSE": "Defense", "GRWRHITECH": "Chemicals", "GSFC": "Chemicals",

    "GSLSU": "Construction Supplies", "GSPL": "Gas Utilities", "GTECJAINX": "Software & IT Services",

    "GTL": "Telecom", "GTLINFRA": "Telecom", "GTPL": "Media & Publishing",

    "GUFICBIO": "Pharmaceuticals", "GUJALKALI": "Chemicals", "GUJAPOLLO": "Metals & Mining",

    "GUJRAFFIA": "Chemicals", "GUJTHEM": "Pharmaceuticals", "GULFOILLUB": "Oil & Gas",

    "GULFPETRO": "Oil & Gas", "GULPOLY": "Chemicals", "GVPIL": "Construction & Engineering",

    "GVPTECH": "Software & IT Services", "GVT&D": "Machinery", "HAL": "Defense",

    "HALDER": "Food & Tobacco", "HALEOSLABS": "Pharmaceuticals", "HAPPSTMNDS": "Software & IT Services",

    "HAPPYFORGE": "Auto Parts", "HARDWYN": "Metals & Mining", "HARIOMPIPE": "Metals & Mining",

    "HARRMALAYA": "Food & Tobacco", "HARSHA": "Machinery", "HATHWAY": "Media & Publishing",

    "HATSUN": "Food & Tobacco", "HAVELLS": "Machinery", "HAVISHA": "Hotels & Entertainment",

    "HBLENGINE": "Machinery", "HCC": "Construction & Engineering", "HCG": "Healthcare Services",

    "HCL-INSYS": "Communications", "HEADSUP": "Specialty Retailers", "HECPROJECT": "Construction & Engineering",

    "HEG": "Machinery", "HEIDELBERG": "Construction Materials", "HEMIPROP": "Real Estate",

    "HERANBA": "Chemicals", "HERITGFOOD": "Food & Tobacco", "HEROMOTOCO": "Auto Parts",

    "HESTERBIO": "Pharmaceuticals", "HEXATRADEX": "Diversified Wholesale", "HEXT": "Software & IT Services",

    "HFCL": "Communications", "HGINFRA": "Construction & Engineering", "HGM": "Software & IT Services",

    "HGS": "Software & IT Services", "HIKAL": "Pharmaceuticals", "HILTON": "Metals & Mining",

    "HIMATSEIDE": "Textiles & Apparel", "HINDCOMPOS": "Auto Parts", "HINDCOPPER": "Metals & Mining",

    "HINDOILEXP": "Oil & Gas", "HINDPETRO": "Oil & Gas", "HINDWAREAP": "Construction Supplies",

    "HINDZINC": "Metals & Mining", "HIRECT": "Machinery", "HISARMETAL": "Metals & Mining",

    "HITECH": "Metals & Mining", "HITECHCORP": "Containers & Packaging", "HLEGLAS": "Machinery",

    "HLVLTD": "Hotels & Entertainment", "HMAAGRO": "Food & Drug Retailing", "HMVL": "Media & Publishing",

    "HNDFDS": "Food & Tobacco", "HONASA": "Specialty Retailers", "HONAUT": "Electronic Parts",

    "HONDAPOWER": "Machinery", "HPAL": "Chemicals", "HPIL": "Chemicals",

    "HPL": "Machinery", "HSCL": "Chemicals", "HTMEDIA": "Media & Publishing",

    "HUBTOWN": "Real Estate", "HUHTAMAKI": "Containers & Packaging", "HYBRIDFIN": "Professional Services",

    "HYUNDAI": "Auto Parts", "IBULLSLTD": "Software & IT Services", "ICDSLTD": "Real Estate",

    "ICEMAKE": "Machinery", "ICICIGI": "Insurance", "ICICIPRULI": "Insurance",

    "ICIL": "Textiles & Apparel", "ICRA": "Professional Services", "IDEA": "Telecom",

    "IDEAFORGE": "Defense", "IFBAGRO": "Beverages", "IFBIND": "Household Goods",

    "IFGLEXPOR": "Construction Materials", "IGARASHI": "Auto Parts", "IGCL": "Chemicals",

    "IGIL": "Professional Services", "IGL": "Gas Utilities", "IGPL": "Chemicals",

    "IKIO": "Machinery", "IKS": "Software & IT Services", "IMAGICAA": "Hotels & Entertainment",

    "IMFA": "Metals & Mining", "IMPAL": "Auto Parts", "INCREDIBLE": "Metals & Mining",

    "INDGN": "Professional Services", "INDHOTEL": "Hotels & Entertainment", "INDIACEM": "Construction Materials",

    "INDIAGLYCO": "Chemicals", "INDIAMART": "Software & IT Services", "INDIANCARD": "Machinery",

    "INDIANHUME": "Construction & Engineering", "INDIGO": "Passenger Transportation", "INDIGOPNTS": "Chemicals",

    "INDIQUBE": "Real Estate", "INDNIPPON": "Auto Parts", "INDOAMIN": "Chemicals",

    "INDOBORAX": "Chemicals", "INDOCO": "Pharmaceuticals", "INDOFARM": "Machinery",

    "INDORAMA": "Textiles & Apparel", "INDOTECH": "Machinery", "INDOUS": "Biotechnology",

    "INDOWIND": "Electrical Utilities", "INDRAMEDCO": "Healthcare Services", "INDSWFTLAB": "Pharmaceuticals",

    "INDTERRAIN": "Textiles & Apparel", "INDUSTOWER": "Telecom", "INFOBEAN": "Software & IT Services",

    "INFOMEDIA": "Holding Companies", "INGERRAND": "Machinery", "INNOVACAP": "Pharmaceuticals",

    "INNOVANA": "Software & IT Services", "INOXGREEN": "Construction & Engineering", "INOXINDIA": "Machinery",

    "INOXWIND": "Renewable Energy", "INSECTICID": "Chemicals", "INSPIRISYS": "Software & IT Services",

    "INTELLECT": "Fintech", "INTENTECH": "Software & IT Services", "INTERARCH": "Construction & Engineering",

    "INTLCONV": "Machinery", "IOC": "Oil & Gas", "IOLCP": "Pharmaceuticals",

    "IONEXCHANG": "Professional Services", "IPCALAB": "Pharmaceuticals", "IPL": "Chemicals",

    "IRB": "Construction & Engineering", "IRCON": "Construction & Engineering", "IRCTC": "Passenger Transportation",

    "IRIS": "Software & IT Services", "IRISDOREME": "Textiles & Apparel", "IRMENERGY": "Gas Utilities",

    "ISFT": "Software & IT Services", "ISGEC": "Machinery", "ISHANCH": "Chemicals",

    "ITCHOTELS": "Hotels & Entertainment", "ITDC": "Hotels & Entertainment", "ITI": "Communications",

    "IVALUE": "Software & IT Services", "IVP": "Chemicals", "IXIGO": "Hotels & Entertainment",

    "IZMO": "Software & IT Services", "JAGRAN": "Media & Publishing", "JAGSNPHARM": "Pharmaceuticals",

    "JAIBALAJI": "Metals & Mining", "JAICORPLTD": "Containers & Packaging", "JAINREC": "Metals & Mining",

    "JAIPURKURT": "Textiles & Apparel", "JAMNAAUTO": "Auto Parts", "JARO": "Education Services",

    "JASH": "Machinery", "JAYAGROGN": "Food & Tobacco", "JAYBARMARU": "Auto Parts",

    "JAYKAY": "Machinery", "JAYNECOIND": "Metals & Mining", "JAYSREETEA": "Food & Tobacco",

    "JBCHEPHARM": "Pharmaceuticals", "JBMA": "Auto Parts", "JETFREIGHT": "Logistics",

    "JGCHEM": "Chemicals", "JHS": "Personal Products", "JINDALPOLY": "Containers & Packaging",

    "JINDALSAW": "Metals & Mining", "JINDALSTEL": "Metals & Mining", "JINDRILL": "Oil & Gas Services",

    "JINDWORLD": "Textiles & Apparel", "JISLDVREQS": "Machinery", "JISLJALEQS": "Machinery",

    "JKCEMENT": "Construction Materials", "JKIL": "Construction & Engineering", "JKLAKSHMI": "Construction Materials",

    "JKPAPER": "Paper & Forest Products", "JKTYRE": "Auto Parts", "JLHL": "Healthcare Services",

    "JMA": "Auto Parts", "JNKINDIA": "Machinery", "JOCIL": "Chemicals",

    "JPPOWER": "Electrical Utilities", "JSL": "Metals & Mining", "JSLL": "Pharmaceuticals",

    "JSWCEMENT": "Construction Materials", "JSWENERGY": "Electrical Utilities", "JSWINFRA": "Transport Infrastructure",

    "JTEKTINDIA": "Auto Parts", "JTLIND": "Metals & Mining", "JUBLCPL": "Chemicals",

    "JUBLFOOD": "Hotels & Entertainment", "JUBLINGREA": "Chemicals", "JUBLPHARMA": "Pharmaceuticals",

    "JUNIPER": "Hotels & Entertainment", "JUSTDIAL": "Software & IT Services", "JWL": "Machinery",

    "JYOTHYLAB": "Personal Products", "JYOTICNC": "Machinery", "JYOTISTRUC": "Construction & Engineering",

    "KABRAEXTRU": "Machinery", "KAJARIACER": "Construction Supplies", "KALAMANDIR": "Specialty Retailers",

    "KALPATARU": "Construction Supplies", "KALYANIFRG": "Metals & Mining", "KALYANKJIL": "Specialty Retailers",

    "KAMATHOTEL": "Hotels & Entertainment", "KAMDHENU": "Metals & Mining", "KAMOPAINTS": "Chemicals",

    "KANANIIND": "Textiles & Apparel", "KANORICHEM": "Chemicals", "KANPRPLA": "Containers & Packaging",

    "KANSAINER": "Chemicals", "KAPSTON": "Professional Services", "KARMAENG": "Electrical Utilities",

    "KAUSHALYA": "Construction & Engineering", "KAVDEFENCE": "Communications", "KAYA": "Personal Products",

    "KAYNES": "Electronic Parts", "KCP": "Construction Materials", "KCPSUGIND": "Food & Tobacco",

    "KDDL": "Textiles & Apparel", "KEC": "Construction & Engineering", "KEEPLEARN": "Software & IT Services",

    "KEI": "Machinery", "KELLTONTEC": "Software & IT Services", "KERNEX": "Electronic Parts",

    "KESORAMIND": "Chemicals", "KFINTECH": "Fintech", "KHADIM": "Specialty Retailers",

    "KILITCH": "Pharmaceuticals", "KIMS": "Healthcare Services", "KINGFA": "Chemicals",

    "KIOCL": "Metals & Mining", "KIRIINDUS": "Chemicals", "KIRLOSBROS": "Machinery",

    "KIRLOSENG": "Machinery", "KIRLOSIND": "Metals & Mining", "KIRLPNU": "Machinery",

    "KITEX": "Textiles & Apparel", "KKCL": "Textiles & Apparel", "KMEW": "Machinery",

    "KMSUGAR": "Food & Tobacco", "KNAGRI": "Food & Tobacco", "KNRCON": "Construction & Engineering",

    "KOHINOOR": "Food & Tobacco", "KOKUYOCMLN": "Professional Services", "KOLTEPATIL": "Real Estate",

    "KOPRAN": "Pharmaceuticals", "KOTARISUG": "Food & Tobacco", "KOTHARIPET": "Chemicals",

    "KOTHARIPRO": "Diversified Wholesale", "KOTYARK": "Oil & Gas", "KPEL": "Construction & Engineering",

    "KPIGREEN": "Electrical Utilities", "KPIL": "Construction & Engineering", "KPITTECH": "Software & IT Services",

    "KPRMILL": "Textiles & Apparel", "KRBL": "Food & Tobacco", "KREBSBIO": "Pharmaceuticals",

    "KRIDHANINF": "Metals & Mining", "KRISHANA": "Chemicals", "KRISHIVAL": "Food & Tobacco",

    "KRISHNADEF": "Metals & Mining", "KRITI": "Construction Supplies", "KRITIKA": "Metals & Mining",

    "KRN": "Machinery", "KRONOX": "Chemicals", "KROSS": "Auto Parts",

    "KRSNAA": "Healthcare Services", "KRYSTAL": "Professional Services", "KSB": "Machinery",

    "KSCL": "Food & Tobacco", "KSHINTL": "Machinery", "KSL": "Metals & Mining",

    "KSOLVES": "Software & IT Services", "KUANTUM": "Paper & Forest Products", "KWIL": "Food & Tobacco",

    "LAGNAM": "Textiles & Apparel", "LAL": "Textiles & Apparel", "LALPATHLAB": "Healthcare Services",

    "LAMBODHARA": "Textiles & Apparel", "LANCORHOL": "Real Estate", "LANDMARK": "Specialty Retailers",

    "LAOPALA": "Household Goods", "LASA": "Pharmaceuticals", "LATENTVIEW": "Software & IT Services",

    "LATTEYS": "Machinery", "LAURUSLABS": "Pharmaceuticals", "LAXMICOT": "Textiles & Apparel",

    "LAXMIDENTL": "Healthcare Equipment", "LCCINFOTEC": "Software & IT Services", "LEMERITE": "Textiles & Apparel",

    "LEMONTREE": "Hotels & Entertainment", "LENSKART": "Healthcare Equipment", "LEXUS": "Construction Supplies",

    "LGBBROSLTD": "Machinery", "LGEINDIA": "Household Goods", "LGHL": "Textiles & Apparel",

    "LIBAS": "Specialty Retailers", "LIBERTSHOE": "Textiles & Apparel", "LICI": "Insurance",

    "LINC": "Professional Services", "LINCOLN": "Pharmaceuticals", "LINDEINDIA": "Chemicals",

    "LLOYDSENGG": "Machinery", "LLOYDSENT": "Metals & Mining", "LLOYDSME": "Metals & Mining",

    "LMW": "Machinery", "LODHA": "Real Estate", "LORDSCHLO": "Chemicals",

    "LOTUSDEV": "Real Estate", "LOTUSEYE": "Healthcare Services", "LOVABLE": "Textiles & Apparel",

    "LPDC": "Construction & Engineering", "LTFOODS": "Food & Tobacco", "LTM": "Software & IT Services",

    "LTTS": "Construction & Engineering", "LUMAXIND": "Auto Parts", "LUMAXTECH": "Auto Parts",

    "LUPIN": "Pharmaceuticals", "LUXIND": "Textiles & Apparel", "LXCHEM": "Chemicals",

    "LYKALABS": "Pharmaceuticals", "LYPSAGEMS": "Textiles & Apparel", "M&M": "Auto Parts",

    "MAANALU": "Metals & Mining", "MACPOWER": "Machinery", "MADHAV": "Construction Supplies",

    "MADHUCON": "Construction & Engineering", "MADRASFERT": "Chemicals", "MAGADSUGAR": "Food & Tobacco",

    "MAGNUM": "Paper & Forest Products", "MAHEPC": "Machinery", "MAHESHWARI": "Paper & Forest Products",

    "MAHLIFE": "Real Estate", "MAHLOG": "Logistics", "MAHSCOOTER": "Holding Companies",

    "MAHSEAMLES": "Metals & Mining", "MAITHANALL": "Metals & Mining", "MALLCOM": "Professional Services",

    "MALUPAPER": "Paper & Forest Products", "MAMATA": "Machinery", "MANAKALUCO": "Metals & Mining",

    "MANAKCOAT": "Metals & Mining", "MANAKSIA": "Metals & Mining", "MANALIPETC": "Chemicals",

    "MANGLMCEM": "Construction Materials", "MANINDS": "Metals & Mining", "MANINFRA": "Construction & Engineering",

    "MANKIND": "Pharmaceuticals", "MANOMAY": "Textiles & Apparel", "MANORAMA": "Food & Tobacco",

    "MANORG": "Chemicals", "MANUGRAPH": "Machinery", "MANYAVAR": "Specialty Retailers",

    "MAPMYINDIA": "Software & IT Services", "MARALOVER": "Textiles & Apparel", "MARATHON": "Real Estate",

    "MARICO": "Food & Tobacco", "MARINE": "Machinery", "MARKOLINES": "Transport Infrastructure",

    "MARKSANS": "Pharmaceuticals", "MASTEK": "Software & IT Services", "MATRIMONY": "Software & IT Services",

    "MAWANASUG": "Food & Tobacco", "MAXESTATES": "Real Estate", "MAXHEALTH": "Healthcare Services",

    "MAXIND": "Healthcare Services", "MAYURUNIQ": "Textiles & Apparel", "MAZDA": "Machinery",

    "MAZDOCK": "Defense", "MBAPL": "Chemicals", "MBEL": "Construction & Engineering",

    "MBLINFRA": "Construction & Engineering", "MCLOUD": "Software & IT Services", "MEDANTA": "Healthcare Services",

    "MEDIASSIST": "Healthcare Services", "MEDICAMEQ": "Pharmaceuticals", "MEDICO": "Pharmaceuticals",

    "MEDPLUS": "Food & Drug Retailing", "MEESHO": "Software & IT Services", "MEGASTAR": "Food & Tobacco",

    "MENONBE": "Auto Parts", "METROBRAND": "Specialty Retailers", "METROPOLIS": "Healthcare Services",

    "MFML": "Textiles & Apparel", "MFSL": "Insurance", "MGEL": "Food & Tobacco",

    "MGL": "Gas Utilities", "MHLXMIRU": "Textiles & Apparel", "MHRIL": "Hotels & Entertainment",

    "MICEL": "Semiconductors", "MIDHANI": "Metals & Mining", "MIDWESTLTD": "Construction Materials",

    "MINDACORP": "Auto Parts", "MINDTECK": "Software & IT Services", "MIRCELECTR": "Consumer Electronics",

    "MIRZAINT": "Textiles & Apparel", "MITCON": "Construction & Engineering", "MITTAL": "Textiles & Apparel",

    "MKPL": "Food & Tobacco", "MMFL": "Metals & Mining", "MMP": "Metals & Mining",

    "MMTC": "Metals & Mining", "MOBIKWIK": "Professional Services", "MODINATUR": "Food & Tobacco",

    "MODIRUBBER": "Hotels & Entertainment", "MODIS": "Construction Supplies", "MODISONLTD": "Metals & Mining",

    "MODTHREAD": "Textiles & Apparel", "MOHITIND": "Textiles & Apparel", "MOIL": "Metals & Mining",

    "MOKSH": "Textiles & Apparel", "MOL": "Chemicals", "MOLDTECH": "Construction & Engineering",

    "MOLDTKPAC": "Containers & Packaging", "MONTECARLO": "Textiles & Apparel", "MOREPENLAB": "Pharmaceuticals",

    "MOSCHIP": "Semiconductors", "MOTHERSON": "Auto Parts", "MOTISONS": "Specialty Retailers",

    "MOTOGENFIN": "Real Estate", "MPHASIS": "Software & IT Services", "MPSLTD": "Media & Publishing",

    "MRF": "Auto Parts", "MRPL": "Oil & Gas", "MSPL": "Metals & Mining",

    "MSTCLTD": "Software & IT Services", "MSUMI": "Auto Parts", "MTARTECH": "Machinery",

    "MTNL": "Telecom", "MUFTI": "Specialty Retailers", "MUKANDLTD": "Metals & Mining",

    "MUKKA": "Food & Tobacco", "MUKTAARTS": "Media & Publishing", "MUNJALAU": "Auto Parts",

    "MUNJALSHOW": "Auto Parts", "MURUDCERA": "Construction Supplies", "MVGJL": "Specialty Retailers",

    "MWL": "Metals & Mining", "NACLIND": "Chemicals", "NAGREEKEXP": "Textiles & Apparel",

    "NAHARINDUS": "Textiles & Apparel", "NAHARPOLY": "Containers & Packaging", "NARMADA": "Food & Tobacco",

    "NATCAPSUQ": "Pharmaceuticals", "NATCOPHARM": "Pharmaceuticals", "NATHBIOGEN": "Food & Tobacco",

    "NATIONALUM": "Metals & Mining", "NAUKRI": "Software & IT Services", "NAVA": "Consumer Goods",

    "NAVINFLUOR": "Chemicals", "NAVKARCORP": "Logistics", "NAVKARURB": "Construction & Engineering",

    "NAVNETEDUL": "Media & Publishing", "NAZARA": "Software & IT Services", "NBCC": "Construction & Engineering",

    "NCC": "Construction & Engineering", "NCLIND": "Construction Materials", "NDL": "Textiles & Apparel",

    "NDLVENTURE": "Real Estate", "NDRAUTO": "Auto Parts", "NDTV": "Media & Publishing",

    "NECCLTD": "Logistics", "NECLIFE": "Pharmaceuticals", "NELCAST": "Metals & Mining",

    "NELCO": "Communications", "NEOGEN": "Chemicals", "NEPHROPLUS": "Healthcare Services",

    "NESCO": "Real Estate", "NETWEB": "Software & IT Services", "NETWORK18": "Media & Publishing",

    "NEULANDLAB": "Pharmaceuticals", "NEWGEN": "Software & IT Services", "NEXTMEDIA": "Media & Publishing",

    "NFL": "Chemicals", "NGIL": "Food & Tobacco", "NGLFINE": "Pharmaceuticals",

    "NH": "Healthcare Services", "NHPC": "Electrical Utilities", "NIACL": "Insurance",

    "NIBE": "Defense", "NIBL": "Machinery", "NIITLTD": "Professional Services",

    "NIITMTS": "Education Services", "NILAINFRA": "Real Estate", "NILASPACES": "Real Estate",

    "NILKAMAL": "Chemicals", "NIPPOBATRY": "Machinery", "NIRAJ": "Construction & Engineering",

    "NIRAJISPAT": "Textiles & Apparel", "NITCO": "Construction Supplies", "NITINSPIN": "Textiles & Apparel",

    "NITIRAJ": "Machinery", "NIVABUPA": "Insurance", "NKIND": "Food & Tobacco",

    "NLCINDIA": "Electrical Utilities", "NMDC": "Metals & Mining", "NOCIL": "Chemicals",

    "NOIDATOLL": "Transport Infrastructure", "NORBTEAEXP": "Food & Tobacco", "NOVAAGRI": "Chemicals",

    "NPST": "Fintech", "NRAIL": "Paper & Forest Products", "NRBBEARING": "Machinery",

    "NRL": "Professional Services", "NSLNISP": "Metals & Mining", "NTPCGREEN": "Electrical Utilities",

    "NUCLEUS": "Software & IT Services", "NURECA": "Healthcare Equipment", "NUVOCO": "Construction Materials",

    "NYKAA": "Diversified Retail", "OAL": "Chemicals", "OBCL": "Logistics",

    "OBEROIRLTY": "Real Estate", "OCCLLTD": "Chemicals", "ODIGMA": "Media & Publishing",

    "OFSS": "Software & IT Services", "OIL": "Oil & Gas", "OLAELEC": "Auto Parts",

    "OLECTRA": "Auto Parts", "OMAXAUTO": "Auto Parts", "OMAXE": "Real Estate",

    "OMFREIGHT": "Logistics", "OMINFRAL": "Construction & Engineering", "ONEPOINT": "Professional Services",

    "ONESOURCE": "Biotechnology", "ONMOBILE": "Software & IT Services", "ONWARDTEC": "Software & IT Services",

    "OPTIEMUS": "Consumer Electronics", "ORBTEXP": "Textiles & Apparel", "ORCHASP": "Software & IT Services",

    "ORCHPHARMA": "Pharmaceuticals", "ORICONENT": "Containers & Packaging", "ORIENTALTL": "Construction Materials",

    "ORIENTBELL": "Construction Supplies", "ORIENTCEM": "Construction Materials", "ORIENTCER": "Construction Materials",

    "ORIENTELEC": "Household Goods", "ORIENTHOT": "Hotels & Entertainment", "ORIENTLTD": "Containers & Packaging",

    "ORIENTPPR": "Paper & Forest Products", "ORIENTTECH": "Software & IT Services", "ORISSAMINE": "Metals & Mining",

    "ORKLAINDIA": "Food & Tobacco", "ORTINGLOBE": "Pharmaceuticals", "OSIAHYPER": "Food & Drug Retailing",

    "OSWALGREEN": "Real Estate", "OSWALPUMPS": "Machinery", "OSWALSEEDS": "Food & Tobacco",

    "PACEDIGITK": "Construction & Engineering", "PAGEIND": "Textiles & Apparel", "PAKKA": "Paper & Forest Products",

    "PANACEABIO": "Pharmaceuticals", "PANACHE": "Consumer Electronics", "PANAMAPET": "Chemicals",

    "PANSARI": "Real Estate", "PAR": "Pharmaceuticals", "PARACABLES": "Machinery",

    "PARADEEP": "Chemicals", "PARAGMILK": "Food & Tobacco", "PARAS": "Defense",

    "PARASPETRO": "Holding Companies", "PARKHOSPS": "Healthcare Services", "PARKHOTELS": "Hotels & Entertainment",

    "PASHUPATI": "Textiles & Apparel", "PASUPTAC": "Textiles & Apparel", "PATANJALI": "Food & Tobacco",

    "PATELENG": "Construction & Engineering", "PATELRMART": "Food & Drug Retailing", "PATINTLOG": "Logistics",

    "PAUSHAKLTD": "Chemicals", "PAYTM": "Professional Services", "PCBL": "Chemicals",

    "PCJEWELLER": "Textiles & Apparel", "PDMJEPAPER": "Paper & Forest Products", "PDSL": "Textiles & Apparel",

    "PENIND": "Construction & Engineering", "PERSISTENT": "Software & IT Services", "PETRONET": "Oil & Gas Services",

    "PFIZER": "Pharmaceuticals", "PFOCUS": "Media & Publishing", "PGEL": "Electronic Parts",

    "PGHH": "Personal Products", "PGHL": "Pharmaceuticals", "PGIL": "Textiles & Apparel",

    "PHOENIXLTD": "Real Estate", "PICCADIL": "Beverages", "PIDILITIND": "Chemicals",

    "PIGL": "Construction & Engineering", "PIIND": "Chemicals", "PILANIINVS": "Holding Companies",

    "PILITA": "Household Goods", "PINELABS": "Software & IT Services", "PIONEEREMB": "Textiles & Apparel",

    "PITTIENG": "Machinery", "PIXTRANS": "Auto Parts", "PKTEA": "Food & Tobacco",

    "PLASTIBLEN": "Chemicals", "PLATIND": "Chemicals", "PLAZACABLE": "Machinery",

    "PNC": "Media & Publishing", "PNCINFRA": "Construction & Engineering", "PNGJL": "Specialty Retailers",

    "POCL": "Metals & Mining", "PODDARMENT": "Chemicals", "POKARNA": "Construction Materials",

    "POLICYBZR": "Fintech", "POLYCAB": "Machinery", "POLYMED": "Healthcare Equipment",

    "POLYPLEX": "Chemicals", "PONNIERODE": "Food & Tobacco", "POWERINDIA": "Machinery",

    "POWERMECH": "Construction & Engineering", "PPAP": "Auto Parts", "PPL": "Construction Supplies",

    "PPLPHARMA": "Pharmaceuticals", "PRABHA": "Oil & Gas", "PRAENG": "Real Estate",

    "PRAJIND": "Construction & Engineering", "PRAKASH": "Metals & Mining", "PRAKASHSTL": "Metals & Mining",

    "PRECAM": "Auto Parts", "PRECOT": "Textiles & Apparel", "PRECWIRE": "Machinery",

    "PREMEXPLN": "Chemicals", "PREMIERENE": "Renewable Energy", "PRESTIGE": "Real Estate",

    "PRICOLLTD": "Auto Parts", "PRIMO": "Chemicals", "PRINCEPIPE": "Construction Supplies",

    "PRITI": "Software & IT Services", "PRITIKAUTO": "Auto Parts", "PRIVISCL": "Chemicals",

    "PROSTARM": "Electrical Utilities", "PROTEAN": "Software & IT Services", "PROZONER": "Real Estate",

    "PRSMJOHNSN": "Construction Materials", "PRUDMOULI": "Food & Tobacco", "PSPPROJECT": "Construction & Engineering",

    "PTC": "Electrical Utilities", "PTCIL": "Metals & Mining", "PTL": "Real Estate",

    "PUNJABCHEM": "Chemicals", "PURVA": "Real Estate", "PVP": "Real Estate",

    "PVRINOX": "Hotels & Entertainment", "PVSL": "Passenger Transportation", "PWL": "Education Services",

    "PYRAMID": "Containers & Packaging", "QPOWER": "Machinery", "QUADFUTURE": "Machinery",

    "QUESS": "Professional Services", "QUICKHEAL": "Software & IT Services", "RACLGEAR": "Auto Parts",

    "RADAAN": "Media & Publishing", "RADHIKAJWE": "Specialty Retailers", "RADIANTCMS": "Professional Services",

    "RADICO": "Beverages", "RADIOCITY": "Media & Publishing", "RAILTEL": "Telecom",

    "RAIN": "Chemicals", "RAINBOW": "Healthcare Services", "RAJMET": "Metals & Mining",

    "RAJOOENG": "Machinery", "RAJRATAN": "Metals & Mining", "RAJSREESUG": "Food & Tobacco",

    "RAJTV": "Media & Publishing", "RALLIS": "Chemicals", "RAMANEWS": "Beverages",

    "RAMAPHO": "Chemicals", "RAMASTEEL": "Metals & Mining", "RAMCOCEM": "Construction Materials",

    "RAMCOIND": "Construction Materials", "RAMCOSYS": "Software & IT Services", "RAMKY": "Construction & Engineering",

    "RAMRAT": "Machinery", "RANASUG": "Food & Tobacco", "RANEHOLDIN": "Auto Parts",

    "RATEGAIN": "Software & IT Services", "RATNAMANI": "Metals & Mining", "RATNAVEER": "Metals & Mining",

    "RAYMOND": "Textiles & Apparel", "RAYMONDLSL": "Specialty Retailers", "RAYMONDREL": "Real Estate",

    "RBA": "Hotels & Entertainment", "RBZJEWEL": "Specialty Retailers", "RCF": "Chemicals",

    "REDINGTON": "Consumer Electronics", "REDTAPE": "Specialty Retailers", "REFEX": "Coal",

    "REGAAL": "Food & Tobacco", "REGENCERAM": "Construction Supplies", "RELAXO": "Textiles & Apparel",

    "RELCHEMQ": "Textiles & Apparel", "RELIABLE": "Professional Services", "RELIGARE": "Insurance",

    "RELTD": "Renewable Energy", "REMSONSIND": "Auto Parts", "RENUKA": "Food & Tobacco",

    "REPL": "Professional Services", "REPRO": "Professional Services", "RESPONIND": "Construction Supplies",

    "RETAIL": "Food & Drug Retailing", "RGL": "Textiles & Apparel", "RHETAN": "Metals & Mining",

    "RHIM": "Construction Materials", "RHL": "Hotels & Entertainment", "RICOAUTO": "Auto Parts",

    "RIIL": "Construction & Engineering", "RISHABH": "Machinery", "RITCO": "Logistics",

    "RITES": "Professional Services", "RKDL": "Beverages", "RKEC": "Construction & Engineering",

    "RKFORGE": "Metals & Mining", "RKSWAMY": "Media & Publishing", "RMDRIP": "Machinery",

    "RML": "Auto Parts", "RNBDENIMS": "Textiles & Apparel", "ROHLTD": "Hotels & Entertainment",

    "ROLEXRINGS": "Machinery", "ROLLT": "Containers & Packaging", "ROML": "Food & Tobacco",

    "ROSSARI": "Chemicals", "ROSSELLIND": "Defense", "ROSSTECH": "Defense",

    "ROTO": "Machinery", "ROUTE": "Software & IT Services", "RPEL": "Construction Materials",

    "RPGLIFE": "Pharmaceuticals", "RPOWER": "Electrical Utilities", "RPPINFRA": "Construction & Engineering",

    "RPPL": "Containers & Packaging", "RPSGVENT": "Software & IT Services", "RPTECH": "Consumer Electronics",

    "RRKABEL": "Machinery", "RSWM": "Textiles & Apparel", "RSYSTEMS": "Software & IT Services",

    "RTNINDIA": "Software & IT Services", "RTNPOWER": "Electrical Utilities", "RUBFILA": "Auto Parts",

    "RUBICON": "Biotechnology", "RUBYMILLS": "Textiles & Apparel", "RUCHINFRA": "Logistics",

    "RUCHIRA": "Paper & Forest Products", "RUPA": "Textiles & Apparel", "RUSHIL": "Paper & Forest Products",

    "RUSTOMJEE": "Real Estate", "RVHL": "Real Estate", "RVNL": "Construction & Engineering",

    "RVTH": "Machinery", "SAATVIKGL": "Renewable Energy", "SADBHIN": "Construction & Engineering",

    "SAFARI": "Textiles & Apparel", "SAGARDEEP": "Metals & Mining", "SAGCEM": "Construction Materials",

    "SAGILITY": "Professional Services", "SAHYADRI": "Construction Materials", "SAIL": "Metals & Mining",

    "SAILIFE": "Pharmaceuticals", "SAKAR": "Pharmaceuticals", "SAKHTISUG": "Food & Tobacco",

    "SAKSOFT": "Software & IT Services", "SALASAR": "Metals & Mining", "SALONA": "Textiles & Apparel",

    "SALZERELEC": "Machinery", "SAMBHAAV": "Media & Publishing", "SAMBHV": "Metals & Mining",

    "SAMHI": "Hotels & Entertainment", "SAMPANN": "Auto Parts", "SANATHAN": "Textiles & Apparel",

    "SANDESH": "Media & Publishing", "SANDHAR": "Auto Parts", "SANDUMA": "Metals & Mining",

    "SANGAMIND": "Textiles & Apparel", "SANGHVIMOV": "Professional Services", "SANOFI": "Pharmaceuticals",

    "SANOFICONR": "Pharmaceuticals", "SANSERA": "Auto Parts", "SANSTAR": "Food & Tobacco",

    "SAPPHIRE": "Hotels & Entertainment", "SARDAEN": "Metals & Mining", "SAREGAMA": "Media & Publishing",

    "SARLAPOLY": "Textiles & Apparel", "SASKEN": "Software & IT Services", "SATIA": "Paper & Forest Products",

    "SAURASHCEM": "Construction Materials", "SBC": "Textiles & Apparel", "SBCL": "Machinery",

    "SBGLP": "Real Estate", "SCHAEFFLER": "Machinery", "SCHAND": "Media & Publishing",

    "SCHNEIDER": "Machinery", "SCI": "Logistics", "SCILAL": "Real Estate",

    "SCODATUBES": "Metals & Mining", "SDBL": "Beverages", "SEAMECLTD": "Oil & Gas Services",

    "SECMARK": "Software & IT Services", "SECURKLOUD": "Software & IT Services", "SELMC": "Textiles & Apparel",

    "SEMAC": "Construction & Engineering", "SENCO": "Textiles & Apparel", "SENORES": "Pharmaceuticals",

    "SEPC": "Construction & Engineering", "SERVOTECH": "Machinery", "SESHAPAPER": "Paper & Forest Products",

    "SETL": "Machinery", "SFL": "Household Goods", "SGIL": "Metals & Mining",

    "SGL": "Textiles & Apparel", "SGMART": "Construction Supplies", "SHADOWFAX": "Logistics",

    "SHAH": "Metals & Mining", "SHAHALLOYS": "Metals & Mining", "SHAILY": "Chemicals",

    "SHAKTIPUMP": "Machinery", "SHALBY": "Healthcare Services", "SHALPAINTS": "Chemicals",

    "SHANTI": "Food & Tobacco", "SHANTIGEAR": "Machinery", "SHANTIGOLD": "Textiles & Apparel",

    "SHARDACROP": "Chemicals", "SHARDAMOTR": "Auto Parts", "SHEMAROO": "Media & Publishing",

    "SHILCTECH": "Machinery", "SHILPAMED": "Pharmaceuticals", "SHIVALIK": "Chemicals",

    "SHIVAMILLS": "Textiles & Apparel", "SHIVATEX": "Textiles & Apparel", "SHIVAUM": "Metals & Mining",

    "SHK": "Chemicals", "SHOPERSTOP": "Diversified Retail", "SHRADHA": "Construction & Engineering",

    "SHREDIGCEM": "Construction Materials", "SHREECEM": "Construction Materials", "SHREEJISPG": "Logistics",

    "SHREEPUSHK": "Chemicals", "SHREERAMA": "Containers & Packaging", "SHREYANIND": "Paper & Forest Products",

    "SHRINGARMS": "Textiles & Apparel", "SHRIPISTON": "Auto Parts", "SHRIRAMPPS": "Real Estate",

    "SHYAMCENT": "Metals & Mining", "SHYAMMETL": "Metals & Mining", "SIEMENS": "Machinery",

    "SIGIND": "Chemicals", "SIGMA": "Software & IT Services", "SIGMAADV": "Defense",

    "SIGNATURE": "Real Estate", "SIGNPOST": "Media & Publishing", "SIKKO": "Chemicals",

    "SIL": "Textiles & Apparel", "SILGO": "Textiles & Apparel", "SILLYMONKS": "Media & Publishing",

    "SILVERTUC": "Software & IT Services", "SIMPLEXINF": "Construction & Engineering", "SINCLAIR": "Hotels & Entertainment",

    "SINDHUTRAD": "Logistics", "SINTERCOM": "Auto Parts", "SIRCA": "Chemicals",

    "SIS": "Professional Services", "SIYSIL": "Textiles & Apparel", "SJS": "Auto Parts",

    "SJVN": "Electrical Utilities", "SKFINDIA": "Machinery", "SKFINDUS": "Machinery",

    "SKIPPER": "Construction & Engineering", "SKMEGGPROD": "Food & Tobacco", "SKYGOLD": "Textiles & Apparel",

    "SMARTLINK": "Communications", "SMARTWORKS": "Real Estate", "SMLMAH": "Machinery",

    "SMLT": "Machinery", "SMSPHARMA": "Pharmaceuticals", "SNOWMAN": "Logistics",

    "SOBHA": "Real Estate", "SOLARA": "Pharmaceuticals", "SOLARINDS": "Chemicals",

    "SOLARWORLD": "Renewable Energy", "SOLEX": "Renewable Energy", "SOMANYCERA": "Construction Supplies",

    "SOMATEX": "Textiles & Apparel", "SOMICONVEY": "Auto Parts", "SONACOMS": "Auto Parts",

    "SONAMLTD": "Specialty Retailers", "SONATSOFTW": "Software & IT Services", "SOTL": "Oil & Gas",

    "SOUTHWEST": "Oil & Gas Services", "SPAL": "Textiles & Apparel", "SPARC": "Pharmaceuticals",

    "SPECIALITY": "Hotels & Entertainment", "SPECTRUM": "Machinery", "SPENCERS": "Specialty Retailers",

    "SPIC": "Chemicals", "SPLIL": "Textiles & Apparel", "SPLPETRO": "Chemicals",

    "SPMLINFRA": "Construction & Engineering", "SPORTKING": "Textiles & Apparel", "SRD": "Chemicals",

    "SREEL": "Textiles & Apparel", "SRF": "Chemicals", "SRHHYPOLTD": "Chemicals",

    "SRM": "Construction & Engineering", "SRTL": "Textiles & Apparel", "SSDL": "Textiles & Apparel",

    "SSWL": "Auto Parts", "STALLION": "Chemicals", "STANLEY": "Household Goods",

    "STAR": "Pharmaceuticals", "STARCEMENT": "Construction Materials", "STARHEALTH": "Insurance",

    "STARPAPER": "Paper & Forest Products", "STCINDIA": "Diversified Wholesale", "STEELCAS": "Metals & Mining",

    "STEELXIND": "Software & IT Services", "STEL": "Holding Companies", "STERTOOLS": "Auto Parts",

    "STLNETWORK": "Software & IT Services", "STLTECH": "Communications", "STOVEKRAFT": "Household Goods",

    "STUDDS": "Leisure Products", "STYL": "Professional Services", "STYLAMIND": "Construction Supplies",

    "STYLEBAAZA": "Textiles & Apparel", "STYRENIX": "Chemicals", "SUBEXLTD": "Software & IT Services",

    "SUBROS": "Auto Parts", "SUDARCOLOR": "Chemicals", "SUDARSCHEM": "Chemicals",

    "SUDEEPPHRM": "Pharmaceuticals", "SUKHJITS": "Food & Tobacco", "SULA": "Beverages",

    "SUMEETINDS": "Chemicals", "SUMICHEM": "Chemicals", "SUNCLAY": "Auto Parts",

    "SUNDARAM": "Paper & Forest Products", "SUNDRMBRAK": "Auto Parts", "SUNDRMFAST": "Auto Parts",

    "SUNDROP": "Food & Tobacco", "SUNFLAG": "Metals & Mining", "SUNTECK": "Real Estate",

    "SUNTV": "Media & Publishing", "SUPERHOUSE": "Textiles & Apparel", "SUPERSPIN": "Real Estate",

    "SUPRAJIT": "Auto Parts", "SUPREME": "Real Estate", "SUPREMEIND": "Chemicals",

    "SUPREMEINF": "Construction & Engineering", "SUPRIYA": "Pharmaceuticals", "SURAJEST": "Real Estate",

    "SURAJLTD": "Metals & Mining", "SURAKSHA": "Healthcare Services", "SURANASOL": "Renewable Energy",

    "SURANAT&P": "Electrical Utilities", "SURYALAXMI": "Textiles & Apparel", "SURYAROSNI": "Metals & Mining",

    "SUTLEJTEX": "Textiles & Apparel", "SUVEN": "Biotechnology", "SUVIDHAA": "Software & IT Services",

    "SUYOG": "Construction & Engineering", "SUZLON": "Renewable Energy", "SVLL": "Logistics",

    "SVPGLOB": "Textiles & Apparel", "SWANCORP": "Textiles & Apparel", "SWARAJENG": "Auto Parts",

    "SWELECTES": "Machinery", "SWIGGY": "Software & IT Services", "SWSOLAR": "Construction & Engineering",

    "SYMPHONY": "Household Goods", "SYNCOMF": "Pharmaceuticals", "SYNGENE": "Biotechnology",

    "SYRMA": "Electronic Parts", "TAINWALCHM": "Chemicals", "TAJGVK": "Hotels & Entertainment",

    "TALBROAUTO": "Auto Parts", "TANLA": "Software & IT Services", "TARACHAND": "Construction & Engineering",

    "TARAPUR": "Machinery", "TARC": "Real Estate", "TARIL": "Machinery",

    "TARMAT": "Construction & Engineering", "TARSONS": "Healthcare Equipment", "TASTYBITE": "Food & Tobacco",

    "TATACHEM": "Chemicals", "TATACOMM": "Telecom", "TATACONSUM": "Food & Tobacco",

    "TATAPOWER": "Electrical Utilities", "TATATECH": "Hardware & Software", "TATVA": "Chemicals",

    "TBOTEK": "Hotels & Entertainment", "TBZ": "Specialty Retailers", "TCC": "Real Estate",

    "TCI": "Logistics", "TCIEXP": "Logistics", "TCPLPACK": "Containers & Packaging",

    "TDPOWERSYS": "Machinery", "TEAMLEASE": "Professional Services", "TECHNOE": "Construction & Engineering",

    "TECILCHEM": "Holding Companies", "TEGA": "Machinery", "TEJASNET": "Communications",

    "TEMBO": "Textiles & Apparel", "TENNIND": "Auto Parts", "TERASOFT": "Software & IT Services",

    "TEXINFRA": "Real Estate", "TEXMOPIPES": "Construction Supplies", "TEXRAIL": "Machinery",

    "TGBHOTELS": "Hotels & Entertainment", "THANGAMAYL": "Specialty Retailers", "THEJO": "Professional Services",

    "THELEELA": "Hotels & Entertainment", "THEMISMED": "Pharmaceuticals", "THERMAX": "Machinery",

    "THOMASCOOK": "Hotels & Entertainment", "THOMASCOTT": "Specialty Retailers", "THYROCARE": "Healthcare Services",

    "TI": "Beverages", "TICL": "Construction & Engineering", "TIGERLOGS": "Logistics",

    "TIIL": "Machinery", "TIINDIA": "Auto Parts", "TIL": "Machinery",

    "TIMETECHNO": "Containers & Packaging", "TIMKEN": "Machinery", "TINNARUBR": "Chemicals",

    "TIPSFILMS": "Media & Publishing", "TIPSMUSIC": "Media & Publishing", "TIRUMALCHM": "Chemicals",

    "TITAGARH": "Machinery", "TMCV": "Auto Parts", "TMPV": "Auto Parts",

    "TNPETRO": "Chemicals", "TNPL": "Paper & Forest Products", "TNTELE": "Communications",

    "TOLINS": "Auto Parts", "TORNTPHARM": "Pharmaceuticals", "TORNTPOWER": "Electrical Utilities",

    "TOTAL": "Logistics", "TOUCHWOOD": "Media & Publishing", "TPHQ": "Construction & Engineering",

    "TPLPLASTEH": "Containers & Packaging", "TRACXN": "Professional Services", "TRANSRAILL": "Construction & Engineering",

    "TRANSWORLD": "Logistics", "TRAVELFOOD": "Hotels & Entertainment", "TREEHOUSE": "Personal Products",

    "TREJHARA": "Software & IT Services", "TREL": "Real Estate", "TRF": "Machinery",

    "TRIDENT": "Textiles & Apparel", "TRIGYN": "Software & IT Services", "TRITURBINE": "Machinery",

    "TRIVENI": "Food & Tobacco", "TRUALT": "Renewable Energy", "TTKHLTCARE": "Pharmaceuticals",

    "TTKPRESTIG": "Household Goods", "TTL": "Textiles & Apparel", "TTML": "Telecom",

    "TVSELECT": "Consumer Electronics", "TVSHLTD": "Auto Parts", "TVSMOTOR": "Auto Parts",

    "TVSSCS": "Logistics", "TVSSRICHAK": "Auto Parts", "TVTODAY": "Media & Publishing",

    "TVVISION": "Media & Publishing", "UBL": "Beverages", "UCAL": "Auto Parts",

    "UDS": "Professional Services", "UEL": "Electrical Utilities", "UFBL": "Hotels & Entertainment",

    "UFLEX": "Containers & Packaging", "UFO": "Media & Publishing", "UGARSUGAR": "Food & Tobacco",

    "UMAEXPORTS": "Food & Tobacco", "UMIYA-MRO": "Construction Supplies", "UNICHEMLAB": "Pharmaceuticals",

    "UNIDT": "Oil & Gas Services", "UNIECOM": "Software & IT Services", "UNIENTER": "Chemicals",

    "UNIMECH": "Defense", "UNIPARTS": "Auto Parts", "UNITDSPR": "Beverages",

    "UNITECH": "Real Estate", "UNITEDPOLY": "Textiles & Apparel", "UNITEDTEA": "Food & Tobacco",

    "UNIVASTU": "Construction & Engineering", "UNIVCABLES": "Machinery", "UNOMINDA": "Auto Parts",

    "UPL": "Chemicals", "URAVIDEF": "Machinery", "URBANCO": "Software & IT Services",

    "URJA": "Renewable Energy", "USHAMART": "Metals & Mining", "USK": "Construction & Engineering",

    "UTLSOLAR": "Machinery", "UTTAMSUGAR": "Food & Tobacco", "V2RETAIL": "Specialty Retailers",

    "VADILALIND": "Food & Tobacco", "VAIBHAVGBL": "Textiles & Apparel", "VAKRANGEE": "Software & IT Services",

    "VALIANTORG": "Chemicals", "VARDHACRLC": "Textiles & Apparel", "VARROC": "Auto Parts",

    "VASCONEQ": "Construction & Engineering", "VASWANI": "Metals & Mining", "VBL": "Beverages",

    "VCL": "Textiles & Apparel", "VEDL": "Metals & Mining", "VEEDOL": "Oil & Gas",

    "VENKEYS": "Food & Tobacco", "VENTIVE": "Hotels & Entertainment", "VENUSPIPES": "Metals & Mining",

    "VENUSREM": "Pharmaceuticals", "VERANDA": "Education Services", "VERTOZ": "Media & Publishing",

    "VESUVIUS": "Machinery", "VETO": "Machinery", "VGL": "Textiles & Apparel",

    "VGUARD": "Machinery", "VIDHIING": "Food & Tobacco", "VIDYAWIRES": "Machinery",

    "VIJAYA": "Healthcare Services", "VIKASECO": "Chemicals", "VIKASLIFE": "Chemicals",

    "VIKRAMSOLR": "Renewable Energy", "VIKRAN": "Construction & Engineering", "VIMTALABS": "Professional Services",

    "VINATIORGA": "Chemicals", "VINCOFE": "Food & Tobacco", "VINDHYATEL": "Communications",

    "VINNY": "Textiles & Apparel", "VINYLINDIA": "Chemicals", "VIPCLOTHNG": "Textiles & Apparel",

    "VIPIND": "Textiles & Apparel", "VIPULLTD": "Real Estate", "VIRINCHI": "Software & IT Services",

    "VISAKAIND": "Construction Materials", "VISHNU": "Chemicals", "VISHWARAJ": "Food & Tobacco",

    "VIVIDHA": "Textiles & Apparel", "VIYASH": "Pharmaceuticals", "VMART": "Diversified Retail",

    "VMM": "Diversified Retail", "VMSTMT": "Metals & Mining", "VOLTAMP": "Machinery",

    "VOLTAS": "Machinery", "VRAJ": "Metals & Mining", "VRLLOG": "Logistics",

    "VSSL": "Metals & Mining", "VSTIND": "Food & Tobacco", "VSTL": "Metals & Mining",

    "VSTTILLERS": "Machinery", "VTL": "Textiles & Apparel", "WAAREEENER": "Renewable Energy",

    "WAAREERTL": "Electrical Utilities", "WABAG": "Water Utilities", "WAKEFIT": "Household Goods",

    "WALCHANNAG": "Machinery", "WCIL": "Logistics", "WEBELSOLAR": "Renewable Energy",

    "WEIZMANIND": "Textiles & Apparel", "WEL": "Household Goods", "WELCORP": "Metals & Mining",

    "WELENT": "Construction & Engineering", "WELSPUNLIV": "Textiles & Apparel", "WENDT": "Machinery",

    "WESTLIFE": "Hotels & Entertainment", "WEWIN": "Professional Services", "WEWORK": "Real Estate",

    "WHEELS": "Auto Parts", "WHIRLPOOL": "Household Goods", "WINDLAS": "Pharmaceuticals",

    "WINDMACHIN": "Machinery", "WIPL": "Paper & Forest Products", "WOCKPHARMA": "Pharmaceuticals",

    "WONDERLA": "Hotels & Entertainment", "WORTHPERI": "Containers & Packaging", "WSI": "Construction & Engineering",

    "WSTCSTPAPR": "Paper & Forest Products", "XCHANGING": "Software & IT Services", "XELPMOC": "Software & IT Services",

    "XPROINDIA": "Chemicals", "XTGLOBAL": "Software & IT Services", "YASHO": "Chemicals",

    "YATHARTH": "Healthcare Services", "YATRA": "Hotels & Entertainment", "YUKEN": "Machinery",

    "ZAGGLE": "Fintech", "ZEEL": "Media & Publishing", "ZEELEARN": "Education Services",

    "ZEEMEDIA": "Media & Publishing", "ZENITHEXPO": "Textiles & Apparel", "ZENITHSTL": "Metals & Mining",

    "ZENSARTECH": "Software & IT Services", "ZENTEC": "Defense", "ZFCVINDIA": "Auto Parts",

    "ZIMLAB": "Pharmaceuticals", "ZODIACLOTH": "Textiles & Apparel", "ZOTA": "Pharmaceuticals",

    "ZUARI": "Chemicals", "ZUARIIND": "Food & Tobacco", "ZYDUSLIFE": "Pharmaceuticals",

    "ZYDUSWELL": "Food & Tobacco", "PNGSREVA": "Textiles & Apparel", "OMNI": "Professional Services",

    "INA": "Renewable Energy", "SEDEMAC": "Auto Parts", "AEPL": "Machinery",

    "MARSONS": "Machinery", "RSL": "Metals & Mining", "SINGERIND": "Household Goods",

    "INNOVISION": "Professional Services", "GSPCROP": "Chemicals", "BCPL": "Transport Infrastructure",

    "CMPDI": "Education Services"

}





# ==========================================

# 2. FEATURE 3: NIFTY 50 RELATIVE STRENGTH BENCHMARK

# ==========================================

def get_nifty_benchmark():

    """Fetches the 30-day performance of the broader market (^NSEI)."""

    logging.info("=> Fetching Nifty 50 (^NSEI) Benchmark for Relative Strength...")

    try:

        nifty = yf.Ticker("^NSEI").history(period="60d")

        # Calculate exactly how much Nifty moved in the last 30 trading days

        nifty_ret = (nifty['Close'].iloc[-1] - nifty['Close'].iloc[-30]) / nifty['Close'].iloc[-30]

        return nifty_ret

    except Exception as e:

        logging.error(f"Failed to fetch Nifty: {e}")

        return 0.0



NIFTY_30D_RETURN = get_nifty_benchmark()



# ==========================================

# 3. FEATURE 4: MULTI-TIMEFRAME (MTF) MACRO FILTER

# ==========================================

def is_macro_trend_bullish(symbol):

    """Checks Weekly data. If Macro trend is down, rejects Intraday/BTST."""

    try:

        # Fetch Weekly Data to check the absolute macro trend

        weekly = yf.Ticker(f"{symbol}.NS").history(period="1y", interval="1wk")

        if len(weekly) < 10: return False

        

        # Calculate 10-Week SMA (Roughly a 50-Day SMA)

        weekly['10_WMA'] = weekly['Close'].rolling(window=10).mean()

        current_wma = weekly['10_WMA'].iloc[-1]

        current_close = weekly['Close'].iloc[-1]

        

        # If the stock is trading below its 10-Week moving average, the macro trend is BEARISH. Reject.

        if current_close < current_wma:

            return False

        return True

    except:

        return False



# ==========================================

# 4. INSTITUTIONAL SMART FILTERS (VCP & VOLUME)

# ==========================================

def run_institutional_filters(symbol):

    """Runs the VCP Squeeze and Volume Multiplier logic."""

    try:

        df = yf.Ticker(f"{symbol}.NS").history(period="1y", interval="1d")

        if len(df) < 50: return None

        

        # --- FEATURE 1: VOLUME SPIKE GATE (> 250% of Average) ---

        # Calculate the 20-day average volume (ignoring today so it doesn't skew the average)

        df['Vol_20_SMA'] = df['Volume'].shift(1).rolling(window=20).mean()

        current_vol = df['Volume'].iloc[-1]

        avg_vol = df['Vol_20_SMA'].iloc[-1]

        

        volume_multiplier = current_vol / avg_vol

        volume_passed = volume_multiplier >= 2.5  # Must be 250% higher than average

        

        # --- FEATURE 2: VCP SQUEEZE DETECTOR (Bollinger inside Keltner) ---

        # 1. Bollinger Bands (20-day, 2 Std Dev)

        df['20_SMA'] = df['Close'].rolling(window=20).mean()

        df['20_STD'] = df['Close'].rolling(window=20).std()

        df['BB_Upper'] = df['20_SMA'] + (2 * df['20_STD'])

        df['BB_Lower'] = df['20_SMA'] - (2 * df['20_STD'])

        

        # 2. Keltner Channels (20-day, 1.5 ATR)

        df['TR'] = np.maximum(df['High'] - df['Low'], 

                   np.maximum(abs(df['High'] - df['Close'].shift(1)), 

                              abs(df['Low'] - df['Close'].shift(1))))

        df['ATR_20'] = df['TR'].rolling(window=20).mean()

        

        df['KC_Upper'] = df['20_SMA'] + (1.5 * df['ATR_20'])

        df['KC_Lower'] = df['20_SMA'] - (1.5 * df['ATR_20'])

        

        # 3. The Squeeze Condition: Bollinger Bands completely inside Keltner Channels

        df['Squeeze_On'] = (df['BB_Upper'] < df['KC_Upper']) & (df['BB_Lower'] > df['KC_Lower'])

        

        # Must have been squeezing for the last 3 consecutive days to be a true "Coiled Spring"

        squeeze_passed = df['Squeeze_On'].tail(3).all()

        

        # --- FEATURE 3: RELATIVE STRENGTH (RS) CALCULATION ---

        stock_30d_return = (df['Close'].iloc[-1] - df['Close'].iloc[-30]) / df['Close'].iloc[-30]

        # Divide stock performance by Nifty performance. > 1 means it is beating the market.

        rs_score = stock_30d_return - NIFTY_30D_RETURN 

        rs_passed = rs_score > 0.05 # Must beat Nifty by at least 5% over 30 days

        

        return {

            "Symbol": symbol,

            "Close_Price": round(df['Close'].iloc[-1], 2),

            "Volume_Spike": f"{round(volume_multiplier * 100, 1)}%",

            "Vol_Passed": volume_passed,

            "VCP_Squeeze": squeeze_passed,

            "RS_Score": round(rs_score * 100, 2),

            "RS_Passed": rs_passed

        }

    except Exception as e:

        return None



# ==========================================

# 5. MASTER EXECUTION ENGINE

# ==========================================

def generate_elite_dashboard():

    logging.info("=========================================================")

    logging.info("INITIATING SMART BREAKOUT SCANNER (INSTITUTIONAL LOGIC)")

    logging.info(f"NIFTY 50 30-Day Return: {round(NIFTY_30D_RETURN * 100, 2)}%")

    logging.info("=========================================================\n")

    

    elite_stocks = []

    

    for symbol in NSE_SYMBOLS:

        logging.info(f"Scanning {symbol}...")

        

        # 1. Macro Trend Check (Daily/Weekly)

        if not is_macro_trend_bullish(symbol):

            logging.info(f"  [X] {symbol} rejected: Macro Weekly Trend is BEARISH.")

            continue

            

        # 2. Institutional Logic Check

        data = run_institutional_filters(symbol)

        if not data: continue

        

        # 3. The Elite Gatekeeper Logic

        # To make it to the final dashboard, it MUST pass the Relative Strength & Volume filters.

        # If it also has a VCP Squeeze, it is an "EXPLOSIVE" setup.

        if data["Vol_Passed"] and data["RS_Passed"]:

            setup_type = "🔥 EXPLOSIVE (VCP + VOL)" if data["VCP_Squeeze"] else "📈 STRONG MOMENTUM"

            

            elite_stocks.append({

                "SYMBOL": data["Symbol"],

                "LTP": data["Close_Price"],

                "SETUP_TYPE": setup_type,

                "VOLUME_SPIKE": data["Volume_Spike"],

                "MARKET_OUTPERFORMANCE": f"+{data['RS_Score']}% vs Nifty",

                "VCP_COILED_SPRING": "YES" if data["VCP_Squeeze"] else "NO"

            })

            logging.info(f"  [✓] {symbol} PASSED: {setup_type}")

        else:

            logging.info(f"  [X] {symbol} rejected: Lacks Institutional Volume or Relative Strength.")



    # Generate Final Excel Dashboard

    if elite_stocks:

        df_elite = pd.DataFrame(elite_stocks)

        df_elite.to_excel(OUTPUT_FILE, index=False, sheet_name="ELITE BREAKOUTS")

        logging.info(f"\n[SUCCESS] Elite Dashboard updated with {len(elite_stocks)} highly profitable setups!")

        logging.info(f"File saved to: {OUTPUT_FILE}")

    else:

        logging.info("\n[ALERT] No stocks passed the institutional filters today. Cash is the safest position.")



if __name__ == "__main__":

    generate_elite_dashboard() 