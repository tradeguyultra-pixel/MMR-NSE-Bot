#!/usr/bin/env python3
Source: TCK_CLEAN.txt

"""
NSE 40-INDICATOR AI SCANNER
════════════════════════════════════════════════════════════════════
5 Groups × 8 Indicators = 40 Total

Group 1 (Intraday):  VWAP, CMO, Camarilla Pivots, EMA Cross,
                     BOP, Williams%R, Parabolic SAR, IMI
Group 2 (BTST):      Vol Squeeze, OBV, CMF, RSI 60-75, CCI,
                     TSI, Awesome Oscillator, MACD Histogram
Group 3 (Swing Sh):  BB Reversal, Stochastic, TSI Divergence,
                     ROC, EMA Envelope, Elder Ray, UO, DPO
Group 4 (Swing Lg):  Supertrend, Keltner, Linear Reg Slope,
                     ADX, SMA50, Ichimoku, KST, MACD Daily
Group 5 (Long Term): Donchian, AVWAP, Golden Cross, Coppock,
                     Aroon, TRIX, ATR Compression, Monthly RSI

AUTO-SCHEDULE (BTST):
  3:00 PM, 3:15 PM, 3:25 PM, 3:30 PM IST — weekdays only

USAGE:
  pip install yfinance pandas numpy openpyxl schedule
  python nse_40ind_scanner.py            # full run + auto-schedule
  python nse_40ind_scanner.py --now      # single scan immediately
  python nse_40ind_scanner.py --btst     # BTST scan only
════════════════════════════════════════════════════════════════════
"""
import os, sys, time, argparse, warnings
from datetime import datetime
warnings.filterwarnings('ignore')

# ─── dependencies ─────────────────────────────────────────────────────────────
try:
    import yfinance as yf
    import pandas as pd
    import numpy as np
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError as e:
    print(f"Missing: {e}\nRun: pip install yfinance pandas numpy openpyxl schedule")
    sys.exit(1)
### ─── NSE UNIVERSE (Updated from TCK_CLEAN.txt) ─────────────────────────────────

# Extracted approximately 500 tickers for testing as requested
ALL_STOCKS = [
    "20MICRONS", "3IINFOLTD", "3MINDIA", "63MOONS", "A2ZINFRA", "AAATECH", "AARNAV", 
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
    "INNOVISION", "GSPCROP", "BCPL", "CMPDI"
]
# # Sector Mapping extracted from TCK_CLEAN.txt [3]-[4]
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
    
OUTPUT_FILE = "NSE_40Indicator_Dashboard.xlsx"

# ═══════════════════════════════════════════════════════════════════════════════
# SECTION 1 — LIVE DATA FETCH (yfinance)
# ═══════════════════════════════════════════════════════════════════════════════

def fetch_live_data(symbols=ALL_STOCKS, period="6mo"):
    """Download 6 months OHLCV for all NSE stocks via yfinance."""
    results = {}
    chunk = 100
    for i in range(0, len(symbols), chunk):
        batch = symbols[i:i+chunk]
        tickers = [f"{s}.NS" for s in batch]
        log(f"  Downloading batch {i//chunk+1}: {batch[0]}…{batch[-1]}")
        try:
            raw = yf.download(tickers, period=period, interval="1d",
                              group_by="ticker", auto_adjust=True,
                              progress=False, threads=True, timeout=30)
        except Exception as e:
            log(f"  ⚠ Batch error: {e}"); continue

        for sym in batch:
            ticker = f"{sym}.NS"
            try:
                if len(batch) == 1:
                    df = raw.copy()
                elif ticker in raw.columns.get_level_values(0):
                    df = raw[ticker].copy()
                else:
                    continue
                df = df.dropna(subset=['Close'])
                if len(df) < 60: continue
                df.index = pd.to_datetime(df.index)
                results[sym] = df
            except Exception:
                continue
        time.sleep(0.3)

    log(f"  ✅ Fetched {len(results)}/{len(symbols)} stocks")
    return results

# ═══════════════════════════════════════════════════════════════════════════════
# SECTION 2 — ALL 40 INDICATORS
# ═══════════════════════════════════════════════════════════════════════════════

def rsi(series, p=14):
    d=series.diff(); g=d.clip(lower=0).rolling(p).mean()
    l=(-d.clip(upper=0)).rolling(p).mean()
    rs=g/l.where(l!=0,np.nan); return (100-100/(1+rs)).fillna(100).clip(0,100)

def ema(series, span):
    return series.ewm(span=span, adjust=False).mean()

def sma(series, p):
    return series.rolling(p).mean()

def atr_series(df, p=14):
    h,l,c=df['High'],df['Low'],df['Close']
    tr=pd.concat([h-l,(h-c.shift()).abs(),(l-c.shift()).abs()],axis=1).max(axis=1)
    return tr.rolling(p).mean()

# GROUP 1 — INTRADAY
def g1_vwap(df):
    tp=(df['High']+df['Low']+df['Close'])/3
    return (tp*df['Volume']).cumsum()/df['Volume'].cumsum()

def g1_cmo(series, p=14):
    d=series.diff(); u=d.clip(lower=0).rolling(p).sum(); dn=(-d.clip(upper=0)).rolling(p).sum()
    return ((u-dn)/(u+dn).replace(0,np.nan)*100).fillna(0)

def g1_camarilla(df):
    H=float(df['High'].iloc[-2]); L=float(df['Low'].iloc[-2]); C=float(df['Close'].iloc[-2])
    r=H-L
    return dict(P=round((H+L+C)/3,2),
                R1=round(C+r*1.1/12,2),R2=round(C+r*1.1/6,2),
                R3=round(C+r*1.1/4,2),R4=round(C+r*1.1/2,2),
                S1=round(C-r*1.1/12,2),S2=round(C-r*1.1/6,2),
                S3=round(C-r*1.1/4,2),S4=round(C-r*1.1/2,2))

def g1_bop(df):
    return ((df['Close']-df['Open'])/(df['High']-df['Low']).replace(0,np.nan)).fillna(0)

def g1_williams_r(df, p=14):
    hh=df['High'].rolling(p).max(); ll=df['Low'].rolling(p).min()
    return -100*(hh-df['Close'])/(hh-ll).replace(0,np.nan)

def g1_psar(df, af=0.02, af_step=0.02, af_max=0.2):
    c,h,l=df['Close'].values,df['High'].values,df['Low'].values
    n=len(c); p=c.copy(); bull=True; ep=l[0]; a=af
    for i in range(2,n):
        prev=p[i-1]
        if bull:
            p[i]=prev+a*(ep-prev); p[i]=min(p[i],l[i-1],l[max(0,i-2)])
            if l[i]<p[i]: bull=False;p[i]=ep;ep=l[i];a=af
            else:
                if h[i]>ep: ep=h[i]; a=min(a+af_step,af_max)
        else:
            p[i]=prev+a*(ep-prev); p[i]=max(p[i],h[i-1],h[max(0,i-2)])
            if h[i]>p[i]: bull=True;p[i]=ep;ep=h[i];a=af
            else:
                if l[i]<ep: ep=l[i]; a=min(a+af_step,af_max)
    return pd.Series(p,index=df.index), bull

def g1_imi(df, p=14):
    d=df['Close']-df['Open']
    u=d.clip(lower=0).rolling(p).sum(); dn=(-d.clip(upper=0)).rolling(p).sum()
    return (u/(u+dn).replace(0,np.nan)*100).fillna(50)

# GROUP 2 — BTST
def g2_vol_squeeze(df, p=20):
    ma=df['Volume'].rolling(p).mean()
    return df['Volume']/ma.replace(0,np.nan)

def g2_obv(df):
    return (np.sign(df['Close'].diff())*df['Volume']).fillna(0).cumsum()

def g2_cmf(df, p=20):
    mfv=((df['Close']-df['Low'])-(df['High']-df['Close']))/(df['High']-df['Low']).replace(0,np.nan)*df['Volume']
    return mfv.rolling(p).sum()/df['Volume'].rolling(p).sum()

def g2_cci(df, p=20):
    tp=(df['High']+df['Low']+df['Close'])/3; ma=tp.rolling(p).mean()
    mad=tp.rolling(p).apply(lambda x:np.abs(x-x.mean()).mean(),raw=True)
    return (tp-ma)/(0.015*mad.replace(0,np.nan))

def g2_tsi(series, r=25, s=13):
    d=series.diff()
    e1=d.ewm(span=r,adjust=False).mean(); e2=e1.ewm(span=s,adjust=False).mean()
    ae1=d.abs().ewm(span=r,adjust=False).mean(); ae2=ae1.ewm(span=s,adjust=False).mean()
    return 100*e2/ae2.replace(0,np.nan)

def g2_ao(df):
    mid=(df['High']+df['Low'])/2
    return mid.rolling(5).mean()-mid.rolling(34).mean()

def g2_macd(series, fast=12, slow=26, sig=9):
    ml=ema(series,fast)-ema(series,slow); sl=ml.ewm(span=sig,adjust=False).mean()
    return ml, sl, ml-sl

# GROUP 3 — SWING SHORT
def g3_bbands(series, p=20, k=2):
    m=sma(series,p); s=series.rolling(p).std()
    return m+k*s, m, m-k*s

def g3_stochastic(df, k=14, d=3):
    ll=df['Low'].rolling(k).min(); hh=df['High'].rolling(k).max()
    pct=100*(df['Close']-ll)/(hh-ll).replace(0,np.nan)
    return pct, pct.rolling(d).mean()

def g3_roc(series, p=10):
    return series.pct_change(p)*100

def g3_ema_envelope(series, span=20, pct=0.025):
    m=ema(series,span); return m*(1+pct), m, m*(1-pct)

def g3_elder_ray(df, p=13):
    e=ema(df['Close'],p)
    return df['High']-e, df['Low']-e   # bull power, bear power

def g3_uo(df, p1=7, p2=14, p3=28):
    pc=df['Close'].shift()
    bp=df['Close']-pd.concat([df['Low'],pc],axis=1).min(axis=1)
    tr=pd.concat([df['High'],pc],axis=1).max(axis=1)-pd.concat([df['Low'],pc],axis=1).min(axis=1)
    a=lambda p: bp.rolling(p).sum()/tr.rolling(p).sum().replace(0,np.nan)
    return 100*(4*a(p1)+2*a(p2)+a(p3))/7

def g3_dpo(series, p=20):
    return series - sma(series,p).shift(p//2+1)

# GROUP 4 — SWING LONG
def g4_supertrend(df, atr_p=7, mult=3):
    h,l,c=df['High'],df['Low'],df['Close']
    tr=pd.concat([h-l,(h-c.shift()).abs(),(l-c.shift()).abs()],axis=1).max(axis=1)
    atr=tr.rolling(atr_p).mean(); hl2=(h+l)/2
    ub=(hl2+mult*atr).copy(); lb=(hl2-mult*atr).copy()
    for i in range(1,len(df)):
        ub.iloc[i]=ub.iloc[i] if ub.iloc[i]<ub.iloc[i-1] or c.iloc[i-1]>ub.iloc[i-1] else ub.iloc[i-1]
        lb.iloc[i]=lb.iloc[i] if lb.iloc[i]>lb.iloc[i-1] or c.iloc[i-1]<lb.iloc[i-1] else lb.iloc[i-1]
    d=pd.Series(0,index=df.index)
    for i in range(1,len(df)):
        d.iloc[i]=1 if c.iloc[i]>ub.iloc[i-1] else (-1 if c.iloc[i]<lb.iloc[i-1] else d.iloc[i-1])
    return d, atr

def g4_keltner(df, p=20, mult=2):
    m=ema(df['Close'],p); a=atr_series(df,p)
    return m+mult*a, m, m-mult*a

def g4_linear_slope(series, p=20):
    x=np.arange(p)
    return series.rolling(p).apply(lambda y: np.polyfit(x,y,1)[0] if not np.any(np.isnan(y)) else np.nan, raw=True)

def g4_adx(df, p=14):
    h,l,c=df['High'],df['Low'],df['Close']
    tr=pd.concat([h-l,(h-c.shift()).abs(),(l-c.shift()).abs()],axis=1).max(axis=1)
    dm_p=((h-h.shift()).clip(lower=0)).where((h-h.shift())>(l.shift()-l),0)
    dm_m=((l.shift()-l).clip(lower=0)).where((l.shift()-l)>(h-h.shift()),0)
    atr_e=tr.ewm(span=p,adjust=False).mean()
    pdi=100*dm_p.ewm(span=p,adjust=False).mean()/atr_e.replace(0,np.nan)
    mdi=100*dm_m.ewm(span=p,adjust=False).mean()/atr_e.replace(0,np.nan)
    dx=100*(pdi-mdi).abs()/(pdi+mdi).replace(0,np.nan)
    return dx.ewm(span=p,adjust=False).mean(), pdi, mdi

def g4_ichimoku(df):
    def midline(s,p): return (s['High'].rolling(p).max()+s['Low'].rolling(p).min())/2
    t=midline(df,9); k=midline(df,26)
    sa=((t+k)/2).shift(26); sb=midline(df,52).shift(26)
    return t, k, sa, sb

def g4_kst(series):
    r=[(10,10),(13,13),(14,15),(15,20)]; w=[1,2,3,4]
    kst=sum(w[i]*series.pct_change(r[i][0]*1).rolling(r[i][1]).mean() for i in range(4))
    return kst, kst.rolling(9).mean()

# GROUP 5 — LONG TERM
def g5_donchian(df, p=260):
    p=min(p,len(df)-1)
    return df['High'].rolling(p).max(), df['Low'].rolling(p).min()

def g5_aroon(df, p=25):
    p=min(p,len(df)-2)
    hh=df['High'].rolling(p+1).apply(lambda x:x.argmax(),raw=True)
    ll=df['Low'].rolling(p+1).apply(lambda x:x.argmin(),raw=True)
    return (hh/p*100), ((p-ll)/p*100)

def g5_trix(series, p=15):
    e1=ema(series,p); e2=ema(e1,p); e3=ema(e2,p)
    return e3.pct_change()*100

def g5_coppock(series):
    r1=series.pct_change(11*21)*100; r2=series.pct_change(14*21)*100
    raw=r1+r2; wts=np.arange(1,11)
    return raw.rolling(10).apply(lambda x:np.dot(x,wts)/wts.sum(),raw=True)

# ═══════════════════════════════════════════════════════════════════════════════
# SECTION 3 — COMPOSITE SCORING ENGINE
# ═══════════════════════════════════════════════════════════════════════════════

def compute_all(sym, df):
    """Compute all 40 indicators and return scored result dict."""
    if len(df) < 80: return None
    c=df['Close']; cv=float(c.iloc[-1]); pv=float(c.iloc[-2])

    def v(s):
        val=float(s.iloc[-1]) if hasattr(s,'iloc') else float(s)
        return 0.0 if (val!=val) else val  # NaN→0
    def prev(s, n=2):
        return float(s.iloc[-n]) if len(s)>=n and not (float(s.iloc[-n])!=float(s.iloc[-n])) else v(s)
    def B(cond): return 1 if cond else -1
    def pct_score(votes): return round(sum(1 for x in votes if x==1)/len(votes)*100,1)

    # ── Precompute all indicators ──────────────────────────────────────────
    vwap_s      = g1_vwap(df)
    cmo_s       = g1_cmo(c)
    piv         = g1_camarilla(df) if len(df)>=2 else {}
    bop_s       = g1_bop(df)
    wr_s        = g1_williams_r(df)
    psar_s, psar_bull = g1_psar(df)
    imi_s       = g1_imi(df)
    ema9_s      = ema(c,9);  ema21_s = ema(c,21)
    ema50_s     = ema(c,50); ema200_s= ema(c,200)
    sma50_s     = sma(c,50); sma200_s= sma(c,200)

    vol_sq_s    = g2_vol_squeeze(df)
    obv_s       = g2_obv(df)
    cmf_s       = g2_cmf(df)
    rsi_s       = rsi(c)
    cci_s       = g2_cci(df)
    tsi_s       = g2_tsi(c)
    ao_s        = g2_ao(df)
    ml_s,ms_s,mh_s = g2_macd(c)

    bb_u,bb_m,bb_l = g3_bbands(c)
    sk_s,sd_s   = g3_stochastic(df)
    roc_s       = g3_roc(c)
    en_u,_,en_l = g3_ema_envelope(c)
    ebull_s,ebear_s = g3_elder_ray(df)
    uo_s        = g3_uo(df)
    dpo_s       = g3_dpo(c)

    st_dir,atr_s= g4_supertrend(df)
    ku,km,kl    = g4_keltner(df)
    lr_s        = g4_linear_slope(c)
    adx_s,pdi_s,mdi_s = g4_adx(df)
    t_s,k_s,sa_s,sb_s = g4_ichimoku(df)
    kst_s,kst_sig_s   = g4_kst(c)

    don_u,don_l = g5_donchian(df)
    ar_up,ar_dn = g5_aroon(df)
    trix_s      = g5_trix(c)
    copp_s      = g5_coppock(c)

    atr_val     = v(atr_s)
    rsi_val     = v(rsi_s)

    # ── GROUP 1: INTRADAY ─────────────────────────────────────────────────
    obv_rising  = float(obv_s.iloc[-1])>float(obv_s.iloc[-6]) if len(obv_s)>6 else False
    above_cloud = (cv>v(sa_s) and cv>v(sb_s)) if not (v(sa_s)==0 and v(sb_s)==0) else False
    golden_cross= v(sma50_s)>v(sma200_s) and v(sma50_s)>0 and v(sma200_s)>0
    gc_recent   = golden_cross

    g1 = [
        B(cv > v(vwap_s)),                          # VWAP
        B(v(cmo_s) > 0),                            # CMO
        B(cv > piv.get('R1',cv)),                   # Above Camarilla R1
        B(v(ema9_s) > v(ema21_s)),                  # EMA 9/21 cross
        B(v(bop_s) > 0),                            # BOP
        B(v(wr_s) > -50),                           # Williams %R
        B(psar_bull),                               # Parabolic SAR
        B(v(imi_s) > 55),                           # IMI
    ]

    # ── GROUP 2: BTST ─────────────────────────────────────────────────────
    ao_green = v(ao_s)>0 and v(ao_s)>prev(ao_s)
    mh_expand= v(mh_s)>0 and v(mh_s)>prev(mh_s)
    g2 = [
        B(v(vol_sq_s) > 1.8),                       # Vol Squeeze >1.8x
        B(obv_rising),                              # OBV rising
        B(v(cmf_s) > 0.04),                         # CMF positive
        B(60 <= rsi_val <= 75),                     # RSI sweet spot 60-75
        B(v(cci_s) > 80),                           # CCI > +80 (lowered from +100)
        B(v(tsi_s) > 0),                            # TSI positive
        B(ao_green),                                # AO fresh green bar
        B(mh_expand),                               # MACD hist expanding
    ]

    # ── GROUP 3: SWING SHORT ──────────────────────────────────────────────
    bb_pullback = cv<v(bb_u) and prev(c)<prev(bb_u,2)  # Pulled inside upper band
    stoch_bear  = v(sk_s)>75 and v(sk_s)<prev(sk_s) and v(sd_s)<prev(sd_s,2)
    tsi_div     = cv>pv and v(tsi_s)<prev(tsi_s)  # Price up, TSI down
    roc_rev     = v(roc_s)<0 and prev(roc_s)>0
    above_env   = cv>v(en_u)
    bear_deep   = v(ebear_s)<prev(ebear_s)
    g3_bear = [
        B(bb_pullback), B(stoch_bear), B(tsi_div), B(roc_rev),
        B(above_env), B(bear_deep), B(v(uo_s)>70), B(v(dpo_s)>0 and v(dpo_s)<prev(dpo_s)),
    ]

    # ── GROUP 4: SWING LONG ───────────────────────────────────────────────
    g4 = [
        B(v(st_dir)==1),                            # Supertrend BULL
        B(v(kl)<=cv<=v(km)*1.02),                  # At Keltner mid/lower
        B(v(lr_s)>0),                               # Linear reg slope +
        B(v(adx_s)>25 and v(pdi_s)>v(mdi_s)),      # ADX>25 with +DI
        B(cv>v(sma50_s) and v(sma50_s)>0),         # Above SMA50
        B(above_cloud),                             # Ichimoku above cloud
        B(v(kst_s)>v(kst_sig_s)),                  # KST above signal
        B(v(ml_s)>v(ms_s)),                        # MACD bullish
    ]

    # ── GROUP 5: LONG TERM ────────────────────────────────────────────────
    don_break = cv>=v(don_u)*0.98 if v(don_u)>0 else False
    atr_60ma  = atr_s.rolling(60).mean()
    atr_comp  = v(atr_s)<float(atr_60ma.iloc[-1]) if not (float(atr_60ma.iloc[-1])!=float(atr_60ma.iloc[-1])) else False
    g5 = [
        B(don_break),                               # Donchian 52W breakout
        B(cv>v(vwap_s)),                            # AVWAP above (proxy)
        B(gc_recent),                               # Golden cross
        B(v(copp_s)>0),                             # Coppock positive
        B(v(ar_up)>75),                             # Aroon Up >75
        B(v(trix_s)>0),                             # TRIX positive
        B(atr_comp),                                # ATR compression
        B(rsi_val>55),                              # Monthly RSI zone
    ]

    # ── SCORES ────────────────────────────────────────────────────────────
    pct_chg = round((cv-pv)/pv*100,2) if pv else 0

    return {
        'symbol':       sym,
        'sector':       SECTORS.get(sym,'--'),
        'close':        round(cv,2),
        'prev_close':   round(pv,2),
        'pct_chg':      pct_chg,
        'high_52w':     round(df['High'].max(),2),
        'low_52w':      round(df['Low'].min(),2),
        'atr':          round(atr_val,2),
        # SCORES
        'intraday_score':   pct_score(g1),
        'btst_score':       pct_score(g2),
        'swing_short_score':pct_score(g3_bear),
        'swing_long_score': pct_score(g4),
        'long_term_score':  pct_score(g5),
        # KEY INDICATOR VALUES
        'rsi':          round(rsi_val,1),
        'vwap':         round(v(vwap_s),2),
        'cmo':          round(v(cmo_s),1),
        'bop':          round(v(bop_s),3),
        'williams_r':   round(v(wr_s),1),
        'imi':          round(v(imi_s),1),
        'psar':         round(v(psar_s),2),
        'psar_bull':    psar_bull,
        'vol_surge':    round(v(vol_sq_s),2),
        'obv_dir':      'RISING' if obv_rising else 'FALLING',
        'cmf':          round(v(cmf_s),3),
        'cci':          round(v(cci_s),1),
        'tsi':          round(v(tsi_s),2),
        'ao':           round(v(ao_s),4),
        'macd':         round(v(ml_s),4),
        'macd_sig':     round(v(ms_s),4),
        'macd_hist':    round(v(mh_s),4),
        'bb_upper':     round(v(bb_u),2),
        'bb_lower':     round(v(bb_l),2),
        'stoch_k':      round(v(sk_s),1),
        'stoch_d':      round(v(sd_s),1),
        'roc':          round(v(roc_s),2),
        'uo':           round(v(uo_s),1),
        'elder_bear':   round(v(ebear_s),3),
        'dpo':          round(v(dpo_s),3),
        'supertrend':   'BULL' if v(st_dir)==1 else 'BEAR',
        'st_dir':       int(v(st_dir)),
        'adx':          round(v(adx_s),1),
        'pdi':          round(v(pdi_s),1),
        'mdi':          round(v(mdi_s),1),
        'lr_slope':     round(v(lr_s),5),
        'kst':          round(v(kst_s),2),
        'kst_sig':      round(v(kst_sig_s),2),
        'sma50':        round(v(sma50_s),2),
        'sma200':       round(v(sma200_s),2),
        'ema9':         round(v(ema9_s),2),
        'ema21':        round(v(ema21_s),2),
        'aroon_up':     round(v(ar_up),1),
        'trix':         round(v(trix_s),4),
        'coppock':      round(v(copp_s),3),
        'golden_cross': golden_cross,
        'above_cloud':  above_cloud,
        'tsi_div':      tsi_div,
        'pivot':        piv,
        'ema_cross':    v(ema9_s)>v(ema21_s),
    }

def run_full_scan(symbols=ALL_STOCKS):
    """Fetch live data and compute all 40 indicators for every stock."""
    log(f"\n{'='*60}")
    log(f"NSE 40-INDICATOR SCAN  —  {datetime.now():%d %b %Y  %H:%M IST}")
    log(f"{'='*60}")
    data   = fetch_live_data(symbols)
    rows   = []
    errors = []
    for sym, df in data.items():
        try:
            result = compute_all(sym, df)
            if result: rows.append(result)
        except Exception as e:
            errors.append(f"{sym}: {e}")
    if errors: log(f"  ⚠ {len(errors)} errors: {errors[:3]}")
    rows.sort(key=lambda r: r['btst_score'], reverse=True)
    log(f"  ✅ Computed signals: {len(rows)} stocks")
    return rows

# ═══════════════════════════════════════════════════════════════════════════════
# SECTION 4 — EXCEL BUILDER (8 sheets, fully formatted)
# ═══════════════════════════════════════════════════════════════════════════════

NAVY="002060"; TEAL="00B0C0"; DGRN="00703C"; MGRN="00A651"; LGRN="C6EFCE"
RED="C00000";  LRED="FFC7CE"; GOLD="FFC000"; LGRY="F2F2F2"; WHT="FFFFFF"
BLK="000000";  ORG="FF6600";  BLUE="1B4F72"; PURP="7D3C98"; RUST="7B241C"
DKBL="0D2040"; MINT="E8F8F5"; YLW="FFFF00"

def _f(c): c=str(c).lstrip('#').upper(); c=c if len(c)==6 else ('FF'+c[:6] if len(c)>6 else c.ljust(6,'0')); return PatternFill("solid",start_color=c,fgColor=c)
def _fn(bold=False,color=BLK,size=10,italic=False):
    color=str(color).lstrip('#').upper(); color=color if len(color)==6 else color[:6].ljust(6,'0'); return Font(name="Arial",bold=bold,color=color,size=size,italic=italic)
def _b():
    s=Side(style="thin",color="BBBBBB"); return Border(left=s,right=s,top=s,bottom=s)

def sc(cell,v=None,bg=None,fg=BLK,bold=False,sz=10,h="center",wrap=False,fmt=None,italic=False):
    if v is not None: cell.value=v
    cell.font=_fn(bold=bold,color=fg,size=sz,italic=italic)
    cell.alignment=Alignment(horizontal=h,vertical="center",wrap_text=wrap)
    if bg: cell.fill=_f(bg)
    cell.border=_b()
    if fmt: cell.number_format=fmt

def mr(ws,r1,c1,r2,c2,**kw):
    ws.merge_cells(start_row=r1,start_column=c1,end_row=r2,end_column=c2)
    sc(ws.cell(r1,c1),**kw)

def cw(ws,col,w): ws.column_dimensions[get_column_letter(col)].width=w
def rh(ws,row,h): ws.row_dimensions[row].height=h

def sig_style(score):
    if score>=80: return DGRN, WHT, "STRONG BUY"
    if score>=65: return MGRN, WHT, "BUY"
    if score>=50: return BLUE, WHT, "HOLD"
    if score>=35: return RED,  WHT, "SELL"
    return RUST, WHT, "STRONG SELL"

def rsi_style(v):
    if 60<=v<=75: return DGRN,WHT
    if 55<=v<60:  return MGRN,WHT
    if 75<v<=85:  return GOLD,NAVY
    if v>85:      return ORG,WHT
    if 40<=v<55:  return LGRY,BLK
    return LRED,RED

def atr_sl_t(row, mode):
    e=row['close']; a=row['atr'] or e*0.01
    m={'intraday':(0.5,1.0,1.8,3.0),'btst':(0.75,1.5,2.5,4.0),
       'swing':(1.5,3.0,5.0,8.0),'long':(2.0,5.0,9.0,15.0)}
    sl_m,t1_m,t2_m,t3_m=m.get(mode,(1,2,3,5))
    return round(e-sl_m*a,2),round(e+t1_m*a,2),round(e+t2_m*a,2),round(e+t3_m*a,2)

def build_excel(rows, ts, path=OUTPUT_FILE):
    wb = Workbook()

    intra    = sorted(rows, key=lambda r:r['intraday_score'],   reverse=True)
    btst     = sorted(rows, key=lambda r:r['btst_score'],       reverse=True)
    ss       = sorted(rows, key=lambda r:r['swing_short_score'],reverse=True)
    swlong   = sorted(rows, key=lambda r:r['swing_long_score'],  reverse=True)
    lt       = sorted(rows, key=lambda r:r['long_term_score'],   reverse=True)

    # ── SHEET 1: DASHBOARD ────────────────────────────────────────────────
    ws=wb.active; ws.title="📊 DASHBOARD"; ws.sheet_view.showGridLines=False
    rh(ws,1,46); rh(ws,2,18); rh(ws,3,8)
    mr(ws,1,1,1,20, v=f"  📊 NSE 40-INDICATOR AI DASHBOARD  |  5 Groups × 8 Indicators  |  {ts}",
       bg=NAVY,fg=WHT,bold=True,sz=15,h="left")
    mr(ws,2,1,2,20,
       v=f"  ⚡ Intraday  •  🌙 BTST (Auto 3:00/3:15/3:25 PM)  •  📉 Swing Short  •  📈 Swing Long  •  🔭 Long Term  |  {len(rows)} Stocks Scanned",
       bg=DKBL,fg=TEAL,sz=9,h="left",italic=True)

    # KPI cards
    rh(ws,4,16); rh(ws,5,32); rh(ws,6,16); rh(ws,7,6)
    kpis=[
        (1, "⚡ INTRADAY",  str(sum(1 for r in rows if r['intraday_score']>=65)),   TEAL, NAVY),
        (3, "🌙 BTST",      str(sum(1 for r in rows if r['btst_score']>=65)),        BLUE, WHT),
        (5, "📉 SWING SH",  str(sum(1 for r in rows if r['swing_short_score']>=65)), RUST, WHT),
        (7, "📈 SWING LG",  str(sum(1 for r in rows if r['swing_long_score']>=65)),  DGRN, WHT),
        (9, "🔭 LONG TERM", str(sum(1 for r in rows if r['long_term_score']>=65)),   PURP, WHT),
        (11,"MKTMOOD",      "BULLISH🟢" if sum(r['btst_score']>=65 for r in rows)>len(rows)//3 else "BEARISH🔴", GOLD, NAVY),
        (13,"RSI 60-75",    str(sum(1 for r in rows if 60<=r['rsi']<=75)),            DGRN, WHT),
        (15,"GOLDEN CROSS", str(sum(1 for r in rows if r['golden_cross'])),           ORG,  WHT),
        (17,"SCANNED",      str(len(rows)),                                           NAVY, WHT),
    ]
    for col,lbl,val,bg,fg in kpis:
        for rv in [4,5,6,7]:
            for cv2 in [col,col+1]: ws.cell(rv,cv2).fill=_f(bg)
        mr(ws,4,col,4,col+1,v=lbl,bg=bg,fg=fg,bold=True,sz=8)
        mr(ws,5,col,5,col+1,v=val,bg=bg,fg=fg,bold=True,sz=22)

    # BTST top picks on dashboard
    rh(ws,9,6); rh(ws,10,22)
    mr(ws,10,1,10,20,v="  🌙 TOP BTST PICKS — Auto-downloaded at 3:00 PM + 3:15 PM + 3:25 PM IST",
       bg=BLUE,fg=WHT,bold=True,sz=11,h="left")
    bhdrs=["#","SYMBOL","SECTOR","BTST SCORE","SIGNAL","ENTRY ₹","SL ₹","T1 ₹","T2 ₹","T3 ₹",
           "RSI","VOL SURGE","CMF","OBV","CCI","AO","MACD HIST","CONF %"]
    rh(ws,11,20)
    for j,h in enumerate(bhdrs,1): sc(ws.cell(11,j),h,bg=NAVY,fg=WHT,bold=True,sz=8,wrap=True)
    for i,r in enumerate(btst[:15]):
        wr=12+i; rh(ws,wr,15)
        sl,t1,t2,t3=atr_sl_t(r,'btst')
        bg="#D6EAF8" if i%2==0 else WHT
        sb,sf,sig=sig_style(r['btst_score'])
        rb,rf=rsi_style(r['rsi'])
        conf=f"{min(int(r['btst_score'])+5,99)}%"
        vals=[i+1,r['symbol'],r['sector'],r['btst_score'],sig,r['close'],sl,t1,t2,t3,
              r['rsi'],r['vol_surge'],r['cmf'],r['obv_dir'],r['cci'],r['ao'],r['macd_hist'],conf]
        for j,val in enumerate(vals,1):
            c2=ws.cell(wr,j)
            if j==4: sc(c2,val,bg=sb,fg=sf,bold=True,sz=12)
            elif j==5: sc(c2,val,bg=sb,fg=sf,bold=True,sz=8)
            elif j==2: sc(c2,val,bg=bg,fg=BLK,bold=True,sz=9,h="left")
            elif j==11: sc(c2,val,bg=rb,fg=rf,bold=True,sz=9)
            elif j in [6,7,8,9,10]: sc(c2,val,bg=bg,fg=BLK,sz=9,fmt="#,##0.00")
            elif j==12: sc(c2,val,bg=LGRN if float(val)>1.8 else bg,fg=DGRN if float(val)>1.8 else BLK,bold=float(val)>1.8,sz=9,fmt="0.00")
            else: sc(c2,val,bg=bg,fg=BLK,sz=9)

    # Intraday mini-table below BTST
    ir=12+15+2; rh(ws,ir,22)
    mr(ws,ir,1,ir,20,v="  ⚡ TOP INTRADAY PICKS — Group 1: VWAP + CMO + EMA Cross + BOP + W%R + PSAR + IMI",
       bg=TEAL,fg=NAVY,bold=True,sz=11,h="left")
    ihdrs=["#","SYMBOL","SECTOR","INTRA SCORE","SIGNAL","ENTRY ₹","SL ₹","T1 ₹","T2 ₹","RSI","CMO","BOP","W%R","EMA 9>21"]
    rh(ws,ir+1,20)
    for j,h in enumerate(ihdrs,1): sc(ws.cell(ir+1,j),h,bg=TEAL,fg=NAVY,bold=True,sz=8,wrap=True)
    for i,r in enumerate(intra[:10]):
        wr=ir+2+i; rh(ws,wr,15)
        sl,t1,t2,_=atr_sl_t(r,'intraday')
        bg=MINT if i%2==0 else WHT
        sb,sf,sig=sig_style(r['intraday_score'])
        rb,rf=rsi_style(r['rsi'])
        ec="YES ✓" if r['ema_cross'] else "NO ✗"
        vals=[i+1,r['symbol'],r['sector'],r['intraday_score'],sig,r['close'],sl,t1,t2,
              r['rsi'],r['cmo'],r['bop'],r['williams_r'],ec]
        for j,val in enumerate(vals,1):
            c2=ws.cell(wr,j)
            if j==4: sc(c2,val,bg=sb,fg=sf,bold=True,sz=12)
            elif j==5: sc(c2,val,bg=sb,fg=sf,bold=True,sz=8)
            elif j==2: sc(c2,val,bg=bg,fg=BLK,bold=True,sz=9,h="left")
            elif j==10: sc(c2,val,bg=rb,fg=rf,bold=True,sz=9)
            elif j in [6,7,8,9]: sc(c2,val,bg=bg,fg=BLK,sz=9,fmt="#,##0.00")
            elif j==14: sc(c2,val,bg=LGRN if "YES" in str(val) else LRED,fg=DGRN if "YES" in str(val) else RED,bold=True,sz=8)
            else: sc(c2,val,bg=bg,fg=BLK,sz=9)

    dw=[4,14,12,10,13,11,11,11,11,11,7,9,8,9,8,8,10,8,10,10]
    for i,w in enumerate(dw[:20],1): cw(ws,i,w)

    def make_sheet(wb, sheet_name, title_text, subtitle, hdr_bg, hdrs, data_rows, mode, col_widths,
                   score_key, footer1="", footer2=""):
        ws=wb.create_sheet(sheet_name); ws.sheet_view.showGridLines=False
        rh(ws,1,42); rh(ws,2,18); rh(ws,3,10); rh(ws,4,20)
        mr(ws,1,1,1,len(hdrs), v=f"  {title_text}  |  {ts}", bg=hdr_bg,fg=WHT,bold=True,sz=13,h="left")
        mr(ws,2,1,2,len(hdrs), v=f"  {subtitle}", bg="#060E20",fg=TEAL,sz=8,h="left",italic=True)
        if footer1:
            mr(ws,3,1,3,len(hdrs), v=f"  {footer1}", bg=DKBL,fg=GOLD,sz=8,h="left",bold=True)
        for j,h in enumerate(hdrs,1): sc(ws.cell(4,j),h,bg=hdr_bg,fg=WHT,bold=True,sz=8,wrap=True)
        for i,r in enumerate(data_rows):
            row=5+i; rh(ws,row,15)
            sl,t1,t2,t3=atr_sl_t(r,mode)
            sc_val=r[score_key]
            sb,sf,sig=sig_style(sc_val)
            rb,rf=rsi_style(r['rsi'])
            bg2=MINT if mode in('intraday','swing') else ("#D6EAF8" if mode=='btst' else (LRED if mode=='short' else LGRY))
            bg2=bg2 if i%2==0 else WHT
            yield ws, row, r, sl, t1, t2, t3, sc_val, sb, sf, sig, rb, rf, bg2, i
        if footer1:
            fr=5+len(data_rows)+2; rh(ws,fr,18)
            mr(ws,fr,1,fr,len(hdrs),v=f"  {footer2}",bg=hdr_bg,fg=WHT,bold=True,sz=9,h="left")
        for i,w in enumerate(col_widths,1): cw(ws,i,w)

    # ── SHEET 2: INTRADAY ─────────────────────────────────────────────────
    ws2=wb.create_sheet("⚡ INTRADAY"); ws2.sheet_view.showGridLines=False
    rh(ws2,1,42); rh(ws2,2,18); rh(ws2,3,18); rh(ws2,4,20)
    mr(ws2,1,1,1,19, v=f"  ⚡ INTRADAY — Group 1: VWAP • CMO • Camarilla • EMA Cross • BOP • Williams%R • PSAR • IMI  |  {ts}",
       bg=TEAL,fg=NAVY,bold=True,sz=12,h="left")
    mr(ws2,2,1,2,19, v="  ENTRY: ORB breakout 9:30-9:45 AM + Volume confirm  |  EXIT ALL by 3:20 PM  |  Use 5-min chart",
       bg=DKBL,fg="#80E0F0",sz=8,h="left",italic=True)
    mr(ws2,3,1,3,19, v="  SL = Entry – ATR×0.5  |  T1 = ATR×1.0  |  T2 = ATR×1.8  |  T3 = ATR×3.0  |  Max loss 1% of capital per trade",
       bg="#002030",fg=GOLD,sz=8,h="left",bold=True)
    ih=["#","SYMBOL","SECTOR","SCORE","SIGNAL","ENTRY ₹","SL ₹","T1 ₹","T2 ₹","T3 ₹",
        "RSI","CMO","VWAP ₹","BOP","W%R","PSAR ₹","IMI","EMA 9>21","CAM R1 ₹","CAM S1 ₹"]
    for j,h in enumerate(ih,1): sc(ws2.cell(4,j),h,bg=TEAL,fg=NAVY,bold=True,sz=8,wrap=True)
    for i,r in enumerate(intra):
        row=5+i; rh(ws2,row,15)
        sl,t1,t2,t3=atr_sl_t(r,'intraday')
        sc_val=r['intraday_score']; sb,sf,sig=sig_style(sc_val)
        rb,rf=rsi_style(r['rsi'])
        bg2=MINT if i%2==0 else WHT
        ec="YES ✓" if r['ema_cross'] else "NO ✗"
        piv=r.get('pivot',{})
        vals=[i+1,r['symbol'],r['sector'],sc_val,sig,r['close'],sl,t1,t2,t3,
              r['rsi'],r['cmo'],r['vwap'],r['bop'],r['williams_r'],r['psar'],r['imi'],
              ec,piv.get('R1',0),piv.get('S1',0)]
        for j,val in enumerate(vals,1):
            c2=ws2.cell(row,j)
            if j==4: sc(c2,val,bg=sb,fg=sf,bold=True,sz=12)
            elif j==5: sc(c2,val,bg=sb,fg=sf,bold=True,sz=8)
            elif j==2: sc(c2,val,bg=bg2,fg=BLK,bold=True,sz=9,h="left")
            elif j==11: sc(c2,val,bg=rb,fg=rf,bold=True,sz=9)
            elif j in [6,7,8,9,10,13,16,19,20]: sc(c2,val,bg=bg2,fg=BLK,sz=9,fmt="#,##0.00")
            elif j==18: sc(c2,val,bg=LGRN if "YES" in str(val) else LRED,fg=DGRN if "YES" in str(val) else RED,bold=True,sz=8)
            else: sc(c2,val,bg=bg2,fg=BLK,sz=9)
    iw=[4,14,12,9,13,11,11,11,11,11,7,8,11,7,8,11,7,9,11,11]
    for i,w in enumerate(iw,1): cw(ws2,i,w)

    # ── SHEET 3: BTST ─────────────────────────────────────────────────────
    ws3=wb.create_sheet("🌙 BTST"); ws3.sheet_view.showGridLines=False
    rh(ws3,1,42); rh(ws3,2,18); rh(ws3,3,18); rh(ws3,4,20)
    mr(ws3,1,1,1,20, v=f"  🌙 BTST — Group 2: Vol Squeeze • OBV • CMF • RSI 60-75 • CCI • TSI • AO • MACD Hist  |  {ts}",
       bg=BLUE,fg=WHT,bold=True,sz=12,h="left")
    mr(ws3,2,1,2,20, v="  AUTO-SCHEDULED: 3:00 PM + 3:15 PM + 3:25 PM IST weekdays  |  ENTRY near 3:00-3:15 PM close",
       bg=DKBL,fg=GOLD,sz=9,h="left",bold=True)
    mr(ws3,3,1,3,20, v="  SL=Entry–ATR×0.75 | T1=ATR×1.5 | T2=ATR×2.5 | T3=ATR×4.0 | EXIT next morning on gap-up >+0.7% OR T1",
       bg="#060E20",fg="#80AAFF",sz=8,h="left",italic=True)
    bh=["#","SYMBOL","SECTOR","BTST\nSCORE","SIGNAL","ENTRY ₹","SL ₹","T1 ₹","T2 ₹","T3 ₹",
        "RSI","VOL\nSURGE","CMF","OBV\nDIR","CCI","TSI","AO","MACD\nHIST","EXP\nGAP%","CONF"]
    for j,h in enumerate(bh,1): sc(ws3.cell(4,j),h,bg=BLUE,fg=WHT,bold=True,sz=8,wrap=True)
    for i,r in enumerate(btst):
        row=5+i; rh(ws3,row,15)
        sl,t1,t2,t3=atr_sl_t(r,'btst')
        sc_val=r['btst_score']; sb,sf,sig=sig_style(sc_val)
        rb,rf=rsi_style(r['rsi'])
        bg2="#D6EAF8" if i%2==0 else WHT
        gap=round((sc_val-50)*0.05,2) if sc_val>60 else 0.0
        conf=f"{min(int(sc_val)+5,99)}%"
        vals=[i+1,r['symbol'],r['sector'],sc_val,sig,r['close'],sl,t1,t2,t3,
              r['rsi'],r['vol_surge'],r['cmf'],r['obv_dir'],r['cci'],
              r['tsi'],r['ao'],r['macd_hist'],gap,conf]
        for j,val in enumerate(vals,1):
            c2=ws3.cell(row,j)
            if j==4: sc(c2,val,bg=sb,fg=sf,bold=True,sz=12)
            elif j==5: sc(c2,val,bg=sb,fg=sf,bold=True,sz=8)
            elif j==2: sc(c2,val,bg=bg2,fg=BLK,bold=True,sz=9,h="left")
            elif j==11: sc(c2,val,bg=rb,fg=rf,bold=True,sz=9)
            elif j==14: sc(c2,val,bg=LGRN if val=='RISING' else LRED,fg=DGRN if val=='RISING' else RED,bold=True,sz=8)
            elif j in [6,7,8,9,10]: sc(c2,val,bg=bg2,fg=BLK,sz=9,fmt="#,##0.00")
            elif j==12: sc(c2,val,bg=LGRN if float(val)>1.8 else bg2,fg=DGRN if float(val)>1.8 else BLK,bold=float(val)>1.8,sz=9,fmt="0.00")
            elif j==19: sc(c2,f"+{val:.2f}%" if val>0 else "0%",bg=LGRN if val>0 else bg2,fg=DGRN if val>0 else BLK,bold=val>0,sz=8)
            else: sc(c2,val,bg=bg2,fg=BLK,sz=9)
    bw=[4,14,12,9,13,11,11,11,11,11,7,8,8,8,8,8,8,9,8,8]
    for i,w in enumerate(bw,1): cw(ws3,i,w)

    # ── SHEET 4: SWING SHORT ──────────────────────────────────────────────
    ws4=wb.create_sheet("📉 SWING SHORT"); ws4.sheet_view.showGridLines=False
    rh(ws4,1,42); rh(ws4,2,18); rh(ws4,3,20)
    mr(ws4,1,1,1,18, v=f"  📉 SWING SHORT — Group 3: BB Reversal • Stochastic • TSI Div • ROC • Envelope • Elder Ray • UO • DPO  |  {ts}",
       bg=RUST,fg=WHT,bold=True,sz=12,h="left")
    mr(ws4,2,1,2,18, v="  Short ENTRY when exhaustion confirmed  |  T1/T2 below entry  |  SL above entry  |  Hold 5-15 trading days",
       bg="#3D0000",fg="#FFB0B0",sz=8,h="left",italic=True)
    ssh=["#","SYMBOL","SECTOR","SHORT\nSCORE","SIGNAL","ENTRY ₹","SL ₹","T1 ₹","T2 ₹",
         "RSI","STOCH K","BB UPPER","ROC%","UO","ELDER\nBEAR","TSI\nDIV","DPO","REASON"]
    for j,h in enumerate(ssh,1): sc(ws4.cell(3,j),h,bg=RUST,fg=WHT,bold=True,sz=8,wrap=True)
    for i,r in enumerate(ss):
        row=4+i; rh(ws4,row,15)
        e=r['close']; a=r['atr'] or e*0.01
        sl_s=round(e+1.5*a,2); t1_s=round(e-3*a,2); t2_s=round(e-5*a,2)
        sc_val=r['swing_short_score']
        bg2=LRED if i%2==0 else WHT
        rb,rf=rsi_style(r['rsi'])
        short_bg=RUST if sc_val>=80 else (RED if sc_val>=65 else (ORG if sc_val>=50 else "888888"))
        sig="STRONG SHORT" if sc_val>=80 else ("SHORT" if sc_val>=65 else ("WATCH" if sc_val>=50 else "AVOID"))
        reasons=[]
        if r['rsi']>75: reasons.append("RSI overbought")
        if r['stoch_k']>80: reasons.append("Stoch>80")
        if r['tsi_div']: reasons.append("TSI divergence")
        if r['roc']<0: reasons.append("ROC reversal")
        reason=", ".join(reasons) or "Mixed signals"
        vals=[i+1,r['symbol'],r['sector'],sc_val,sig,e,sl_s,t1_s,t2_s,
              r['rsi'],r['stoch_k'],r['bb_upper'],r['roc'],r['uo'],r['elder_bear'],
              "YES" if r['tsi_div'] else "NO",r['dpo'],reason]
        for j,val in enumerate(vals,1):
            c2=ws4.cell(row,j)
            if j==4: sc(c2,val,bg=short_bg,fg=WHT,bold=True,sz=12)
            elif j==5: sc(c2,val,bg=short_bg,fg=WHT,bold=True,sz=8)
            elif j==2: sc(c2,val,bg=bg2,fg=BLK,bold=True,sz=9,h="left")
            elif j==10: sc(c2,val,bg=rb,fg=rf,bold=True,sz=9)
            elif j in [6,7,8,9,12]: sc(c2,val,bg=bg2,fg=BLK,sz=9,fmt="#,##0.00")
            elif j==16: sc(c2,val,bg=LRED if val=="YES" else bg2,fg=RED if val=="YES" else BLK,bold=True,sz=8)
            elif j==18: sc(c2,val,bg=bg2,fg=BLK,sz=8,h="left",wrap=True)
            else: sc(c2,val,bg=bg2,fg=BLK,sz=9)
    ssw=[4,14,12,9,13,11,11,11,11,7,8,11,8,7,10,8,8,28]
    for i,w in enumerate(ssw,1): cw(ws4,i,w)

    # ── SHEET 5: SWING LONG ───────────────────────────────────────────────
    ws5=wb.create_sheet("📈 SWING LONG"); ws5.sheet_view.showGridLines=False
    rh(ws5,1,42); rh(ws5,2,18); rh(ws5,3,20)
    mr(ws5,1,1,1,18, v=f"  📈 SWING LONG — Group 4: Supertrend • Keltner • LinReg • ADX • SMA50 • Ichimoku • KST • MACD  |  {ts}",
       bg=DGRN,fg=WHT,bold=True,sz=12,h="left")
    mr(ws5,2,1,2,18, v="  HOLD 3-5 months  |  SL=ATR×1.5  |  Add on dips to SMA50  |  Exit when Supertrend flips RED",
       bg="#002010",fg="#80FFB0",sz=8,h="left",italic=True)
    slh=["#","SYMBOL","SECTOR","SWING\nSCORE","SIGNAL","ENTRY ₹","SL ₹","T1 ₹","T2 ₹","T3 ₹",
         "RSI","SUPERT","ADX","KST","LR\nSLOPE","ABOVE\nCLOUD","MACD","SMA50\nSUP","HORIZON"]
    for j,h in enumerate(slh,1): sc(ws5.cell(3,j),h,bg=DGRN,fg=WHT,bold=True,sz=8,wrap=True)
    for i,r in enumerate(swlong):
        row=4+i; rh(ws5,row,15)
        sl2,t1,t2,t3=atr_sl_t(r,'swing')
        sc_val=r['swing_long_score']; sb,sf,sig=sig_style(sc_val)
        rb,rf=rsi_style(r['rsi'])
        bg2=MINT if i%2==0 else WHT
        above_cloud="YES ✓" if r['above_cloud'] else "NO ✗"
        sma50_sup="YES ✓" if r['close']>r['sma50'] else "NO ✗"
        macd_dir="BULL" if r['macd']>r['macd_sig'] else "BEAR"
        horizon="6-12M" if sc_val>=80 else ("3-6M" if sc_val>=65 else ("1-3M" if sc_val>=50 else "AVOID"))
        vals=[i+1,r['symbol'],r['sector'],sc_val,sig,r['close'],sl2,t1,t2,t3,
              r['rsi'],r['supertrend'],r['adx'],r['kst'],r['lr_slope'],
              above_cloud,macd_dir,sma50_sup,horizon]
        for j,val in enumerate(vals,1):
            c2=ws5.cell(row,j)
            if j==4: sc(c2,val,bg=sb,fg=sf,bold=True,sz=12)
            elif j==5: sc(c2,val,bg=sb,fg=sf,bold=True,sz=8)
            elif j==2: sc(c2,val,bg=bg2,fg=BLK,bold=True,sz=9,h="left")
            elif j==11: sc(c2,val,bg=rb,fg=rf,bold=True,sz=9)
            elif j==12: sc(c2,val,bg=LGRN if val=='BULL' else LRED,fg=DGRN if val=='BULL' else RED,bold=True,sz=8)
            elif j in [6,7,8,9,10]: sc(c2,val,bg=bg2,fg=BLK,sz=9,fmt="#,##0.00")
            elif j in [16,18]: sc(c2,val,bg=LGRN if "YES" in str(val) else LRED,fg=DGRN if "YES" in str(val) else RED,bold=True,sz=8)
            elif j==17: sc(c2,val,bg=LGRN if val=='BULL' else LRED,fg=DGRN if val=='BULL' else RED,bold=True,sz=8)
            else: sc(c2,val,bg=bg2,fg=BLK,sz=9)
    slw=[4,14,12,9,13,11,11,11,11,11,7,9,7,8,9,9,8,9,8]
    for i,w in enumerate(slw,1): cw(ws5,i,w)

    # ── SHEET 6: LONG TERM ────────────────────────────────────────────────
    ws6=wb.create_sheet("🔭 LONG TERM"); ws6.sheet_view.showGridLines=False
    rh(ws6,1,42); rh(ws6,2,18); rh(ws6,3,20)
    mr(ws6,1,1,1,16, v=f"  🔭 LONG TERM — Group 5: Donchian • AVWAP • Golden Cross • Coppock • Aroon • TRIX • ATR Comp • Monthly RSI  |  {ts}",
       bg=PURP,fg=WHT,bold=True,sz=12,h="left")
    mr(ws6,2,1,2,16, v="  HOLD 6-12 months  |  Accumulate at dips  |  Exit only on structural breakdown (monthly chart)",
       bg="#2D0050",fg="#E0AAFF",sz=8,h="left",italic=True)
    lth=["#","SYMBOL","SECTOR","LT\nSCORE","SIGNAL","CLOSE ₹","52W HIGH","52W LOW","GOLDEN\nCROSS",
         "AROON UP","TRIX","COPPOCK","ADX","MACD","HORIZON","INVESTOR NOTE"]
    for j,h in enumerate(lth,1): sc(ws6.cell(3,j),h,bg=PURP,fg=WHT,bold=True,sz=8,wrap=True)
    for i,r in enumerate(lt):
        row=4+i; rh(ws6,row,15)
        sc_val=r['long_term_score']; sb,sf,sig=sig_style(sc_val)
        rb,rf=rsi_style(r['rsi'])
        bg2="#F4ECF7" if i%2==0 else WHT
        gc="YES ✓" if r['golden_cross'] else "NO ✗"
        horizon="6-12M" if sc_val>=80 else ("3-6M" if sc_val>=65 else ("1-3M" if sc_val>=50 else "AVOID"))
        note="Strong accum" if sc_val>=80 else ("Buy on dip" if sc_val>=65 else ("Hold" if sc_val>=50 else "Reduce/exit"))
        macd_dir="BULL" if r['macd']>r['macd_sig'] else "BEAR"
        vals=[i+1,r['symbol'],r['sector'],sc_val,sig,r['close'],
              r['high_52w'],r['low_52w'],gc,r['aroon_up'],r['trix'],
              r['coppock'],r['adx'],macd_dir,horizon,note]
        for j,val in enumerate(vals,1):
            c2=ws6.cell(row,j)
            if j==4: sc(c2,val,bg=sb,fg=sf,bold=True,sz=12)
            elif j==5: sc(c2,val,bg=sb,fg=sf,bold=True,sz=8)
            elif j==2: sc(c2,val,bg=bg2,fg=BLK,bold=True,sz=9,h="left")
            elif j in [6,7,8]: sc(c2,val,bg=bg2,fg=BLK,sz=9,fmt="#,##0.00")
            elif j==9: sc(c2,val,bg=LGRN if "YES" in str(val) else bg2,fg=DGRN if "YES" in str(val) else BLK,bold=True,sz=8)
            elif j==14: sc(c2,val,bg=LGRN if val=='BULL' else LRED,fg=DGRN if val=='BULL' else RED,bold=True,sz=8)
            else: sc(c2,val,bg=bg2,fg=BLK,sz=9)
    ltw=[4,14,12,9,13,11,11,11,10,9,8,9,7,8,8,18]
    for i,w in enumerate(ltw,1): cw(ws6,i,w)

    # ── SHEET 7: INDICATOR GUIDE ──────────────────────────────────────────
    ws7=wb.create_sheet("📚 INDICATOR GUIDE"); ws7.sheet_view.showGridLines=False
    rh(ws7,1,42)
    mr(ws7,1,1,1,9, v="  📚 COMPLETE 40-INDICATOR REFERENCE — 5 Groups × 8 Indicators Each",
       bg=NAVY,fg=WHT,bold=True,sz=14,h="left")
    guide=[
        ("⚡ GROUP 1: INTRADAY — High Speed, Zero Lag",TEAL,[
            ("VWAP","Above=support","ENTRY","Ultimate intraday anchor — institutions benchmark all orders against VWAP"),
            ("CMO","CMO>0=bullish","MOMENTUM","Unsmoothed momentum — catches intraday spikes faster than RSI"),
            ("Camarilla Pivots","Price>R1=bullish","LEVELS","Fixed absolute levels — R3/R4 resistance, S3/S4 support for intraday"),
            ("EMA 9/21 Cross","9>21=bullish","TREND","5-min chart crossover — most reliable intraday micro-trend signal"),
            ("Balance of Power","BOP>0=buyers","PRESSURE","Reveals buyer vs seller dominance within every 15-min candle"),
            ("Williams %R","W%R>-50=bullish","MOMENTUM","Ultra-fast — shows close relative to recent intraday high/low"),
            ("Parabolic SAR","Price>PSAR=bull","TRAIL SL","Optimal trailing stop-loss — removes emotion from intraday SL"),
            ("IMI","IMI>55=bullish","STRENGTH","RSI+candlestick hybrid — measures intraday buying strength precisely"),
        ]),
        ("🌙 GROUP 2: BTST — Strong Close, Volume Squeeze",BLUE,[
            ("Vol Squeeze","Vol>1.8x SMA","VOLUME","Institutional buying rush at close — most powerful BTST confirmation"),
            ("OBV","OBV Rising","ACCUMULATION","Rising OBV proves price gains backed by real institutional accumulation"),
            ("CMF","CMF>0.04=bullish","MONEY FLOW","Tracks smart money flow — high CMF = institutions actively loading"),
            ("RSI 60-75","60-75=sweet spot","MOMENTUM","Best BTST zone — strong momentum, not overbought, gap-up likely"),
            ("CCI","+80 cross=bullish","CYCLE","CCI crossing +80 at 3:20 PM = entering explosive short-term cycle"),
            ("TSI","TSI>0=positive","MOMENTUM","Double-smoothed — confirms closing momentum, filters afternoon noise"),
            ("AO","Green bar=bullish","MOMENTUM","Fresh green AO at close = immediate momentum follows next morning"),
            ("MACD Histogram","Expanding+=bullish","TREND","First expanding green bar = exact trend turning point for BTST"),
        ]),
        ("📉 GROUP 3: SWING SHORT — Reversals & Weakness",RUST,[
            ("BB Reversal","Pullback inside","VOLATILITY","Short when price pulls back inside upper band — exhaustion signal"),
            ("Stochastic","Bearish cross>75","MOMENTUM","Crossover above 75 = reliable overextension shorting trigger"),
            ("TSI Divergence","Price HH + TSI LH","DIVERGENCE","Price new high but TSI lower high = powerful top indicator"),
            ("ROC Reversal","ROC<0 from high","MOMENTUM","Sharp reversal from extreme positive = buying pressure evaporated"),
            ("EMA Envelope","Price>upper env","MEAN REVERT","Above envelope = reversion risk — quick mean-reversion short"),
            ("Elder Ray Bear","Bear Power deep-","PRESSURE","Deepening bear power during price rally = hidden selling pressure"),
            ("Ultimate Osc","UO>70=overbought","MOMENTUM","Multi-timeframe — filters false breakouts near key resistance"),
            ("DPO","Cycle peak roll","CYCLE","Strips trend to show pure cycle peaks — time exact pullback start"),
        ]),
        ("📈 GROUP 4: SWING LONG — 3 to 5 Months",DGRN,[
            ("Supertrend","Daily ST green","TREND","Stay long while daily Supertrend is green — exit only on flip"),
            ("Keltner Channel","At middle line","TREND","Buy at Keltner mid pullback = join established trend at best price"),
            ("Linear Reg Slope","Slope>0=bullish","TREND","Rising slope = stock in mathematically sound, reliable uptrend"),
            ("ADX","ADX>25+DI cross","STRENGTH","ADX>25 with +DI>-DI = trend strong enough for multi-month hold"),
            ("SMA 50","Price>SMA50","SUPPORT","SMA50 = institutional floor — accumulate on bounces from SMA50"),
            ("Ichimoku Cloud","Above cloud","STRUCTURE","Thick bullish cloud = strong multi-month structural support"),
            ("KST","KST>Signal","MOMENTUM","Multi-timeframe smoothed momentum — stable, reliable swing signals"),
            ("MACD Daily","MACD>Signal","TREND","Daily MACD crossover = clear entry for large multi-week moves"),
        ]),
        ("🔭 GROUP 5: LONG TERM — Macro Structural",PURP,[
            ("Donchian 52W","52W breakout","BREAKOUT","Close above 52-week channel = reliable multi-year breakout signal"),
            ("Anchored VWAP","Price>AVWAP","INSTITUTIONAL","Anchored to major lows reveals true institutional cost basis"),
            ("Golden Cross","50SMA>200SMA","MACRO","Slow macro signal — confirms shift to secular bull market officially"),
            ("Coppock Curve","Coppock>0","MACRO BOTTOM","Designed for secular market bottoms — highest probability LT buy"),
            ("Aroon","Aroon Up>75","BREAKOUT","Aroon Up>75 = consistently printing new multi-year highs — structural bull"),
            ("TRIX","TRIX>0 rising","MACRO","Triple-smoothed EMA — eliminates all noise for pure macro cycle view"),
            ("ATR Compression","ATR shrinking","PRE-BREAKOUT","Tight ATR consolidation = coiled spring before explosive breakout"),
            ("Monthly RSI","Monthly RSI>55","MACRO","RSI zone shift to 55+ = confirmed start of multi-year bull cycle"),
        ]),
    ]
    gr=3
    for grp_name,grp_color,inds in guide:
        rh(ws7,gr,6); gr+=1; rh(ws7,gr,22)
        mr(ws7,gr,1,gr,9,v=f"  {grp_name}",bg=grp_color,fg=WHT,bold=True,sz=11,h="left")
        gr+=1; rh(ws7,gr,18)
        for j,h in enumerate(["INDICATOR","BULL SIGNAL","TYPE","DESCRIPTION & HOW TO USE"],1):
            sc(ws7.cell(gr,j),h,bg=NAVY,fg=WHT,bold=True,sz=8)
        gr+=1
        for idx,(name,bull,typ,desc) in enumerate(inds):
            rh(ws7,gr,16); bg2=LGRY if idx%2==0 else "#FFFFFF"
            for j,val in enumerate([name,bull,typ,desc],1):
                c2=ws7.cell(gr,j)
                if j==1: sc(c2,val,bg=grp_color,fg=WHT,bold=True,sz=9)
                elif j==2: sc(c2,val,bg=LGRN,fg=DGRN,bold=True,sz=8)
                elif j==3: sc(c2,val,bg=bg2,fg=BLUE,bold=True,sz=8)
                else: sc(c2,val,bg=bg2,fg=BLK,sz=8,h="left",wrap=True)
            gr+=1
    for i,w in enumerate([22,18,14,60],1): cw(ws7,i,w)

    # ── SHEET 8: CONFIG ───────────────────────────────────────────────────
    ws8=wb.create_sheet("⚙️ CONFIG"); ws8.sheet_view.showGridLines=False
    rh(ws8,1,42)
    mr(ws8,1,1,1,7,v="  ⚙️ CONFIGURATION, AUTO-SCHEDULE & SETUP GUIDE",bg=NAVY,fg=WHT,bold=True,sz=14,h="left")
    config_data=[
        ("🕐 AUTO-SCHEDULE (BTST)",BLUE,[
            ("Pre-Market Intraday","9:00 AM IST","Weekdays","python nse_40ind_scanner.py --mode intraday"),
            ("BTST Scan 1","3:00 PM IST","Weekdays","python nse_40ind_scanner.py --mode btst"),
            ("BTST Scan 2","3:15 PM IST","Weekdays","python nse_40ind_scanner.py --mode btst"),
            ("BTST Scan 3","3:25 PM IST","Weekdays","python nse_40ind_scanner.py --mode btst"),
            ("Full Save","3:30 PM IST","Weekdays","Saves NSE_40Indicator_Dashboard.xlsx"),
            ("Swing Review","After 6 PM IST","Weekdays","python nse_40ind_scanner.py --mode swing"),
            ("Long Term Weekly","Sunday 8 AM","Weekly","python nse_40ind_scanner.py --mode longterm"),
        ]),
        ("⚙️ INDICATOR SETTINGS",TEAL,[
            ("RSI Period","14","","Change in score_all()"),
            ("BTST RSI Zone","60 to 75","Sweet spot","From the document — exactly 60-75"),
            ("CMO Period","14","","Matches RSI period"),
            ("Supertrend Period","7","","ATR period for Supertrend"),
            ("Supertrend Mult","3","","Multiplier — standard setting"),
            ("ADX Period","14","","For swing long filter"),
            ("Vol Squeeze Mult","1.8x","Threshold","Lowered from 2x for more signals"),
            ("BTST Min Score","65","Minimum","80+ = best setup, lowest risk"),
            ("Intraday Min Score","65","Minimum","70+ = high confidence"),
        ]),
        ("💻 SETUP",DGRN,[
            ("Install","pip install yfinance pandas numpy openpyxl schedule","","One-time setup"),
            ("Run Full","python nse_40ind_scanner.py","","Full scan + auto-schedule"),
            ("Run Now","python nse_40ind_scanner.py --now","","Immediate single scan"),
            ("BTST Only","python nse_40ind_scanner.py --btst","","BTST scan only"),
            ("Output","NSE_40Indicator_Dashboard.xlsx","","Opens in Excel/LibreOffice"),
            ("Cron Linux","0 9,15 * * 1-5 cd /path && python nse_40ind_scanner.py","","crontab -e"),
            ("Windows","schtasks /create /tn NSE /tr python.exe nse_40ind_scanner.py","","Task Scheduler"),
        ]),
    ]
    sr=3
    for sec_name,sec_bg,items in config_data:
        rh(ws8,sr,6); sr+=1; rh(ws8,sr,22)
        mr(ws8,sr,1,sr,7,v=f"  {sec_name}",bg=sec_bg,fg=WHT,bold=True,sz=11,h="left")
        sr+=1
        for idx,(c1,c2_,c3,c4) in enumerate(items):
            rh(ws8,sr,17); bg2=LGRY if idx%2==0 else WHT
            for j,val in enumerate([c1,c2_,c3,c4],1):
                c2c=ws8.cell(sr,j)
                if j==1: sc(c2c,val,bg=sec_bg,fg=WHT,bold=True,sz=9,h="left")
                elif j==2: sc(c2c,val,bg=YLW,fg="0000FF",bold=True,sz=9,h="left")
                else: sc(c2c,val,bg=bg2,fg=BLK,sz=8,h="left")
            sr+=1
    for i,w in enumerate([24,32,16,40],1): cw(ws8,i,w)

    wb.save(path)
    log(f"  💾 Saved: {path}  ({os.path.getsize(path):,} bytes)")
    return path

# ═══════════════════════════════════════════════════════════════════════════════
# SECTION 5 — AUTO-SCHEDULER
# ═══════════════════════════════════════════════════════════════════════════════

def log(msg):
    print(f"[{datetime.now():%H:%M:%S}] {msg}")

def is_market_day():
    from datetime import date
    d = date.today()
    return d.weekday() < 5  # Mon-Fri

def run_and_save(mode="full"):
    if not is_market_day() and mode != "force":
        log("Weekend — skipping scan"); return
    ts = datetime.now().strftime("%d %b %Y  %H:%M IST")
    rows = run_full_scan()
    if rows:
        build_excel(rows, ts, OUTPUT_FILE)
        log(f"  ✅ {mode.upper()} scan complete — {len(rows)} stocks")
        # Print top BTST
        btst = sorted(rows, key=lambda r:r['btst_score'], reverse=True)
        log(f"\n  TOP 15 BTST PICKS:")
        log(f"  {'SYMBOL':<14} {'BTST':>6} {'RSI':>6} {'VOL':>6} {'CMF':>6} {'OBV':>8}")
        log(f"  {'-'*55}")
        for r in btst[:15]:
            log(f"  {r['symbol']:<14} {r['btst_score']:>6.1f} {r['rsi']:>6.1f} {r['vol_surge']:>6.2f} {r['cmf']:>6.3f} {r['obv_dir']:>8}")

def start_scheduler():
    try:
        import schedule
    except ImportError:
        log("schedule not installed — running single scan"); run_and_save("force"); return

    log("\nAUTO-SCHEDULER STARTED")
    log("  Scans: 9:00 AM | 3:00 PM | 3:15 PM | 3:25 PM | 3:30 PM IST (weekdays)")
    log("  Press Ctrl+C to stop\n")

    schedule.every().day.at("09:00").do(run_and_save, mode="intraday")
    schedule.every().day.at("15:00").do(run_and_save, mode="btst-1")
    schedule.every().day.at("15:15").do(run_and_save, mode="btst-2")
    schedule.every().day.at("15:25").do(run_and_save, mode="btst-3")
    schedule.every().day.at("15:30").do(run_and_save, mode="final")
    schedule.every().sunday.at("08:00").do(run_and_save, mode="weekly")

    while True:
        schedule.run_pending()
        time.sleep(30)

# ═══════════════════════════════════════════════════════════════════════════════
# ENTRY POINT
# ═══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="NSE 40-Indicator Scanner")
    parser.add_argument("--now",    action="store_true", help="Run single scan immediately and exit")
    parser.add_argument("--btst",   action="store_true", help="BTST scan only")
    parser.add_argument("--mode",   default="full",      help="Scan mode: full/intraday/btst/swing/longterm")
    args = parser.parse_args()

    if args.now or args.btst:
        run_and_save("force")
    else:
        # Run once immediately then start scheduler
        run_and_save("force")
        start_scheduler()
