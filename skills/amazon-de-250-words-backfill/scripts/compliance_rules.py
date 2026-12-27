"""250 词合规过滤规则（可编辑）。每条 = 命中即整条词组剔除，并记录原因。"""
import re

RULES = []


def add(reason, words):
    for w in words:
        RULES.append((reason, w.strip().lower()))


# 1) 竞品品牌 / 商标（含德语站常见快时尚与鞋服品牌）
add("竞品品牌", [
    "adidas", "nike", "puma", "jordan", "reebok", "under armour", "only", "vero moda",
    "tom tailor", "tommy hilfiger", "hilfiger", "levis", "levi's", "eterna", "street one",
    "up2fashion", "s.oliver", "s oliver", "esprit", "comma", "cecil", "pieces", "shein",
    "zara", "h&m", "hm", "mango", "bonprix", "jack&jones", "jack jones", "name it",
    "mayoral", "steiff", "sigikid", "gap", "uniqlo", "primark", "c&a", "new yorker",
    "takko", "kik", "ernsting", "legami", "hunter", "grohe", "ikea", "skubb", "erborian",
    "everdrop", "duofresh", "lifewit", "lifwit", "meiqihome", "dealkits", "madmia",
    "onltilde", "satiskid", "atrosenmütze", "seyhat", "qibivfo", "tiwuuyo", "penchuan",
    "yuejieselected", "yoreva", "vacbird", "vacplus", "umoving", "boxlegend", "jastown",
    "keez", "klikis", "klickies", "boppo", "bitzee", "tiptoi", "popmart", "youtooz",
    # 男装/运动裤反查里高频出现的品牌（含连写与 and 写法）
    "jack and jones", "jack & jones", "jack and jones", "comeor", "camp david",
    "uncle sam", "lotto", "umbro", "ross camp", "bench", "john devin",
    "urban classics", "teamgoal", "papas", "fruit of the loom", "champion",
    "amazon basics", "only & sons", "selected homme", "lerros", "camel active",
    # 261210DE 男裤反查实测补充（竞品品牌/店铺，整段品牌词组命中即剔）
    "dickies", "carhartt", "stone island", "gsou snow", "g-star", "gstar", "g star",
    "hugo boss", "boss", "brax", "brandit", "wrangler", "diesel", "superdry", "replay",
    "picaldi", "indicode", "timezone", "5.11", "strauss", "olymp", "jako",
    "mammut", "vaude", "fjällräven", "fjallraven", "härkila", "harkila", "killtec",
    "schöffel", "schoeffel", "mikk line", "jack wolfskin", "wolfskin", "crevice",
    "trollkids", "reima", "rivales", "generisch", "gabber", "galaxus", "about you",
    "schnayderman's", "norway", "erkek", "pantolon", "legend", "starside", "alpha industries",
    "alpha industrie", "jack wolfskin", "jack & jones", "jack und jones",
    # 261210DE 灯芯绒/工装/滑雪反查补充（快时尚/牛仔/户外/工装品牌，含拼写变体）
    "sons of anarchy", "leif nelson", "dockers", "ralf lauren", "ralph lauren", "smilodox",
    "bugatti", "guess", "jmierr", "jjxx", "trigema", "grin and bear", "pierre cardin",
    "icon amsterdam", "icon", "reell", "lindbergh", "gino", "lee", "booksmart", "kirakucco",
    "kirakuco", "mac driver", "redrum", "morn", "joy sportswear", "coofandy", "homeboy",
    "the north face", "north face", "goldwell", "adamo", "garvee", "hmiya", "tazzio", "jans",
    "softloom", "wolkenkraft", "french avenue", "burocs", "men of mayhem", "pantasy",
    "terminator", "assassins creed", "lonsdale", "ellesse", "jeel", "cippo", "baxx",
    "amaci", "gant", "vertx", "bw shop", "big seven", "höhenhorn", "hohenhorn",
    "helikon", "helikon tex", "cmp", "33000ft", "spyder", "ziener", "pioneer camp",
    "gsou", "expedition 33", "pantasy terminator", "helikon-tex",
])

# 2) IP / 影视动漫游戏角色与作品名
add("IP/角色名", [
    "funko", "hirono", "labubu", "lego", "disney", "marvel", "avengers", "minecraft",
    "pokemon", "peppa", "spongebob", "popeye", "grinch", "grogu", "ohnezahn", "bluey",
    "gorillaz", "gta", "gta5", "huggy", "bop it", "bob it", "pop it", "popit", "guess who",
    "one piece", "star wars", "harry potter", "barbie", "paw patrol", "sonic",
    "hello kitty", "choso", "inu", "therian",
    # 261210DE 灯芯绒/工装反查里夹带的影视/动漫 IP
    "sons of anarchy", "mean girls", "pathaan", "booksmart", "assassins creed",
])

# 3) 低俗 / 性 / 侮辱 / 排泄类
add("低俗或侮辱", [
    "ficken", "fick", "flutschi", "kacka", "kacke", "kackende", "kackscheiße", "scheiße",
    "scheiss", "furzender", "furz", "stinker", "poo", "porno", "sex", "nackt",
    "butt", "suck", "würger", "mittelfinger", "arsch", "wichser", "huren", "titten",
    "penis", "muschi", "dumm",
])

# 4) 医疗 / 功效 / 抗菌 / 安全类宣称（欧盟 BPR/MDR 及多站点高危）
add("医疗功效宣称", [
    "heilend", "heilt", "heilung", "schmerzfrei", "schmerzlindernd", "therapie",
    "therapeutisch", "medizinisch", "arthrose", "rheuma", "durchblutung",
    "verbrennung", "brandwunde", "desinfizierend", "antiviral", "antibakteriell",
    "antimikrobiell", "keimfrei", "bakterienabtötend", "entzündungshemmend",
    "entzuendungshemmend", "neurodermitis", "ekzem", "orthopädisch", "orthopaedisch",
    "hypoallergen",
    # EN / FR / IT / ES / JA
    "cure", "cures", "curing", "back pain", "fda approved", "fda-approved",
    "antibacterial", "antimicrobial", "antibactérien", "antibactérienne",
    "antibatterico", "antibacteriano",
    "医療用", "肩こり解消", "腰痛解消", "抗菌", "殺菌", "除菌",
])

# 4b) 环保 / 绿洗 / 第三方认证高危宣称（EU Green Claims / 无证认证）
add("环保或认证高危宣称", [
    "oeko-tex", "oekotex", "ökotex", "gots", "bluesign", "fair trade", "tüv-geprüft",
    "tuv-geprueft", "ce-geprüft", "ce-zertifiziert", "fsc-zertifiziert",
    "klimaneutral", "co2-neutral", "co2 neutral", "umweltfreundlich", "biologisch abbaubar",
    "schadstofffrei", "chemiefrei", "eco-friendly", "organic", "dermatologisch getestet",
    "klinisch getestet", "bio-zertifiziert", "100% bio", "100 % bio", "nachhaltig",
    "écologique", "ecologique", "ecologico", "ecológico", "エコフレンドリー", "オーガニック",
])

# 5) 绝对化 / 排名 / 测试宣称
add("绝对化或排名", [
    "beste", "bester", "bestes", "nr.1", "nr 1", "nummer 1", "nummer eins", "testsieger",
    "testsieg", "test", "günstigste", "billigste", "ultimativer", "perfekt", "weltbeste",
    "unschlagbar", "100%", "100 %", "garantiert", "lebenslange garantie", "geld zurück",
    "geld-zurück",
    # EN / FR / IT / ES / JA
    "best seller", "bestseller", "100% guarantee", "100% guaranteed",
    "meilleur vendeur", "100% garantie", "miglior venditore", "garanzia 100%",
    "más vendido", "mas vendido", "garantía 100%", "garantia 100%",
    "最安値", "100%保証", "100% 保証", "１００％保証",
])

# 6) 促销 / 价格 / 免费 / 库存紧迫
add("促销价格词", [
    "gratis", "kostenlos", "kostenlose", "kostenloser", "kostenloses", "kostenlosen",
    "kostenfrei", "kostenfreie", "kostenfreier", "kostenfreies", "kostenfreien",
    "versandkostenfrei", "versandkostenfreie", "versandkostenfreier",
    "gutschein", "rabatt", "sale", "angebot", "ausverkauf",
    "black friday", "cyber monday", "prime day", "aktion", "sparen", "preis",
    "preisfehler", "fehlerpreis", "schnäppchen", "schnaeppchen",
    # EN / FR / IT / ES / JA
    "free shipping", "free delivery", "livraison gratuite", "spedizione gratuita",
    "envío gratis", "envio gratis", "送料無料",
])

# 7) 平台 / 渠道 / 站外导流
add("平台渠道词", [
    "amazon", "ebay", "aliexpress", "temu", "shein", "otto", "kaufland", "wish",
    "zalando", "etsy", "shopify", "vinted", "kleinanzeigen", "prime", "url", "www", "http",
])

# 8) 敏感人群 / 政治社会标签
add("敏感标签", [
    "autismus", "autistisch", "autist", "autisten", "behinderung", "behindert",
    "patriarchale", "spießertum", "kpop", "nightclub",
])

# 9) 无意义人名 / 地名 / 音节残词
add("无意义人名地名", [
    "michael jackson", "abba", "simons cat", "rita falk", "gothicana", "emp", "benjamin",
    "laura", "polina", "stephen", "jackson", "rumi", "mira", "brooklyn", "conel", "sx.",
    "yoreva", "tarts", "takis", "random", "dingsbums", "umoving",
])

# 9b) 非德语/非英语的外语词（西/意/法/波/荷/土），仅德语站无检索价值
DE_ONLY_FOREIGN_WORDS = {
    "vliegtuig", "slapen", "giyim", "kadın", "kadin", "ropa", "bolsas", "calcetines",
    "indumenti", "vestiti", "ubrania", "couette", "sottovuoto", "prozniowe", "próżniowe",
    "worki", "sac", "para", "borsa", "con",
}
add("外语词", sorted(DE_ONLY_FOREIGN_WORDS))

# 德语站专属：在英语等站点为高频通用词，仅在德语站按竞品品牌剔除
DE_ONLY_BRAND_COLLISIONS = {"only", "pieces"}

# 10) 无检索价值的填充词（整条只由这些词组成时剔除）
STOPWORDS = set("""
ab als aus bei bin bis da das dem den der des die du er es für fuer hat ich ihr im in ist ja
kann kein man mein mir mit my na nein no non nun oh on per se sind so to und vom von war
wie wir zur the and by for i like of on or to with you your have haves was were will
""".split())

# 11) 单词/词组长度上限：超长长尾在后台搜索词里只占额度，不带来转化
MAX_PHRASE_LEN = 60

# 允许字符（拉丁字母含重音符号、数字、空格与常见连接符；% 仅用于材质成分，其余 100% 由规则拦截）
ALLOWED_CHARS = re.compile(r"^[a-zà-öø-ÿœšžÿß0-9 &/\-.,+×*()'’%]+$")
ALLOWED_CHARS_JA = re.compile(r"^[a-zà-öø-ÿœšžÿß0-9\u3040-\u30ff\u4e00-\u9fffー・ &/\-.,+×*()'’%]+$")
_CJK_RE = re.compile(r"[\u3040-\u30ff\u4e00-\u9fff]")


_MATERIAL_PCT_RE = re.compile(
    r"100\s*%(?!\s*(?:(?:polyester|poliester|poli[eé]ster|poliestere|"
    r"elasthan|elastan|elastane|elastano|[eé]lasthanne|elastanne|"
    r"baumwolle|cotton|coton|cotone|algod[oó]n|"
    r"viskose|viscose|viscosa|polyamid|polyamide|poliamida|poliammide|"
    r"acryl|polyacryl|acrylique|acrilico|acr[ií]lico|"
    r"wolle|wool|laine|lana|seide|silk|soie|seta|seda|"
    r"leinen|linen|lin|lino|lyocell|modal|tencel|rayon|spandex|nylon|"
    r"kaschmir|cashmere|cachemire|cachemira|"
    r"hanf|hemp|chanvre|canapa|c[aá][ñn]amo|"
    r"bambus|bamboo|bambou|bamb[uù]|bambu|"
    r"leder|leather|cuir|pelle|cuero|pu|polyurethan|polyurethane|polyur[eé]thane|poliuretano|"
    r"silikon|silicone|edelstahl|stainless|holz|wood|glas|glass|keramik|ceramic)\b|"
    r"ポリエステル|綿|コットン|ナイロン|レーヨン|ウール|シルク|リネン|麻|"
    r"ポリウレタン|スパンデックス|アクリル|カシミヤ|モダール|テンセル|シリコン|ステンレス))",
    re.I,
)


def check(phrase, language=None):
    """返回剔除原因；None 表示通过。支持可选 language（de/en/fr/it/es/ja）。"""
    p = str(phrase or "").strip()
    if not p:
        return "无有效字符"
    low = p.lower()
    if len(p) > MAX_PHRASE_LEN:
        return "超长（>60 字符）"
    lang = str(language or "").strip().lower()
    is_de = (not lang) or lang.startswith("de")
    is_ja = lang.startswith("ja")
    # 优先匹配违禁规则，确保即使未显式传 language="ja" 也能精准报出日文/多语种违规原因
    for reason, w in RULES:
        if not is_de and (reason == "外语词" or (reason == "竞品品牌" and w in DE_ONLY_BRAND_COLLISIONS)):
            continue
        if w in ("100%", "100 %"):
            if _MATERIAL_PCT_RE.search(low):
                return reason
            continue
        if _CJK_RE.search(w):
            if w in low:
                return reason
        else:
            pat = r"(?<![a-zà-öø-ÿœšžÿß0-9])" + re.escape(w) + r"(?![a-zà-öø-ÿœšžÿß0-9])"
            if re.search(pat, low):
                return reason
    allowed = ALLOWED_CHARS_JA if is_ja else ALLOWED_CHARS
    if not allowed.match(low):
        return "含中文/乱码/非法字符"
    # 保留连字符服装合成词（t-shirt / v-ausschnitt / v-neck / a-linie / u-ausschnitt 等）整体不拆碎
    tokens = [t.strip("-") for t in re.split(r"[^a-zà-öø-ÿœšžÿß0-9\u3040-\u30ff\u4e00-\u9fffー\-]+", low) if t.strip("-")]
    if not tokens:
        return "无有效字符"
    if is_ja:
        return None
    def _is_stray_letter(tok):
        if re.fullmatch(r"[a-zà-öø-ÿœšžÿß]-[a-zà-öø-ÿœšžÿß]{2,}", tok):
            return False
        parts = [p for p in tok.split("-") if p]
        return any(len(p) == 1 and p.isalpha() and p not in ("x", "s", "m", "l") for p in parts)
    if all(t in STOPWORDS or _is_stray_letter(t) for t in tokens):
        return "无检索价值"
    if any(_is_stray_letter(t) for t in tokens):
        return "含单字母残词"
    return None
