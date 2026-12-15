"""Offline spellchecking engine using Windows Native COM (ISpellChecker) with a portable fallback."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
import ctypes
from ctypes import wintypes
import os
from pathlib import Path
import sys
import tempfile
import threading
import uuid
from typing import Dict, Iterable, List, Optional, Set, Tuple, Union


DEFAULT_DICTIONARY_PATH = Path.home() / ".markitdown_dictionary.txt"

# CLSID_SpellCheckerFactory = {7AB36653-1796-484B-BDFA-E74F1DB7C1DC}
# IID_ISpellCheckerFactory  = {8E018A9D-2415-4677-BF08-794EA61F94BB}
_CLSID_SPELL_CHECKER_FACTORY_STR = "{7AB36653-1796-484B-BDFA-E74F1DB7C1DC}"
_IID_ISPELL_CHECKER_FACTORY_STR = "{8E018A9D-2415-4677-BF08-794EA61F94BB}"

_PREFERRED_LANGUAGES = ("en-US", "en-GB", "en")

_COINIT_APARTMENTTHREADED = 0x2
_CLSCTX_INPROC_SERVER = 0x1
_S_OK = 0
_S_FALSE = 1
_RPC_E_CHANGED_MODE = -2147417850  # 0x80010106 as signed 32-bit HRESULT


# ---------------------------------------------------------------------------
# Built-in fallback English word list (~1,800+ common words)
# ---------------------------------------------------------------------------

_FALLBACK_WORD_BLOCK = """
a able about above abroad absence absent absolute absolutely absorb abstract abuse academic accept
acceptable acceptance access accessible accident accidentally accommodate accompany accomplish
according account accountable accurate accurately accuse achieve achievement acid acknowledge
acquire across act action active actively activist activity actor actress actual actually ad adapt
add addition additional address adequate adjust adjustment administer administration administrative
administrator admire admission admit adopt adult advance advanced advantage adventure advertise
advertising advice advise adviser advocate affair affect afford afraid after afternoon again against
age agency agenda agent aggressive ago agree agreement ahead aid aide aim air aircraft airline
airport alarm album alcohol alive all alliance allow almost alone along already also alter alternative
although always amazing ambient ambition ambitious among amount analysis analyst analyze ancient and
anger angle angry animal anniversary announce announcement annual another answer anticipate anxiety
any anybody anymore anyone anything anyway anywhere apart apartment apparent apparently appeal appear
appearance apple application apply appoint appointment appreciate approach appropriate approval approve
approximately architect architecture area argue argument arise arm armed army around arrange
arrangement arrest arrival arrive art article artist artistic as ash aside ask asleep aspect assault
assert assess assessment asset assign assignment assist assistance assistant associate association
assume assumption assure at athlete athletic atmosphere attach attack attempt attend attention
attitude attorney attract attraction attractive attribute audience author authority auto automatic
automatically autumn available average avoid award aware awareness away awful

baby back background bad badly bag bake balance ball ban band bank bar bare barely barrel barrier
base baseball basic basically basis basket basketball bath bathroom battery battle be beach beam bean
bear beard beat beautiful beauty because become bed bedroom beer before begin beginning behavior
behind being belief believe bell belong below belt bench bend beneath benefit beside besides best bet
better between beyond bias bicycle bid big bike bill billion bind biological bird birth birthday bit
bite bitter black blade blame blank blanket blind block blood blow blue board boat body boil bold
bomb bond bone bonus book boom boot border bore born borrow boss both bother bottle bottom bounce
bound boundary bow bowl box boy boyfriend brain branch brand brave bread break breakfast breast breath
breathe breathing brick bridge brief briefly bright brilliant bring broad broadcast broken broker
brother brown brush bubble buck budget buffer bug build builder building bulk bullet bunch burden
burn bury bus bush business busy but butter button buy buyer by

cabin cabinet cable cafe cage cake calculate calculation calendar call calm camera camp campaign campus
can canal cancel cancer candidate candle candy cap capability capable capacity capital captain capture
car carbon card care career careful carefully cargo carpet carrier carry cart case cash cast castle
cat catalog catch category catholic cause caution cave cease ceiling celebrate celebration celebrity
cell cellular center central century ceremony certain certainly chain chair chairman challenge chamber
champion championship chance change changing channel chaos chapter character characteristic
characterize charge charity charm chart charter chase cheap cheat check cheek cheer cheese chef
chemical chemistry chest chicken chief child childhood chip chocolate choice choose chord chorus
chronic church cigarette circle circumstance cite citizen city civil civilian civilization claim clamp
clarity class classic classical classify classroom clean cleaner clear clearly clerk click client
cliff climate climb clinic clinical clock clone close closely closer closest cloth clothes clothing
cloud club clue cluster coach coal coast coat code coffee cognitive coin cold collapse collar colleague
collect collection collective college colonial color column combination combine come comedy comfort
comfortable command commander comment commercial commission commit commitment committee common commonly
communicate communication community company compare comparison compete competition competitive
competitor complain complaint complete completely complex complexity compliance complicated comply
component compose composition compound comprehensive comprise computer compute concentrate concentration
concept concern concerned concerning concert conclude conclusion concrete condition conduct conference
confess confession confidence confident confirm conflict confront confuse confusion congress connect
connection conscious consensus consequence conservative consider considerable considerably consideration
consist consistent consistently constant constantly constitute constitution constitutional construct
construction consult consultant consume consumer consumption contact contain container contemporary
content contest context continue continued continuing continuous contract contrast contribute
contribution control controversial controversy convention conventional conversation convert convince
cook cookie cooking cool cooperate cooperation coordinate cop cope copy copyright core corn corner
corporate corporation correct correctly correlation correspond corridor cost costly costume cottage
cotton couch could council counsel counselor count counter counterpart country county couple courage
course court cousin cover coverage cow crack craft crash crawl crazy cream create creation creative
creativity creature credit creek crew cricket crime criminal crisis crisp criteria criterion critic
critical criticism criticize crop cross crowd crown crucial crude cruel cruise crush cry crystal
cultural culture cup curious current currently curriculum curtain curve custom customer cut cute
cycle

dad daily damage dance danger dangerous dare dark darkness data database date daughter dawn day dead
deal dealer dealing dear death debate debt decade decent decide decision deck declare decline decorate
decrease dedicate deep deeply deer defeat defend defendant defender defense defensive deficit define
definitely definition degree delay delegate delete deliberate delicate delight deliver delivery demand
democracy democrat democratic demonstrate demonstration denial dense density deny depart department
depend dependent depending depict deploy deposit depress depression depth deputy derive describe
description desert deserve design designer desire desk desperate despite destroy destruction detail
detailed detect detection detective determine develop developer development device devil devise devote
dialogue diamond diary dictate dictionary die diet differ difference different differently difficult
difficulty dig digital dignity dilemma dimension diminish dining dinner dip direct direction directly
director dirt dirty disability disabled disagree disappear disappoint disappointment disaster disc
discipline disclose discount discourse discover discovery discriminate discrimination discuss
discussion disease dish disk dismiss disorder display dispute dissolve distance distant distinct
distinction distinguish distribute distribution district disturb diverse diversity divide dividend
division divorce do doctor document documentary dog dollar domain domestic dominant dominate donate
donation done donkey donor door dose dot double doubt down downtown dozen draft drag drama dramatic
dramatically draw drawer drawing dream dress drift drill drink drive driver drop drought drown drug
drum drunk dry duck due dull dumb dump duplicate during dust duty dwarf dynamic

each eager ear early earn earnings earth earthquake ease easily east eastern easy eat echo ecological
economic economics economist economy edge edit edition editor educate education educational educator
effect effective effectively efficiency efficient effort egg eight either elaborate elbow elder elderly
elect election electric electrical electricity electronic element elementary elevate eliminate elite
else elsewhere email embarrass embrace emerge emergency emission emotion emotional emphasis emphasize
empire employ employee employer employment empty enable enact encounter encourage end endless endorse
endure enemy energy enforce engage engagement engine engineer engineering enhance enjoy enormous
enough ensure enter enterprise entertain entertainment enthusiasm entire entirely entitle entity
entrance entry envelope environment environmental envy episode equal equally equation equip equipment
equity equivalent era erase erect error escape especially essay essential essentially establish
establishment estate estimate etc eternal ethic ethical ethics ethnic evaluate evaluation even evening
event eventually ever every everybody everyday everyone everything everywhere evidence evident evil
evolution evolve exact exactly exam examination examine example exceed excellent except exception
excessive exchange excite excited excitement exciting exclude exclusive exclusively excuse execute
execution executive exercise exhaust exhibit exhibition exist existence existing exit expand expansion
expect expectation expedition expense expensive experience experienced experiment experimental expert
expertise explain explanation explicit explode exploit exploration explore explosion export expose
exposure express expression extend extension extensive extent external extra extraordinary extreme
extremely eye eyebrow

fabric face facility fact factor factory faculty fade fail failure faint fair fairly faith fall false
fame familiar family famous fan fancy fantastic far fare farm farmer fashion fast fat fatal fate
father fault favor favorite fax fear feather feature federal fee feed feedback feel feeling fellow
female fence festival fetch fever few fiber fiction field fierce fifteen fifth fifty fight fighter
fighting figure file fill film filter final finally finance financial find finding fine finger finish
fire firm firmly first fiscal fish fisherman fishing fist fit fitness five fix fixed flag flame flash
flat flavor flaw flee fleet flesh flexibility flexible flight flip float flood floor flour flow flower
fluid flush fly focus fog fold folk follow following fond food fool foot football for forbid force
forecast foreign forest forever forget forgive fork form formal format formation former formula forth
fortune forward foster found foundation founder four fourth fraction fragile frame framework franchise
frankly fraud free freedom freeze french frequency frequent frequently fresh friction friend friendly
friendship frighten frog from front frontier frost frown frozen fruit frustrate frustration fuel full
fully fun function functional fund fundamental funding funeral funny fur furniture furthermore fury fuse
future

gain galaxy gallery gallon gamble game gang gap garage garbage garden garlic gas gasoline gate gather
gauge gaze gear gender gene general generally generate generation generous genetic genius genre gentle
gently genuine gesture get ghost giant gift gifted giggle girl girlfriend give given glad glance glass
glimpse global globe gloom glorious glory gloss glove glow glue go goal goat god gold golden golf
good goodbye goods goose gorgeous gospel gossip got govern government governor grab grace grade
gradual gradually graduate grain grand grandfather grandmother grant grape graph grasp grass grateful
grave gravity gray great greatly green greet grief grill grin grind grip grocery gross ground group
grow growing growth guarantee guard guess guest guide guideline guilt guilty guitar gulf gun gut guy
gym

habit habitat hair half hall hallway halt hammer hand handful handle hang happen happily happy harbor
hard hardly hardware harm harmony harsh harvest hat hate haul have hazard he head headache headline
headquarters heal health healthy heap hear hearing heart heat heaven heavily heavy heel height heir
helicopter hell hello helmet help helpful helpless hence her herb here heritage hero hers herself
hesitate hey hi hidden hide high highlight highly highway hike hill him himself hint hip hire his
historian historic historical history hit hobby hockey hold holder hole holiday hollow holy home
homeland homeless homework honest honestly honey honor hook hope hopeful hopefully horizon hormone
horn horror horse hospital host hostage hot hotel hour house household housing how however huge
human humanity humble humor hundred hungry hunt hunter hurdle hurry hurt husband hybrid hypothesis

i ice icon idea ideal identical identify identity ideology ie if ignore ill illegal illness illustrate
image imagination imagine immediate immediately immigrant immigration impact implement implementation
implication imply import importance important impose impossible impress impression impressive improve
improvement impulse in incentive incident include including income incorporate increase increased
increasingly incredible indeed independence independent index indian indicate indication indicator
indigenous individual industrial industry inevitable inevitably infant infect infection inflation
influence inform information infrastructure ingredient inhabit inherent initial initially initiate
initiative injure injury ink inner innocent innovation innovative input inquire inquiry insect insert
inside insight insist inspect inspection inspector inspire install installation instance instant
instead instinct institute institution institutional instruct instruction instructor instrument
insufficient insurance intact integrate integration intellectual intelligence intelligent intend intense
intensity intent intention interact interaction interest interested interesting interface interfere
interior internal international internet interpret interpretation interrupt interval intervene
intervention interview intimate into introduce introduction invade invasion invent invention invest
investigate investigation investigator investment investor invisible invite involve involvement iron
irony is island isolate isolated issue it item its itself

jacket jail jam jar jaw jazz jeans jet jewel jewelry job join joint joke journal journalism journalist
journey joy judge judgment judicial juice jump junction jungle junior junk jury just justice justify

keen keep keeper kept kernel kettle key keyboard kick kid kidnap kidney kill killer killing kind
kingdom kiss kit kitchen kite knee kneel knew knife knight knit knock knot know knowledge known

label labor laboratory lack ladder lady laid lake lamb lamp land landing landlord landmark landscape
lane language lap laptop large largely laser last late lately later latest latter laugh laughter
launch laundry law lawn lawsuit lawyer lay layer lazy lead leader leadership leading leaf league lean
leap learn learning least leather leave lecture led left leg legacy legal legend legislation
legislative legislator legitimate leisure lemon lend length lens less lesson let letter level liberal
liberty library license lid lie life lifestyle lift light lighting lightly lightning like likelihood
likely limb limit limitation limited line linear linger link lion lip liquid list listen listener
literally literary literature little live lively liver living load loan lobby local locate location
lock lodge log logic logical lonely long look loop loose lose loss lost lot lots loud lounge love
lovely lover low lower loyal loyalty luck lucky luggage lumber lump lunch lung luxury lyric

machine mad magazine magic magical magnet magnetic maid mail main mainly maintain maintenance major
majority make maker makeup male mall mama man manage management manager mandate manipulate manner
mansion manual manufacture manufacturer many map marble march margin marine mark market marketing
marriage married marry mask mass massive master match mate material math mathematical mathematics
matter mature max maximum may maybe mayor me meal mean meaning meaningful meanwhile measure
measurement meat mechanic mechanical mechanism medal media medical medication medicine medieval medium
meet meeting melt member membership memory mental mention menu merchant mercy mere merely merge merit
mess message metal metaphor meter method methodology metric metropolitan mice middle midnight might
mighty migrate migration mild mile military milk mill million mind mine mineral minimal minimize
minimum minister ministry minor minority minus minute miracle mirror miss missile missing mission
mistake mix mixed mixture mobile mode model moderate modern modest modify module mold molecular
molecule mom moment momentum Monday money monitor monkey monster month monthly mood moon moral more
moreover morning mortal mortgage most mostly mother motion motivate motivation motor mount mountain
mouse mouth move movement movie much mud multiple multiply murder muscle museum mushroom music
musical musician must mutual my myself mysterious mystery myth

nail naive naked name namely narrative narrow nasty nation national native natural naturally nature
naval navigate navigation near nearby nearly neat necessary necessarily neck need needle negative
negotiate negotiation neighbor neighborhood neither nerve nervous nest net network neutral never
nevertheless new newly news newspaper next nice nick niece night nightmare nine ninety no nobody nod
noise noisy nominate nomination none nonetheless noon nor norm normal normally north northern nose
not notable note notebook nothing notice notion noun novel now nowhere nuclear number numerous nurse
nut nutrient nutrition

oak obey object objection objective obligation observe observer obsess obstacle obtain obvious
obviously occasion occasional occasionally occupation occupy occur ocean odd odds of off offend
offense offensive offer offering office officer official often oh oil ok okay old olive olympic on once
one ongoing onion online only onto open opening openly opera operate operating operation operator
opinion opponent opportunity oppose opposite opposition opt optic optical optimal optimism optimistic
option or oral orange orbit orchard order ordinary organ organic organism organization organize
orientation origin original originally other otherwise ought our ours ourselves out outcome outdoor
outer outfit outlet outline output outside outstanding oven over overall overcome overflow overhead
overlap overlook overnight overseas owe own owner ownership

pace pack package pad page paid pain painful paint painter painting pair palace pale palm pan panel
panic pant paper parade parallel parent park parking parliament part partial partially participant
participate participation particle particular particularly partly partner partnership party pass
passage passenger passing passion passive past pasta paste pat patch patent path patience patient
patrol patron pattern pause pave paw pay payment peace peaceful peak peanut pearl peasant pebble
peculiar pedal peel peer pen penalty pencil pending penetrate penny people pepper per perceive percent
percentage perception perfect perfectly perform performance perhaps period permanent permission permit
persist person personal personality personally personnel perspective persuade pet petition phase
phenomenon philosophy phone photo photograph photographer photography phrase physical physically
physician physics piano pick picture pie piece pig pile pill pillow pilot pin pinch pine pink pioneer
pipe pit pitch pitcher pity pizza place plain plan plane planet planning plant plastic plate platform
play player plaza plea plead pleasant please pleasure pledge plenty plot plow plug plunge plural plus
pocket poem poet poetry point pointer poison pole police policy polish polite political politician
politics poll pollute pollution pond pool poor pop popular population porch pore pork port portable
portal portion portrait portray pose position positive possess possession possibility possible
possibly post poster pot potato potential potentially potter pottery pound pour poverty powder power
powerful practical practically practice practitioner praise pray prayer preach precede precious precise
precisely precision predict prediction prefer preference pregnant prejudice preliminary premise premium
prepare prepared prescription presence present presentation preserve president presidential press
pressure presumably presume pretend pretty prevail prevent previous previously prey price pride priest
primarily primary prime primitive prince princess principal principle print printer prior priority
prison prisoner privacy private privilege prize pro probable probably probe problem procedure proceed
process processing processor proclaim produce producer product production productive productivity
profession professional professor profile profit program programmer programming progress prohibit
project prominent promise promote promotion prompt proof proper properly property proportion proposal
propose proposed prosecutor prospect protect protection protective protein protest protocol proud prove
provide provider province provision provoke psychological psychologist psychology pub public publication
publicity publicly publish publisher pull pulse pump punch punish punishment pupil purchase pure
purely purple purpose pursue pursuit push put puzzle

qualify quality quantity quarter quarterback queen quest question quick quickly quiet quietly quit
quite quote

rabbit race racial rack radar radiation radical radio rage rail railroad rain rainbow raise rake rally
ram ranch random range rank rapid rapidly rare rarely rat rate rather rating ratio rational raw reach
react reaction read reader readily reading ready real realistic reality realize really realm rear
reason reasonable reasonably rebel rebuild recall receive recent recently reception recipe recipient
recognize recommend recommendation record recording recover recovery recruit red reduce reduction
refer reference reflect reflection reform refrigerator refuse regard regardless regime region regional
register registration regret regular regularly regulate regulation reinforce reject relate relation
relationship relative relatively relax release relevant reliable relief relieve religion religious
rely remain remaining remark remarkable remember remind remote remove render renew rent repair repeat
repeatedly replace replacement reply report reporter represent representation representative reproduce
republic republican reputation request require requirement rescue research researcher resemble
reservation reserve reside residence resident resign resist resistance resolution resolve resort
resource respect respective respectively respond respondent response responsibility responsible rest
restaurant restore restrain restrict restriction result resume retail retain retire retirement retreat
return reveal revenue reverse review revise revision revolution revolutionary reward rhetoric rhythm
rib ribbon rice rich rid ride rider ridge ridiculous rifle right rigid rim ring riot rip ripe rise
risk ritual rival river road roar roast rob robot rock rocket rod role roll rolling roman romantic
roof room root rope rose rotate rough roughly round route routine row royal rub rubber rubbish rude
rug ruin rule ruler rumor run runner running rural rush rust

sacred sad sadly safe safely safety sail sailor saint sake salad salary sale salmon salt same sample
sanction sand sandwich satellite satisfaction satisfy Saturday sauce save saving say scale scan scandal
scare scared scary scatter scenario scene scent schedule scheme scholar scholarship school science
scientific scientist scope score scramble scratch scream screen script sculpture sea seal search
season seat second secondary secret secretary section sector secure security see seed seek seem
segment seize seldom select selection self sell senate senator send senior sense sensitive sensitivity
sentence separate separation sequence series serious seriously servant serve server service session
set setting settle settlement seven several severe severely sew sex sexual shade shadow shaft shake
shall shallow shame shape share shared shark sharp sharply she shear shed sheep sheer sheet shelf
shell shelter shift shine ship shirt shock shoe shoot shooting shop shopping shore short shortage
shortly shot should shoulder shout shove show shower shrink shrug shut shuttle shy sibling sick side
sigh sight sign signal signature significance significant significantly silence silent silk silly
silver similar similarly simple simply simulate simulation sin since sincere sing singer single sink
sip sir sister sit site situation six size skate ski skill skilled skin skip skirt skull sky slam slap
slash slave slavery sleep sleeve slice slide slight slightly slim slip slope slot slow slowly small
smart smash smell smile smoke smooth smoothly snake snap snatch sneak snow so soak soap soccer
social socialist society sock socket sodium soft softly software soil solar sold soldier sole solely
solid solution solve some somebody somehow someone something sometimes somewhat somewhere son song
soon sophisticated sore sorrow sorry sort soul sound soup sour source south southern space spare
spark speak speaker special specialist specialize specialty species specific specifically specify
specimen spectacle spectrum speech speed spell spelling spend spending sphere spill spin spine
spirit spiritual spit spite splash split spoil spoke spokesman sponsor spoon sport spot spouse spray
spread spring sprinkle spy squad square squeeze stability stable stack stadium staff stage stain stair
stake stalk stall stamp stand standard standing star stare stark start starter starting state
statement static station statistical statistics statue status stay steady steak steal steam steel
steep steer stem step stereo stern stick sticky stiff still stimulate stimulus stir stitch stock
stomach stone stool stoop stop storage store storm story stout stove straight strain strand strange
stranger strap strategic strategy straw strawberry stream street strength strengthen stress stretch
strict strictly strike string strip stripe stroke strong strongly structural structure struggle stuck
student studio study stuff stumble stunning stupid style subject submit subsequent subsequently
substance substantial substantially substitute subtle suburb succeed success successful successfully
such suck sudden suddenly sue suffer sufficient sugar suggest suggestion suicide suit suitable suite
sum summarize summary summer summit sun Sunday sunlight sunny super superb superior supermarket
supervise supervision supervisor supper supply support supporter suppose supposed supposedly supreme
sure surely surface surge surgeon surgery surprise surprised surprising surprisingly surrender surround
surrounding survey survival survive survivor suspect suspend suspicion sustain swallow swamp swan
swap swarm swear sweat sweater sweep sweet swell swift swim swing switch sword symbol symptom
syndrome syntax system systematic

table tablet tackle tactic tag tail take tale talent talk tall tame tank tap tape target task taste
tax taxi tea teach teacher teaching team tear tease technical technique technology teen teenage
teenager telephone telescope television tell temper temperature temple temporary ten tend tendency
tender tennis tense tension tent tenth term terminal terms terrible terribly territory terror terrorism
terrorist test testify testimony text textbook texture than thank thanks that the theater their theirs
them theme themselves then theology theoretical theory therapy there thereby therefore these they
thick thief thigh thin thing think thinking third thirst thirsty thirteen thirty this thorn thorough
thoroughly those though thought thousand thread threat threaten three threshold threw thrill throat
throne through throughout throw thrust thumb thunder Thursday thus tick ticket tide tidy tie tiger
tight tightly tile till tilt timber time timeline timing tin tiny tip tire tired tissue title to
tobacco today toe together toilet token told tolerate toll tomato tomorrow ton tone tongue tonight
too took tool tooth top topic torch tore torn toss total totally touch tough tour tourism tourist
tournament toward towards towel tower town toxic toy trace track tract trade tradition traditional
traffic tragedy tragic trail train trainer training trait transaction transfer transform transformation
transit transition translate translation transmit transparent transport transportation trap trash
trauma travel traveler tray treasure treat treatment treaty tree tremble tremendous trend trial tribe
tribute trick trigger trim trip triumph troop trophy tropical trouble troubling truck true truly
trunk trust truth try tube tuck Tuesday tumor tune tunnel turkey turn turnover turtle tutor twelve
twenty twice twin twist two type typical typically

ugly ultimate ultimately umbrella unable uncertain uncertainty uncle uncover under undergo
undergraduate underground underlying undermine understand understanding undertake undo unfortunately
uniform union unique unit unite united unity universal universe university unknown unless unlike
unlikely unlimited unlock unorthodox unpack unpleasant until unusual up update upgrade uphold upon
upper upset upstairs upward urban urge urgent us usage use used useful user usual usually utility
utilize utter utterly

vacant vacation vaccine vacuum vague vain valid validity valley valuable value van vanish vanity
variable variation variety various vary vast vegetable vehicle veil vein velocity vendor venture
venue verb verbal verdict verify version versus vertical very vessel veteran via viable vibrant
vice victim victory video view viewer village villain violate violation violence violent virtual
virtually virtue virus visible vision visit visitor visual vital vitamin vivid vocal voice void
volume voluntary volunteer vote voter vulnerable

wage wagon waist wait waiter wake walk wall wallet wander want war ward warehouse warm warmth warn
warning warrant warrior wash waste watch water wave wax way we weak weakness wealth wealthy weapon
wear weather weave web wedding Wednesday weed week weekend weekly weigh weight weird welcome welfare
well west western wet whale what whatever wheat wheel when whenever where whereas wherever whether
which while whip whisper whistle white who whoever whole wholly whom whose why wicked wide widely
widen widespread widow width wife wild wilderness wildlife will willing willingness win wind window
wine wing winner winter wipe wire wisdom wise wish wit witch with withdraw withdrawal within without
witness wolf woman wonder wonderful wood wooden wool word work worker working workout works workshop
world worldwide worm worry worse worship worst worth worthy would wound wow wrap wrath wreck wrist
write writer writing written wrong wrote

yard yawn year yearly yell yellow yes yesterday yet yield you young youngster your yours yourself
youth

zeal zero zinc zone zoo
"""


def _build_fallback_words() -> Set[str]:
    words: Set[str] = set()
    for token in _FALLBACK_WORD_BLOCK.split():
        cleaned = token.strip().lower()
        if cleaned:
            words.add(cleaned)
    # Common contractions & short forms
    words.update(
        {
            "ain't", "aren't", "can't", "couldn't", "didn't", "doesn't", "don't",
            "hadn't", "hasn't", "haven't", "he'd", "he'll", "he's", "here's",
            "i'd", "i'll", "i'm", "i've", "isn't", "it'd", "it'll", "it's",
            "let's", "mightn't", "mustn't", "shan't", "she'd", "she'll", "she's",
            "shouldn't", "that's", "there's", "they'd", "they'll", "they're",
            "they've", "wasn't", "we'd", "we'll", "we're", "we've", "weren't",
            "what's", "where's", "who's", "won't", "wouldn't", "you'd", "you'll",
            "you're", "you've", "o'clock",
        }
    )
    return words


_FALLBACK_WORDS: frozenset[str] = frozenset(_build_fallback_words())
_ALPHABET = "abcdefghijklmnopqrstuvwxyz"


# ---------------------------------------------------------------------------
# Windows COM interop helpers
# ---------------------------------------------------------------------------

class _GUID(ctypes.Structure):
    _fields_ = [
        ("Data1", ctypes.c_ulong),
        ("Data2", ctypes.c_ushort),
        ("Data3", ctypes.c_ushort),
        ("Data4", ctypes.c_ubyte * 8),
    ]

    @classmethod
    def from_uuid_str(cls, guid_str: str) -> "_GUID":
        u = uuid.UUID(guid_str)
        return cls.from_buffer_copy(u.bytes_le)


def _setup_ole32():
    """Load ole32.dll on Windows and configure critical 64-bit signatures."""
    if sys.platform != "win32":
        return None
    try:
        ole32 = ctypes.windll.ole32
        ole32.CoInitializeEx.argtypes = [ctypes.c_void_p, ctypes.c_ulong]
        ole32.CoInitializeEx.restype = ctypes.c_long

        ole32.CoUninitialize.argtypes = []
        ole32.CoUninitialize.restype = None

        ole32.CoCreateInstance.argtypes = [
            ctypes.POINTER(_GUID),
            ctypes.c_void_p,
            ctypes.c_ulong,
            ctypes.POINTER(_GUID),
            ctypes.POINTER(ctypes.c_void_p),
        ]
        ole32.CoCreateInstance.restype = ctypes.c_long

        # CRITICAL: prevent 64-bit pointer truncation/overflow from IEnumString.Next
        ole32.CoTaskMemFree.argtypes = [ctypes.c_void_p]
        ole32.CoTaskMemFree.restype = None
        return ole32
    except Exception:
        return None


_OLE32 = _setup_ole32()
_CLSID_SPELL_CHECKER_FACTORY = (
    _GUID.from_uuid_str(_CLSID_SPELL_CHECKER_FACTORY_STR) if sys.platform == "win32" else None
)
_IID_ISPELL_CHECKER_FACTORY = (
    _GUID.from_uuid_str(_IID_ISPELL_CHECKER_FACTORY_STR) if sys.platform == "win32" else None
)


def _get_vtable(com_ptr: ctypes.c_void_p):
    return ctypes.cast(com_ptr, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p)))[0]


def _com_release(com_ptr: Optional[ctypes.c_void_p]) -> None:
    if not com_ptr or not com_ptr.value:
        return
    try:
        vtable = _get_vtable(com_ptr)
        release_fn = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)(vtable[2])
        release_fn(com_ptr)
    except Exception:
        pass


# Vtable WINFUNCTYPE method prototypes (slot 0..2 are IUnknown)
if sys.platform == "win32":
    # ISpellCheckerFactory slot 5: CreateSpellChecker(LPCWSTR, ISpellChecker**)
    _FN_FACTORY_CREATE = ctypes.WINFUNCTYPE(
        ctypes.c_long,
        ctypes.c_void_p,
        wintypes.LPCWSTR,
        ctypes.POINTER(ctypes.c_void_p),
    )
    # ISpellChecker slot 4: Check(LPCWSTR, IEnumSpellingError**)
    _FN_CHECKER_CHECK = ctypes.WINFUNCTYPE(
        ctypes.c_long,
        ctypes.c_void_p,
        wintypes.LPCWSTR,
        ctypes.POINTER(ctypes.c_void_p),
    )
    # ISpellChecker slot 5: Suggest(LPCWSTR, IEnumString**)
    _FN_CHECKER_SUGGEST = ctypes.WINFUNCTYPE(
        ctypes.c_long,
        ctypes.c_void_p,
        wintypes.LPCWSTR,
        ctypes.POINTER(ctypes.c_void_p),
    )
    # IEnumSpellingError slot 3: Next(ISpellingError**)
    _FN_ENUM_ERROR_NEXT = ctypes.WINFUNCTYPE(
        ctypes.c_long,
        ctypes.c_void_p,
        ctypes.POINTER(ctypes.c_void_p),
    )
    # ISpellingError slot 3: get_StartIndex(UINT*)
    _FN_ERROR_START_INDEX = ctypes.WINFUNCTYPE(
        ctypes.c_long,
        ctypes.c_void_p,
        ctypes.POINTER(wintypes.UINT),
    )
    # ISpellingError slot 4: get_Length(UINT*)
    _FN_ERROR_LENGTH = ctypes.WINFUNCTYPE(
        ctypes.c_long,
        ctypes.c_void_p,
        ctypes.POINTER(wintypes.UINT),
    )
    # IEnumString slot 3: Next(ULONG, LPOLESTR*, ULONG*)
    # Using c_void_p for LPOLESTR* preserves the raw 64-bit pointer for CoTaskMemFree
    _FN_ENUM_STRING_NEXT = ctypes.WINFUNCTYPE(
        ctypes.c_long,
        ctypes.c_void_p,
        wintypes.ULONG,
        ctypes.POINTER(ctypes.c_void_p),
        ctypes.POINTER(wintypes.ULONG),
    )


# ---------------------------------------------------------------------------
# Helpers for normalization, stemming, and edit-distance fallback
# ---------------------------------------------------------------------------

def _clean_word(word: str) -> str:
    """Trim whitespace and outer apostrophes while preserving internal apostrophes."""
    if not isinstance(word, str):
        return ""
    return word.strip().strip("'\u2019\u2018`\"")


def _normalize_apostrophes(text: str) -> str:
    return text.replace("\u2019", "'").replace("\u2018", "'")


def _apply_leading_case(suggestion: str, original: str) -> str:
    if not suggestion or not original:
        return suggestion
    if original[0].isupper() and not suggestion[0].isupper():
        return suggestion[0].upper() + suggestion[1:]
    return suggestion


def _is_ignored_token(cleaned: str) -> bool:
    """Return True if token should automatically be treated as correct."""
    if len(cleaned) < 2:
        return True
    if any(ch.isdigit() for ch in cleaned):
        return True
    if not any(ch.isalpha() for ch in cleaned):
        return True
    if len(cleaned) <= 5 and cleaned.isalpha() and cleaned.isupper():
        return True
    return False


def _edits1(word: str) -> Set[str]:
    splits = [(word[:i], word[i:]) for i in range(len(word) + 1)]
    deletes = [L + R[1:] for L, R in splits if R]
    transposes = [L + R[1] + R[0] + R[2:] for L, R in splits if len(R) > 1]
    replaces = [L + c + R[1:] for L, R in splits if R for c in _ALPHABET]
    inserts = [L + c + R for L, R in splits for c in _ALPHABET]
    return set(deletes + transposes + replaces + inserts)


# ---------------------------------------------------------------------------
# OfflineSpellChecker
# ---------------------------------------------------------------------------

class OfflineSpellChecker:
    """Offline spellchecker backed by Windows Native COM with portable fallback."""

    def __init__(
        self,
        dictionary_path: Optional[Union[str, Path]] = None,
        prefer_native: bool = True,
    ) -> None:
        self.dictionary_path: Path = (
            Path(dictionary_path) if dictionary_path is not None else DEFAULT_DICTIONARY_PATH
        )
        self._prefer_native = bool(prefer_native)
        self._lock = threading.Lock()
        self._io_lock = threading.Lock()
        self._io_executor: Optional[ThreadPoolExecutor] = None
        self._local = threading.local()
        self._ignored_words: Set[str] = set()
        self._custom_words: Set[str] = set()
        self._correct_cache: Dict[str, bool] = {}
        self._suggest_cache: Dict[Tuple[str, int], List[str]] = {}
        self._load_custom_dictionary()

    # -- Custom dictionary persistence -------------------------------------

    def _load_custom_dictionary(self) -> None:
        if not self.dictionary_path.is_file():
            return
        try:
            with open(self.dictionary_path, "r", encoding="utf-8") as fh:
                loaded: Set[str] = set()
                for line in fh:
                    w = _normalize_apostrophes(_clean_word(line)).lower()
                    if w:
                        loaded.add(w)
                self._custom_words = loaded
        except Exception:
            pass

    def _write_custom_dictionary(self, sorted_words: List[str]) -> bool:
        with self._io_lock:
            try:
                self.dictionary_path.parent.mkdir(parents=True, exist_ok=True)
                fd, tmp_path = tempfile.mkstemp(
                    dir=str(self.dictionary_path.parent),
                    prefix=".markitdown_dict_",
                    suffix=".tmp",
                )
                try:
                    with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
                        for w in sorted_words:
                            fh.write(w + "\n")
                    os.replace(tmp_path, str(self.dictionary_path))
                    return True
                except Exception:
                    try:
                        if os.path.exists(tmp_path):
                            os.unlink(tmp_path)
                    except Exception:
                        pass
                    return False
            except Exception:
                return False

    def _save_custom_dictionary_locked(self) -> bool:
        sorted_words = sorted(self._custom_words)
        return self._write_custom_dictionary(sorted_words)

    def _schedule_async_save_locked(self) -> None:
        if self._io_executor is None:
            self._io_executor = ThreadPoolExecutor(
                max_workers=1,
                thread_name_prefix="np_dict_io",
            )

        def _bg_save() -> None:
            with self._lock:
                snapshot = sorted(self._custom_words)
            self._write_custom_dictionary(snapshot)

        self._io_executor.submit(_bg_save)

    def _evict_word_caches_locked(self, cleaned_lower: str) -> None:
        for k in [key for key in self._correct_cache if key.lower() == cleaned_lower]:
            del self._correct_cache[k]
        for k in [key for key in self._suggest_cache if key[0].lower() == cleaned_lower]:
            del self._suggest_cache[k]

    def _clear_caches_locked(self) -> None:
        self._correct_cache.clear()
        self._suggest_cache.clear()

    # -- Windows Native COM Engine -----------------------------------------

    def _get_thread_checker(self) -> Optional[ctypes.c_void_p]:
        """Initialize thread-local COM and return an ISpellChecker pointer if available."""
        if not self._prefer_native or sys.platform != "win32" or _OLE32 is None:
            return None

        state = getattr(self._local, "com_state", None)
        if state is not None:
            return state.get("checker")

        info: Dict[str, Optional[ctypes.c_void_p]] = {"factory": None, "checker": None}
        self._local.com_state = info

        try:
            hr_init = _OLE32.CoInitializeEx(None, _COINIT_APARTMENTTHREADED)
            if hr_init not in (_S_OK, _S_FALSE, _RPC_E_CHANGED_MODE):
                return None

            factory_ptr = ctypes.c_void_p()
            hr = _OLE32.CoCreateInstance(
                ctypes.byref(_CLSID_SPELL_CHECKER_FACTORY),
                None,
                _CLSCTX_INPROC_SERVER,
                ctypes.byref(_IID_ISPELL_CHECKER_FACTORY),
                ctypes.byref(factory_ptr),
            )
            if hr != _S_OK or not factory_ptr.value:
                return None

            info["factory"] = factory_ptr
            factory_vtable = _get_vtable(factory_ptr)
            create_fn = _FN_FACTORY_CREATE(factory_vtable[5])

            for lang in _PREFERRED_LANGUAGES:
                checker_ptr = ctypes.c_void_p()
                hr_create = create_fn(factory_ptr, lang, ctypes.byref(checker_ptr))
                if hr_create == _S_OK and checker_ptr.value:
                    info["checker"] = checker_ptr
                    return checker_ptr

            _com_release(factory_ptr)
            info["factory"] = None
            return None
        except Exception:
            _com_release(info.get("checker"))
            _com_release(info.get("factory"))
            info["checker"] = None
            info["factory"] = None
            return None

    def _com_is_word_correct(self, word: str) -> Optional[bool]:
        """Return True/False from Windows COM ISpellChecker, or None if unavailable."""
        checker = self._get_thread_checker()
        if not checker:
            return None

        enum_err = ctypes.c_void_p()
        try:
            vtable = _get_vtable(checker)
            check_fn = _FN_CHECKER_CHECK(vtable[4])
            hr = check_fn(checker, word, ctypes.byref(enum_err))
            if hr != _S_OK or not enum_err.value:
                return None

            enum_vtable = _get_vtable(enum_err)
            next_fn = _FN_ENUM_ERROR_NEXT(enum_vtable[3])

            err_ptr = ctypes.c_void_p()
            hr_next = next_fn(enum_err, ctypes.byref(err_ptr))
            if hr_next == _S_OK and err_ptr.value:
                try:
                    err_vtable = _get_vtable(err_ptr)
                    start_fn = _FN_ERROR_START_INDEX(err_vtable[3])
                    len_fn = _FN_ERROR_LENGTH(err_vtable[4])
                    start_idx = wintypes.UINT(0)
                    length = wintypes.UINT(0)
                    start_fn(err_ptr, ctypes.byref(start_idx))
                    len_fn(err_ptr, ctypes.byref(length))
                    return length.value == 0
                finally:
                    _com_release(err_ptr)
            return True
        except Exception:
            return None
        finally:
            _com_release(enum_err)

    def _com_suggest(self, word: str, limit: int) -> Optional[List[str]]:
        """Return suggestions from Windows COM ISpellChecker, or None if unavailable."""
        checker = self._get_thread_checker()
        if not checker:
            return None

        enum_str = ctypes.c_void_p()
        try:
            vtable = _get_vtable(checker)
            suggest_fn = _FN_CHECKER_SUGGEST(vtable[5])
            hr = suggest_fn(checker, word, ctypes.byref(enum_str))
            if hr != _S_OK or not enum_str.value:
                return None

            enum_vtable = _get_vtable(enum_str)
            next_fn = _FN_ENUM_STRING_NEXT(enum_vtable[3])

            results: List[str] = []
            seen: Set[str] = set()
            while len(results) < limit:
                str_ptr = ctypes.c_void_p()
                fetched = wintypes.ULONG(0)
                hr_next = next_fn(enum_str, 1, ctypes.byref(str_ptr), ctypes.byref(fetched))
                if hr_next != _S_OK or fetched.value == 0 or not str_ptr.value:
                    if str_ptr.value:
                        _OLE32.CoTaskMemFree(str_ptr)
                    break
                try:
                    candidate = ctypes.wstring_at(str_ptr.value)
                finally:
                    _OLE32.CoTaskMemFree(str_ptr)

                if candidate:
                    key = candidate.lower()
                    if key not in seen:
                        seen.add(key)
                        results.append(candidate)
            return results
        except Exception:
            return None
        finally:
            _com_release(enum_str)

    # -- Fallback dictionary & stemming engine -----------------------------

    def _known_words_view_locked(self) -> Tuple[frozenset[str], Set[str]]:
        return _FALLBACK_WORDS, self._custom_words | self._ignored_words

    def _in_fallback_lexicon_locked(self, lower: str) -> bool:
        base_set, user_set = self._known_words_view_locked()
        if lower in base_set or lower in user_set:
            return True

        # Strip possessive "'s" or trailing "'"
        if lower.endswith("'s") and len(lower) > 3:
            stem = lower[:-2]
            if stem in base_set or stem in user_set or self._stem_matches_locked(stem, base_set, user_set):
                return True
        if lower.endswith("'") and len(lower) > 2:
            stem = lower[:-1]
            if stem in base_set or stem in user_set or self._stem_matches_locked(stem, base_set, user_set):
                return True

        # Hyphenated compound words (e.g., "well-known")
        if "-" in lower:
            parts = [p for p in lower.split("-") if p]
            if parts and all(
                p in base_set or p in user_set or self._stem_matches_locked(p, base_set, user_set)
                for p in parts
            ):
                return True

        return self._stem_matches_locked(lower, base_set, user_set)

    @staticmethod
    def _stem_matches_locked(
        word: str,
        base_set: frozenset[str],
        user_set: Set[str],
    ) -> bool:
        def _has(candidate: str) -> bool:
            return bool(candidate) and (candidate in base_set or candidate in user_set)

        if len(word) < 4:
            return False

        candidates: List[str] = []

        # -s / -es / -ies
        if word.endswith("ies") and len(word) > 4:
            candidates.append(word[:-3] + "y")
        if word.endswith("es") and len(word) > 3:
            candidates.append(word[:-2])
            candidates.append(word[:-1])
        if word.endswith("s") and not word.endswith("ss"):
            candidates.append(word[:-1])

        # -ed / -ied
        if word.endswith("ied") and len(word) > 4:
            candidates.append(word[:-3] + "y")
        if word.endswith("ed") and len(word) > 3:
            stem = word[:-2]
            candidates.append(stem)
            candidates.append(stem + "e")
            if len(stem) >= 2 and stem[-1] == stem[-2]:
                candidates.append(stem[:-1])

        # -ing
        if word.endswith("ing") and len(word) > 4:
            stem = word[:-3]
            candidates.append(stem)
            candidates.append(stem + "e")
            if len(stem) >= 2 and stem[-1] == stem[-2]:
                candidates.append(stem[:-1])
            if stem.endswith("y") and len(stem) >= 2:
                candidates.append(stem[:-1] + "ie")

        # -er / -est
        if word.endswith("ier") and len(word) > 4:
            candidates.append(word[:-3] + "y")
        if word.endswith("er") and len(word) > 3:
            stem = word[:-2]
            candidates.append(stem)
            candidates.append(stem + "e")
            if len(stem) >= 2 and stem[-1] == stem[-2]:
                candidates.append(stem[:-1])

        if word.endswith("iest") and len(word) > 5:
            candidates.append(word[:-4] + "y")
        if word.endswith("est") and len(word) > 4:
            stem = word[:-3]
            candidates.append(stem)
            candidates.append(stem + "e")
            if len(stem) >= 2 and stem[-1] == stem[-2]:
                candidates.append(stem[:-1])

        # -ly / -ily
        if word.endswith("ily") and len(word) > 4:
            candidates.append(word[:-3] + "y")
        if word.endswith("ly") and len(word) > 3:
            stem = word[:-2]
            candidates.append(stem)
            candidates.append(stem + "e")
            if word.endswith("ally") and len(word) > 5:
                candidates.append(word[:-4])

        return any(_has(c) for c in candidates)

    def _fallback_suggest_locked(self, word: str, limit: int) -> List[str]:
        lower = _normalize_apostrophes(word).lower()
        base_set, user_set = self._known_words_view_locked()
        vocab = base_set | user_set

        def _rank_key(cand: str) -> Tuple[int, int, str]:
            # Prefer same first letter, similar length, then alphabetical
            same_first = 0 if cand[:1] == lower[:1] else 1
            len_diff = abs(len(cand) - len(lower))
            return (same_first, len_diff, cand)

        e1 = _edits1(lower)
        hits1 = sorted((w for w in e1 if w in vocab and w != lower), key=_rank_key)
        suggestions: List[str] = hits1[:limit]

        if len(suggestions) < limit and len(lower) <= 12:
            seen = set(suggestions) | {lower}
            e2_hits: Set[str] = set()
            for w1 in e1:
                for w2 in _edits1(w1):
                    if w2 in vocab and w2 not in seen:
                        e2_hits.add(w2)
            for cand in sorted(e2_hits, key=_rank_key):
                suggestions.append(cand)
                seen.add(cand)
                if len(suggestions) >= limit:
                    break

        return suggestions[:limit]

    # -- Internal thread-safe operations (COM runs outside self._lock) -----

    def _is_word_correct_unlocked(self, word: str) -> bool:
        cleaned = _clean_word(word)
        if _is_ignored_token(cleaned):
            return True

        normalized = _normalize_apostrophes(cleaned)
        lower = normalized.lower()

        with self._lock:
            if lower in self._custom_words or lower in self._ignored_words:
                return True
            cached = self._correct_cache.get(normalized)
            if cached is not None:
                return cached

        com_res = self._com_is_word_correct(normalized)

        with self._lock:
            if lower in self._custom_words or lower in self._ignored_words:
                return True
            if com_res is not None:
                result = com_res
            else:
                result = self._in_fallback_lexicon_locked(lower)
            self._correct_cache[normalized] = result
            return result

    def _suggest_unlocked(self, word: str, limit: int = 6) -> List[str]:
        if limit <= 0:
            return []
        cleaned = _clean_word(word)
        if not cleaned:
            return []

        normalized = _normalize_apostrophes(cleaned)
        cache_key = (normalized, limit)
        with self._lock:
            cached = self._suggest_cache.get(cache_key)
            if cached is not None:
                return list(cached)

        raw_suggestions = self._com_suggest(normalized, limit)

        with self._lock:
            if raw_suggestions is None:
                raw_suggestions = self._fallback_suggest_locked(normalized, limit)

            formatted: List[str] = []
            seen: Set[str] = set()
            for item in raw_suggestions:
                adj = _apply_leading_case(item, cleaned)
                key = adj.lower()
                if key not in seen:
                    seen.add(key)
                    formatted.append(adj)
                if len(formatted) >= limit:
                    break

            self._suggest_cache[cache_key] = list(formatted)
            return formatted

    # -- Public API --------------------------------------------------------

    def is_word_correct(self, word: str) -> bool:
        """Return True if the word is valid, ignored, or in the custom dictionary."""
        return self._is_word_correct_unlocked(word)

    def suggest(self, word: str, limit: int = 6) -> List[str]:
        """Return up to `limit` spelling suggestions, preserving leading capitalization."""
        return self._suggest_unlocked(word, limit=limit)

    def check_words_fast(self, words: Iterable[str]) -> List[str]:
        """Check an iterable of words without generating suggestions (high-speed batch check)."""
        misspelled: List[str] = []
        seen: Set[str] = set()
        for raw in words:
            if not isinstance(raw, str) or raw in seen:
                continue
            seen.add(raw)
            if not self._is_word_correct_unlocked(raw):
                misspelled.append(raw)
        return misspelled

    def check_words(self, words: Iterable[str]) -> Dict[str, List[str]]:
        """Check an iterable of words and return {word: [suggestions...]} for misspelled words."""
        results: Dict[str, List[str]] = {}
        seen: Set[str] = set()
        for raw in words:
            if not isinstance(raw, str) or raw in seen:
                continue
            seen.add(raw)
            if not self._is_word_correct_unlocked(raw):
                results[raw] = self._suggest_unlocked(raw, limit=6)
        return results

    def add_to_dictionary(self, word: str, async_save: bool = False) -> bool:
        """Add a word to the persistent custom dictionary without evicting unrelated cached words."""
        cleaned = _normalize_apostrophes(_clean_word(word)).lower()
        if not cleaned:
            return False
        with self._lock:
            self._custom_words.add(cleaned)
            self._evict_word_caches_locked(cleaned)
            if async_save:
                self._schedule_async_save_locked()
                return True
            snapshot = sorted(self._custom_words)
        return self._write_custom_dictionary(snapshot)

    def ignore_word(self, word: str) -> None:
        """Ignore a word for the current session only."""
        cleaned = _normalize_apostrophes(_clean_word(word)).lower()
        if not cleaned:
            return
        with self._lock:
            self._ignored_words.add(cleaned)
            self._evict_word_caches_locked(cleaned)

    def remove_from_dictionary(self, word: str) -> bool:
        """Remove a word from the persistent custom dictionary."""
        cleaned = _normalize_apostrophes(_clean_word(word)).lower()
        if not cleaned:
            return False
        with self._lock:
            if cleaned not in self._custom_words:
                return False
            self._custom_words.remove(cleaned)
            self._evict_word_caches_locked(cleaned)
            snapshot = sorted(self._custom_words)
        return self._write_custom_dictionary(snapshot)

    def get_custom_words(self) -> List[str]:
        """Return a sorted list of words stored in the custom dictionary."""
        with self._lock:
            return sorted(self._custom_words)


# ---------------------------------------------------------------------------
# Module-level singleton
# ---------------------------------------------------------------------------

_SINGLETON_LOCK = threading.Lock()
_SPELL_CHECKER_SINGLETON: Optional[OfflineSpellChecker] = None


def get_spell_checker() -> OfflineSpellChecker:
    """Return the thread-safe process-wide OfflineSpellChecker singleton."""
    global _SPELL_CHECKER_SINGLETON
    with _SINGLETON_LOCK:
        if _SPELL_CHECKER_SINGLETON is None:
            _SPELL_CHECKER_SINGLETON = OfflineSpellChecker()
        return _SPELL_CHECKER_SINGLETON
