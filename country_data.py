"""
country_data.py — Country and nationality reference data for passport parsing.

The passport MRZ encodes the issuing state and the holder's nationality as
three-letter ICAO 3166-1 alpha-3 codes, never as country names. Parsing an
international passport therefore needs a code table instead of assuming that
every document is Indian.

Nothing here is inferred from a document: the table only translates codes the
passport itself prints. Unknown codes are returned verbatim so a value is
never replaced by a guess.

Data is intentionally conservative:

* ``name`` is the common English country name for the code.
* ``nationality`` is the demonym printed on passports ("British", "German").
  Where no safe demonym exists the country name is used instead.
* ``PASSPORT_NUMBER_PATTERNS`` only lists countries whose passport number
  format is well established. A missing pattern means "do not validate",
  never "invalid".
"""
from __future__ import annotations

import re
from dataclasses import dataclass

# code3|code2|name|nationality (nationality empty -> use the country name)
_TABLE = """
AFG|AF|Afghanistan|Afghan
ALB|AL|Albania|Albanian
DZA|DZ|Algeria|Algerian
AND|AD|Andorra|Andorran
AGO|AO|Angola|Angolan
ARG|AR|Argentina|Argentine
ARM|AM|Armenia|Armenian
AUS|AU|Australia|Australian
AUT|AT|Austria|Austrian
AZE|AZ|Azerbaijan|Azerbaijani
BHS|BS|Bahamas|Bahamian
BHR|BH|Bahrain|Bahraini
BGD|BD|Bangladesh|Bangladeshi
BRB|BB|Barbados|Barbadian
BLR|BY|Belarus|Belarusian
BEL|BE|Belgium|Belgian
BLZ|BZ|Belize|Belizean
BEN|BJ|Benin|Beninese
BTN|BT|Bhutan|Bhutanese
BOL|BO|Bolivia|Bolivian
BIH|BA|Bosnia and Herzegovina|Bosnian
BWA|BW|Botswana|Botswanan
BRA|BR|Brazil|Brazilian
BRN|BN|Brunei|Bruneian
BGR|BG|Bulgaria|Bulgarian
BFA|BF|Burkina Faso|Burkinabe
BDI|BI|Burundi|Burundian
KHM|KH|Cambodia|Cambodian
CMR|CM|Cameroon|Cameroonian
CAN|CA|Canada|Canadian
CPV|CV|Cape Verde|Cape Verdean
CAF|CF|Central African Republic|
TCD|TD|Chad|Chadian
CHL|CL|Chile|Chilean
CHN|CN|China|Chinese
COL|CO|Colombia|Colombian
COM|KM|Comoros|Comorian
COG|CG|Congo|Congolese
COD|CD|Democratic Republic of the Congo|Congolese
CRI|CR|Costa Rica|Costa Rican
CIV|CI|Cote d'Ivoire|Ivorian
HRV|HR|Croatia|Croatian
CUB|CU|Cuba|Cuban
CYP|CY|Cyprus|Cypriot
CZE|CZ|Czechia|Czech
DNK|DK|Denmark|Danish
DJI|DJ|Djibouti|Djiboutian
DMA|DM|Dominica|Dominican
DOM|DO|Dominican Republic|Dominican
ECU|EC|Ecuador|Ecuadorian
EGY|EG|Egypt|Egyptian
SLV|SV|El Salvador|Salvadoran
GNQ|GQ|Equatorial Guinea|Equatorial Guinean
ERI|ER|Eritrea|Eritrean
EST|EE|Estonia|Estonian
SWZ|SZ|Eswatini|Swazi
ETH|ET|Ethiopia|Ethiopian
FJI|FJ|Fiji|Fijian
FIN|FI|Finland|Finnish
FRA|FR|France|French
GAB|GA|Gabon|Gabonese
GMB|GM|Gambia|Gambian
GEO|GE|Georgia|Georgian
DEU|DE|Germany|German
GHA|GH|Ghana|Ghanaian
GRC|GR|Greece|Greek
GRD|GD|Grenada|Grenadian
GTM|GT|Guatemala|Guatemalan
GIN|GN|Guinea|Guinean
GNB|GW|Guinea-Bissau|Bissau-Guinean
GUY|GY|Guyana|Guyanese
HTI|HT|Haiti|Haitian
HND|HN|Honduras|Honduran
HKG|HK|Hong Kong|Hong Konger
HUN|HU|Hungary|Hungarian
ISL|IS|Iceland|Icelandic
IND|IN|India|Indian
IDN|ID|Indonesia|Indonesian
IRN|IR|Iran|Iranian
IRQ|IQ|Iraq|Iraqi
IRL|IE|Ireland|Irish
ISR|IL|Israel|Israeli
ITA|IT|Italy|Italian
JAM|JM|Jamaica|Jamaican
JPN|JP|Japan|Japanese
JOR|JO|Jordan|Jordanian
KAZ|KZ|Kazakhstan|Kazakh
KEN|KE|Kenya|Kenyan
KIR|KI|Kiribati|I-Kiribati
KWT|KW|Kuwait|Kuwaiti
KGZ|KG|Kyrgyzstan|Kyrgyz
LAO|LA|Laos|Lao
LVA|LV|Latvia|Latvian
LBN|LB|Lebanon|Lebanese
LSO|LS|Lesotho|Basotho
LBR|LR|Liberia|Liberian
LBY|LY|Libya|Libyan
LIE|LI|Liechtenstein|Liechtensteiner
LTU|LT|Lithuania|Lithuanian
LUX|LU|Luxembourg|Luxembourgish
MAC|MO|Macau|Macanese
MDG|MG|Madagascar|Malagasy
MWI|MW|Malawi|Malawian
MYS|MY|Malaysia|Malaysian
MDV|MV|Maldives|Maldivian
MLI|ML|Mali|Malian
MLT|MT|Malta|Maltese
MHL|MH|Marshall Islands|Marshallese
MRT|MR|Mauritania|Mauritanian
MUS|MU|Mauritius|Mauritian
MEX|MX|Mexico|Mexican
FSM|FM|Micronesia|Micronesian
MDA|MD|Moldova|Moldovan
MCO|MC|Monaco|Monegasque
MNG|MN|Mongolia|Mongolian
MNE|ME|Montenegro|Montenegrin
MAR|MA|Morocco|Moroccan
MOZ|MZ|Mozambique|Mozambican
MMR|MM|Myanmar|Burmese
NAM|NA|Namibia|Namibian
NRU|NR|Nauru|Nauruan
NPL|NP|Nepal|Nepalese
NLD|NL|Netherlands|Dutch
NZL|NZ|New Zealand|New Zealander
NIC|NI|Nicaragua|Nicaraguan
NER|NE|Niger|Nigerien
NGA|NG|Nigeria|Nigerian
PRK|KP|North Korea|North Korean
MKD|MK|North Macedonia|Macedonian
NOR|NO|Norway|Norwegian
OMN|OM|Oman|Omani
PAK|PK|Pakistan|Pakistani
PLW|PW|Palau|Palauan
PSE|PS|Palestine|Palestinian
PAN|PA|Panama|Panamanian
PNG|PG|Papua New Guinea|Papua New Guinean
PRY|PY|Paraguay|Paraguayan
PER|PE|Peru|Peruvian
PHL|PH|Philippines|Filipino
POL|PL|Poland|Polish
PRT|PT|Portugal|Portuguese
QAT|QA|Qatar|Qatari
ROU|RO|Romania|Romanian
RUS|RU|Russia|Russian
RWA|RW|Rwanda|Rwandan
KNA|KN|Saint Kitts and Nevis|Kittitian
LCA|LC|Saint Lucia|Saint Lucian
VCT|VC|Saint Vincent and the Grenadines|Vincentian
WSM|WS|Samoa|Samoan
SMR|SM|San Marino|Sammarinese
STP|ST|Sao Tome and Principe|Sao Tomean
SAU|SA|Saudi Arabia|Saudi
SEN|SN|Senegal|Senegalese
SRB|RS|Serbia|Serbian
SYC|SC|Seychelles|Seychellois
SLE|SL|Sierra Leone|Sierra Leonean
SGP|SG|Singapore|Singaporean
SVK|SK|Slovakia|Slovak
SVN|SI|Slovenia|Slovenian
SLB|SB|Solomon Islands|Solomon Islander
SOM|SO|Somalia|Somali
ZAF|ZA|South Africa|South African
KOR|KR|South Korea|South Korean
SSD|SS|South Sudan|South Sudanese
ESP|ES|Spain|Spanish
LKA|LK|Sri Lanka|Sri Lankan
SDN|SD|Sudan|Sudanese
SUR|SR|Suriname|Surinamese
SWE|SE|Sweden|Swedish
CHE|CH|Switzerland|Swiss
SYR|SY|Syria|Syrian
TWN|TW|Taiwan|Taiwanese
TJK|TJ|Tajikistan|Tajik
TZA|TZ|Tanzania|Tanzanian
THA|TH|Thailand|Thai
TLS|TL|Timor-Leste|Timorese
TGO|TG|Togo|Togolese
TON|TO|Tonga|Tongan
TTO|TT|Trinidad and Tobago|Trinidadian
TUN|TN|Tunisia|Tunisian
TUR|TR|Turkey|Turkish
TKM|TM|Turkmenistan|Turkmen
TUV|TV|Tuvalu|Tuvaluan
UGA|UG|Uganda|Ugandan
UKR|UA|Ukraine|Ukrainian
ARE|AE|United Arab Emirates|Emirati
GBR|GB|United Kingdom|British
USA|US|United States|American
URY|UY|Uruguay|Uruguayan
UZB|UZ|Uzbekistan|Uzbek
VUT|VU|Vanuatu|Ni-Vanuatu
VAT|VA|Vatican City|Vatican
VEN|VE|Venezuela|Venezuelan
VNM|VN|Vietnam|Vietnamese
YEM|YE|Yemen|Yemeni
ZMB|ZM|Zambia|Zambian
ZWE|ZW|Zimbabwe|Zimbabwean
"""


@dataclass(frozen=True)
class Country:
    """Reference entry for one ICAO / ISO 3166-1 alpha-3 country code."""

    code3: str
    code2: str
    name: str
    nationality: str

    @property
    def demonym(self) -> str:
        return self.nationality or self.name


def _build_countries() -> dict[str, Country]:
    countries: dict[str, Country] = {}
    for line in _TABLE.strip().splitlines():
        parts = line.split("|")
        if len(parts) != 4:
            continue
        code3, code2, name, nationality = (part.strip() for part in parts)
        countries[code3] = Country(code3, code2, name, nationality)
    return countries


COUNTRIES: dict[str, Country] = _build_countries()
ALPHA2_TO_ALPHA3: dict[str, str] = {
    country.code2: country.code3 for country in COUNTRIES.values()
}

# Well-established national passport number formats. Keys are alpha-3 codes.
# Anything not listed here is simply not format-validated, because a wrong
# rejection is worse than no check at all.
PASSPORT_NUMBER_PATTERNS: dict[str, str] = {
    "IND": r"^[A-Z][0-9]{7}$",
    "USA": r"^[0-9]{9}$",
    "GBR": r"^[0-9]{9}$",
    "CAN": r"^[A-Z]{2}[0-9]{6}$",
    "AUS": r"^[A-Z][0-9]{7}$",
    "SGP": r"^[A-Z][0-9]{7}[A-Z]?$",
    "JPN": r"^[A-Z]{2}[0-9]{7}$",
    "CHN": r"^[A-Z][0-9]{8}$",
    "KOR": r"^[A-Z][0-9]{8}$",
    "FRA": r"^[0-9]{2}[A-Z]{2}[0-9]{5}$",
    "ITA": r"^[A-Z]{2}[0-9]{7}$",
    "ESP": r"^[A-Z]{3}[0-9]{6}$",
}

# Document codes printed at MRZ position 0-1.
DOCUMENT_TYPES: dict[str, str] = {
    "P": "Passport",
    "PD": "Diplomatic passport",
    "PS": "Service passport",
    "PO": "Official passport",
    "I": "Identity card",
    "ID": "Identity card",
    "A": "Identity card",
    "AC": "Identity card",
    "C": "Identity card",
    "V": "Visa",
}


def normalize_code(code: str | None) -> str | None:
    """Return a clean alpha-3 code, accepting alpha-2 input as well."""
    if not code:
        return None
    cleaned = re.sub(r"[^A-Z]", "", str(code).upper())
    if not cleaned:
        return None
    if len(cleaned) == 2 and cleaned in ALPHA2_TO_ALPHA3:
        return ALPHA2_TO_ALPHA3[cleaned]
    return cleaned[:3]


def lookup(code: str | None) -> Country | None:
    """Country entry for *code*, or ``None`` for an unknown code."""
    normalized = normalize_code(code)
    return COUNTRIES.get(normalized or "")


def country_name(code: str | None) -> str | None:
    """English country name for an alpha-2/alpha-3 code.

    Unknown codes are returned unchanged: the passport printed them, so they
    are data, not errors.
    """
    country = lookup(code)
    if country:
        return country.name
    normalized = normalize_code(code)
    return normalized or None


def nationality_name(code: str | None) -> str | None:
    """Nationality/demonym for a country code (``IND`` -> ``Indian``)."""
    country = lookup(code)
    if country:
        return country.demonym
    normalized = normalize_code(code)
    return normalized or None


def country_for_name(value: str | None) -> Country | None:
    """Reverse lookup by country name or demonym (case-insensitive)."""
    if not value:
        return None
    needle = re.sub(r"[^a-z]", "", value.lower())
    if not needle:
        return None
    for country in COUNTRIES.values():
        for candidate in (country.name, country.nationality,
                          country.code3.lower()):
            if needle == re.sub(r"[^a-z]", "", candidate.lower()):
                return country
    return None


def document_type(document_code: str | None) -> str | None:
    """Human-readable document type for an MRZ document code."""
    if not document_code:
        return None
    code = re.sub(r"[^A-Z]", "", document_code.upper())
    for key in (code, code[:2], code[:1]):
        if key in DOCUMENT_TYPES:
            return DOCUMENT_TYPES[key]
    return None


def validate_passport_number(country_code: str | None,
                             number: str | None) -> bool | None:
    """Check a passport number against the country's known format.

    ``True`` / ``False`` when the country has a known pattern, ``None`` when
    the format is unknown (callers must treat ``None`` as "not validated").
    """
    if not number:
        return None
    normalized = normalize_code(country_code)
    pattern = PASSPORT_NUMBER_PATTERNS.get(normalized or "")
    if not pattern:
        return None
    compact = re.sub(r"[\s<]", "", str(number).upper())
    return bool(re.fullmatch(pattern, compact))
