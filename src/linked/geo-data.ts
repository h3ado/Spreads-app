/**
 * Countries for the Geography data type, bundled with the app (lazy chunk:
 * loaded the first time Data > Geography runs, never at start-up).
 *
 * WRITTEN FROM GENERAL KNOWLEDGE, NOT DOWNLOADED: the figures are approximate,
 * roughly as of 2023 (populations rounded, nominal GDP in billions of US dollars,
 * total area in km² including inland water). They have not been checked against a
 * primary source (UN, World Bank, IMF) and should be before anyone relies on
 * them; GDP is left empty where no reasonable recent estimate was known. Every
 * entity made from this table says so in its Source and As of fields.
 *
 * One line per country:
 *   ISO2|ISO3|Name|Capital|Population|Area km²|Currency|Calling code|Continent|Official languages|GDP (bn USD)|Other names (;)
 */

export const GEO_SOURCE = 'Bundled table, approximate figures written from general knowledge (not checked against a primary source)'
export const GEO_AS_OF = '2023 (approximate)'

export const GEO_ROWS = `AF|AFG|Afghanistan|Kabul|41100000|652230|AFN|93|Asia|Pashto, Dari|17|
AL|ALB|Albania|Tirana|2760000|28748|ALL|355|Europe|Albanian|23|
DZ|DZA|Algeria|Algiers|45600000|2381741|DZD|213|Africa|Arabic, Tamazight|240|
AD|AND|Andorra|Andorra la Vella|80000|468|EUR|376|Europe|Catalan|3.7|
AO|AGO|Angola|Luanda|36700000|1246700|AOA|244|Africa|Portuguese|85|
AG|ATG|Antigua and Barbuda|St. John's|94000|442|XCD|1268|North America|English|2|Antigua
AR|ARG|Argentina|Buenos Aires|46000000|2780400|ARS|54|South America|Spanish|640|
AM|ARM|Armenia|Yerevan|2780000|29743|AMD|374|Asia|Armenian|24|
AU|AUS|Australia|Canberra|26600000|7692024|AUD|61|Oceania|English|1720|
AT|AUT|Austria|Vienna|9100000|83879|EUR|43|Europe|German|516|
AZ|AZE|Azerbaijan|Baku|10100000|86600|AZN|994|Asia|Azerbaijani|73|
BS|BHS|Bahamas|Nassau|410000|13943|BSD|1242|North America|English|14|The Bahamas
BH|BHR|Bahrain|Manama|1570000|785|BHD|973|Asia|Arabic|44|
BD|BGD|Bangladesh|Dhaka|173000000|148460|BDT|880|Asia|Bengali|437|
BB|BRB|Barbados|Bridgetown|282000|430|BBD|1246|North America|English|6.4|
BY|BLR|Belarus|Minsk|9200000|207600|BYN|375|Europe|Belarusian, Russian|72|
BE|BEL|Belgium|Brussels|11800000|30528|EUR|32|Europe|Dutch, French, German|632|
BZ|BLZ|Belize|Belmopan|410000|22966|BZD|501|North America|English|3.3|
BJ|BEN|Benin|Porto-Novo|13700000|114763|XOF|229|Africa|French|20|
BT|BTN|Bhutan|Thimphu|780000|38394|BTN|975|Asia|Dzongkha|2.9|
BO|BOL|Bolivia|Sucre|12400000|1098581|BOB|591|South America|Spanish, Quechua, Aymara, Guaraní|46|
BA|BIH|Bosnia and Herzegovina|Sarajevo|3200000|51197|BAM|387|Europe|Bosnian, Croatian, Serbian|27|Bosnia
BW|BWA|Botswana|Gaborone|2680000|581730|BWP|267|Africa|English, Setswana|19|
BR|BRA|Brazil|Brasília|216000000|8515767|BRL|55|South America|Portuguese|2170|Brasil
BN|BRN|Brunei|Bandar Seri Begawan|450000|5765|BND|673|Asia|Malay|15|Brunei Darussalam
BG|BGR|Bulgaria|Sofia|6450000|110879|EUR|359|Europe|Bulgarian|102|
BF|BFA|Burkina Faso|Ouagadougou|23300000|274200|XOF|226|Africa|French|20|
BI|BDI|Burundi|Gitega|13200000|27834|BIF|257|Africa|Kirundi, French, English|2.6|
CV|CPV|Cabo Verde|Praia|600000|4033|CVE|238|Africa|Portuguese|2.6|Cape Verde
KH|KHM|Cambodia|Phnom Penh|16900000|181035|KHR|855|Asia|Khmer|31|
CM|CMR|Cameroon|Yaoundé|28600000|475442|XAF|237|Africa|French, English|48|
CA|CAN|Canada|Ottawa|40000000|9984670|CAD|1|North America|English, French|2140|
CF|CAF|Central African Republic|Bangui|5700000|622984|XAF|236|Africa|French, Sango|2.6|CAR
TD|TCD|Chad|N'Djamena|18300000|1284000|XAF|235|Africa|French, Arabic|13|
CL|CHL|Chile|Santiago|19600000|756102|CLP|56|South America|Spanish|335|
CN|CHN|China|Beijing|1410000000|9596961|CNY|86|Asia|Standard Chinese|17800|People's Republic of China;PRC
CO|COL|Colombia|Bogotá|52100000|1141748|COP|57|South America|Spanish|364|
KM|COM|Comoros|Moroni|850000|2235|KMF|269|Africa|Comorian, Arabic, French|1.3|
CG|COG|Republic of the Congo|Brazzaville|6100000|342000|XAF|242|Africa|French|15|Congo;Congo-Brazzaville
CD|COD|Democratic Republic of the Congo|Kinshasa|102000000|2344858|CDF|243|Africa|French|66|DRC;DR Congo;Congo-Kinshasa
CR|CRI|Costa Rica|San José|5200000|51100|CRC|506|North America|Spanish|86|
CI|CIV|Côte d'Ivoire|Yamoussoukro|28900000|322463|XOF|225|Africa|French|79|Ivory Coast;Cote d'Ivoire
HR|HRV|Croatia|Zagreb|3850000|56594|EUR|385|Europe|Croatian|82|
CU|CUB|Cuba|Havana|11000000|109884|CUP|53|North America|Spanish||
CY|CYP|Cyprus|Nicosia|1260000|9251|EUR|357|Europe|Greek, Turkish|32|
CZ|CZE|Czechia|Prague|10900000|78867|CZK|420|Europe|Czech|330|Czech Republic
DK|DNK|Denmark|Copenhagen|5950000|42933|DKK|45|Europe|Danish|404|
DJ|DJI|Djibouti|Djibouti|1140000|23200|DJF|253|Africa|French, Arabic|3.9|
DM|DMA|Dominica|Roseau|73000|751|XCD|1767|North America|English|0.65|
DO|DOM|Dominican Republic|Santo Domingo|11300000|48671|DOP|1809|North America|Spanish|121|
EC|ECU|Ecuador|Quito|18000000|276841|USD|593|South America|Spanish|119|
EG|EGY|Egypt|Cairo|112700000|1002450|EGP|20|Africa|Arabic|396|
SV|SLV|El Salvador|San Salvador|6360000|21041|USD|503|North America|Spanish|34|
GQ|GNQ|Equatorial Guinea|Malabo|1710000|28051|XAF|240|Africa|Spanish, French, Portuguese|12|
ER|ERI|Eritrea|Asmara|3750000|117600|ERN|291|Africa|Tigrinya, Arabic, English||
EE|EST|Estonia|Tallinn|1370000|45228|EUR|372|Europe|Estonian|41|
SZ|SWZ|Eswatini|Mbabane|1210000|17364|SZL|268|Africa|English, Swazi|4.6|Swaziland
ET|ETH|Ethiopia|Addis Ababa|126500000|1104300|ETB|251|Africa|Amharic, Oromo, Tigrinya, Somali, Afar|160|
FJ|FJI|Fiji|Suva|930000|18274|FJD|679|Oceania|English, Fijian, Fiji Hindi|5.4|
FI|FIN|Finland|Helsinki|5580000|338424|EUR|358|Europe|Finnish, Swedish|300|
FR|FRA|France|Paris|68200000|643801|EUR|33|Europe|French|3030|French Republic
GA|GAB|Gabon|Libreville|2440000|267668|XAF|241|Africa|French|19|
GM|GMB|Gambia|Banjul|2770000|10689|GMD|220|Africa|English|2.3|The Gambia
GE|GEO|Georgia|Tbilisi|3700000|69700|GEL|995|Asia|Georgian|30|
DE|DEU|Germany|Berlin|84500000|357588|EUR|49|Europe|German|4460|Deutschland
GH|GHA|Ghana|Accra|34100000|238533|GHS|233|Africa|English|76|
GR|GRC|Greece|Athens|10400000|131957|EUR|30|Europe|Greek|243|Hellas
GD|GRD|Grenada|St. George's|126000|344|XCD|1473|North America|English|1.3|
GT|GTM|Guatemala|Guatemala City|18100000|108889|GTQ|502|North America|Spanish|104|
GN|GIN|Guinea|Conakry|14200000|245857|GNF|224|Africa|French|23|
GW|GNB|Guinea-Bissau|Bissau|2150000|36125|XOF|245|Africa|Portuguese|2|
GY|GUY|Guyana|Georgetown|810000|214969|GYD|592|South America|English|17|
HT|HTI|Haiti|Port-au-Prince|11700000|27750|HTG|509|North America|French, Haitian Creole|20|
HN|HND|Honduras|Tegucigalpa|10600000|112492|HNL|504|North America|Spanish|34|
HU|HUN|Hungary|Budapest|9600000|93028|HUF|36|Europe|Hungarian|212|
IS|ISL|Iceland|Reykjavík|390000|103000|ISK|354|Europe|Icelandic|31|
IN|IND|India|New Delhi|1430000000|3287263|INR|91|Asia|Hindi, English|3550|Bharat
ID|IDN|Indonesia|Jakarta|278000000|1904569|IDR|62|Asia|Indonesian|1370|
IR|IRN|Iran|Tehran|89200000|1648195|IRR|98|Asia|Persian|400|Persia
IQ|IRQ|Iraq|Baghdad|45500000|438317|IQD|964|Asia|Arabic, Kurdish|250|
IE|IRL|Ireland|Dublin|5260000|70273|EUR|353|Europe|Irish, English|545|Eire;Republic of Ireland
IL|ISR|Israel|Jerusalem|9800000|22072|ILS|972|Asia|Hebrew|510|
IT|ITA|Italy|Rome|58900000|301340|EUR|39|Europe|Italian|2250|Italia
JM|JAM|Jamaica|Kingston|2830000|10991|JMD|1876|North America|English|19|
JP|JPN|Japan|Tokyo|124500000|377975|JPY|81|Asia|Japanese|4210|Nippon
JO|JOR|Jordan|Amman|11300000|89342|JOD|962|Asia|Arabic|51|
KZ|KAZ|Kazakhstan|Astana|20000000|2724900|KZT|7|Asia|Kazakh, Russian|262|
KE|KEN|Kenya|Nairobi|55100000|580367|KES|254|Africa|English, Swahili|108|
KI|KIR|Kiribati|Tarawa|133000|811|AUD|686|Oceania|English, Gilbertese|0.28|
KP|PRK|North Korea|Pyongyang|26200000|120538|KPW|850|Asia|Korean||DPRK;Democratic People's Republic of Korea
KR|KOR|South Korea|Seoul|51700000|100210|KRW|82|Asia|Korean|1710|Korea;Republic of Korea;ROK
XK|XKX|Kosovo|Pristina|1760000|10887|EUR|383|Europe|Albanian, Serbian|10|
KW|KWT|Kuwait|Kuwait City|4310000|17818|KWD|965|Asia|Arabic|162|
KG|KGZ|Kyrgyzstan|Bishkek|7000000|199951|KGS|996|Asia|Kyrgyz, Russian|14|Kyrgyz Republic
LA|LAO|Laos|Vientiane|7600000|236800|LAK|856|Asia|Lao|15|Lao PDR
LV|LVA|Latvia|Riga|1880000|64589|EUR|371|Europe|Latvian|43|
LB|LBN|Lebanon|Beirut|5350000|10452|LBP|961|Asia|Arabic|18|
LS|LSO|Lesotho|Maseru|2310000|30355|LSL|266|Africa|Sesotho, English|2.1|
LR|LBR|Liberia|Monrovia|5420000|111369|LRD|231|Africa|English|4.3|
LY|LBY|Libya|Tripoli|6900000|1759540|LYD|218|Africa|Arabic|50|
LI|LIE|Liechtenstein|Vaduz|39600|160|CHF|423|Europe|German|7.4|
LT|LTU|Lithuania|Vilnius|2860000|65300|EUR|370|Europe|Lithuanian|77|
LU|LUX|Luxembourg|Luxembourg|660000|2586|EUR|352|Europe|Luxembourgish, French, German|86|
MG|MDG|Madagascar|Antananarivo|30300000|587041|MGA|261|Africa|Malagasy, French|16|
MW|MWI|Malawi|Lilongwe|20900000|118484|MWK|265|Africa|English, Chichewa|13|
MY|MYS|Malaysia|Kuala Lumpur|34300000|330803|MYR|60|Asia|Malay|400|
MV|MDV|Maldives|Malé|520000|298|MVR|960|Asia|Dhivehi|6.6|
ML|MLI|Mali|Bamako|23300000|1240192|XOF|223|Africa|Bambara and twelve other national languages|21|
MT|MLT|Malta|Valletta|540000|316|EUR|356|Europe|Maltese, English|20|
MH|MHL|Marshall Islands|Majuro|42000|181|USD|692|Oceania|Marshallese, English|0.28|
MR|MRT|Mauritania|Nouakchott|4860000|1030700|MRU|222|Africa|Arabic|10|
MU|MUS|Mauritius|Port Louis|1260000|2040|MUR|230|Africa|English, French|14|
MX|MEX|Mexico|Mexico City|128500000|1964375|MXN|52|North America|Spanish|1790|México
FM|FSM|Micronesia|Palikir|115000|702|USD|691|Oceania|English|0.46|Federated States of Micronesia
MD|MDA|Moldova|Chișinău|2500000|33846|MDL|373|Europe|Romanian|17|
MC|MCO|Monaco|Monaco|38000|2.02|EUR|377|Europe|French|9|
MN|MNG|Mongolia|Ulaanbaatar|3450000|1564116|MNT|976|Asia|Mongolian|20|
ME|MNE|Montenegro|Podgorica|620000|13812|EUR|382|Europe|Montenegrin|7.4|
MA|MAR|Morocco|Rabat|37800000|446550|MAD|212|Africa|Arabic, Tamazight|141|
MZ|MOZ|Mozambique|Maputo|33900000|801590|MZN|258|Africa|Portuguese|21|
MM|MMR|Myanmar|Naypyidaw|54600000|676578|MMK|95|Asia|Burmese|66|Burma
NA|NAM|Namibia|Windhoek|2600000|825615|NAD|264|Africa|English|12|
NR|NRU|Nauru|Yaren|12700|21|AUD|674|Oceania|Nauruan, English|0.15|
NP|NPL|Nepal|Kathmandu|30900000|147181|NPR|977|Asia|Nepali|41|
NL|NLD|Netherlands|Amsterdam|17900000|41850|EUR|31|Europe|Dutch|1120|Holland;The Netherlands
NZ|NZL|New Zealand|Wellington|5200000|268021|NZD|64|Oceania|English, Māori, NZ Sign Language|253|Aotearoa
NI|NIC|Nicaragua|Managua|6900000|130373|NIO|505|North America|Spanish|17.8|
NE|NER|Niger|Niamey|27200000|1267000|XOF|227|Africa|Hausa and other national languages|17|
NG|NGA|Nigeria|Abuja|223800000|923768|NGN|234|Africa|English|363|
MK|MKD|North Macedonia|Skopje|1830000|25713|MKD|389|Europe|Macedonian, Albanian|15|Macedonia
NO|NOR|Norway|Oslo|5520000|385207|NOK|47|Europe|Norwegian, Sámi|485|Norge
OM|OMN|Oman|Muscat|4640000|309500|OMR|968|Asia|Arabic|108|
PK|PAK|Pakistan|Islamabad|240500000|881913|PKR|92|Asia|Urdu, English|338|
PW|PLW|Palau|Ngerulmud|18000|459|USD|680|Oceania|Palauan, English|0.27|
PS|PSE|Palestine|Ramallah|5400000|6020|ILS|970|Asia|Arabic|17|State of Palestine
PA|PAN|Panama|Panama City|4470000|75417|PAB|507|North America|Spanish|83|
PG|PNG|Papua New Guinea|Port Moresby|10300000|462840|PGK|675|Oceania|English, Tok Pisin, Hiri Motu|31|
PY|PRY|Paraguay|Asunción|6860000|406752|PYG|595|South America|Spanish, Guaraní|43|
PE|PER|Peru|Lima|34400000|1285216|PEN|51|South America|Spanish, Quechua, Aymara|268|
PH|PHL|Philippines|Manila|117300000|300000|PHP|63|Asia|Filipino, English|437|
PL|POL|Poland|Warsaw|36700000|312696|PLN|48|Europe|Polish|811|Polska
PT|PRT|Portugal|Lisbon|10500000|92212|EUR|351|Europe|Portuguese|287|
QA|QAT|Qatar|Doha|2720000|11586|QAR|974|Asia|Arabic|213|
RO|ROU|Romania|Bucharest|19000000|238397|RON|40|Europe|Romanian|351|
RU|RUS|Russia|Moscow|144400000|17098246|RUB|7|Europe|Russian|2020|Russian Federation
RW|RWA|Rwanda|Kigali|14100000|26338|RWF|250|Africa|Kinyarwanda, French, English, Swahili|14|
KN|KNA|Saint Kitts and Nevis|Basseterre|47000|261|XCD|1869|North America|English|1.1|St Kitts and Nevis
LC|LCA|Saint Lucia|Castries|180000|617|XCD|1758|North America|English|2.5|St Lucia
VC|VCT|Saint Vincent and the Grenadines|Kingstown|104000|389|XCD|1784|North America|English|1.1|St Vincent and the Grenadines
WS|WSM|Samoa|Apia|225000|2842|WST|685|Oceania|Samoan, English|0.94|
SM|SMR|San Marino|San Marino|33600|61|EUR|378|Europe|Italian|1.9|
ST|STP|São Tomé and Príncipe|São Tomé|230000|964|STN|239|Africa|Portuguese|0.68|Sao Tome and Principe
SA|SAU|Saudi Arabia|Riyadh|36900000|2149690|SAR|966|Asia|Arabic|1070|
SN|SEN|Senegal|Dakar|17800000|196722|XOF|221|Africa|French|31|
RS|SRB|Serbia|Belgrade|6620000|77474|RSD|381|Europe|Serbian|75|
SC|SYC|Seychelles|Victoria|120000|459|SCR|248|Africa|Seychellois Creole, English, French|2.1|
SL|SLE|Sierra Leone|Freetown|8800000|71740|SLE|232|Africa|English|3.8|
SG|SGP|Singapore|Singapore|5920000|728|SGD|65|Asia|English, Malay, Mandarin, Tamil|501|
SK|SVK|Slovakia|Bratislava|5430000|49035|EUR|421|Europe|Slovak|133|Slovak Republic
SI|SVN|Slovenia|Ljubljana|2120000|20273|EUR|386|Europe|Slovene|69|
SB|SLB|Solomon Islands|Honiara|740000|28896|SBD|677|Oceania|English|1.6|
SO|SOM|Somalia|Mogadishu|18100000|637657|SOS|252|Africa|Somali, Arabic|11|
ZA|ZAF|South Africa|Pretoria|60400000|1221037|ZAR|27|Africa|Zulu, Xhosa, Afrikaans, English and eight others|377|
SS|SSD|South Sudan|Juba|11100000|619745|SSP|211|Africa|English||
ES|ESP|Spain|Madrid|48400000|505990|EUR|34|Europe|Spanish|1580|España
LK|LKA|Sri Lanka|Sri Jayawardenepura Kotte|22000000|65610|LKR|94|Asia|Sinhala, Tamil|84|Ceylon
SD|SDN|Sudan|Khartoum|48100000|1861484|SDG|249|Africa|Arabic, English||
SR|SUR|Suriname|Paramaribo|620000|163820|SRD|597|South America|Dutch|3.6|
SE|SWE|Sweden|Stockholm|10500000|450295|SEK|46|Europe|Swedish|593|Sverige
CH|CHE|Switzerland|Bern|8800000|41285|CHF|41|Europe|German, French, Italian, Romansh|885|Schweiz;Suisse
SY|SYR|Syria|Damascus|23200000|185180|SYP|963|Asia|Arabic||Syrian Arab Republic
TW|TWN|Taiwan|Taipei|23400000|36193|TWD|886|Asia|Mandarin Chinese|755|
TJ|TJK|Tajikistan|Dushanbe|10100000|143100|TJS|992|Asia|Tajik|12|
TZ|TZA|Tanzania|Dodoma|67400000|947303|TZS|255|Africa|Swahili, English|79|
TH|THA|Thailand|Bangkok|71800000|513120|THB|66|Asia|Thai|515|Siam
TL|TLS|Timor-Leste|Dili|1360000|14874|USD|670|Asia|Tetum, Portuguese|2.2|East Timor
TG|TGO|Togo|Lomé|9050000|56785|XOF|228|Africa|French|9.2|
TO|TON|Tonga|Nukuʻalofa|107000|747|TOP|676|Oceania|Tongan, English|0.5|
TT|TTO|Trinidad and Tobago|Port of Spain|1530000|5128|TTD|1868|North America|English|28|Trinidad
TN|TUN|Tunisia|Tunis|12500000|163610|TND|216|Africa|Arabic|48|
TR|TUR|Türkiye|Ankara|85300000|783562|TRY|90|Asia|Turkish|1110|Turkey;Turkiye
TM|TKM|Turkmenistan|Ashgabat|6500000|488100|TMT|993|Asia|Turkmen||
TV|TUV|Tuvalu|Funafuti|11300|26|AUD|688|Oceania|Tuvaluan, English|0.06|
UG|UGA|Uganda|Kampala|48600000|241550|UGX|256|Africa|English, Swahili|49|
UA|UKR|Ukraine|Kyiv|37000000|603550|UAH|380|Europe|Ukrainian|179|Kiev
AE|ARE|United Arab Emirates|Abu Dhabi|9500000|83600|AED|971|Asia|Arabic|504|UAE;Emirates
GB|GBR|United Kingdom|London|68300000|242495|GBP|44|Europe|English|3340|UK;U.K.;Great Britain;Britain;United Kingdom of Great Britain and Northern Ireland
US|USA|United States|Washington, D.C.|334900000|9833520|USD|1|North America|English|27360|USA;U.S.A.;U.S.;US;United States of America;America
UY|URY|Uruguay|Montevideo|3420000|176215|UYU|598|South America|Spanish|77|
UZ|UZB|Uzbekistan|Tashkent|36400000|448978|UZS|998|Asia|Uzbek|90|
VU|VUT|Vanuatu|Port Vila|330000|12189|VUV|678|Oceania|Bislama, English, French|1.1|
VA|VAT|Vatican City|Vatican City|800|0.49|EUR|379|Europe|Italian, Latin||Holy See;Vatican
VE|VEN|Venezuela|Caracas|28300000|916445|VES|58|South America|Spanish||
VN|VNM|Vietnam|Hanoi|98900000|331212|VND|84|Asia|Vietnamese|430|Viet Nam
YE|YEM|Yemen|Sanaa|34400000|527968|YER|967|Asia|Arabic||
ZM|ZMB|Zambia|Lusaka|20600000|752612|ZMW|260|Africa|English|28|
ZW|ZWE|Zimbabwe|Harare|16700000|390757|ZWG|263|Africa|English, Shona, Ndebele and thirteen others|35|
HK|HKG|Hong Kong|Hong Kong|7500000|1110|HKD|852|Asia|Chinese, English|382|Hong Kong SAR
PR|PRI|Puerto Rico|San Juan|3200000|9104|USD|1787|North America|Spanish, English|117|
GL|GRL|Greenland|Nuuk|56600|2166086|DKK|299|North America|Greenlandic|3.2|Kalaallit Nunaat`
