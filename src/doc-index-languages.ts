/**
 * How the languages of Word sort the letters of an index: measured with Word 16
 * for its 259 languages, with 1226 letters and 1460 pairs of letters each.
 *
 * @module doc-index-languages
 */

/** Letters in the order most languages share. Letters of a group only differ when the rest of the entries is the same. */
export const COMMON_ORDER = 
		'aáàâäǎăāãåąấầắằẫẵảẩẳạậặ b cćċĉčç dďđð eéèėêëěĕēẽęếềễẻểẹệə f gġĝǧğģ hĥħ iıíìİîïǐĭīĩįỉị jĵ kĸķ lĺŀľļł m nńňñņŉ ŋ № oóòôöǒŏōõǫőốồøỗỏơổọớờỡộởợ p q rŕřŗ sśŝšşș ſ tťţț ŧ ' +
		'uúùûüǔŭūũůųűǘǜǚǖủưụứừữửự v wŵ x yýỳŷÿỹỷỵ zźżž αά β γ δ εέ ζ ηή θ ιίϊΐ κ λ μ ν ξ οό π ρ σ τ υύϋΰ φ χ ψ ωώ а б в гѓғ ґ д ђ еѐё ә є ж з ѕ иѝй ії ј кќ қ л љ м н ң һ њ о ө п р ' +
		'с т ћ уў ү ұ ф х ҳ ц ч џ ш щ ъ ы ь э ю я ա բ գ դ ե զ է ը թ ժ ի լ խ ծ կ հ ձ ղ ճ մ յ ն շ ո չ պ ջ ռ ս վ տ ր ց ւ փ ք օ ֆ ა ბ გ დ ე ვ ზ თ ი კ ლ მ ნ ო პ ჟ რ ს ტ უ ფ ქ ღ ყ შ ჩ ც ' +
		'ძ წ ჭ ხ ჯ ჰ ァぁアあ ィぃイい ゥぅウうヴ ェぇエえ ォぉオお ヵカかガが キきギぎ クくグぐ ヶケけゲげ コこゴご サさザざ シしジじ スすズず セせゼぜ ソそゾぞ タたダだ チちヂぢ ッっツつヅづ テてデで トとドど ナな ニに ヌぬ ネね ノの ハはバばパぱ ヒひビびピぴ フふブぶプぷ ヘへベべペぺ ホほボぼポぽ マま ' +
		'ミみ ムむ メめ モも ャゃヤや ュゅユゆ ョょヨよ ラら リり ルる レれ ロろ ヮゎワわ ヰゐ ヱゑ ヲを ンん א ב ג ד ה ו ז ח ט י ךכ ל םמ ןנ ס ע ףפ ץצ ק ר ש ת ء اإأآ ب پ ة ت ٹ ث ج چ ح خ د ڈ ذ ر ڑ ز ژ س ش ص ض ط ظ ع غ ف ق ك ' +
		'ک گ ل م ںن هہھ وؤ ى يےیئ ە';

/**
 * What a language changes in it, by its Windows code or the primary part of that. `a<å` is a group of its own
 * behind that of a, `o>ő` puts letters behind another one of a group. Letters in brackets count as one.
 */
export const LANGUAGE_ORDERS: Readonly<Record<number, string>> = {
	2: 'і<й',
	5: 'a>ä c>ċ c<č e>ėë h<(ch) ı>ï l>ŀ o>ö r<ř ſ<š u>ü y>ÿ z>ż z<ž',
	6: 'q>ĸ ỹ>ű ỵ>ü z<æä æ<øöő ø<å(aa)',
	10: 'n<ñ',
	11: 'ỹ>ű ỵ>ü z<å å<ä ä<öőø',
	14: 'c<(cs) d<(dz) (dz)<(dzs) g<(gy) l<(ly) ŋ<(ny) o<öő ſ<(sz) t<(ty) u<üű z<(zs)',
	15: 'a<á d<ð e<é i<í o<ó u<ú y<ý z<þ þ<æ æ<öø',
	20: 'ỹ>ű ỵ>ü z<æä æ<øöő ø<å(aa)',
	21: 'a<ą c<ć e<ę l<ł n<ń o<ó ſ<ś z<ź ź<ż',
	23: 'z<à à<è è<ì ì<ò ò<ù ù<á á<é é<í í<ó ó<ú ú<â â<ê ê<î î<ô ô<û û<ä ä<ö ö<ü',
	24: 'a<ă ă<â i<î ſ<șş ^ŧ>ţț',
	25: 'і<й',
	26: 'a>ǎă c<č č<ć d<(dž) (dž)<đ e>ěĕ g>ǧğ i>ǐ ı>ĭ l>ľ l<(lj) n>ň n<(nj) o>ǒŏ r>ř ſ<š u>ǔŭ z<ž',
	27: 'a<ä c>ċ c<č e>ėë h<(ch) ı>ï l>ŀ o>ö o<ô r<ř ſ<š u>ü y>ÿ z>ż z<ž',
	28: 'c<ç d<(dh) e<ë g<(gj) l<(ll) n<(nj) r<(rr) ſ<(sh) t<(th) (th)<þ x<(xh) (xh)<ýỳŷÿỹỷỵ z<(zh)',
	29: 'ỹ>ű ỵ>ü z<å å<ä ä<öőø',
	31: 'c<ç g<ğ h<ı o<ö ſ<ş u<ü',
	32: 'ا<آ ه<ة ة<ء',
	34: 'і<ї ї<й щ<ь',
	36: 'c<č č<ć d<đ ſ<š š<ś z<ž ž<ź',
	37: 's>ſ s<š š<zźż z<ž v>w v<õ õ<ä ä<öŵ ö<ü',
	38: 'a<ā c<č e<ē g<ģ i<y y<ī k<ķ l<ļ ŋ<ņ o<ō r<ŗ s<š u<ū x<ýỳŷÿỹỷỵ z<ž',
	39: 'c<č ể>ė ị>y ſ<š x<ýỳŷÿỹỷỵ z<ž',
	40: 'і<й',
	41: 'ا<آ ق<ک ں<و ه<ؤ ؤ<ی',
	42: 
		'a>àảã á>ạ a<ăằẳẵắặ ă<âầẩẫấậ c<(ch) d<đ e>èẻẽ é>ẹ e<êềểễếệ g<(gi) ı>ìỉĩ í>ị i<î k<(kh) n<(ng) (ng)<(nh) o>òỏõ ó>ọ o<ôồổỗốộ ô<ơờởỡớợ p<(ph) q<(qu) t<(th) (th)<þ þ<(tr) ' +
		'u>ùủũ ú>ụ u<ưừửữứự ư<û y>ỳỷỹ ý>ỵ',
	44: 'c<ç e<ə g<ğ h<x x<ı k<q o<ö ſ<ş u<ü қ<ы ұ<һ',
	47: 'ђ<ѓ ћ<ќ',
	58: 'b<ċ f<ġ g<(għ) h<ħ y<ż',
	59: 'a<áâ c<č d<đ g<ǧğ ŋ>ńñ o<õ s<š z<ž ž<æ æ<ø ø<å å<ä ä<ö є<ё ѕ<һ',
	63: 'а<ә ґ<ғ є<ё и<й й<ї у<ұ ҳ<һ ы<і',
	64: 'і<й',
	66: 'e<ä j<ž ŋ<ň o<ö s<ş u<ü y<ý',
	68: 'а<ә і<й т<ү ҳ<һ',
	80: 'і<й',
	82: 'c<(ch) d<(dd) f<(ff) g<(ng) l<(ll) p<(ph) r<(rh) t<(th) (th)<þ',
	89: 'ه<ء',
	95: 'c<č g<ǧ r<v',
	98: 'ĭ>y x<ýỳŷÿỹỷỵ',
	99: 'ا<آ ق<ک ں<ہھ ہ<وؤ ه<ي ى<ےیئ',
	109: 'г<ғ і<й ҳ<һ э<ә',
	111: 'q>ĸ ỹ>ű ỵ>ü z<æä æ<øöő ø<å(aa)',
	117: 'ā>ä a<ćċĉčç ć<ďđð ĕ>ë e<iīï i<ġĝǧğģ ġ<oöō o<uüū h<ıíìîǐĭĩįỉị ı<ĵ ŋ<óòôǒŏõǫőốồøỗỏơổọớờỡộởợ p<w w<b b<c c<d d<f f<g g<j ŧ<úùûǔŭũůųűǘǜǚǖủưụứừữửự v<ŵ',
	122: 'c<(ch) l<(ll) ŋ<(ng) (ng)<ñ t<(tr) u<ü',
	124: 'é>ė',
	126: 'c<(ch) (ch)<(c\'h)',
	128: 'c<(ch) e<é g<(gh) ŋ<(nh) o<ö ſ<(sh) ا<ەه ں<ہھ',
	129: 'á>āä é>ēë í>īï ŋ<(ng) ó>ōö ú>ūü w<(wh)',
	133: 'ґ<ђ е<ё і<й с<һ',
	134: 'n<ñ',
	140: 'ا<آ ق<ک ں<ہھ ہ<وؤ ه<ي ى<ےیئ',
	1034: 'c<(ch) l<(ll) n<ñ',
	1070: 'c<č e<ě h<(ch) k<ł s<š t<ć z<ž',
	1083: 'a<áâ c<č d<đ g<ǧğ ŋ>ńñ o<õ s<š z<ž ž<æ æ<ä ä<ø ø<öő ö<å є<ё ѕ<һ',
	2052: '^ך>כ ^ם>מ ^ן>נ ^ץ>צ',
	2115: 'і<й',
	2118: 'ه<ء',
	4100: '^ך>כ ^ם>מ ^ן>נ ^ץ>צ',
	4155: 'a<áâ c<č d<đ g<ǧğ ŋ>ńñ o<õ s<š z<ž ž<æ æ<ä ä<ø ø<öő ö<å є<ё ѕ<һ',
	6203: 'a<áâ c<č d<đ g<ǧğ ŋ>ńñ o<õ s<š z<ž ž<æ æ<ä ä<ø ø<öő ö<å є<ё ѕ<һ',
};

/** Windows codes of the languages with their tags. */
export const LANGUAGE_TAGS = 
		'1024=und 1025=ar-SA 1026=bg-BG 1027=ca-ES 1028=zh-TW 2052=zh-CN 4100=zh-SG 1029=cs-CZ 1030=da-DK 1031=de-DE 1032=el-GR 1033=en-US 1034=es-ES 1035=fi-FI 1036=fr-FR 1037=he-IL 1038=hu-HU ' +
		'1039=is-IS 1040=it-IT 1041=ja-JP 1042=ko-KR 1043=nl-NL 1044=nb-NO 1045=pl-PL 1046=pt-BR 1047=rm-CH 1048=ro-RO 1049=ru-RU 1050=hr-HR 1051=sk-SK 1052=sq-AL 1053=sv-SE ' +
		'1054=th-TH 1055=tr-TR 1056=ur-PK 1057=id-ID 1058=uk-UA 1059=be-BY 1060=sl-SI 1061=et-EE 1062=lv-LV 1063=lt-LT 1064=tg-Cyrl-TJ 1065=fa-IR 1066=vi-VN 1067=hy-AM ' +
		'1068=az-Latn-AZ 1069=eu-ES 1070=hsb-DE 1071=mk-MK 1072=st-ZA 1073=ts-ZA 1074=tn-ZA 1075=ve-ZA 1076=xh-ZA 1077=zu-ZA 1078=af-ZA 1079=ka-GE 1080=fo-FO 1081=hi-IN 1082=mt-MT ' +
		'1083=se-NO 1085=yi-001 1086=ms-MY 1087=kk-KZ 1088=ky-KG 1089=sw-KE 1090=tk-TM 1091=uz-Latn-UZ 1092=tt-RU 1093=bn-IN 1094=pa-IN 1095=gu-IN 1096=or-IN 1097=ta-IN 1098=te-IN ' +
		'1099=kn-IN 1100=ml-IN 1101=as-IN 1102=mr-IN 1103=sa-IN 1104=mn-MN 1105=bo-CN 1106=cy-GB 1107=km-KH 1108=lo-LA 1109=my-MM 1110=gl-ES 1111=kok-IN 1112=mni-IN ' +
		'1113=sd-Deva-IN 1114=syr-SY 1115=si-LK 1116=chr-Cher-US 1117=iu-Cans-CA 1118=am-ET 1119=tzm-Arab-MA 1120=ks-Arab 1121=ne-NP 1122=fy-NL 1123=ps-AF 1124=fil-PH 1125=dv-MV ' +
		'1126=bin-NG 1127=ff-Latn-NG 1128=ha-Latn-NG 1129=ibb-NG 1130=yo-NG 1131=quz-BO 1132=nso-ZA 1133=ba-RU 1134=lb-LU 1135=kl-GL 1136=ig-NG 1137=kr-Latn-NG 1138=om-ET ' +
		'1139=ti-ET 1140=gn-PY 1141=haw-US 1142=la-VA 1143=so-SO 1144=ii-CN 1145=pap-029 1146=arn-CL 1148=moh-CA 1150=br-FR 1152=ug-CN 1153=mi-NZ 1154=oc-FR 1155=co-FR 1156=gsw-FR ' +
		'1157=sah-RU 1158=quc-Latn-GT 1159=rw-RW 1160=wo-SN 1164=fa-AF 1169=gd-GB 1170=ku-Arab-IQ 2049=ar-IQ 2051=ca-ES-valencia 2055=de-CH 2057=en-GB 2058=es-MX 2060=fr-BE ' +
		'2064=it-CH 2067=nl-BE 2068=nn-NO 2070=pt-PT 2072=ro-MD 2073=ru-MD 2074=sr-Latn-CS 2077=sv-FI 2080=ur-IN 2092=az-Cyrl-AZ 2094=dsb-DE 2098=tn-BW 2107=se-SE 2108=ga-IE ' +
		'2110=ms-BN 2115=uz-Cyrl-UZ 2117=bn-BD 2118=pa-Arab-PK 2121=ta-LK 2128=mn-Mong-CN 2137=sd-Arab-PK 2141=iu-Latn-CA 2143=tzm-Latn-DZ 2144=ks-Deva-IN 2145=ne-IN ' +
		'2151=ff-Latn-SN 2155=quz-EC 2163=ti-ER 3073=ar-EG 3076=zh-HK 3079=de-AT 3081=en-AU 3082=es-ES 3084=fr-CA 3098=sr-Cyrl-CS 3131=se-FI 3152=mn-Mong-MN 3179=quz-PE ' +
		'4096=gsw-CH 4097=ar-LY 4103=de-LU 4105=en-CA 4106=es-GT 4108=fr-CH 4122=hr-BA 4155=smj-NO 4191=tzm-Tfng-MA 5121=ar-DZ 5124=zh-MO 5127=de-LI 5129=en-NZ 5130=es-CR ' +
		'5132=fr-LU 5146=bs-Latn-BA 5179=smj-SE 6145=ar-MA 6153=en-IE 6154=es-PA 6156=fr-MC 6170=sr-Latn-BA 6203=sma-NO 7169=ar-TN 7177=en-ZA 7178=es-DO 7180=fr-029 ' +
		'7194=sr-Cyrl-BA 7227=sma-SE 8193=ar-OM 8201=en-JM 8202=es-VE 8204=fr-RE 8218=bs-Cyrl-BA 8251=sms-FI 9217=ar-YE 9225=en-029 9226=es-CO 9228=fr-CD 9242=sr-Latn-RS ' +
		'9275=smn-FI 10241=ar-SY 10249=en-BZ 10250=es-PE 10252=fr-SN 10266=sr-Cyrl-RS 11265=ar-JO 11273=en-TT 11274=es-AR 11276=fr-CM 11290=sr-Latn-ME 12289=ar-LB 12297=en-ZW ' +
		'12298=es-EC 12300=fr-CI 12314=sr-Cyrl-ME 13313=ar-KW 13321=en-PH 13322=es-CL 13324=fr-ML 14337=ar-AE 14345=en-ID 14346=es-UY 14348=fr-MA 15361=ar-BH 15369=en-HK ' +
		'15370=es-PY 15372=fr-HT 16385=ar-QA 16393=en-IN 16394=es-BO 17417=en-MY 17418=es-SV 18441=en-SG 18442=es-HN 19466=es-NI 20490=es-PR 21514=es-US 22538=es-419';
