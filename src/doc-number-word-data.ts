/**
 * Words Word 16 writes for numbers in the languages other than English, with
 * its spelling, spaces and mistakes. Taken from its results of fields with
 * `\* CardText` and `\* OrdText`; see `doc-number-words.ts` for the form.
 *
 * @module doc-number-word-data
 */

/** By primary language: lists of words, two-digit numbers, then the parts of cardinals and of ordinals. 0x41a is Cyrillic. */
export const NUMBER_WORDS: Readonly<Record<number, readonly [lists: string, pairs: string, cardinal: string, ordinal: string]>> = {
	// Bulgarian
	0x02: [
		'един|два|три|четири|пет|шест|седем|осем|девет|десет|единадесет|дванадесет|тринадесет|четиринадесет|петнадесет|шестнадесет|седемнадесет|осемнадесет|деветнадесет/двадесет|тридесет|четиридесет|петдесет|шестдесет|седемдесет|осемдесет|деветдесет/=1;;; и /=0;;;/=0;1;;т;0~и един;1~и два;2~и три;3~и четири;4~и пет;5~и шест;6~и седем;7~и осем;8~и девет;9~и десет/=1;;и ;/=0;;;стотини;0~стои;1~двестаи;2~тристаи/=6;1;; /=4;;;;9~десет/=0;;; хиляди;0~хиляда;1~две хиляди/=1;;; хиляди/=9;;;/=6;1;;хиляди/=9;;; /=10;;; /=9;;; /=12;;; /=0;;;ият;0~първият;1~вторият;2~третият;3~четвъртият;6~седмият;7~осмият/=1;;;ият/=17;;;/=0;;;стотеният;0~стотеният;1~двестотеният/=7;;;и ;5~шестстотин  и /=9;1;;ният;0~една хилядният;11~дванадесетхилядният;12~тринадесетхилядният;16~седемнадесетхилядният/=10;1;;ният/=22;;;/=22;;;;0~една една хилядният/=7;;;хилядният/=7;;;и /=9;;; и ;0~една хиляди и ;11~дванадесетхиляди и ;12~тринадесетхиляди и ;16~седемнадесетхиляди и /=14;;;и /=28;;;/=28;;;;0~една една хиляди и /=27;;;хиляди и ',
		'0.1.2.3/4.5.2.3/8.1.2.3/9.10.2.11/13.14.2.15/17.18.2.19/22.23.2.24/25.23.2.24/28.29.2.30/31.29.2.30',
		'нула/0.1.6.7/2.1.6.7/3.3.12.7/4.4.16.7/0.1.6.7@h',
		'нулевят/5.5.20.21/5.5.20.21/6.7.26.27/8.9.32.27',
	],
	// Catalan
	0x03: [
		'U|Dos|Tres|Quatre|Cinc|Sis|Set|Vuit|Nou|Deu|Onze|Dotze|Tretze|Catorze|Quinze|Setze|Disset|Divuit|Dinou/Vint|Trenta|Quaranta|Cinquanta|Seixanta|Setanta|Vuitanta|Noranta/=1;;;-i-/=0;l;;/=0;l;;/=1;l;;/=2;l;;/=0;;;-cents;0~Cent/=7;;; /=7;l;;/=8;l;;/=0;;; mil;0~Mil/=1;;; mil;0~Vine mil/=1;;; y ;0~Vint/=11;l;;/=11;l;;;0~un mil/=12;l;;/=13;l;;/=8;;;mil;3~Cuatro-cents mil;5~Seis-cents mil;6~Sete-cents mil;7~Ocho-cents mil;8~Nove-cents mil/=18;3;;/=11;;; /=12;;; /=14;;; /=15;;; /=16;;; /=18;;; /Primer|Segon|Tercer|Quart|Cinquè|Sisè|Setè|Vuitè|Novè|Desè|Onzè|Dozè|Tretzè|Catorzè|Quinzè|Setzè|Dissetè|Divuitè|Dinovè/=26;l;;;0~unè;1~dosè;2~tresè/=26;l;;;0~unè;1~dosè;2~tresè/=7;2;;é;0~Cené/=29;1;;t /=29;l;;/=30;l;;/=11;;;é/=1;;; milé/=1;;;-;0~Vint-i-/=15;;;é/=15;;;é/=34;l;;/=35;l;;/=18;;;é/=34;1;; /=23;;;/=41;l;;',
		'0.1.2.3/4.5.6.3/11.12.13.14/15.16.17.14/20.21.13.22/23.24.17.22/26.1.2.27/28.5.6.27/33.34.35.36/37.38.39.36/20.41.35.42/23.43.39.42',
		'Zero/0.1.7.8/1.1.9.10/2.3.18.19/4.5.25.19',
		'Error! Number cannot be represented in specified format./6.7.29.30/7.7.31.32/8.9.40.19/10.11.25.19',
	],
	// Czech
	0x05: [
		'jedna|dva|tři|čtyři|pět|šest|sedm|osm|devět|deset|jedenáct|dvanáct|třináct|čtrnáct|patnáct|šestnáct|sedmnáct|osmnáct|devatenáct/dvacet|třicet|čtyřicet|padesát|šedesát|sedmdesát|osmdesát|devadesát/=1;;; /=0;;;/=0;;; set;0~sto;1~dvě stě;2~tři sta;3~čtyři sta/=4;;; /=0;;; tisíc;0~tisíc;1~dva tisíce;2~tři tisíce;3~čtyři tisíce/=2;;;tisíc/=6;;;;0~jedna tisíc/=6;;;;0~jedna tisíc/=0;;;stotisíc;1~dvastotisíce;2~třistotisíce;3~čtyřistotisíce/=0;;;sto/=6;;; /=7;;; /=8;;; /=9;;; /=10;;; /=0;;;ý;0~první;1~druhý;2~třetí;3~čtvrtý;4~pátý;8~devátý;9~desátý/=1;2;;átý/=18;;; /=17;;;/=0;;;istý;0~stý;1~dvoustý;2~třístý;3~čtyřstý;8~devítistý/=21;;; /=17;;; tisící;0~tisící;9~desátýtisící/=19;;;tisící;5~sedmdesátýtisící;6~osmdesátýtisící/=19;;;;5~sedmdesátý;6~osmdesátý/=17;;; tisící/=23;;;;0~první tisící/=22;;;tisící/=23;;; /=24;;; /=26;;; /=27;;; /=28;;; ',
		'0.1.2.3/6.7.2.8/9.7.2.8/12.13.2.14/15.13.2.14/17.18.19.20/23.24.25.26/27.24.25.26/29.30.25.31/32.30.25.31',
		'nula/0.0.4.5/0.0.4.5/1.2.10.11/3.4.16.11',
		'nultý/5.5.21.22/5.5.21.22/6.7.28.22/8.9.33.22',
	],
	// Danish
	0x06: [
		'og et|og to|og tre|og fire|og fem|og seks|og syv|og otte|og ni|og ti|og elleve|og tolv|og tretten|og fjorten|og femten|og seksten|og sytten|og atten|og nitten/og tyve|og tredive|og fyrre|og halvtreds|og tres|og halvfjerds|og firs|og halvfems/tyve|tredive|fyrre|halvtreds|tres|halvfjerds|firs|halvfems/=0;;;og;0~og enog/et|to|tre|fire|fem|seks|syv|otte|ni|ti|elleve|tolv|tretten|fjorten|femten|seksten|sytten|atten|nitten/=4;;;og;0~enog/=4;;; hundrede/=6;;; og /=4;;og;/=2;;og;/=5;;og;/=4;;; tusinde;0~tusinde/=2;;; tusinde/=4;;; tusinde/=5;2;; hundrede tusinde/=5;2;; hundrede /=13;;; /=12;;; /=14;;; /=0;;;de;0~og første;1~og anden;2~og tredje;3~og fjerde;4~og femte;5~og sjette;6~og syvende;7~og ottende;8~og niende;9~og tiende;10~og ellevte;11~og tolvte/=1;;;indstyvende;0~og tyvende;1~og tredivte;2~og fyrretyvende/=2;;;indstyvende;0~tyvende;1~tredivte;2~fyrretyvende/=4;;;de;0~første;1~anden;2~tredje;3~fjerde;4~femte;5~sjette;6~syvende;7~ottende;8~niende;9~tiende;10~ellevte;11~tolvte/=22;;og;/=21;;og;',
		'0.1.2.3r/4.2.2.5r/8.9.2.10r/11.12.12.5r/13.12.12.5r/16.17.17.5r/19.20.21.3r/22.21.21.5r/23.24.21.10r',
		'nul/1.1.6.7/2.1.6.7/3.4.14.15/5.5.18.15/0.1.6.7@h',
		'nulte/7.7.6.7/8.7.6.7/3.4.14.15/5.5.18.15/6.7.6.7@h',
	],
	// German
	0x07: [
		'Eins|Zwei|Drei|Vier|Fünf|Sechs|Sieben|Acht|Neun|Zehn|Elf|Zwölf|Dreizehn|Vierzehn|Fünfzehn|Sechzehn|Siebzehn|Achtzehn|Neunzehn/Zwanzig|Dreißig|Vierzig|Fünfzig|Sechzig|Siebzig|Achtzig|Neunzig/=1;l;;/=0;;;und;0~Einund/=0;l;;/=3;l;;/=0;;;hundert;0~Hundert/=5;3;;hundert/=0;;;tausend;0~Eintausend/=1;;;tausend/=9;l;;/=8;l;;/=6;;;tausend/=0;;;te;0~Erste;2~Dritte;7~Achte/=1;;;ste/=14;l;;/=13;l;;/=6;;;ste/=7;;;ste/=8;;;ste/=9;;;ste/=20;l;;/=19;l;;/=12;;;ste',
		'0.1.2.3r/4.2.2.5r/8.9.10.3r/11.10.10.5r/13.14.15.3r/16.15.15.5r/19.20.21.3r/22.21.21.5r',
		'Null/0.1.6.6/1.1.7.7/2.3.12.6/2.3.12.6',
		'Nullte/4.5.17.6/5.5.18.7/6.7.23.6/2.3.12.6',
	],
	// Greek
	0x08: [
		'ένα|δύο|τρία|τέσσερα|πέντε|έξι|επτά|οκτώ|εννέα|δέκα|ένδεκα|δώδεκα|δεκατρία|δεκατέσσερα|δεκαπέντε|δεκαέξι|δεκαεπτά|δεκαοκτώ|δεκαεννέα/είκοσι|τριάντα|σαράντα|πενήντα|εξήντα|εβδομήντα|ογδόντα|ενενήντα/=1;;; /=0;;;/=0;2;;ιακόσια;0~εκατό;3~τετρακόσια;4~πεντακόσια;5~εξακόσια;6~επτακόσια;7~οκτακόσια/=4;;; ;0~εκατόν /=0;;; χιλιάδες;0~χίλια;2~τρεις χιλιάδες;3~τέσσερις χιλιάδες;12~δεκατρείς χιλιάδες;13~δεκατέσσερις χιλιάδες/=2;;;χιλιάδες;0~είκοσιχιλιάδες/=6;;;;0~ένα χιλιάδες/=6;;;;0~ένα χιλιάδες/=2;;;χιλιάδες/=0;;;εκατόχιλιάδες/=0;;;εκατό /=6;;; /=7;;; /=8;;; /=9;;; /=10;;; /=11;;; /πρώτο|δεύτερο|τρίτο|τέταρτο|πέμπτο|έκτο|έβδομο|όγδοο|ένατο|δέκατο|ενδέκατο|δωδέκατο|δέκατο τρίτο|δέκατο τέταρτο|δέκατο πέμπτο|δέκατο έκτο|δέκατο έβδομο|δέκατο όγδοο|δέκατο ένατο/εικοστό|τριακοστό|τεσσαρακοστό|πεντηκοστό|εξηκοστό|εβδομηκοστό|ογδοηκοστό|ενενηκοστό/=20;;; /=19;;;/=0;2;;ιακοσιοστό;0~εκατοστό;3~τετρακοσιοστό;4~πεντακοσιοστό;5~εξακοσιοστό;6~επτακοσιοστό;7~οκτακοσιοστό/=23;;; /=0;1;;ακισχιλιοστό;0~χιλιοστό;1~δισχιλιοστό;2~τρισχιλιοστό;3~τετρακισχιλιοστό;4~πεντακισχιλιοστό;5~εξακισχιλιοστό;8~εννιακισχιλιοστό;9~δεκακισχιλιοστό;10~ενδεκακισχιλιοστό;11~δωδεκακισχιλιοστό;12~δεκατριακισχιλιοστό;13~δεκατετρακισχιλιοστό;14~δεκαπεντακισχιλιοστό;15~δεκαεξακισχιλιοστό;18~δεκαεννιακισχιλιοστό/=21;;;χιλιοστό;0~εικοσακισχιλιοστό/=19;;; χιλιοστό/=19;;; χιλιοστό/=26;;;;0~εικοσακισ χιλιοστό/=12;1;;χιλιοστό/=25;;; /=26;;; /=27;;; /=28;;; /=29;;; /=30;;; ',
		'0.1.2.3/6.7.2.8/9.10.2.8/13.14.2.15/16.17.2.15/19.20.21.22/25.26.21.27/28.29.21.27/31.32.21.33/34.35.21.33',
		'μηδέν;1999~χιλιάδες εννιακόσια ενενήντα εννέα/0.0.4.5/0.0.4.5/1.2.11.12/3.4.18.12',
		'μηδενικό/5.5.23.24/5.5.23.24/6.7.30.12/8.9.36.12',
	],
	// Spanish
	0x0a: [
		'Uno|Dos|Tres|Cuatro|Cinco|Seis|Siete|Ocho|Nueve|Diez|Once|Doce|Trece|Catorce|Quince|Dieciséis|Diecisiete|Dieciocho|Diecinueve/Veinte|Treinta|Cuarenta|Cincuenta|Sesenta|Setenta|Ochenta|Noventa/=1;;; y ;0~Veinti/=0;l;;/=0;l;;/=1;l;;/=2;l;;/=0;;;cientos;0~Ciento;4~Quinientos;6~Setecientos;8~Novecientos/=7;;; /=7;l;;/=8;l;;/=0;;; mil;0~Mil/=1;;; mil/=3;;; mil/=11;l;;;0~un mil/=12;l;;/=8;;;mil;0~Cien mil/=11;;; /=12;;; /=13;;; /=14;;; /=15;;; /=16;;; /Primero|Segundo|Tercero|Cuarto|Quinto|Sexto|Séptimo|Octavo|Noveno|Décimo|Undécimo|Duodécimo|Decimotercero|Decimocuarto|Decimoquinto|Decimosexto|Decimoséptimo|Decimoctavo|Decimonoveno/Vigésimo|Trigésimo|Cuadragésimo|Quincuagésimo|Sexagésimo|Septuagésimo|Octogésimo|Nonagésimo/=24;;; /=23;l;;/=23;l;;/=24;l;;/=25;l;;/Centésimo|Ducentésimo| tricentésimo| cuadringentésimo|Quingentésimo|Sexcentésimo|Septingentésimo|Octingentésimo|Noningentésimo/=30;;; /=30;l;;;2~tricentésimo;3~cuadringentésimo/=32;;; /=0;;;milésimo;0~Milésimo/=12;;;ésimo/=34;l;;/=34;l;;;0~unmilésimo/=35;l;;/=0;;;cientosmilésimo;0~Cienmilésimo;4~Quincientosmilésimo/=0;;;cientos;0~Ciento;4~Quincientos/=34;;; /=35;;; /=36;;; /=37;;; /=38;;; /=39;;; ',
		'0.1.2.3;22~Veintidós;23~Veintitrés;26~Veintiséis/4.5.6.3;22~veintidós;23~veintitrés;26~veintiséis/11.12.2.13;22~Veintidósmil;23~Veintitrésmil;26~Veintiséismil/14.15.6.13;22~veintidósmil;23~veintitrésmil;26~veintiséismil/17.18.2.19;22~Veintidósmil ;23~Veintitrésmil ;26~Veintiséismil /20.21.6.19;22~veintidósmil ;23~veintitrésmil ;26~veintiséismil /23.24.25.26/27.28.29.26/34.35.2.36/37.38.6.36/41.42.2.43/44.45.6.43',
		'Cero/0.1.7.8/1.1.9.10/2.3.16.8;501~Quinientosun mil/4.5.22.8',
		'Cero/6.7.30.31/7.7.32.33/8.9.39.40/10.11.46.40',
	],
	// Finnish
	0x0b: [
		'yksi|kaksi|kolme|neljä|viisi|kuusi|seitsemän|kahdeksan|yhdeksän|kymmenen|yksitoista|kaksitoista|kolmetoista|neljätoista|viisitoista|kuusitoista|seitsemäntoista|kahdeksantoista|yhdeksäntoista/kaksikymmentä|kolmekymmentä|neljäkymmentä|viisikymmentä|kuusikymmentä|seitsemänkymmentä|kahdeksankymmentä|yhdeksänkymmentä/=0;;;/=0;;;sataa;0~sata/=0;;;tuhatta/=1;;;tuhatta/=4;;;/=3;;;tuhatta/=4;;; /=5;;; /=8;;;/=7;;; /ensimmäinen|toinen|kolmas|neljäs|viides|kuudes|seitsemäs|kahdeksas|yhdeksäs|kymmenes|yhdestoista|kahdestoista|kolmastoista|neljästoista|viidestoista|kuudestoista|seitsemästoista|kahdeksastoista|yhdeksästoista/kahdeskymmenes|kolmaskymmenes|neljäskymmenes|viideskymmenes|kuudeskymmenes|seitsemäskymmenes|kahdeksaskymmenes|yhdeksäskymmenes/=12;;;;0~yhdes;1~kahdes/=14;;;sadas;0~sadas/=12;;;tuhannes;0~tuhannes;1~kahdestuhannes/=13;;;tuhannes/=12;;;tuhannes;0~yhdestuhannes/=16;;;;0~yhdestuhannes/=15;;;tuhannes/=16;;; /=17;;; /=18;;; /=19;;; /=20;;; ',
		'0.1.1.2/4.5.1.6/8.9.1.10/12.13.13.14/16.17.13.18/19.17.13.18/21.22.13.23/24.22.13.23',
		'nolla/0.0.3.3/0.0.3.3/1.1.7.3/2.2.11.3',
		'Error! Number cannot be represented in specified format./3.3.15.15/3.3.15.15/4.5.20.15/6.7.25.15',
	],
	// French
	0x0c: [
		'un|deux|trois|quatre|cinq|six|sept|huit|neuf|dix|onze|douze|treize|quatorze|quinze|seize|dix-sept|dix-huit|dix-neuf/vingt|trente|quarante|cinquante|soixante|soixante-dix|quatre-vingts|quatre-vingt-dix/=1;;;;5~soixante;6~quatre-vingt;7~quatre-vingt/=0;;-;;0~ et un/=3;;-dix;;0~ et onze;1~-douze;2~-treize;3~-quatorze;4~-quinze;5~-seize/=0;;; cents;0~cent/=5;1;; ;0~cent /=0;;; mille;0~mille/=1;;; mille/=3;;; mille/=4;;; mille/=0;;; mille/=6;;;mille/=7;;; /=8;;; /=9;;; /=10;;; /=11;;; /=12;;; /=0;;;ième;0~premier;3~quatrième;4~cinquième;8~neuvième;10~onzième;11~douzième;12~treizième;13~quatorzième;14~quinzième;15~seizième;18~dix-neuvième/=1;1;;ième;0~vingtième;5~soixante-dixième;7~quatre-vingt-dixième/=19;;-;;0~ et unième/=4;1;;ième;6~-dix-septième;7~-dix-huitième;8~-dix-neuvième/=19;;;;0~unième/=6;1;;ième/=7;1;;ième/=8;1;;ième;6~quatre-vingt millième/=9;1;;ième/=10;1;;ième/=11;1;;ième/=12;1;;ième/=8;;; ;6~quatre-vingt mille ',
		'0.1.2.3.4v;81~quatre-vingt-un;91~quatre-vingt-onze/7.8.2.9.10v;81~quatre-vingt-un mille;91~quatre-vingt-onze mille/11.8.2.9.10v;81~quatre-vingt-un mille;91~quatre-vingt-onze mille/13.14.2.15.16v;81~quatre-vingt-un mille ;91~quatre-vingt-onze mille /17.14.2.15.16v;81~quatre-vingt-un mille ;91~quatre-vingt-onze mille /19.20.2.21.22v;81~quatre-vingt-unième;91~quatre-vingt-onzième/23.20.2.21.22v;81~quatre-vingt-unième;91~quatre-vingt-onzième/25.26.2.27.28v;81~quatre-vingt-un millième;91~quatre-vingt-onze millième/29.26.2.27.28v;81~quatre-vingt-un millième;91~quatre-vingt-onze millième/13.31.2.15.16v;81~quatre-vingt-un mille ;91~quatre-vingt-onze mille /17.31.2.15.16v;81~quatre-vingt-un mille ;91~quatre-vingt-onze mille ',
		'zéro/0.0.5.6/0.0.5.6/1.2.12.6/3.4.18.6',
		'zéro/5.6.24.6/6.6.24.6/7.8.30.6/9.10.18.6',
	],
	// Hungarian
	0x0e: [
		'egy|kettő|három|négy|öt|hat|hét|nyolc|kilenc|tíz|tizenegy|tizenkettő|tizenhárom|tizennégy|tizenöt|tizenhat|tizenhét|tizennyolc|tizenkilenc/húsz|harminc|negyven|ötven|hatvan|hetven|nyolcvan|kilencven/=1;;;;0~huszon/=0;;;/=0;;;száz;0~száz/=0;;;száz/=0;;;ezer;0~ezer;10~tizenegyezer-/=1;;;ezer/=6;;;;0~egyezer-/=6;;;;0~egyezer-/=5;;;ezer/=0;;;ezer-;0~ezer/=7;;;-/=0;;;ezer-/=0;;;ezer-/=10;;;-/első|második|harmadik|negyedik|ötödik|hatodik|hetedik|nyolcadik|kilencedik|tizedik|tizenegyedik|tizenkettedik|tizenharmadik|tizennegyedik|tizenötödik|tizenhatodik|tizenhetedik|tizennyolcadik|tizenkilencedik/=1;;;edik;0~huszadik;1~harmincadik;4~hatvanadik;6~nyolcvanadik/=16;;;;0~egyedik;1~kettedik/=16;;;;0~egyedik;1~kettedik/=4;;;adik/=5;;;adik/=0;;;ezredik;0~ezredik/=7;2;;redik/=0;;;ezredik/=0;;;ezredik/=5;;;ezredik',
		'0.1.2.3/6.7.2.8/9.7.2.8/11.12.2.13/14.12.2.13/16.17.2.18/19.17.2.18/22.23.2.24/25.23.2.24',
		'nulla/0.0.4.4/0.0.5.5/1.2.10.5/3.4.15.5',
		'nulladik/5.6.20.4/6.6.21.5/7.8.26.5/3.4.15.5',
	],
	// Italian
	0x10: [
		'uno|due|tre|quattro|cinque|sei|sette|otto|nove|dieci|undici|dodici|tredici|quattordici|quindici|sedici|diciassette|diciotto|diciannove/venti|trenta|quaranta|cinquanta|sessanta|settanta|ottanta|novanta/=1;1;;/=0;;a;;0~uno;2~atré;7~otto/=0;;;;2~tré/=0;;;cento;0~cento/=0;;;mila;0~mille/=1;;;mila/=3;;;mila;2~atremila/=0;;;mila/=5;;;mila/=0;1;;esimo;0~primo;1~secondo;2~terzo;3~quarto;4~quinto;5~sesto;6~settimo;7~ottavo;8~nono;9~decimo/=2;;;esimo/=3;1;;esimo;2~atreesimo;5~aseiesimo/=0;1;o;esimo;0~unesimo;2~otreesimo;5~oseiesimo;7~ottesimo;9~odecimo/=12;;o;;6~ottantesimo/=2;;o;;6~ottant/=5;1;;esimo/=5;1;;/=14;s;;;0~unesimo;7~ottesimo/=6;1;;lesimo;0~millesimo/=7;1;;lesimo/=8;1;;lesimo/=9;1;;lesimo/=10;1;;lesimo',
		'0.1.2.3;22~ventidue;23~ventitré;24~ventiquattro;25~venticinque;26~ventisei;27~ventisette;29~ventinove/4.1.2.3;22~ventidue;23~ventitré;24~ventiquattro;25~venticinque;26~ventisei;27~ventisette;29~ventinove/6.7.2.8;22~ventiduemila;23~ventitremila;24~ventiquattromila;25~venticinquemila;26~ventiseimila;27~ventisettemila;29~ventinovemila/9.7.2.8;22~ventiduemila;23~ventitremila;24~ventiquattromila;25~venticinquemila;26~ventiseimila;27~ventisettemila;29~ventinovemila/11.12.2.13;22~ventiduesimo;23~ventitreesimo;24~ventiquattresimo;25~venticinquesimo;26~ventiseiesimo;27~ventisettesimo;29~ventinovesimo/14.15.16.13;22~oventiduesimo;23~oventitreesimo;24~oventiquattresimo;25~oventicinquesimo;26~oventiseiesimo;27~oventisettesimo;29~oventinovesimo/19.12.2.13;22~ventiduesimo;23~ventitreesimo;24~ventiquattresimo;25~venticinquesimo;26~ventiseiesimo;27~ventisettesimo;29~ventinovesimo/20.21.2.22;22~ventiduemillesimo;23~ventitremillesimo;24~ventiquattromillesimo;25~venticinquemillesimo;26~ventiseimillesimo;27~ventisettemillesimo;29~ventinovemillesimo/23.21.2.22;22~ventiduemillesimo;23~ventitremillesimo;24~ventiquattromillesimo;25~venticinquemillesimo;26~ventiseimillesimo;27~ventisettemillesimo;29~ventinovemillesimo',
		'zero/0.1.5.5/1.1.5.5/2.3.10.5/2.3.10.5',
		'zero/4.5.17.18/6.5.17.18/7.8.24.5/2.3.10.5',
	],
	// Dutch
	0x13: [
		'één|twee|drie|vier|vijf|zes|zeven|acht|negen|tien|elf|twaalf|dertien|veertien|vijftien|zestien|zeventien|achttien|negentien/twintig|dertig|veertig|vijftig|zestig|zeventig|tachtig|negentig/=0;;;en;1~tweeën;2~drieën/=0;;;honderd/=0;;;duizend;0~duizend/=1;;; duizend/=0;;;duizend/=3;;;duizend/=0;;;de;0~eerste;2~derde;7~achtste/=1;;;ste/=3;;;ste/=4;;;ste/=5;;;ste/=6;;;ste/=7;;;ste',
		'0.1.1.2r/4.5.5.2r/6.5.5.2r/8.9.9.2r/11.12.12.2r/13.12.12.2r',
		'nul/0.0.3.3/0.0.3.3/1.2.7.3/2.2.7.3',
		'nulde/3.3.10.3/3.3.10.3/4.5.14.3/2.2.7.3',
	],
	// Norwegian
	0x14: [
		'en|to|tre|fire|fem|seks|sju|åtte|ni|ti|elleve|tolv|tretten|fjorten|femten|seksten|sytten|atten|nitten/tjue|tretti|førti|femti|seksti|sytti|åtti|nitti/=0;;;/=0;;;hundre;0~etthundre/=3;;;og/=0;;og;/=1;;og;/=0;;;tusen;0~ettusen/=1;;;tusen/=7;;;/=0;;;hundretusen/=0;;;hundre/=0;;;de;0~første;1~andre;2~tredje;3~fjerde;4~femte;5~sjette;6~sjuende;7~åttende;8~niende;9~tiende;10~ellevte;11~tolvte/=1;;;ende;0~tjuende/=12;;;/=3;;;de/=12;;og;/=13;;og;/=7;;;de/=8;;;de/=18;;;/=10;;;de',
		'0.1.1.2/5.6.6.2/7.8.1.9/12.13.1.14/16.17.6.14/18.19.1.20',
		'nul/0.0.3.4/1.0.3.4/2.2.10.11/2.2.10.11',
		'nulte/3.3.15.4/4.3.15.4/5.5.21.11/2.2.10.11',
	],
	// Polish
	0x15: [
		'jeden|dwa|trzy|cztery|pięć|sześć|siedem|osiem|dziewięć|dziesięć|jedenaście|dwanaście|trzynaście|czternaście|piętnaście|szesnaście|siedemnaście|osiemnaście|dziewiętnaście/dwadzieścia|trzydzieści|czterdzieści|pięćdziesiąt|sześćdziesiąt|siedemdziesiąt|osiemdziesiąt|dziewięćdziesiąt/=1;;; /=0;;;/=0;;;set;0~sto;1~dwieście;2~trzysta;3~czterysta/=4;;; /=0;;; tysięcy;0~tysiąc;1~dwa tysiące;2~trzy tysiące;3~cztery tysiące/=2;;;tysięcy/=6;;;;0~jeden tysięcy/=6;;;;0~jeden tysięcy/=5;;;tysięcy/=6;;; /=7;;; /=8;;; /=9;;; /=10;;; /pierwszy|drugi|trzeci|czwarty|piąty|szósty|siódmy|ósmy|dziewiąty|dziesiąty|jedenasty|dwunasty|trzynasty|czternasty|piętnasty|szesnasty|siedemnasty|osiemnasty|dziewiętnasty/=1;;;y;0~dwudziesty;1~trzydziesty;2~czterdziesty/=17;;; /=16;;;/=4;2;;etny;1~dwusetny/=16;1;;otysięczny;0~tysiączny;1~dwutysięczny;2~trzytysięczny;3~czterotysięczny;4~piąciotysięczny;5~szeąciotysięczny;6~siedmiotysięczny;7~óąmiotysięczny;8~dziewiąciotysięczny;9~dziesiąciotysięczny/=1;1;;ciotysięczny;0~dwudziestotysięczny;1~trzydziestotysięczny;2~czterdziestotysięczny/=1;1;;cio;0~dwudziesto;1~trzydziesto;2~czterdziesto/=21;;;;0~jednotysięczny/=21;;;;0~jednotysięczny/=4;;;tysięczny;0~stutysięczny;1~dwustutysięczny;2~trzystutysięczny;3~czterystutysięczny;5~szeuśćsettysięczny/=4;;;;0~stu;1~dwustu;2~trzystu;3~czterystu;5~szeuśćset',
		'0.1.2.3/6.7.2.8/9.7.2.8/11.12.2.13/14.12.2.13/16.17.18.19/21.22.23.24/25.22.23.24/11.7.2.13/14.7.2.13',
		'zero/0.0.4.5/0.0.4.5/1.2.10.5/3.4.15.5',
		'zerowy/5.5.20.5/5.5.20.5/6.7.26.27/8.9.15.5',
	],
	// Portuguese
	0x16: [
		'Um|Dois|Três|Quatro|Cinco|Seis|Sete|Oito|Nove|Dez|Onze|Doze|Treze|Quatorze|Quinze|Dezesseis|Dezessete|Dezoito|Dezenove/Vinte|Trinta|Quarenta|Cinqüenta|Sessenta|Setenta|Oitenta|Noventa/=1;;; e /=0;l;;/=0;l;;/=1;l;;/=2;l;;/=0;;;centos;0~Cem;1~Duzentos;2~Trezentos;4~Quinhentos/=7;;; e ;0~Cento e /=4;;e ;/=5;;e ;/=6;;e ;/=8;l3;e ;/=8;l;;/=0;;; mil;0~Mil/=1;;; mil/=3;;; mil/=14;l;;;0~e um mil/=15;l;;/=7;;; mil/=8;2;;/=14;;; /=15;;; /=16;;; /=17;;; /=18;;; /=19;;; /Primeiro|Segundo|Terceiro|Quarto|Quinto|Sexto|Sétimo|Oitavo|Nono|Décimo|Décimo primeiro|Décimo segundo|Décimo terceiro|Décimo quarto|Décimo quinto|Décimo sexto|Décimo sétimo|Décimo oitavo|Décimo nono/Vigésimo|Trigésimo|Quadragésimo|Qüinquagésimo|Sexagésimo|Setuagésimo|Octogésimo|Nonagésimo/=28;;; /=27;l;;/=27;l;;/=28;l;;/=29;l;;/Centésimo|Ducentésimo|Trecentésimo|Quadringentésimo|Qüingentésimo|Sexcentésimo|Setingentésimo|Octingentésimo|Nongentésimo/=34;;; /=34;l;e ;/=35;l;;/=14;;;ésimos;0~Milésimo/=15;;;ésimos/=16;;;ésimos/=38;l;;/=39;l;;/=19;;;ésimos/=38;;; /=39;;; /=40;;; /=41;;; /=42;;; /=43;;; ',
		'0.1.2.3/4.5.6.3/9.10.11.3/14.15.2.16/17.18.6.16/21.22.2.23/24.25.6.23/27.28.29.30/31.32.33.30/38.39.2.40/41.42.6.40/44.45.2.46/47.48.6.46',
		'Zero/0.1.7.8/2.1.12.13/3.4.19.20/5.6.26.20',
		'Zero/7.8.34.35/8.8.36.37/9.10.43.20/11.12.49.20',
	],
	// Romanian
	0x18: [
		'unu|doi|trei|patru|cinci|șase|șapte|opt|nouă|zece|unsprezece|doisprezece|treisprezece|paisprezece|cincisprezece|șaisprezece|șaptesprezece|optsprezece|nouăsprezece/douăzeci|treizeci|patruzeci|cincizeci|șaizeci|șaptezeci|optzeci|nouăzeci/=1;;; și /=0;;;/=0;;; sute;0~o sută;1~două sute/=4;;; /=0;;; mii;0~o mie;1~două mie/=1;;; de mii/=0;;; de mii/=5;;;de mii/=6;;; /=7;;; /=8;;; /=9;;; /=0;;al ;lea;0~întâi;7~al optulea/=1;;al ;lea/=2;;al ;/=0;;;lea;7~optulea/=0;;;lea;7~optulea/=1;;;lea/=4;;al ;lea/=5;;al ;/=4;;;lea/=6;;al ;lea/=7;;al ;lea/=17;3;; de miilea/=6;;;lea/=7;;;lea/=9;;al ;lea/=23;3;; /=24;3;; /=25;3;; /=28;3;; ',
		'0.1.2.3/6.7.2.8/10.11.2.12/14.15.16.17/18.19.2.17/23.24.16.25/26.27.2.25/29.30.16.31/10.11.2.31',
		'zero/0.0.4.5/0.0.4.5/1.1.9.5/2.2.13.5',
		'zero/3.4.20.21/4.4.22.5/5.6.28.21/7.8.32.21',
	],
	// Russian
	0x19: [
		'один|два|три|четыре|пять|шесть|семь|восемь|девять|десять|одиннадцать|двенадцать|тринадцать|четырнадцать|пятнадцать|шестнадцать|семнадцать|восемнадцать|девятнадцать/двадцать|тридцать|сорок|пятьдесят|шестьдесят|семьдесят|восемьдесят|девяносто/=1;;; /=0;;;/=0;;;сот;0~сто;1~двести;2~триста;3~четыреста/=4;;; /=0;;; тысяч;0~одна тысяча;1~две тысячи;2~три тысячи;3~четыре тысячи/=2;;;тысяч/=6;;;/=5;;;тысяч/=6;;; /=7;;; /=6;;; /=9;;; /=0;1;;ый;0~первый;1~второй;2~третий;3~четвертый;5~шестой;6~седьмой;7~восьмой/=1;1;;ый;2~сороковой;3~пятидесятый;4~шестидесятый;5~семидесятый;6~восьмидесятый/=14;;;/=14;2;;исотый;0~сотый;1~двухсотый;2~трехсотый;3~четырехсотый;6~семисотый/=14;2;;итысячный;0~тысячный;1~двухтысячный;2~трехтысячный;3~четырехтысячный;6~семитысячный;14~пятнадцатыитысячный/=15;2;;итысячный;2~сорокатысячный;7~девяностотысячный/=15;2;;и;2~сорока;7~девяносто/=18;;;;0~однотысячный/=18;;;;0~однотысячный;14~пятнадцатитысячный/=17;2;;тысячный;0~стотысячный/=17;2;;;0~сто',
		'0.1.2.3/6.7.2.8/10.11.2.12/14.15.2.16/18.19.20.21/22.19.20.21',
		'ноль/0.0.4.5/0.0.4.5/1.1.9.5/2.2.13.5',
		'нулевой/3.3.17.5/3.3.17.5/4.5.23.24/2.2.13.5',
	],
	// Croatian, Bosnian and Serbian in Latin letters
	0x1a: [
		'jedan|dva|tri|četiri|pet|šest|sedam|osam|devet|deset|jedanaest|dvanaest|trinaest|četrnaest|petnaest|šesnaest|sedamnaest|osamnaest|devetnaest/dvadeset|trideset|četrdeset|pedeset|šezdeset|sedamdeset|osamdeset|devedeset/=1;;; /=0;;;/=0;;;sto;0~sto;1~dvjesto;5~šesto/=4;;; /=0;;; tisuća;0~tisuću;1~dvije tisuće;2~tri tisuće;3~četiri tisuće/=2;;;tisuću/=6;;;;0~jedan tisuću;1~dva tisuće/=6;;;;0~jedna tisuću/=5;;;tisuća;0~sto tisuću;1~dvjesto tisuće;2~tristo tisuće;3~četiristo tisuće/=6;;; /=7;;; /=8;;; /=9;;; /=10;;; /=0;;;i;0~prvi;1~drugi;2~treći;3~četvrti;6~sedmi;7~osmi/=1;;;i/=1;;;i /=16;;;/=4;;;ti;5~šeststoti/=6;1;;iti/=7;1;;iti;1~tridest tisućiti/=2;;;;1~tridest /=8;1;;iti/=9;1;;iti/=10;1;;iti/=22;3;;u ',
		'0.1.2.3/6.7.2.8/9.7.2.8/11.12.2.13/14.12.2.13/16.17.18.19/21.22.23.24/25.22.23.24/11.27.23.13/14.27.23.13',
		'nula/0.0.4.5/0.0.4.5/1.2.10.5/3.4.15.5',
		'nulti/5.5.20.5/5.5.20.5/6.7.26.5/8.9.15.5',
	],
	// Serbian and Bosnian in Cyrillic letters
	0x41a: [
		'један|два|три|четири|пет|шест|седам|осам|девет|десет|једанаест|дванаест|тринаест|четрнаест|петнаест|шеснаест|седамнаест|осамнаест|деветнаест/двадесет|тридесет|четрдесет|педесет|шездесет|седамдесет|осамдесет|деведесет/=1;;; /=0;;;/=0;;;сто;0~сто;1~двјесто;5~шесто/=4;;; /=0;;; тисућа;0~тисућу;1~двије тисуће;2~три тисуће;3~четири тисуће/=2;;;тисућу/=6;;;;0~један тисућу;1~два тисуће/=6;;;;0~једна тисућу/=5;;;тисућа;0~сто тисућу;1~двјесто тисуће;2~тристо тисуће;3~четиристо тисуће/=6;;; /=7;;; /=8;;; /=9;;; /=10;;; /=0;;;и;0~први;1~други;2~трећи;3~четврти;6~седми;7~осми/=1;;;и/=1;;;и /=16;;;/=4;;;ти;5~шестстоти/=6;1;;ити/=7;1;;ити;1~тридест тисућити/=2;;;;1~тридест /=8;1;;ити/=9;1;;ити/=10;1;;ити/=22;3;;у ',
		'0.1.2.3/6.7.2.8/9.7.2.8/11.12.2.13/14.12.2.13/16.17.18.19/21.22.23.24/25.22.23.24/11.27.23.13/14.27.23.13',
		'нула/0.0.4.5/0.0.4.5/1.2.10.5/3.4.15.5',
		'нулти/5.5.20.5/5.5.20.5/6.7.26.5/8.9.15.5',
	],
	// Slovak
	0x1b: [
		'jeden|dva|tri|štyri|päť|šesť|sedem|osem|deväť|desať|jedenásť|dvanásť|trinásť|štrnásť|pätnásť|šestnásť|sedemnásť|osemnásť|devätnásť/dvadsať|tridsať|štyridsať|päťdesiat|šesťdesiat|sedemdesiat|osemdesiat|deväťdesiat/=0;;;/=0;;;sto;0~sto;1~dvesto/=0;;;tisíc/=1;;;tisíc/=4;;;/=3;;;tisíc/=0;1;;ty;0~prvý;1~druhý;2~tretí;3~štvrtý;4~piaty;5~šiesty;6~siedmy;7~ôsmy;8~deviaty;9~desiaty/=1;;;y;0~dvadsiaty;1~tridsiaty;2~štyridsiaty/=8;;;/=3;1;;ý;1~dvojstý;2~trojstý/=11;1;;o/=8;;;tisíci;0~tisíci;1~dvojtisíci;5~šesťtisíci;6~sedemtisíci;9~desaťtisíci/=5;;;i;1~třicátýtisíci;2~čtyřicátýtisíci;4~šedesátýtisíci;5~sedmdesátýtisíci;6~osmdesátýtisíci;7~devadesátýtisíci/dvadsať|třicátý|čtyřicátý|päťdesiat|šedesátý|sedmdesátý|osmdesátý|devadesátý/=13;;;;0~jedentisíci/=13;;;;0~jedentisíci/=7;;;i/=13;1;;/=14;1;;/=16;1;;/=17;1;;',
		'0.1.1.2/4.5.1.6/8.9.9.10/13.14.15.16/17.14.15.16/19.20.15.21/22.20.15.21',
		'nula/0.0.3.3/0.0.3.3/1.1.7.3/1.1.7.3',
		'nultý/2.2.11.12/2.2.11.12/3.4.18.3/5.6.7.3',
	],
	// Swedish
	0x1d: [
		'ett|två|tre|fyra|fem|sex|sju|åtta|nio|tio|elva|tolv|tretton|fjorton|femton|sexton|sjutton|arton|nitton/tjugo|trettio|fyrtio|femtio|sextio|sjuttio|åttio|nittio/=0;;;/=0;;;hundra/=0;;;tusen;0~ettusen/=1;;;tusen/=4;;;/=3;;;tusen/=0;;;de;0~första;1~andra;2~tredje;3~fjärde;4~femte;5~sjätte;6~sjunde;7~åttonde;8~nionde;9~tionde;10~elfte;11~tolfte/=1;;;nde/=8;;;/=3;;;de/=4;;;de/=5;;;de/=12;;;/=7;;;de',
		'0.1.1.2/4.5.1.6/8.9.1.10/12.13.1.14',
		'noll/0.0.3.3/0.0.3.3/1.1.7.3/1.1.7.3',
		'nollte/2.2.11.3/2.2.11.3/3.3.15.3/1.1.7.3',
	],
	// Turkish
	0x1f: [
		'bir|iki|üç|dört|beş|altı|yedi|sekiz|dokuz|on|onbir|oniki|onüç|ondört|onbeş|onaltı|onyedi|onsekiz|ondokuz/yirmi|otuz|kırk|elli|altmış|yetmiş|seksen|doksan/=0;;;/=0;;;yüz;0~yüz/=0;;;bin;0~bin/=1;;;bin/=0;;;bin/=0;;;bin/=3;;;bin/=0;;;inci;1~ikinci;2~üçüncü;3~dördüncü;5~altıncı;6~yedinci;8~dokuzuncu;9~onuncu;11~onikinci;12~onüçüncü;13~ondördüncü;15~onaltıncı;16~onyedinci;18~ondokuzuncu/=1;;;ıncı;0~yirminci;1~otuzuncu;3~ellinci;5~yetmişinci;6~sekseninci/=9;;;/=3;;;üncü/=4;;;inci/=5;;;inci/=6;;;inci/=7;;;inci/=8;;;inci',
		'0.1.1.2/4.5.1.6/7.5.1.6/9.10.1.11/13.14.1.15/16.14.1.15',
		'sıfır/0.0.3.3/0.0.3.3/1.2.8.3/1.2.8.3',
		'sıfırıncı/3.3.12.3/3.3.12.3/4.5.17.3/1.2.8.3',
	],
	// Ukrainian
	0x22: [
		'один|два|три|чотири|п\'ять|шість|сім|вісім|дев\'ять|десять|одинадцять|дванадцять|тринадцять|чотирнадцять|п\'ятнадцять|шістнадцять|сімнадцять|вісімнадцять|дев\'ятнадцять/двадцять|тридцять|сорок|п\'ятдесят|шістдесят|сімдесят|вісімдесят|дев\'яносто/=1;;; /=0;;;/=0;1;;сот;0~сто;1~двісті;2~триста;3~чотириста;6~сімсот;7~вісімсот/=4;;; /=0;;; тисяч;0~тисяча;1~дві тисячі;2~три тисячі;3~чотири тисячі/=2;;;тисяч/=6;;;;0~одна тисяча/=5;;;тисяч/=6;;; /=7;;; /=8;;; /=9;;; /=0;1;;ий;0~перший;1~другий;2~третій;3~четвертий;5~шостий;6~сьомий;7~восьмий/=1;;;ий;0~двадцятий;1~тридцятий;2~сороковий;7~дев\'яностий/=14;;;/=14;1;;сотий;0~сотий;1~двохсотий;2~трьохсотий;3~чотирьохсотий;5~шестисотий;6~семисотий/=14;1;;тисячний;0~тисячний;1~двохтисячний;2~трьохтисячний;3~чотирьохтисячний;5~шеститисячний;6~семитисячний/=15;1;;тисячний;2~сорокатисячний;7~дев\'яностотисячний/=15;1;;;2~сорока;7~дев\'яносто/=18;;;;0~одна однотисячний/=18;;;;0~однотисячний/=17;2;;тисячний;0~стотисячний/=17;2;;;0~сто',
		'0.1.2.3/6.7.2.8/10.11.2.12/14.15.2.16/18.19.20.21/22.19.20.21',
		'нуль/0.0.4.5/0.0.4.5/1.1.9.5/2.2.13.5',
		'нульовий/3.3.17.5/3.3.17.5/4.5.23.24/2.2.13.5',
	],
	// Slovenian
	0x24: [
		'ena|dva|tri|štiri|pet|šest|sedem|osem|devet|deset|enajst|dvanajst|trinajst|štirinajst|petnajst|šestnajst|sedemnajst|osemnajst|devetnajst/dvajset|trideset|štirideset|petdeset|šestdeset|sedemdeset|osemdeset|devetdeset/=0;;;in/=0;;;sto;0~sto;1~dvesto/=3;;;;0~enasto/=0;1;;t tisoč;0~tisoč;1~dvatisoč;2~tritisoč;3~štiritisoč;4~pettisoč;5~šesttisoč;6~sedemtisoč;7~osemtisoč;8~devettisoč;9~desettisoč/=1;;; tisoč/=5;;;;0~en tisoč/=3;;; tisoč/=3;;; /=5;;; /=6;;; /=7;;; /=8;;; /=0;;;i;0~prvi;1~drugi;2~tretji;3~četrti;6~sedmi;7~osmi/=1;;;i/=3;;;ti;3~štiristo/=0;;;tisoči;0~tisoči/=1;;;tisoči/=0;;;tisoči/=0;;;stotisoči;0~stotisoči/=0;;;sto;0~sto/=17;1;;/=18;1;;/=19;1;;/=20;1;;',
		'0.1.1.2r/5.6.6.2r/7.6.6.2r/10.11.11.2r/12.11.11.2r/14.15.15.2r/17.18.18.2r/19.18.18.2r/22.23.23.2r/24.23.23.2r',
		'nič/0.0.3.3/0.0.4.4/1.2.8.9/3.4.13.9/0.0.3.3@o',
		'ničti/5.5.16.3/5.5.16.3/6.7.20.21/8.9.25.21',
	],
	// Estonian
	0x25: [
		'üks|kaks|kolm|neli|viis|kuus|seitse|kaheksa|üheksa|kümme|üksteist|kaksteist|kolmteist|neliteist|viisteist|kuusteist|seitseteist|kaheksateist|üheksateist/kakskümmend|kolmkümmend|nelikümmend|viiskümmend|kuuskümmend|seitsekümmend|kaheksakümmend|üheksakümmend/=1;;; /=0;;;/=0;;;sada;0~sada/=4;;; /=0;;; tuhat;0~tuhat/=1;;;tuhat/=0;;; tuhat/=0;;; tuhat/=5;;;tuhat/=6;;; /=7;;; /=8;;; /=9;;; /=10;;; /esimene|teine|kolmas|neljas|viies|kuues|seitsmes|kaheksas|üheksas|kümnes|üheteistkümnes|kaheteistkümnes|kolmeteistkümnes|neljateistkümnes|viieteistkümnes|kuueteistkümnes|seitsmeteistkümnes|kaheksateistkümnes|üheksateistkümnes/kahekümnes|kolmekümnes|neljakümnes|viiekümnes|kuuekümnes|seitsmekümnes|kaheksakümnes|üheksakümnes/=17;1;; /=16;;;/=16;;;ajas;0~sajas;1~kahesajas;2~kolmesajas/=20;1;; /=16;1;; tuhandes;0~tuhandes;1~kahe tuhandes;2~kolme tuhandes/=18;;;tuhandes/=22;;;;0~ühe tuhandes/=22;;;;0~ühe tuhandes/=21;;;tuhandes/=22;1;; /=23;1;; /=24;1;; /=25;1;; /=26;1;; ',
		'0.1.2.3/6.7.2.8/9.7.2.8/11.12.2.13/14.12.2.13/16.17.18.19/22.23.18.24/25.23.18.24/27.28.18.29/30.28.18.29',
		'null/0.0.4.5/0.0.4.5/1.2.10.5/3.4.15.5',
		'nullis/5.5.20.21/5.5.20.21/6.7.26.21/8.9.31.21',
	],
	// Latvian
	0x26: [
		'viens|divi|trīs|četri|pieci|seši|septiņi|astoņi|deviņi|desmit|vienpadsmit|divpadsmit|trīspadsmit|četrpadsmit|piecpadsmit|sešpadsmit|septiņpadsmit|astoņpadsmit|deviņpadsmit/divdesmit|trīsdesmit|četrdesmit|piecdesmit|sešdesmit|septiņdesmit|astoņdesmit|deviņdesmit/=1;;; /=0;;;/=0;;; simti;0~simti/=4;;; ;0~simts /=0;;; tūkstoši;0~tūkstotis/=1;;;tūkstoši/=6;;;;0~viens tūkstotis/=0;;;simtitūkstoši;0~simtstūkstoši/=0;;;simti ;0~simts /=6;;; /=7;;; /=8;;; /=9;;; /=0;;;ais;0~pirmais;1~otrais;2~trešais;3~ceturtais;4~piektais;5~sestais;6~septītais;7~astotais;8~devītais/=1;;;ais/=15;;;/=4;1;;ais/=6;1;;ais;0~tūkstošais/=7;1;;ais/=0;;; tūkstošais/=19;;;;0~vientūkstošais/=10;2;;tūkstošais;1~divsimttūkstošais/=10;2;;;1~divsimt/=19;3;; /=7;1;; /=21;3;; /=22;3;; /=23;3;; ',
		'0.1.2.3/6.7.2.8/11.12.2.13/15.16.2.17/19.20.2.21/22.20.2.21/25.26.2.27/28.26.2.27',
		'nulle/0.0.4.5/0.0.4.5/1.1.9.10/2.2.14.10',
		'nultais/3.3.18.5/3.3.18.5/4.5.23.24/6.7.29.24',
	],
	// Lithuanian
	0x27: [
		'vienas|du|trys|keturi|penki|šeši|septyni|aštuoni|devyni|dešimt|vienuolika|dvylika|trylika|keturiolika|penkiolika|šešiolika|septyniolika|aštuoniolika|devyniolika/dvidešimt|trisdešimt|keturiasdešimt|penkiasdešimt|šešiasdešimt|septyniasdešimt|aštuoniasdešimt|devyniasdešimt/=1;;; /=0;;;/=0;;; šimtai;0~šimtas/=4;;; /=0;;; tūkstančių;0~tūkstantis;1~du tūkstančiai;2~trys tūkstančiai;3~keturi tūkstančiai;4~penki tūkstančiai;5~šeši tūkstančiai;6~septyni tūkstančiai;7~aštuoni tūkstančiai;8~devyni tūkstančiai/=2;;;tūkstančių/=6;;;;0~vienas tūkstantis/=0;;;šimtaitūkstančiai;0~šimtastūkstančiai/=0;;;šimtai ;0~šimtas /=6;1;;aų ;0~tūkstantis ;1~du tūkstančiai ;2~trys tūkstančiai ;3~keturi tūkstančiai ;4~penki tūkstančiai ;5~šeši tūkstančiai ;6~septyni tūkstančiai ;7~aštuoni tūkstančiai ;8~devyni tūkstančiai /=7;1;;aų /=8;;; /=9;;; /=0;1;;tas;0~pirmas;1~antras;2~trečias;3~ketvirtas;6~septintas;7~aštuntas;8~devintas/=1;;;as/=15;;;/=4;1;;sis/=0;;; tūkstantasis;0~tūkstantasis/=7;3;;tasis/=0;;; tūkstantasis/=0;;; tūkstantasis/=5;;;tūkstantasis/=11;;;;0~vienas tūkstantis /=5;;;tūkstančių ',
		'0.1.2.3/6.7.2.8/11.12.2.13/15.16.2.17/19.20.2.21/22.20.2.21/24.12.2.13',
		'nulis/0.0.4.5/0.0.4.5/1.1.9.10/2.2.14.10',
		'nulinis/3.3.18.5/3.3.18.5/4.5.23.5/2.6.25.5',
	],
	// Basque
	0x2d: [
		'bat|bi|hiru|lau|bost|sei|zazpi|zortzi|bederatzi|hamar|hamaika|hamabi|hamairu|hamalau|hamabost|hamasei|hamazazpi|hemezortzi|hemeretzi/hogei|hogeita hamar|berrogei|berrogeita hamar|hirurogei|hirurogeita hamar|laurogei|laurogeita hamar/=1;;;ta ;1~hogeita h;3~berrogeita h;5~hirurogeita h;7~laurogeita h/=0;;;/=0;;ama;;0~amaika;2~amairu;7~emezortzi;8~emeretzi/=0;;;ehun;0~ehun;1~berrehun;2~hirurehun;3~laurehun/=5;;; eta /=0;;eta ;/=1;;eta ;/=2;;eta ;/=5;;eta ;/=0;;; mila;0~mila/=1;;; mila/=0;;; mila/=4;;; mila/=0;;; mila/=5;;; mila/=5;;; /=11;;; /=12;;; /=13;;; /=14;;; /=15;;; /=16;;; /=0;;;garren;0~lehenengo/=1;;;garren/=0;;;garren/=4;;;garren/=0;;;garren/=5;;;garren/=28;;eta ;/=25;;eta ;/=29;;eta ;/=11;;;garren/=12;;;garren/=13;;;garren/=14;;;garren/=15;;;garren/=16;;;garren',
		'0.1.2.3.4w/7.8.9.3.4w/11.12.2.13.14w/15.12.2.13.14w/18.19.2.20.21w/22.19.2.20.21w/24.25.2.26.27w/28.25.2.26.27w/30.31.9.26.27w/33.34.2.35.36w/37.34.2.35.36w',
		'zero/0.0.5.6/1.0.10.6/2.3.16.17/4.5.23.17',
		'zerogarren/6.7.29.6/8.7.32.6/9.10.38.17/4.5.23.17',
	],
};
