namespace ExcelNumberFormat
{
    /// <summary>
    /// The month and day names that Excel 16 for Windows shows for a Hijri or Persian date in each language.
    /// =TEXT(date, "[$-60429]mmmm") gives a Hijri name in the language 0429.
    /// =TEXT(date, "[$-16040C]mmmm") gives the name of a Persian month in the language 040C.
    /// The names are built in, so each runtime gives the same names.
    /// Some short day names and some month names are not those of the day or the month in the language. Excel shows them so.
    /// </summary>
    internal static class CalendarNameTable
    {
        /// <summary>
        /// The names of the calendar 6 in a language, or null for a language that has the English names.
        /// </summary>
        public static CalendarNames FindHijri(WindowsLanguageCodeIdentifier lcid)
        {
            return Find(HijriEntries, lcid) ?? (lcid.IsLanguageIn(ArabicNameLanguages) ? CalendarNames.Arabic : null);
        }

        /// <summary>
        /// The names of the calendar 22 in a language, or null for a language that has the names of Persian or English.
        /// </summary>
        public static CalendarNames FindPersian(WindowsLanguageCodeIdentifier lcid)
        {
            return Find(PersianEntries, lcid);
        }

        private static CalendarNames Find(Entry[] entries, WindowsLanguageCodeIdentifier lcid)
        {
            foreach (var entry in entries)
            {
                if (lcid.IsLanguageIn(entry.Languages))
                    return new CalendarNames(entry.MonthNames, entry.ShortMonthNames, entry.DayNames, entry.ShortDayNames);
            }

            return null;
        }

        // These languages have the names of Arabic (Saudi Arabia)
        private const string ArabicNameLanguages = "0445 045F 0473 0873 380C";

        /// <summary>
        /// The languages are locale ids. The names have a "|" between them. The day names start with Sunday.
        /// The short names are null if they are the same as the full names.
        /// </summary>
        private class Entry
        {
            public Entry(string languages, string monthNames, string shortMonthNames, string dayNames, string shortDayNames)
            {
                Languages = languages;
                MonthNames = monthNames;
                ShortMonthNames = shortMonthNames;
                DayNames = dayNames;
                ShortDayNames = shortDayNames;
            }

            public string Languages { get; }

            public string MonthNames { get; }

            public string ShortMonthNames { get; }

            public string DayNames { get; }

            public string ShortDayNames { get; }
        }

        private static readonly Entry[] HijriEntries =
        {
            new Entry("040C 080C 0C0C 100C 140C 180C 1C0C 200C 240C 280C 2C0C 300C 340C 3C0C",
                "Mouharam|Safar|Rabi' Aoual|Rabi' Thani|Jamada El Oula|Jamada El Thaniah|Rajab|Chaaban|Ramadan|Chaoual|Zoul Ki'dah|Zoul Hijjah",
                null,
                "dimanche|lundi|mardi|mercredi|jeudi|vendredi|samedi",
                "dim.|lun.|mar.|mer.|jeu.|ven.|sam."),
            new Entry("041C",
                "Muharrem|Safer|Rabiulevvel|Rabiulahir|Xhemadilevvel|Xhemadilahir|Rexhep|Shaban|Ramazan|Sheval|Dhulkade|Dhulhixhxhe",
                null,
                "e diel|e hënë|e martë|e mërkurë|e enjte|e premte|e shtunë",
                "Die|Hën|Mar|Mër|Enj|Pre|Sht"),
            new Entry("041F",
                "Muharrem|Safer|Rebiyülevvel|Rebiyülahir|Cemaziyelevvel|Cemaziyelahir|Recep|Şaban|Ramazan|Şevval|Zilkade|Zilhicce",
                null,
                "Pazar|Pazartesi|Salı|Çarşamba|Perşembe|Cuma|Cumartesi",
                "Paz|Pzt|Sal|Çar|Per|Cum|Cmt"),
            new Entry("0420",
                "محرّم|صفر|ربیع الأوّل|ربیع الثانی|جمادى الأول|جمادى الثانی|رجب|شعبان|رمضان|شوّال|ذو القعد|ذو الحجّ",
                null,
                "اتوار|پير|منگل|بدھ|جمعرات|جمعه|هفته",
                null),
            new Entry("0421",
                "Muharam|Safar|Rabiulawal|Rabiulakhir|Jumadilawal|Jumadilakhir|Rajab|Syakban|Ramadan|Syawal|Zulkaidah|Zulhijah",
                null,
                "Minggu|Senin|Selasa|Rabu|Kamis|Jumat|Sabtu",
                "Mgg|Sen|Sel|Rab|Kam|Jum|Sab"),
            new Entry("0428 7C28",
                "Муҳаррам|Сафар|Рабеъулаввал|Рабеъуссонӣ|Ҷимодиюлаввал|Ҷимодиюссонӣ|Раҷаб|Шаъбон|Рамазон|Шаввол|Зулқаъда|Зулҳиҷҷа",
                null,
                "Яш|Душанбе|Сешанбе|Чоршанбе|Панҷшанбе|Ҷумъа|Шанбе",
                "Яш|Дш|Сш|Чш|Пш|Ҷм|Шн"),
            new Entry("0429",
                "محرم|صفر|ربیع الاول|ربیع الثانی|جمادی الاول|جمادی الثانی|رجب|شعبان|رمضان|شوال|ذی القعده|ذی الحجه",
                null,
                "يكشنبه|دوشنبه|سه\u00A0شنبه|چهارشنبه|پنجشنبه|جمعه|شنبه",
                null),
            new Entry("042C 782C",
                "Məhərrəm|Səfər|Rəbiüləvvəl|Rəbiülaxır|Cəmadiyələvvəl|Cəmadiyəlaxır|Rəcəb|Şaban|Ramazan|Şəvval|Zilqədə|Zilhiccə",
                null,
                "Bazar|Bazar\u00A0ertəsi|Çərşənbə\u00A0axşamı|Çərşənbə|Cümə\u00A0axşamı|Cümə|Şənbə",
                "B|Be|Ça|Ç|Ca|C|Ş"),
            new Entry("043E",
                "Muharram|Safar|Rabiul Awal|Rabiul Akhir|Jamadil Awal|Jamadil Akhir|Rejab|Syaaban|Ramadhan|Syawal|Zulkaedah|Zulhijjah",
                "Muh|Saf|Raw|Rak|Jaw|Jak|Rej|Syb|Ram|Syw|Zkh|Zhj",
                "Ahad|Isnin|Selasa|Rabu|Khamis|Jumaat|Sabtu",
                "Ahd|Isn|Sel|Rab|Kha|Jum|Sab"),
            new Entry("043F",
                "Қаңтар|Ақпан|Наурыз|Сәуір|Мамыр|Маусым|Шілде|Тамыз|Қыркүйек|Қазан|Қараша|Желтоқсан",
                "Қаң|Ақп|Нау|Сәу|Мам|Мау|Шіл|Там|Қыр|Қаз|Қар|Жел",
                "Жексенбі|Дүйсенбі|Сейсенбі|Сәрсенбі|Бейсенбі|Жұма|Сенбі",
                "Жек|Дүй|Сей|Сәр|Бей|Жұм|Сен"),
            new Entry("0440",
                "үчтүн айы|бирдин айы|жалган куран|чын куран|бугу|кулжа|теке|баш оона|аяк оона|тогуздун айы|жетинин айы|бештин айы",
                null,
                "Жекшемби|Дүйшөмбү|Шейшемби|Шаршемби|Бейшемби|Жума|Ишемби",
                "Жш|Дш|Шш|Шр|Бш|Жм|Иш"),
            new Entry("0442",
                "Aşyr|Sapar|Rebiül-ewwel|Rebiül-ahyr|Jemaziýel-ewwel|Jemaziýel-ahyr|Rejep|Meret|Remezan|Baýram|Zilkade|Gurban",
                "Aşy|Sap|Rbe|Rba|Jme|Jma|Rej|Mer|Rem|Baý|Zil|Gur",
                "Duşenbe|Sişenbe|Çarşenbe|Penşenbe|Anna|Şenbe|Ýekşenbe",
                "Db|Sb|Çb|Pb|An|Şb|Ýb"),
            new Entry("0443 7C43",
                "Muharram|Safar|Robi’ ul-avval|Robi’ us-soniy|Jumad ul-avval|Jumad us-soniy|Rajab|Sha’bon|Ramazon|Shavvol|Zulqa’da|Zulhijja",
                null,
                "yakshanba|dushanba|seshanba|chorshanba|payshanba|juma|shanba",
                "Du|Se|Ch|Pa|Ju|Sh|Ya"),
            new Entry("0444",
                "Мөхәррәм|Сәфәр|Рабигыль-әүвәл|Рабигыль-ахир|Җөмәдиәл-әүвәл|Җөмәдиәл-ахир|Рәҗәп|Шәгъбан|Рамазан|Шәүвәл|Зөлкагыйдә|Зөлхиҗҗә",
                null,
                "Якшәмбе|Дүшәмбе|Сишәмбе|Чәршәмбе|Пәнҗешәмбе|Җомга|Шимбә",
                "Якш.|Дүш.|Сиш.|Чәрш.|Пәнҗ.|Җом.|Шим."),
            new Entry("0463",
                "محرم|صفر|ربيع الأوّل|ربيع الثاني|جمادى الأول|جمادى الثانى|رجب|شعبان|رمضان|شوّال|ذو القعدة|ذو الحجّة",
                null,
                "یکشنبه|دوشنبه|سه\u200Cشنبه|چارشنبه|پنجشنبه|جمعه|شنبه",
                null),
            new Entry("0465",
                "މުޙައްރަމް|ޞަފަރު|ރަބީޢުލްއައްވަލް|ރަބީޢުލްއާޚިރު|ޖުމާދަލްއޫލާ|ޖުމާދަލްއާޚިރާ|ރަޖަބް|ޝަޢްބާން|ރަމަޟާން|ޝައްވާލް|ޛުލްޤަޢިދާ|ޛުލްޙިއްޖާ",
                null,
                "އާދީއްތަ|ހޯމަ|އަންގާރަ|ބުދަ|ބުރާސްފަތި|ހުކުރު|ހޮނިހިރު",
                null),
            new Entry("0467 0867 7C67",
                "haaraana|dewo haaraana|gammu|rakki gammu|rakkaati gammu|afuru|yummum yaawa|yaawa|koorka|humturaandu|safturaandu|taaski",
                "haar|d. haar|gam|r. gam|ri. gam|afu|y. yaa|yaa|koor|humt|saft|taas",
                "Alati|Tenen|Talaata|Alarba|Alkamisa|Juma|Asewe",
                "Ala|Ten|Tal|Ala|Alk|Jum|Ase"),
            new Entry("046A",
                "Oṣu Muharram|Oṣu Safar|Oṣu R Awwal|Oṣu R Aakhir|Oṣu J Awwal|Oṣu J Aakhira|Oṣu Rajab|Oṣu Sha'baan|Oṣu Ramadhan|Oṣu Shawwal|Oṣu Dhul Qa'dah|Oṣu Dhul Hijjah",
                null,
                "Ọjọ́ Àìkú|Ọjọ́ Ajé|Ọjọ́ Ìsẹ́gun|Ọjọ́rú|Ọjọ́bọ̀|Ọjọ́ Ẹtì|Ọjọ́ Àbámẹ́ta",
                "Àìk|Aj|Ìṣg|Ọjr|Ọjb|Ẹt|Àbá"),
            new Entry("0480",
                "مۇھەررەم|سەپەر|رەبىئۇلئەۋۋەل|رەبىئۇلئاخىر|جەمادىيەلئەۋۋەل|جەمادىيەلئاخىر|رەجەب|شەئبان|رامىزان|شەۋۋال|زۇلقەئدە|زۇلھەججە",
                null,
                "يەكشەنبە|دۈشەنبە|سەيشەنبە|چارشەنبە|پەيشەنبە|جۈمە|شەنبە",
                "يە|دۈ|سە|چا|پە|جۈ|شە"),
            new Entry("0488",
                "Tamxarit|Màggal|Gàmmu|Rakki-gàmmu|Rakkaati-gàmmu|Maami-koor|Ndeyi-koor|Baraxlu|Koor|Kori|Diggi-tabaski|Tabaski",
                null,
                "Dibéer|Altine|Talaata|Àllarba|Alxames|Àjjuma|Gaawu",
                "Dib.|Alt.|Tal.|Àll.|Alx.|Àjj.|Gaa."),
            new Entry("048C",
                "محرّم|صفر|ربيع الأوّل|ربيع الثاني|جمادى الأول|جمادى الثاني|رجب|شعبان|رمضان|شوّال|ذو القعدة|ذو الحجّة",
                null,
                "یکشنبه|دوشنبه|سه\u200C شنبه|چهار شنبه|پنجشنبه|جمعه|شنبه",
                null),
            new Entry("0492 7C92",
                "ذی الحجه|سەفەر|ڕەبیعی یەک|ڕەبیعی دوو|جومادی یەک|جومادی دوو|رەجەب|شەعبان|ڕەمەزان|شەوال|زولعەقدە|زولحەجە",
                null,
                "یەکشەممە|دووشەممە|سێشەممە|چوارشەممە|پێنجشەممە|ھەینی|شەممە",
                null),
            new Entry("0820",
                "محرم|صفر|ربیع الاول|ربیع الثانی|جمادی الاول|جمادی الثانی|رجب|شعبان|رمضان|شوال|ذو القعد|ذو الحج",
                null,
                "اتوار|پير|منگل|بدھ|جمعرات|جمعه|هفته",
                null),
            new Entry("083E",
                "Muharram|Safar|Rabiul Awal|Rabiul Akhir|Jamadil Awal|Jamadil Akhir|Rejab|Syaaban|Ramadhan|Syawal|Zulkaedah|Zulhijjah",
                "Muh|Saf|Raw|Rak|Jaw|Jak|Rej|Syb|Ram|Syw|Zkh|Zhj",
                "Ahad|Isnin|Selasa|Rabu|Khamis|Jumaat|Sabtu",
                "Ahad|Isnin|Sel|Rabu|Khamis|Jumaat|Sabtu"),
            new Entry("0845",
                "মহরম|সফর|রবি-উল-আউয়াল|রবিp-আথ-থানি|জুমাদা-আল-উলা|জুমাদা-আথ-আখিরা|রজব|শাবান|রমজান|শাওয়াল|ধু-আল-কদা|ধূ-আল-হিজ্জা",
                "মহরম|সফর|রবি-উল-আউয়াল|রবি-আথ-থানি|জুমাদা-আল-উলা|জুমাদা-আথ-আখিরা|রজব|শাবান|রমজান|শাওয়াল|ধু-আল-কদা|ধূ-আল-হিজ্জা",
                "রবিবার|সোমবার|মঙ্গলবার|বুধবার|বৃহস্পতিবার|শুক্রবার|শনিবার",
                "রবি.|সোম.|মঙ্গল.|বুধ.|বৃহ.|শুক্র.|শনি."),
            new Entry("0846 7C46",
                "محرّم|صفر|ربیع الأوّل|ربیع الثانی|جمادى الأول|جمادى الثانی|رجب|شعبان|رمضان|شوّال|ذو القعد|ذو الحجّ",
                null,
                "سومر|اڱارو|اربع|خميس|جمعو|ڇنڇر|آچر",
                "سو|اڱ|ار|خم|جمعو|ڇن|آچ"),
            new Entry("0859 7C59",
                "محرّم|صفر|ربیع الأوّل|ربیع الثانی|جمادى الأول|جمادى الثانی|رجب|شعبان|رمضان|شوّال|ذو القعد|ذو الحجّ",
                "محرّم|صفر|ربیع i|ربیع ii|جمادى i|جمادى ii|رجب|شعبان|رمضان|شوّال|ذو القعد|ذو الحجّ",
                "سومر|اڱارو|اربع|خميس|جمعو|ڇنڇر|آچر",
                "سو|اڱ|ار|خم|جمعو|ڇن|آچ"),
            new Entry("085F 7C5F",
                "Muharram|Safar|Rabiâ al-awwal (Rabiâ I)|Rabiâ al-thani (Rabiâ II)|Jumada al-oula (Jumada I)|Jumada al-thania (Jumada II)|Radjab|Chaâban|Ramadan|Chawwal|Dhu al-Qiâda|Dhu al-Hijjah",
                "Muh|Saf|Ra-I|Ra-II|Ju-I|Ju-II|Raj|Cha|Ram|Chw|Qiâ|Hij",
                "Acer|Arime|Aram|Ahad|Amhadh|Sem|Sedh",
                "Ace|Ari|Ara|Aha|Amh|Sem|Sed"),
            new Entry("0C01 1001 1401",
                "محرم|صفر|ربيع الأول|ربيع الآخرة|جمادى الأولى|جمادى الآخرة|رجب|شعبان|رمضان|شوال|ذو القعدة|ذو الحجة",
                null,
                "الأحد|الإثنين|الثلاثاء|الأربعاء|الخميس|الجمعة|السبت",
                null),
            new Entry("105F 785F",
                "ⵎⵓⵃⴰⵕⵕⴰⵎ|ⵚⴰⴼⴰⵕ|ⵕⴰⴱⵉⵄ ⵍⵡⵡⵍ (ⵕⴰⴱⵉⵄ 1)|ⵕⴰⴱⵉⵄ ⵜⵜⴰⵏⵉ (ⵕⴰⴱⵉⵄ 2)|ⵊⵓⵎⴰⴷⴰ ⵍⵡⵡⵍ (ⵊⵓⵎⴰⴷⴰ 1)|ⵊⵓⵎⴰⴷⴰ ⵜⵜⴰⵏⵉ (ⵊⵓⵎⴰⴷⴰ 2)|ⵕⴰⵊⴰⴱ|ⵛⵄⴱⴰⵏ|ⵕⵎⴹⴰⵏ|ⵛⵡⵡⴰⵍ|ⴷⵓ ⵍⵇⵉⵄⴷⴰ|ⴷⵓ ⵍⵃⵉⵊⵊⴰ",
                null,
                "ⴰⵙⴰⵎⴰⵙ|ⴰⵢⵏⴰⵙ|ⴰⵙⵉⵏⴰⵙ|ⴰⴽⵕⴰⵙ|ⴰⴽⵡⴰⵙ|ⴰⵙⵉⵎⵡⴰⵙ|ⴰⵙⵉⴹⵢⴰⵙ",
                "ⵙⵎⵙ|ⵢⵏⵙ|ⵙⵏⵙ|ⴽⵕⵙ|ⴽⵡⵙ|ⵙⵎⵡ|ⵙⴹⵙ"),
            new Entry("3009 4409 4C09",
                "Muharram|Safar|Rabiul Awal|Rabiul Akhir|Jamadil Awal|Jamadil Akhir|Rejab|Syaaban|Ramadhan|Syawal|Zulkaedah|Zulhijjah",
                "Muh|Sfr|Raw|Rak|Jaw|Jak|Rjb|Syb|Ram|Syw|Zkh|Zhj",
                "Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday",
                "Sun|Mon|Tue|Wed|Thu|Fri|Sat"),
            new Entry("742C",
                "Мәһәррәм|Сәфәр|Рәбиүләввәл|Рәбиүахыр|Ҹәмадијәләввәл|Ҹәмадијәлахыр|Рәҹәб|Шабан|Рамазан|Шәввал|Зилгәдә|Зилһиҹҹә",
                null,
                "Базар|Базар\u00A0ертәси|Чәршәнбә\u00A0ахшамы|Чәршәнбә|Ҹүмә\u00A0ахшамы|Ҹүмә|Шәнбә",
                "Б|Бе|Ча|Ч|Ҹа|Ҹ|Ш"),
            new Entry("7843",
                "Муҳаррам|Сафар|Робиъ ул-аввал|Робиъ ус-соний|Жумад ул-аввал|Жумад ус-соний|Ражаб|Шаъбон|Рамазон|Шаввол|Зулқаъда|Зулҳижжа",
                null,
                "якшанба|душанба|сешанба|чоршанба|пайшанба|жума|шанба",
                "якш|дш|сш|чш|пш|ж|ш"),
        };

        private static readonly Entry[] PersianEntries =
        {
            new Entry("040C 080C 0C0C 100C 140C 180C 1C0C 200C 240C 280C 2C0C 300C 340C 380C 3C0C",
                "Fàrvàrdine|ordibéhécht|khordad|tir|mordàd|shàhŕivàr|méhr|aban|azàr|déy|bàhmàn|ésfànd",
                null,
                "Yékchanbé|Dochànbé|Séchànbe|Chaharchanbé|Pànjchànbé|Jomé|Chànbe",
                null),
            new Entry("042C 742C 782C",
                "Fərvərdin|Ürdibehişt|Xürdad|Tir|Mürdad|Şəhrivər|Mehr|Aban|Azər|Day|Bəhmən|İsfənd",
                "Fər|Üsrd|Xür|Tir|Mür|Şəh|Meh|Abn|Azr|Day|Bəh|İsf",
                "Bazar|Bazar ertəsi|Çərşənbə axşamı|Çərşənbə|Cümə axşamı|Cümə|Şənbə",
                "B|B.E|Ç.A|Ç|C.A|C|Ş"),
            new Entry("0442",
                "Farwardin|Ordibeheşt|Hordad|Tir|Mordad|Şahriwar|Mehr|Aban|Azar|Deý|Bahman|Esfand",
                "Far|Ord|Hor|Tir|Mor|Şah|Meh|Aba|Aza|Deý|Bah|Esf",
                "Ýekşenbe|Duşenbe|Sişenbe|Çarşenbe|Penşenbe|Anna|Şenbe",
                "Ýek|Duş|Siş|Çar|Pen|Ann|Şen"),
            new Entry("045A",
                "ܦܪܘܪܕܝܢ|ܐܪܕܝܒܗܫܬ|ܟ݂ܪܕܐܕ|ܬܝܪ|ܐܡܪܕܐܕ|ܫܗܪܝܘܪ|ܡܗܪ|ܐܒܐܢ|ܐܕ݂ܪ|ܕܝ|ܒܗܡܢ|ܐܣܦܢܕ",
                "ܦܪܘ|ܐܪܕ|ܟܪܕ|ܬܝܪ|ܐܡܕ|ܫܪܝ|ܡܗܪ|ܐܒܢ|ܐܕܪ|ܕܝ|ܒܗܡ|ܐܣܦ",
                "ܝܟ ܫܢܒܗ|ܕܘܫܢܒܗ|ܕܘܫܢܒܗ|ܔܗܐܪܫܢܒܗ|ܒܢܔ ܫܢܒܗ|ܔܡܥܗ|ܫܢܒܗ",
                "ܝܟܫ|ܕܘܫ|ܣܗܫ|ܔܗܫ|ܒܢܫ|ܔܡܥ|ܫܢܒ"),
            new Entry("0463",
                "وری|غويی|غبرګولی|چنګاښ|زمری|وږی|تله|لړم|ليندۍ|مرغومی|سلواغه|كب",
                null,
                "یکشنبه|دوشنبه|سه\u200Cشنبه|چارشنبه|پنجشنبه|جمعه|شنبه",
                null),
            new Entry("048C",
                "حمل|ثور|جوزا|سرطان|اسد|سنبله|میزان|عقرب|قوس|جدی|دلو|حوت",
                null,
                "یکشنبه|دوشنبه|سه\u200C شنبه|چهار شنبه|پنجشنبه|جمعه|شنبه",
                null),
            new Entry("0492",
                "خاکەلێوە|گوڵان|جۆزەردان|پووشپەڕ|گەلاوێژ|خەرمانان|ڕەزبەر|گەڵاڕێزان|سەرماوەز|بەفرانبار|ڕێبەندان|ڕەشەمە",
                null,
                "یەکشەممە|دووشەممە|سێشەممە|چوارشەممە|پێنجشەممە|ھەینی|شەممە",
                null),
        };
    }
}
