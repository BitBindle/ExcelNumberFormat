using System;
using System.Globalization;
using NUnit.Framework;

namespace ExcelNumberFormat.Tests
{
    /// <summary>
    /// Excel 16 for Windows gives these texts for =TEXT(serial, format), in the 1900 date system.
    /// </summary>
    [TestFixture]
    public class CalendarNamesOfLanguagesTests
    {
        // A day in each month of the Hijri year 1448. The first seven days are a Sunday, a Monday and so on.
        static readonly int[] Serials = { 46201, 46230, 46259, 46288, 46317, 46346, 46375, 46404, 46433, 46462, 46491, 46527 };

        static string Format(object value, string format)
        {
            return new NumberFormat(format).Format(value, CultureInfo.InvariantCulture);
        }

        // The locale ids of the languages with the same names, the names of the months and days, and their short names
        [TestCase("0401 0445 045F 0473 0801 0873 1801 1C01 2001 2401 2801 2C01 3001 3401 3801 380C 3C01 4001",
            "محرم|صفر|ربيع\u00A0الأول|ربيع\u00A0الثاني|جمادى\u00A0الأولى|جمادى\u00A0الثانية|رجب|شعبان|رمضان|شوال|ذو\u00A0القعدة|ذو\u00A0الحجة",
            "محرم|صفر|ربيع\u00A0الأول|ربيع\u00A0الثاني|جمادى\u00A0الأولى|جمادى\u00A0الثانية|رجب|شعبان|رمضان|شوال|ذو\u00A0القعدة|ذو\u00A0الحجة",
            "الأحد|الإثنين|الثلاثاء|الأربعاء|الخميس|الجمعة|السبت",
            "الأحد|الإثنين|الثلاثاء|الأربعاء|الخميس|الجمعة|السبت")]
        [TestCase("0402 0403 0404 0405 0406 0407 0408 0409 040A 040B 040D 040E 040F 0410 0411 0412 0413 0414 0415 0416 0417 0418 0419 041A 041B 041D 041E 0422 0423 0424 0425 0426 0427 042A 042B 042D 042E 042F 0430 0431 0432 0433 0434 0435 0436 0437 0438 0439 043A 043B 043D 0441 0446 0447 0448 0449 044A 044B 044C 044D 044E 044F 0450 0451 0452 0453 0454 0455 0456 0457 045A 045B 045C 045D 045E 0460 0461 0462 0464 0468 046B 046C 046D 046E 046F 0470 0471 0472 0474 0475 0476 0477 0478 047A 047C 047E 0481 0482 0483 0484 0485 0487 0491 0803 0804 0807 0809 080A 0810 0813 0814 0816 0818 0819 081A 081D 082E 0832 083B 083C 0849 085D 0860 0861 086B 0C04 0C07 0C09 0C0A 0C1A 0C3B 0C50 0C51 0C6B 1004 1007 1009 100A 101A 103B 1404 1407 1409 140A 141A 143B 1809 180A 181A 183B 1C09 1C0A 1C1A 1C3B 2009 200A 201A 203B 240A 241A 243B 2809 280A 281A 2C09 2C0A 2C1A 300A 301A 3409 340A 380A 3C09 3C0A 4009 400A 440A 4809 480A 4C0A 500A 540A 5C0A 641A 681A 6C1A 701A 703B 743B 7804 7814 781A 783B 7850 785D",
            "Muharram|Safar|Rabi' Awwal|Rabi' Thani|Jamada El Oula|Jamada El Thaniah|Rajab|Sha'ban|Ramadan|Shawwal|Thoul Ki'dah|Thoul Hijjah",
            "Muharram|Safar|Rabi' Awwal|Rabi' Thani|Jamada El Oula|Jamada El Thaniah|Rajab|Sha'ban|Ramadan|Shawwal|Thoul Ki'dah|Thoul Hijjah",
            "AlAhad|AlEthnien|AthThulatha|AlArbia'a|AlKhamis|AlJumaa|AsSabt",
            "AlAhad|AlEthnien|AthThulatha|AlArbia'a|AlKhamis|AlJumaa|AsSabt")]
        [TestCase("040C 080C 0C0C 100C 140C 180C 1C0C 200C 240C 280C 2C0C 300C 340C 3C0C",
            "Mouharam|Safar|Rabi' Aoual|Rabi' Thani|Jamada El Oula|Jamada El Thaniah|Rajab|Chaaban|Ramadan|Chaoual|Zoul Ki'dah|Zoul Hijjah",
            "Mouharam|Safar|Rabi' Aoual|Rabi' Thani|Jamada El Oula|Jamada El Thaniah|Rajab|Chaaban|Ramadan|Chaoual|Zoul Ki'dah|Zoul Hijjah",
            "dimanche|lundi|mardi|mercredi|jeudi|vendredi|samedi",
            "dim.|lun.|mar.|mer.|jeu.|ven.|sam.")]
        [TestCase("041C",
            "Muharrem|Safer|Rabiulevvel|Rabiulahir|Xhemadilevvel|Xhemadilahir|Rexhep|Shaban|Ramazan|Sheval|Dhulkade|Dhulhixhxhe",
            "Muharrem|Safer|Rabiulevvel|Rabiulahir|Xhemadilevvel|Xhemadilahir|Rexhep|Shaban|Ramazan|Sheval|Dhulkade|Dhulhixhxhe",
            "e diel|e hënë|e martë|e mërkurë|e enjte|e premte|e shtunë",
            "Die|Hën|Mar|Mër|Enj|Pre|Sht")]
        [TestCase("041F",
            "Muharrem|Safer|Rebiyülevvel|Rebiyülahir|Cemaziyelevvel|Cemaziyelahir|Recep|Şaban|Ramazan|Şevval|Zilkade|Zilhicce",
            "Muharrem|Safer|Rebiyülevvel|Rebiyülahir|Cemaziyelevvel|Cemaziyelahir|Recep|Şaban|Ramazan|Şevval|Zilkade|Zilhicce",
            "Pazar|Pazartesi|Salı|Çarşamba|Perşembe|Cuma|Cumartesi",
            "Paz|Pzt|Sal|Çar|Per|Cum|Cmt")]
        [TestCase("0420",
            "محرّم|صفر|ربیع الأوّل|ربیع الثانی|جمادى الأول|جمادى الثانی|رجب|شعبان|رمضان|شوّال|ذو القعد|ذو الحجّ",
            "محرّم|صفر|ربیع الأوّل|ربیع الثانی|جمادى الأول|جمادى الثانی|رجب|شعبان|رمضان|شوّال|ذو القعد|ذو الحجّ",
            "اتوار|پير|منگل|بدھ|جمعرات|جمعه|هفته",
            "اتوار|پير|منگل|بدھ|جمعرات|جمعه|هفته")]
        [TestCase("0421",
            "Muharam|Safar|Rabiulawal|Rabiulakhir|Jumadilawal|Jumadilakhir|Rajab|Syakban|Ramadan|Syawal|Zulkaidah|Zulhijah",
            "Muharam|Safar|Rabiulawal|Rabiulakhir|Jumadilawal|Jumadilakhir|Rajab|Syakban|Ramadan|Syawal|Zulkaidah|Zulhijah",
            "Minggu|Senin|Selasa|Rabu|Kamis|Jumat|Sabtu",
            "Mgg|Sen|Sel|Rab|Kam|Jum|Sab")]
        [TestCase("0428",
            "Муҳаррам|Сафар|Рабеъулаввал|Рабеъуссонӣ|Ҷимодиюлаввал|Ҷимодиюссонӣ|Раҷаб|Шаъбон|Рамазон|Шаввол|Зулқаъда|Зулҳиҷҷа",
            "Муҳаррам|Сафар|Рабеъулаввал|Рабеъуссонӣ|Ҷимодиюлаввал|Ҷимодиюссонӣ|Раҷаб|Шаъбон|Рамазон|Шаввол|Зулқаъда|Зулҳиҷҷа",
            "Яш|Душанбе|Сешанбе|Чоршанбе|Панҷшанбе|Ҷумъа|Шанбе",
            "Яш|Дш|Сш|Чш|Пш|Ҷм|Шн")]
        [TestCase("0429",
            "محرم|صفر|ربیع الاول|ربیع الثانی|جمادی الاول|جمادی الثانی|رجب|شعبان|رمضان|شوال|ذی القعده|ذی الحجه",
            "محرم|صفر|ربیع الاول|ربیع الثانی|جمادی الاول|جمادی الثانی|رجب|شعبان|رمضان|شوال|ذی القعده|ذی الحجه",
            "يكشنبه|دوشنبه|سه\u00A0شنبه|چهارشنبه|پنجشنبه|جمعه|شنبه",
            "يكشنبه|دوشنبه|سه\u00A0شنبه|چهارشنبه|پنجشنبه|جمعه|شنبه")]
        [TestCase("042C 782C",
            "Məhərrəm|Səfər|Rəbiüləvvəl|Rəbiülaxır|Cəmadiyələvvəl|Cəmadiyəlaxır|Rəcəb|Şaban|Ramazan|Şəvval|Zilqədə|Zilhiccə",
            "Məhərrəm|Səfər|Rəbiüləvvəl|Rəbiülaxır|Cəmadiyələvvəl|Cəmadiyəlaxır|Rəcəb|Şaban|Ramazan|Şəvval|Zilqədə|Zilhiccə",
            "Bazar|Bazar\u00A0ertəsi|Çərşənbə\u00A0axşamı|Çərşənbə|Cümə\u00A0axşamı|Cümə|Şənbə",
            "B|Be|Ça|Ç|Ca|C|Ş")]
        [TestCase("043E",
            "Muharram|Safar|Rabiul Awal|Rabiul Akhir|Jamadil Awal|Jamadil Akhir|Rejab|Syaaban|Ramadhan|Syawal|Zulkaedah|Zulhijjah",
            "Muh|Saf|Raw|Rak|Jaw|Jak|Rej|Syb|Ram|Syw|Zkh|Zhj",
            "Ahad|Isnin|Selasa|Rabu|Khamis|Jumaat|Sabtu",
            "Ahd|Isn|Sel|Rab|Kha|Jum|Sab")]
        [TestCase("043F",
            "Қаңтар|Ақпан|Наурыз|Сәуір|Мамыр|Маусым|Шілде|Тамыз|Қыркүйек|Қазан|Қараша|Желтоқсан",
            "Қаң|Ақп|Нау|Сәу|Мам|Мау|Шіл|Там|Қыр|Қаз|Қар|Жел",
            "Жексенбі|Дүйсенбі|Сейсенбі|Сәрсенбі|Бейсенбі|Жұма|Сенбі",
            "Жек|Дүй|Сей|Сәр|Бей|Жұм|Сен")]
        [TestCase("0440",
            "үчтүн айы|бирдин айы|жалган куран|чын куран|бугу|кулжа|теке|баш оона|аяк оона|тогуздун айы|жетинин айы|бештин айы",
            "үчтүн айы|бирдин айы|жалган куран|чын куран|бугу|кулжа|теке|баш оона|аяк оона|тогуздун айы|жетинин айы|бештин айы",
            "Жекшемби|Дүйшөмбү|Шейшемби|Шаршемби|Бейшемби|Жума|Ишемби",
            "Жш|Дш|Шш|Шр|Бш|Жм|Иш")]
        [TestCase("0442",
            "Aşyr|Sapar|Rebiül-ewwel|Rebiül-ahyr|Jemaziýel-ewwel|Jemaziýel-ahyr|Rejep|Meret|Remezan|Baýram|Zilkade|Gurban",
            "Aşy|Sap|Rbe|Rba|Jme|Jma|Rej|Mer|Rem|Baý|Zil|Gur",
            "Duşenbe|Sişenbe|Çarşenbe|Penşenbe|Anna|Şenbe|Ýekşenbe",
            "Db|Sb|Çb|Pb|An|Şb|Ýb")]
        [TestCase("0443",
            "Muharram|Safar|Robi’ ul-avval|Robi’ us-soniy|Jumad ul-avval|Jumad us-soniy|Rajab|Sha’bon|Ramazon|Shavvol|Zulqa’da|Zulhijja",
            "Muharram|Safar|Robi’ ul-avval|Robi’ us-soniy|Jumad ul-avval|Jumad us-soniy|Rajab|Sha’bon|Ramazon|Shavvol|Zulqa’da|Zulhijja",
            "yakshanba|dushanba|seshanba|chorshanba|payshanba|juma|shanba",
            "Du|Se|Ch|Pa|Ju|Sh|Ya")]
        [TestCase("0444",
            "Мөхәррәм|Сәфәр|Рабигыль-әүвәл|Рабигыль-ахир|Җөмәдиәл-әүвәл|Җөмәдиәл-ахир|Рәҗәп|Шәгъбан|Рамазан|Шәүвәл|Зөлкагыйдә|Зөлхиҗҗә",
            "Мөхәррәм|Сәфәр|Рабигыль-әүвәл|Рабигыль-ахир|Җөмәдиәл-әүвәл|Җөмәдиәл-ахир|Рәҗәп|Шәгъбан|Рамазан|Шәүвәл|Зөлкагыйдә|Зөлхиҗҗә",
            "Якшәмбе|Дүшәмбе|Сишәмбе|Чәршәмбе|Пәнҗешәмбе|Җомга|Шимбә",
            "Якш.|Дүш.|Сиш.|Чәрш.|Пәнҗ.|Җом.|Шим.")]
        [TestCase("0463",
            "محرم|صفر|ربيع الأوّل|ربيع الثاني|جمادى الأول|جمادى الثانى|رجب|شعبان|رمضان|شوّال|ذو القعدة|ذو الحجّة",
            "محرم|صفر|ربيع الأوّل|ربيع الثاني|جمادى الأول|جمادى الثانى|رجب|شعبان|رمضان|شوّال|ذو القعدة|ذو الحجّة",
            "یکشنبه|دوشنبه|سه\u200Cشنبه|چارشنبه|پنجشنبه|جمعه|شنبه",
            "یکشنبه|دوشنبه|سه\u200Cشنبه|چارشنبه|پنجشنبه|جمعه|شنبه")]
        [TestCase("0465",
            "މުޙައްރަމް|ޞަފަރު|ރަބީޢުލްއައްވަލް|ރަބީޢުލްއާޚިރު|ޖުމާދަލްއޫލާ|ޖުމާދަލްއާޚިރާ|ރަޖަބް|ޝަޢްބާން|ރަމަޟާން|ޝައްވާލް|ޛުލްޤަޢިދާ|ޛުލްޙިއްޖާ",
            "މުޙައްރަމް|ޞަފަރު|ރަބީޢުލްއައްވަލް|ރަބީޢުލްއާޚިރު|ޖުމާދަލްއޫލާ|ޖުމާދަލްއާޚިރާ|ރަޖަބް|ޝަޢްބާން|ރަމަޟާން|ޝައްވާލް|ޛުލްޤަޢިދާ|ޛުލްޙިއްޖާ",
            "އާދީއްތަ|ހޯމަ|އަންގާރަ|ބުދަ|ބުރާސްފަތި|ހުކުރު|ހޮނިހިރު",
            "އާދީއްތަ|ހޯމަ|އަންގާރަ|ބުދަ|ބުރާސްފަތި|ހުކުރު|ހޮނިހިރު")]
        [TestCase("0467 0867",
            "haaraana|dewo haaraana|gammu|rakki gammu|rakkaati gammu|afuru|yummum yaawa|yaawa|koorka|humturaandu|safturaandu|taaski",
            "haar|d. haar|gam|r. gam|ri. gam|afu|y. yaa|yaa|koor|humt|saft|taas",
            "Alati|Tenen|Talaata|Alarba|Alkamisa|Juma|Asewe",
            "Ala|Ten|Tal|Ala|Alk|Jum|Ase")]
        [TestCase("046A",
            "Oṣu Muharram|Oṣu Safar|Oṣu R Awwal|Oṣu R Aakhir|Oṣu J Awwal|Oṣu J Aakhira|Oṣu Rajab|Oṣu Sha'baan|Oṣu Ramadhan|Oṣu Shawwal|Oṣu Dhul Qa'dah|Oṣu Dhul Hijjah",
            "Oṣu Muharram|Oṣu Safar|Oṣu R Awwal|Oṣu R Aakhir|Oṣu J Awwal|Oṣu J Aakhira|Oṣu Rajab|Oṣu Sha'baan|Oṣu Ramadhan|Oṣu Shawwal|Oṣu Dhul Qa'dah|Oṣu Dhul Hijjah",
            "Ọjọ́ Àìkú|Ọjọ́ Ajé|Ọjọ́ Ìsẹ́gun|Ọjọ́rú|Ọjọ́bọ̀|Ọjọ́ Ẹtì|Ọjọ́ Àbámẹ́ta",
            "Àìk|Aj|Ìṣg|Ọjr|Ọjb|Ẹt|Àbá")]
        [TestCase("0480",
            "مۇھەررەم|سەپەر|رەبىئۇلئەۋۋەل|رەبىئۇلئاخىر|جەمادىيەلئەۋۋەل|جەمادىيەلئاخىر|رەجەب|شەئبان|رامىزان|شەۋۋال|زۇلقەئدە|زۇلھەججە",
            "مۇھەررەم|سەپەر|رەبىئۇلئەۋۋەل|رەبىئۇلئاخىر|جەمادىيەلئەۋۋەل|جەمادىيەلئاخىر|رەجەب|شەئبان|رامىزان|شەۋۋال|زۇلقەئدە|زۇلھەججە",
            "يەكشەنبە|دۈشەنبە|سەيشەنبە|چارشەنبە|پەيشەنبە|جۈمە|شەنبە",
            "يە|دۈ|سە|چا|پە|جۈ|شە")]
        [TestCase("0488",
            "Tamxarit|Màggal|Gàmmu|Rakki-gàmmu|Rakkaati-gàmmu|Maami-koor|Ndeyi-koor|Baraxlu|Koor|Kori|Diggi-tabaski|Tabaski",
            "Tamxarit|Màggal|Gàmmu|Rakki-gàmmu|Rakkaati-gàmmu|Maami-koor|Ndeyi-koor|Baraxlu|Koor|Kori|Diggi-tabaski|Tabaski",
            "Dibéer|Altine|Talaata|Àllarba|Alxames|Àjjuma|Gaawu",
            "Dib.|Alt.|Tal.|Àll.|Alx.|Àjj.|Gaa.")]
        [TestCase("048C",
            "محرّم|صفر|ربيع الأوّل|ربيع الثاني|جمادى الأول|جمادى الثاني|رجب|شعبان|رمضان|شوّال|ذو القعدة|ذو الحجّة",
            "محرّم|صفر|ربيع الأوّل|ربيع الثاني|جمادى الأول|جمادى الثاني|رجب|شعبان|رمضان|شوّال|ذو القعدة|ذو الحجّة",
            "یکشنبه|دوشنبه|سه\u200C شنبه|چهار شنبه|پنجشنبه|جمعه|شنبه",
            "یکشنبه|دوشنبه|سه\u200C شنبه|چهار شنبه|پنجشنبه|جمعه|شنبه")]
        [TestCase("0492",
            "ذی الحجه|سەفەر|ڕەبیعی یەک|ڕەبیعی دوو|جومادی یەک|جومادی دوو|رەجەب|شەعبان|ڕەمەزان|شەوال|زولعەقدە|زولحەجە",
            "ذی الحجه|سەفەر|ڕەبیعی یەک|ڕەبیعی دوو|جومادی یەک|جومادی دوو|رەجەب|شەعبان|ڕەمەزان|شەوال|زولعەقدە|زولحەجە",
            "یەکشەممە|دووشەممە|سێشەممە|چوارشەممە|پێنجشەممە|ھەینی|شەممە",
            "یەکشەممە|دووشەممە|سێشەممە|چوارشەممە|پێنجشەممە|ھەینی|شەممە")]
        [TestCase("0820",
            "محرم|صفر|ربیع الاول|ربیع الثانی|جمادی الاول|جمادی الثانی|رجب|شعبان|رمضان|شوال|ذو القعد|ذو الحج",
            "محرم|صفر|ربیع الاول|ربیع الثانی|جمادی الاول|جمادی الثانی|رجب|شعبان|رمضان|شوال|ذو القعد|ذو الحج",
            "اتوار|پير|منگل|بدھ|جمعرات|جمعه|هفته",
            "اتوار|پير|منگل|بدھ|جمعرات|جمعه|هفته")]
        [TestCase("083E",
            "Muharram|Safar|Rabiul Awal|Rabiul Akhir|Jamadil Awal|Jamadil Akhir|Rejab|Syaaban|Ramadhan|Syawal|Zulkaedah|Zulhijjah",
            "Muh|Saf|Raw|Rak|Jaw|Jak|Rej|Syb|Ram|Syw|Zkh|Zhj",
            "Ahad|Isnin|Selasa|Rabu|Khamis|Jumaat|Sabtu",
            "Ahad|Isnin|Sel|Rabu|Khamis|Jumaat|Sabtu")]
        [TestCase("0845",
            "মহরম|সফর|রবি-উল-আউয়াল|রবিp-আথ-থানি|জুমাদা-আল-উলা|জুমাদা-আথ-আখিরা|রজব|শাবান|রমজান|শাওয়াল|ধু-আল-কদা|ধূ-আল-হিজ্জা",
            "মহরম|সফর|রবি-উল-আউয়াল|রবি-আথ-থানি|জুমাদা-আল-উলা|জুমাদা-আথ-আখিরা|রজব|শাবান|রমজান|শাওয়াল|ধু-আল-কদা|ধূ-আল-হিজ্জা",
            "রবিবার|সোমবার|মঙ্গলবার|বুধবার|বৃহস্পতিবার|শুক্রবার|শনিবার",
            "রবি.|সোম.|মঙ্গল.|বুধ.|বৃহ.|শুক্র.|শনি.")]
        [TestCase("0846",
            "محرّم|صفر|ربیع الأوّل|ربیع الثانی|جمادى الأول|جمادى الثانی|رجب|شعبان|رمضان|شوّال|ذو القعد|ذو الحجّ",
            "محرّم|صفر|ربیع الأوّل|ربیع الثانی|جمادى الأول|جمادى الثانی|رجب|شعبان|رمضان|شوّال|ذو القعد|ذو الحجّ",
            "سومر|اڱارو|اربع|خميس|جمعو|ڇنڇر|آچر",
            "سو|اڱ|ار|خم|جمعو|ڇن|آچ")]
        [TestCase("0859",
            "محرّم|صفر|ربیع الأوّل|ربیع الثانی|جمادى الأول|جمادى الثانی|رجب|شعبان|رمضان|شوّال|ذو القعد|ذو الحجّ",
            "محرّم|صفر|ربیع i|ربیع ii|جمادى i|جمادى ii|رجب|شعبان|رمضان|شوّال|ذو القعد|ذو الحجّ",
            "سومر|اڱارو|اربع|خميس|جمعو|ڇنڇر|آچر",
            "سو|اڱ|ار|خم|جمعو|ڇن|آچ")]
        [TestCase("085F",
            "Muharram|Safar|Rabiâ al-awwal (Rabiâ I)|Rabiâ al-thani (Rabiâ II)|Jumada al-oula (Jumada I)|Jumada al-thania (Jumada II)|Radjab|Chaâban|Ramadan|Chawwal|Dhu al-Qiâda|Dhu al-Hijjah",
            "Muh|Saf|Ra-I|Ra-II|Ju-I|Ju-II|Raj|Cha|Ram|Chw|Qiâ|Hij",
            "Acer|Arime|Aram|Ahad|Amhadh|Sem|Sedh",
            "Ace|Ari|Ara|Aha|Amh|Sem|Sed")]
        [TestCase("0C01 1001 1401",
            "محرم|صفر|ربيع الأول|ربيع الآخرة|جمادى الأولى|جمادى الآخرة|رجب|شعبان|رمضان|شوال|ذو القعدة|ذو الحجة",
            "محرم|صفر|ربيع الأول|ربيع الآخرة|جمادى الأولى|جمادى الآخرة|رجب|شعبان|رمضان|شوال|ذو القعدة|ذو الحجة",
            "الأحد|الإثنين|الثلاثاء|الأربعاء|الخميس|الجمعة|السبت",
            "الأحد|الإثنين|الثلاثاء|الأربعاء|الخميس|الجمعة|السبت")]
        [TestCase("105F 785F",
            "ⵎⵓⵃⴰⵕⵕⴰⵎ|ⵚⴰⴼⴰⵕ|ⵕⴰⴱⵉⵄ ⵍⵡⵡⵍ (ⵕⴰⴱⵉⵄ 1)|ⵕⴰⴱⵉⵄ ⵜⵜⴰⵏⵉ (ⵕⴰⴱⵉⵄ 2)|ⵊⵓⵎⴰⴷⴰ ⵍⵡⵡⵍ (ⵊⵓⵎⴰⴷⴰ 1)|ⵊⵓⵎⴰⴷⴰ ⵜⵜⴰⵏⵉ (ⵊⵓⵎⴰⴷⴰ 2)|ⵕⴰⵊⴰⴱ|ⵛⵄⴱⴰⵏ|ⵕⵎⴹⴰⵏ|ⵛⵡⵡⴰⵍ|ⴷⵓ ⵍⵇⵉⵄⴷⴰ|ⴷⵓ ⵍⵃⵉⵊⵊⴰ",
            "ⵎⵓⵃⴰⵕⵕⴰⵎ|ⵚⴰⴼⴰⵕ|ⵕⴰⴱⵉⵄ ⵍⵡⵡⵍ (ⵕⴰⴱⵉⵄ 1)|ⵕⴰⴱⵉⵄ ⵜⵜⴰⵏⵉ (ⵕⴰⴱⵉⵄ 2)|ⵊⵓⵎⴰⴷⴰ ⵍⵡⵡⵍ (ⵊⵓⵎⴰⴷⴰ 1)|ⵊⵓⵎⴰⴷⴰ ⵜⵜⴰⵏⵉ (ⵊⵓⵎⴰⴷⴰ 2)|ⵕⴰⵊⴰⴱ|ⵛⵄⴱⴰⵏ|ⵕⵎⴹⴰⵏ|ⵛⵡⵡⴰⵍ|ⴷⵓ ⵍⵇⵉⵄⴷⴰ|ⴷⵓ ⵍⵃⵉⵊⵊⴰ",
            "ⴰⵙⴰⵎⴰⵙ|ⴰⵢⵏⴰⵙ|ⴰⵙⵉⵏⴰⵙ|ⴰⴽⵕⴰⵙ|ⴰⴽⵡⴰⵙ|ⴰⵙⵉⵎⵡⴰⵙ|ⴰⵙⵉⴹⵢⴰⵙ",
            "ⵙⵎⵙ|ⵢⵏⵙ|ⵙⵏⵙ|ⴽⵕⵙ|ⴽⵡⵙ|ⵙⵎⵡ|ⵙⴹⵙ")]
        [TestCase("3009 4409 4C09",
            "Muharram|Safar|Rabiul Awal|Rabiul Akhir|Jamadil Awal|Jamadil Akhir|Rejab|Syaaban|Ramadhan|Syawal|Zulkaedah|Zulhijjah",
            "Muh|Sfr|Raw|Rak|Jaw|Jak|Rjb|Syb|Ram|Syw|Zkh|Zhj",
            "Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday",
            "Sun|Mon|Tue|Wed|Thu|Fri|Sat")]
        [TestCase("742C",
            "Мәһәррәм|Сәфәр|Рәбиүләввәл|Рәбиүахыр|Ҹәмадијәләввәл|Ҹәмадијәлахыр|Рәҹәб|Шабан|Рамазан|Шәввал|Зилгәдә|Зилһиҹҹә",
            "Мәһәррәм|Сәфәр|Рәбиүләввәл|Рәбиүахыр|Ҹәмадијәләввәл|Ҹәмадијәлахыр|Рәҹәб|Шабан|Рамазан|Шәввал|Зилгәдә|Зилһиҹҹә",
            "Базар|Базар\u00A0ертәси|Чәршәнбә\u00A0ахшамы|Чәршәнбә|Ҹүмә\u00A0ахшамы|Ҹүмә|Шәнбә",
            "Б|Бе|Ча|Ч|Ҹа|Ҹ|Ш")]
        [TestCase("7843",
            "Муҳаррам|Сафар|Робиъ ул-аввал|Робиъ ус-соний|Жумад ул-аввал|Жумад ус-соний|Ражаб|Шаъбон|Рамазон|Шаввол|Зулқаъда|Зулҳижжа",
            "Муҳаррам|Сафар|Робиъ ул-аввал|Робиъ ус-соний|Жумад ул-аввал|Жумад ус-соний|Ражаб|Шаъбон|Рамазон|Шаввол|Зулқаъда|Зулҳижжа",
            "якшанба|душанба|сешанба|чоршанба|пайшанба|жума|шанба",
            "якш|дш|сш|чш|пш|ж|ш")]
        public void TestNamesOfEachLanguage(string languages, string months, string shortMonths, string days, string shortDays)
        {
            foreach (var language in languages.Split(' '))
            {
                for (var i = 0; i < 12; i++)
                {
                    var expected = shortMonths.Split('|')[i] + "|" + months.Split('|')[i] + "|" + shortDays.Split('|')[i % 7] + "|" + days.Split('|')[i % 7];
                    Assert.AreEqual(expected, Format(Serials[i], "[$-6" + language + "]mmm|mmmm|ddd|dddd"), language);
                }
            }
        }

        // The calendar and the locale ids of the languages with the same names, for 2026-09-23
        [TestCase("8", "0401 040D 043D 0462 0801 0C01 1001 105F 1401 1801 180C 1C01 1C0C 2001 200C 2401 2801 280C 2C01 3001 3401 340C 3801 3C01 4001 785F", "תשרי|תשרי|ד|יום\u00A0רביעי")]
        [TestCase("8", "0402 0403 0404 0405 0406 0407 0408 0409 040A 040B 040C 040E 040F 0410 0411 0412 0413 0414 0415 0416 0417 0418 0419 041A 041B 041C 041D 041E 041F 0420 0421 0422 0423 0424 0425 0426 0427 0428 0429 042A 042B 042C 042D 042E 042F 0430 0431 0432 0433 0434 0435 0436 0437 0438 0439 043A 043B 043E 043F 0440 0441 0442 0443 0444 0445 0446 0447 0448 0449 044A 044B 044C 044D 044E 044F 0450 0451 0452 0453 0454 0455 0456 0457 045A 045B 045C 045D 045E 045F 0460 0461 0463 0464 0465 0467 0468 046A 046B 046C 046D 046E 046F 0470 0471 0472 0473 0474 0475 0476 0477 0478 047A 047C 047E 0480 0481 0482 0483 0484 0485 0487 0488 048C 0491 0492 0803 0804 0807 0809 080A 080C 0810 0813 0814 0816 0818 0819 081A 081D 0820 082E 0832 083B 083C 083E 0845 0846 0849 0859 085D 085F 0860 0861 0867 086B 0873 0C04 0C07 0C09 0C0A 0C0C 0C1A 0C3B 0C50 0C51 0C6B 1004 1007 1009 100A 100C 101A 103B 1404 1407 1409 140A 140C 141A 143B 1809 180A 181A 183B 1C09 1C0A 1C1A 1C3B 2009 200A 201A 203B 240A 240C 241A 243B 2809 280A 281A 2C09 2C0A 2C0C 2C1A 3009 300A 300C 301A 3409 340A 380A 380C 3C09 3C0A 3C0C 4009 400A 4409 440A 4809 480A 4C09 4C0A 500A 540A 5C0A 641A 681A 6C1A 701A 703B 742C 743B 7804 7814 781A 782C 783B 7843 7850 785D", "Tishrei|Tishrei|Yom Revi'i|Yom Revi'i")]
        [TestCase("10", "0401 0439 0462 0801 0861 0C01 1001 1401 1801 180C 1C01 1C0C 2001 200C 2401 2801 280C 2C01 3001 3401 340C 3801 3C01 4001", "आश्वीन|आश्वीन|बुधवार|बुधवार")]
        [TestCase("10", "0402 0403 0404 0405 0406 0407 0408 0409 040A 040B 040C 040D 040E 040F 0410 0411 0412 0413 0414 0415 0416 0417 0418 0419 041A 041B 041C 041D 041E 041F 0420 0421 0422 0423 0424 0425 0426 0427 0428 0429 042A 042B 042C 042D 042E 042F 0430 0431 0432 0433 0434 0435 0436 0437 0438 043A 043B 043D 043E 043F 0440 0441 0442 0443 0444 0445 0446 0447 0448 0449 044A 044B 044C 044D 044E 044F 0450 0451 0452 0453 0454 0455 0456 0457 045A 045B 045C 045D 045E 045F 0460 0461 0463 0464 0465 0467 0468 046A 046B 046C 046D 046E 046F 0470 0471 0472 0473 0474 0475 0476 0477 0478 047A 047C 047E 0480 0481 0482 0483 0484 0485 0487 0488 048C 0491 0492 0803 0804 0807 0809 080A 080C 0810 0813 0814 0816 0818 0819 081A 081D 0820 082E 0832 083B 083C 083E 0845 0846 0849 0859 085D 085F 0860 0867 086B 0873 0C04 0C07 0C09 0C0A 0C0C 0C1A 0C3B 0C50 0C51 0C6B 1004 1007 1009 100A 100C 101A 103B 105F 1404 1407 1409 140A 140C 141A 143B 1809 180A 181A 183B 1C09 1C0A 1C1A 1C3B 2009 200A 201A 203B 240A 240C 241A 243B 2809 280A 281A 2C09 2C0A 2C0C 2C1A 3009 300A 300C 301A 3409 340A 380A 380C 3C09 3C0A 3C0C 4009 400A 4409 440A 4809 480A 4C09 4C0A 500A 540A 5C0A 641A 681A 6C1A 701A 703B 742C 743B 7804 7814 781A 782C 783B 7843 7850 785D 785F", "Asvina|Asvina|Budh|Budhavara")]
        [TestCase("16", "0401 0402 0403 0404 0405 0406 0407 0408 040A 040B 040D 040E 040F 0410 0411 0412 0413 0414 0415 0416 0417 0418 0419 041A 041B 041C 041D 041E 041F 0420 0421 0422 0423 0424 0425 0426 0427 0428 0429 042A 042B 042D 042E 042F 0430 0431 0432 0433 0434 0435 0436 0437 0438 0439 043A 043B 043D 043E 043F 0440 0441 0443 0444 0445 0446 0447 0448 0449 044A 044B 044C 044D 044E 044F 0450 0451 0452 0453 0454 0455 0456 0457 045B 045C 045D 045E 045F 0460 0461 0462 0464 0465 0467 0468 046A 046B 046C 046D 046E 046F 0470 0471 0472 0473 0474 0475 0476 0477 0478 047A 047C 047E 0480 0481 0482 0483 0484 0485 0487 0488 0491 0801 0803 0804 0807 080A 0810 0813 0814 0816 0818 0819 081A 081D 0820 082E 0832 083B 083C 083E 0845 0846 0849 0859 085D 085F 0860 0861 0867 086B 0873 0C01 0C04 0C07 0C0A 0C1A 0C3B 0C50 0C51 0C6B 1001 1004 1007 100A 101A 103B 105F 1401 1404 1407 140A 141A 143B 1801 180A 181A 183B 1C01 1C0A 1C1A 1C3B 2001 200A 201A 203B 2401 240A 241A 243B 2801 280A 281A 2C01 2C0A 2C1A 3001 300A 301A 3401 340A 3801 380A 3C01 3C0A 4001 400A 440A 480A 4C0A 500A 540A 641A 681A 6C1A 701A 703B 743B 7804 7814 781A 783B 7843 7850 785D 785F", "مهر|مهر|چهارشنبه|چهارشنبه")]
        [TestCase("16", "0409 0809 0C09 1009 1409 1809 1C09 2009 2809 2C09 3009 3409 3C09 4009 4409 4809 4C09 5C0A", "Mehr|Mehr|Chahārshanbeh|Chahārshanbeh")]
        public void TestNamesOfOtherCalendars(string calendar, string languages, string expected)
        {
            foreach (var language in languages.Split(' '))
                Assert.AreEqual(expected, Format(46288, "[$-" + calendar + language + "]mmm|mmmm|ddd|dddd"), language);
        }

        // The locale ids of the languages with the same names, and the names of the months and days in the Umm al-Qura calendar.
        // For the languages that have the English Hijri names, Excel results exist for one date. For 0407 and 0409, they exist for seven dates.
        [TestCase("0401 041C 041F 0421 042C 043E 0442 0443 0445 045F 0462 0463 0465 046A 0473 048C 0801 083E 0845 0846 0859 0867 0873 0C01 1001 105F 1401 1801 180C 1C01 1C0C 2001 200C 2401 2801 280C 2C01 3001 3401 340C 3801 380C 3C01 4001 742C 782C 7843 785F",
            "محرم|صفر|ربيع\u00A0الأول|ربيع\u00A0الثاني|جمادى\u00A0الأولى|جمادى\u00A0الثانية|رجب|شعبان|رمضان|شوال|ذو\u00A0القعدة|ذو\u00A0الحجة",
            "الأحد|الإثنين|الثلاثاء|الأربعاء|الخميس|الجمعة|السبت")]
        [TestCase("040C",
            "Mouharam|Safar|Rabi' Aoual|Rabi' Thani|Jamada El Oula|Jamada El Thaniah|Rajab|Chaaban|Ramadan|Chaoual|Zoul Ki'dah|Zoul Hijjah",
            "Dimanche|Lundi|Mardi|Mercredi|Jeudi|Vendredi|Samedi")]
        [TestCase("0402 0403 0404 0405 0406 0407 0408 0409 040A 040B 040D 040E 040F 0410 0411 0412 0413 0414 0415 0416 0417 0418 0419 041A 041B 041D 041E 0420 0422 0423 0424 0425 0426 0427 0428 042A 042B 042D 042E 042F 0430 0431 0432 0433 0434 0435 0436 0437 0438 0439 043A 043B 043D 043F 0440 0441 0444 0446 0447 0448 0449 044A 044B 044C 044D 044E 044F 0450 0451 0452 0453 0454 0455 0456 0457 045A 045B 045C 045D 045E 0460 0461 0464 0467 0468 046B 046C 046D 046E 046F 0470 0471 0472 0474 0475 0476 0477 0478 047A 047C 047E 0480 0481 0482 0483 0484 0485 0487 0488 0491 0803 0804 0807 0809 080A 080C 0810 0813 0814 0816 0818 0819 081A 081D 0820 082E 0832 083B 083C 0849 085D 085F 0860 0861 086B 0C04 0C07 0C09 0C0A 0C0C 0C1A 0C3B 0C50 0C51 0C6B 1004 1007 1009 100A 100C 101A 103B 1404 1407 1409 140A 140C 141A 143B 1809 180A 181A 183B 1C09 1C0A 1C1A 1C3B 2009 200A 201A 203B 240A 240C 241A 243B 2809 280A 281A 2C09 2C0A 2C0C 2C1A 3009 300A 300C 301A 3409 340A 380A 3C09 3C0A 3C0C 4009 400A 4409 440A 4809 480A 4C09 4C0A 500A 540A 5C0A 641A 681A 6C1A 701A 703B 743B 7804 7814 781A 783B 7850 785D",
            "Muharram|Safar|Rabi' Awwal|Rabi' Thani|Jamada El Oula|Jamada El Thaniah|Rajab|Sha'ban|Ramadan|Shawwal|Thoul Ki'dah|Thoul Hijjah",
            "AlAhad|AlEthnien|AthThulatha|AlArbia'a|AlKhamis|AlJumaa|AsSabt")]
        [TestCase("0429 0492",
            "محرم|صفر|ربيع\u00A0الأول|ربيع\u00A0الثاني|جمادى\u00A0الأولى|جمادى\u00A0الثانية|رجب|شعبان|رمضان|شوال|ذو\u00A0القعدة|ذو\u00A0الحجة",
            "يکشنبه|دوشنبه|سه شنبه|چهار شنبه|پنجشنبه|جمعه|شنبه")]
        public void TestUmAlQuraNamesOfEachLanguage(string languages, string months, string days)
        {
            foreach (var language in languages.Split(' '))
            {
                for (var i = 0; i < 12; i++)
                {
                    var month = months.Split('|')[i];
                    var day = days.Split('|')[i % 7];
                    Assert.AreEqual(month + "|" + month + "|" + day + "|" + day, Format(Serials[i], "[$-17" + language + "]mmm|mmmm|ddd|dddd"), language);
                }
            }
        }

        // The locale ids of the languages with the same names, the names of the months and days, and their short names in the Persian calendar
        [TestCase("040C 080C 0C0C 100C 140C 180C 1C0C 200C 240C 280C 2C0C 300C 340C 380C 3C0C",
            "Fàrvàrdine|ordibéhécht|khordad|tir|mordàd|shàhŕivàr|méhr|aban|azàr|déy|bàhmàn|ésfànd",
            "Fàrvàrdine|ordibéhécht|khordad|tir|mordàd|shàhŕivàr|méhr|aban|azàr|déy|bàhmàn|ésfànd",
            "Yékchanbé|Dochànbé|Séchànbe|Chaharchanbé|Pànjchànbé|Jomé|Chànbe",
            "Yékchanbé|Dochànbé|Séchànbe|Chaharchanbé|Pànjchànbé|Jomé|Chànbe")]
        [TestCase("042C 742C 782C",
            "Fərvərdin|Ürdibehişt|Xürdad|Tir|Mürdad|Şəhrivər|Mehr|Aban|Azər|Day|Bəhmən|İsfənd",
            "Fər|Üsrd|Xür|Tir|Mür|Şəh|Meh|Abn|Azr|Day|Bəh|İsf",
            "Bazar|Bazar ertəsi|Çərşənbə axşamı|Çərşənbə|Cümə axşamı|Cümə|Şənbə",
            "B|B.E|Ç.A|Ç|C.A|C|Ş")]
        [TestCase("0442",
            "Farwardin|Ordibeheşt|Hordad|Tir|Mordad|Şahriwar|Mehr|Aban|Azar|Deý|Bahman|Esfand",
            "Far|Ord|Hor|Tir|Mor|Şah|Meh|Aba|Aza|Deý|Bah|Esf",
            "Ýekşenbe|Duşenbe|Sişenbe|Çarşenbe|Penşenbe|Anna|Şenbe",
            "Ýek|Duş|Siş|Çar|Pen|Ann|Şen")]
        [TestCase("045A",
            "ܦܪܘܪܕܝܢ|ܐܪܕܝܒܗܫܬ|ܟ݂ܪܕܐܕ|ܬܝܪ|ܐܡܪܕܐܕ|ܫܗܪܝܘܪ|ܡܗܪ|ܐܒܐܢ|ܐܕ݂ܪ|ܕܝ|ܒܗܡܢ|ܐܣܦܢܕ",
            "ܦܪܘ|ܐܪܕ|ܟܪܕ|ܬܝܪ|ܐܡܕ|ܫܪܝ|ܡܗܪ|ܐܒܢ|ܐܕܪ|ܕܝ|ܒܗܡ|ܐܣܦ",
            "ܝܟ ܫܢܒܗ|ܕܘܫܢܒܗ|ܕܘܫܢܒܗ|ܔܗܐܪܫܢܒܗ|ܒܢܔ ܫܢܒܗ|ܔܡܥܗ|ܫܢܒܗ",
            "ܝܟܫ|ܕܘܫ|ܣܗܫ|ܔܗܫ|ܒܢܫ|ܔܡܥ|ܫܢܒ")]
        [TestCase("0463",
            "وری|غويی|غبرګولی|چنګاښ|زمری|وږی|تله|لړم|ليندۍ|مرغومی|سلواغه|كب",
            "وری|غويی|غبرګولی|چنګاښ|زمری|وږی|تله|لړم|ليندۍ|مرغومی|سلواغه|كب",
            "یکشنبه|دوشنبه|سه\u200Cشنبه|چارشنبه|پنجشنبه|جمعه|شنبه",
            "یکشنبه|دوشنبه|سه\u200Cشنبه|چارشنبه|پنجشنبه|جمعه|شنبه")]
        [TestCase("048C",
            "حمل|ثور|جوزا|سرطان|اسد|سنبله|میزان|عقرب|قوس|جدی|دلو|حوت",
            "حمل|ثور|جوزا|سرطان|اسد|سنبله|میزان|عقرب|قوس|جدی|دلو|حوت",
            "یکشنبه|دوشنبه|سه\u200C شنبه|چهار شنبه|پنجشنبه|جمعه|شنبه",
            "یکشنبه|دوشنبه|سه\u200C شنبه|چهار شنبه|پنجشنبه|جمعه|شنبه")]
        [TestCase("0492",
            "خاکەلێوە|گوڵان|جۆزەردان|پووشپەڕ|گەلاوێژ|خەرمانان|ڕەزبەر|گەڵاڕێزان|سەرماوەز|بەفرانبار|ڕێبەندان|ڕەشەمە",
            "خاکەلێوە|گوڵان|جۆزەردان|پووشپەڕ|گەلاوێژ|خەرمانان|ڕەزبەر|گەڵاڕێزان|سەرماوەز|بەفرانبار|ڕێبەندان|ڕەشەمە",
            "یەکشەممە|دووشەممە|سێشەممە|چوارشەممە|پێنجشەممە|ھەینی|شەممە",
            "یەکشەممە|دووشەممە|سێشەممە|چوارشەممە|پێنجشەممە|ھەینی|شەممە")]
        [TestCase("0429",
            "فروردین|اردیبهشت|خرداد|تیر|مرداد|شهریور|مهر|آبان|آذر|دی|بهمن|اسفند",
            "فروردین|اردیبهشت|خرداد|تیر|مرداد|شهریور|مهر|آبان|آذر|دی|بهمن|اسفند",
            "يكشنبه|دوشنبه|سه\u00A0شنبه|چهارشنبه|پنجشنبه|جمعه|شنبه",
            "يكشنبه|دوشنبه|سه\u00A0شنبه|چهارشنبه|پنجشنبه|جمعه|شنبه")]
        [TestCase("0409",
            "Farvardin|Ordibehesht|Khordād|Tir|Mordād|Shahrivar|Mehr|Ᾱban|Ᾱzar|Day|Bahmān|Esfand",
            "Farvardin|Ordibehesht|Khordād|Tir|Mordād|Shahrivar|Mehr|Ᾱban|Ᾱzar|Day|Bahmān|Esfand",
            "Yekshanbeh|Doshanbeh|Seshanbeh|Chahārshanbeh|Panjshanbeh|Jom'eh|shanbeh",
            "Yekshanbeh|Doshanbeh|Seshanbeh|Chahārshanbeh|Panjshanbeh|Jom'eh|shanbeh")]
        public void TestPersianNamesOfEachLanguage(string languages, string months, string shortMonths, string days, string shortDays)
        {
            // A day in each month of the Persian year 1405. The first seven days are a Sunday, a Monday and so on.
            var serials = new[] { 46117, 46146, 46175, 46204, 46240, 46269, 46298, 46327, 46363, 46392, 46421, 46450 };
            foreach (var language in languages.Split(' '))
            {
                for (var i = 0; i < 12; i++)
                {
                    var expected = shortMonths.Split('|')[i] + "|" + months.Split('|')[i] + "|" + shortDays.Split('|')[i % 7] + "|" + days.Split('|')[i % 7];
                    Assert.AreEqual(expected, Format(serials[i], "[$-16" + language + "]mmm|mmmm|ddd|dddd"), language);
                }
            }
        }

        [TestCase("[$-170401]yyyy-mm-dd", "46201=1448-01-13 46230=1448-02-13 46259=1448-03-12 46288=1448-04-12 46317=1448-05-11 46346=1448-06-10 46375=1448-07-10 46404=1448-08-09 46433=1448-09-08 46462=1448-10-08 46491=1448-11-07 46527=1448-12-14")]
        [TestCase("[$-160429]yyyy-mm-dd", "46117=1405-01-16 46146=1405-02-14 46175=1405-03-12 46204=1405-04-10 46240=1405-05-15 46269=1405-06-13 46298=1405-07-11 46327=1405-08-10 46363=1405-09-16 46392=1405-10-15 46421=1405-11-14 46450=1405-12-13")]
        // The dates around the end of the long years 1395, 1425 and 1485, and of other years. Each entry is "serial=text".
        [TestCase("[$-60409]yyyy-mm-dd", "38391=1425-12-29 38392=1425-12-30 38393=1426-01-01 38394=1426-01-02 38403=1426-01-11 38432=1426-02-10 38461=1426-03-10 38490=1426-04-09 " +
            "38519=1426-05-09 38548=1426-06-08 38577=1426-07-08 38606=1426-08-07 38635=1426-09-07 38664=1426-10-06 38693=1426-11-06 38722=1426-12-05 " +
            "38745=1426-12-28 38746=1426-12-29 38747=1427-01-01 38748=1427-01-02")]
        [TestCase("B2yyyy-mm-dd", "38391=1425-12-29 38392=1425-12-30 38393=1426-01-01 38394=1426-01-02 38403=1426-01-11 38432=1426-02-10 38461=1426-03-10 38490=1426-04-09 " +
            "38519=1426-05-09 38548=1426-06-08 38577=1426-07-08 38606=1426-08-07 38635=1426-09-07 38664=1426-10-06 38693=1426-11-06 38722=1426-12-05 " +
            "38745=1426-12-28 38746=1426-12-29 38747=1427-01-01 38748=1427-01-02 5129=1332-02-18 5280=1332-07-22 5433=1332-12-27 5494=1333-02-29 " +
            "5645=1333-08-03 5798=1334-01-08 5859=1334-03-10 6011=1334-08-14 6164=1335-01-20 16086=1363-01-20 16238=1363-06-24 16391=1363-11-30 " +
            "16452=1364-02-01 16603=1364-07-05 16756=1364-12-10 16817=1365-02-12 16968=1365-07-16 17121=1365-12-21 26679=1392-12-11 26830=1393-05-15 " +
            "26983=1393-10-20 27044=1393-12-22 27195=1394-05-25 27348=1394-11-01 27409=1395-01-03 27560=1395-06-06 27713=1395-11-12 27774=1396-01-13 " +
            "27926=1396-06-17 28079=1396-11-23 59916=1486-09-26 60068=1487-03-01 60221=1487-08-06 59551=1485-09-16 59702=1486-02-18 59855=1486-07-24")]
        public void TestDatesOfOtherYears(string format, string results)
        {
            var numberFormat = new NumberFormat(format);
            foreach (var result in results.Split(' '))
            {
                var parts = result.Split('=');
                Assert.AreEqual(parts[1], numberFormat.Format(int.Parse(parts[0], CultureInfo.InvariantCulture), CultureInfo.InvariantCulture), parts[0]);
            }
        }

        [TestCase("[$-60020]mmm|mmmm|ddd|dddd", "ربیع الثانی|ربیع الثانی|بدھ|بدھ")]
        [TestCase("[$-60029]mmm|mmmm|ddd|dddd", "ربیع الثانی|ربیع الثانی|چهارشنبه|چهارشنبه")]
        [TestCase("[$-67C67]mmm|mmmm|ddd|dddd", "r. gam|rakki gammu|Ala|Alarba")]
        [TestCase("[$-67C46]mmm|mmmm|ddd|dddd", "ربیع الثانی|ربیع الثانی|خم|خميس")]
        [TestCase("[$-67C59]mmm|mmmm|ddd|dddd", "ربیع ii|ربیع الثانی|خم|خميس")]
        [TestCase("[$-67C28]mmm|mmmm|ddd|dddd", "Рабеъуссонӣ|Рабеъуссонӣ|Чш|Чоршанбе")]
        [TestCase("[$-67C43]mmm|mmmm|ddd|dddd", "Robi’ us-soniy|Robi’ us-soniy|Pa|chorshanba")]
        [TestCase("[$-67C5F]mmm|mmmm|ddd|dddd", "Ra-II|Rabiâ al-thani (Rabiâ II)|Aha|Ahad")]
        [TestCase("[$-67C92]mmm|mmmm|ddd|dddd", "ڕەبیعی دوو|ڕەبیعی دوو|چوارشەممە|چوارشەممە")]
        public void TestCodeWithoutARegion(string format, string expected)
        {
            Assert.AreEqual(expected, Format(46288, format));
        }

        [Test]
        public void TestArabicWithoutARegion()
        {
            // The text is not verified with Excel. It is that of 0401.
            Assert.AreEqual("ربيع\u00A0الثاني|الأربعاء", Format(46288, "[$-60001]mmmm|dddd"));
        }

        [Test]
        public void TestNamesOfTheResolver()
        {
            // A culture of the resolver with a Hijri calendar replaces the names of Excel
            var culture = (CultureInfo)new CultureInfo("ar-SA").Clone();
            culture.DateTimeFormat.Calendar = new HijriCalendar();
            culture.DateTimeFormat.MonthNames = new[] { "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12", "" };
            Assert.AreEqual("M4", new NumberFormat("[$-60429]mmmm").Format(46288, CultureInfo.InvariantCulture, false, (id, name, c) => culture));

            // The format has the names of Excel again without this resolver
            var format = new NumberFormat("[$-60429]mmmm");
            Assert.AreEqual("ربیع الثانی", format.Format(46288, CultureInfo.InvariantCulture));
            Assert.AreEqual("M4", format.Format(46288, CultureInfo.InvariantCulture, false, (id, name, c) => culture));
            Assert.AreEqual("ربیع الثانی", format.Format(46288, CultureInfo.InvariantCulture));
        }
    }
}
