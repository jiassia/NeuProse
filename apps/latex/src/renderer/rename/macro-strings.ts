import type { Lang } from '@neuprose/i18n'

// Macro name, cursor hint and supported declaration scope.
export const macroStrings = {
  "zh": ["已定义宏","选择标签、文献键或已定义的宏。","宏须在单一 TeX 文件的导言区用 newcommand 或 DeclareMathOperator 显式定义，且作用域明确。"],
  "zh-TW": ["已定義巨集","請選擇標籤、文獻鍵或已定義的巨集。","巨集須在單一 TeX 檔案的前置區以 newcommand 或 DeclareMathOperator 明確定義，且作用域明確。"],
  "en": ["Defined macro","Select a label, citation key or defined macro.","Choose a macro with one explicit newcommand or DeclareMathOperator declaration in a single TeX preamble and unambiguous scope."],
  "ja": ["定義済みマクロ","ラベル、引用キー、または定義済みマクロを選択してください。","単一の TeX ファイルのプリアンブルで newcommand または DeclareMathOperator により明示的に定義された、スコープが明確なマクロを選択してください。"],
  "ko": ["정의된 매크로","레이블, 인용 키 또는 정의된 매크로를 선택하세요.","단일 TeX 파일의 전처리부에서 newcommand 또는 DeclareMathOperator로 한 번 정의한 범위가 명확한 매크로를 선택하세요."],
  "de": ["Definiertes Makro","Label, Zitierschlüssel oder definiertes Makro auswählen.","Das Makro muss in der Präambel einer einzelnen TeX-Datei einmal mit newcommand oder DeclareMathOperator definiert sein und einen eindeutigen Geltungsbereich haben."],
  "fr": ["Macro définie","Sélectionnez une étiquette, une clé de citation ou une macro définie.","La macro doit être définie une seule fois par newcommand ou DeclareMathOperator dans le préambule d’un seul fichier TeX, avec une portée non ambiguë."],
  "es": ["Macro definida","Selecciona una etiqueta, una clave de cita o una macro definida.","La macro debe tener un ámbito claro y una única definición con newcommand o DeclareMathOperator en el preámbulo de un solo archivo TeX."],
  "ar": ["ماكرو معرّف","اختر تسمية أو مفتاح استشهاد أو ماكرو معرّفاً.","اختر ماكرو واضح النطاق معرّفاً مرة واحدة باستخدام newcommand أو DeclareMathOperator في مقدمة ملف TeX واحد."],
  "cs": ["Definované makro","Vyberte návěští, citační klíč nebo definované makro.","Makro musí mít jednoznačný rozsah a jedinou definici pomocí newcommand nebo DeclareMathOperator v preambuli jednoho souboru TeX."],
  "he": ["מאקרו מוגדר","יש לבחור תווית, מפתח ציטוט או מאקרו מוגדר.","יש לבחור מאקרו בעל תחום ברור שמוגדר פעם אחת באמצעות newcommand או DeclareMathOperator במבוא של קובץ TeX יחיד."],
  "hi": ["परिभाषित मैक्रो","लेबल, उद्धरण कुंजी या परिभाषित मैक्रो चुनें।","एक TeX फ़ाइल की प्रस्तावना में newcommand या DeclareMathOperator से एक बार परिभाषित और स्पष्ट दायरे वाला मैक्रो चुनें।"],
  "id": ["Makro terdefinisi","Pilih label, kunci sitasi, atau makro terdefinisi.","Pilih makro bercakupan jelas yang didefinisikan sekali dengan newcommand atau DeclareMathOperator pada preambul satu berkas TeX."],
  "it": ["Macro definita","Seleziona un’etichetta, una chiave bibliografica o una macro definita.","La macro deve avere un ambito chiaro e una sola definizione con newcommand o DeclareMathOperator nel preambolo di un singolo file TeX."],
  "ms": ["Makro yang ditakrifkan","Pilih label, kunci petikan atau makro yang ditakrifkan.","Pilih makro yang mempunyai skop jelas dan ditakrifkan sekali dengan newcommand atau DeclareMathOperator dalam mukadimah satu fail TeX."],
  "nl": ["Gedefinieerde macro","Selecteer een label, citatiesleutel of gedefinieerde macro.","Kies een macro met een eenduidig bereik die eenmaal met newcommand of DeclareMathOperator in de preambule van één TeX-bestand is gedefinieerd."],
  "pl": ["Zdefiniowane makro","Wybierz etykietę, klucz cytowania lub zdefiniowane makro.","Wybierz makro o jednoznacznym zakresie, zdefiniowane raz przez newcommand lub DeclareMathOperator w preambule jednego pliku TeX."],
  "pt": ["Macro definida","Selecione um rótulo, uma chave de citação ou uma macro definida.","Escolha uma macro de escopo claro definida uma única vez por newcommand ou DeclareMathOperator no preâmbulo de um único arquivo TeX."],
  "ru": ["Определённый макрос","Выберите метку, ключ цитирования или определённый макрос.","Выберите макрос с однозначной областью действия, определённый один раз через newcommand или DeclareMathOperator в преамбуле одного файла TeX."],
  "th": ["แมโครที่นิยามไว้","เลือกป้ายกำกับ คีย์อ้างอิง หรือแมโครที่นิยามไว้","เลือกแมโครที่มีขอบเขตชัดเจนและนิยามเพียงครั้งเดียวด้วย newcommand หรือ DeclareMathOperator ในส่วนต้นของไฟล์ TeX ไฟล์เดียว"],
  "tr": ["Tanımlı makro","Bir etiket, atıf anahtarı veya tanımlı makro seçin.","Tek bir TeX dosyasının önsözünde newcommand veya DeclareMathOperator ile bir kez tanımlanmış, kapsamı açık bir makro seçin."],
  "vi": ["Macro đã định nghĩa","Chọn nhãn, khóa trích dẫn hoặc macro đã định nghĩa.","Chọn macro có phạm vi rõ ràng, được định nghĩa một lần bằng newcommand hoặc DeclareMathOperator trong phần mở đầu của một tệp TeX."],
} satisfies Record<Lang, [string, string, string]>
