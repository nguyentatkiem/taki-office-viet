/**
 * Hình dựng sẵn OOXML mà LibreOffice lưu vào PPT dưới dạng hình tùy biến 0xFFF (đỉnh + lệnh đoạn + công thức, geo* = 0, không
 * lưu tên hình). Công thức LibreOffice ghi bị mất thông tin (hằng 100000/200000 bão hòa thành 32767, hằng góc ép int16, biểu
 * thức lồng trỏ sai công thức) nên không tính lại được đúng → nhận dạng theo dấu vân tay cấu trúc (`geomFingerprint`) và ghi lại
 * tên prstGeom gốc (giá trị điều chỉnh mặc định).
 *
 * Bảng sinh tự động: 179 hình dựng sẵn của pptxgenjs → LibreOffice 24 lưu .ppt → dấu vân tay (bỏ cặp trùng cấu trúc;
 * ellipse/flowChartConnector cùng hình → ellipse). Kiểm bằng test/nhom2.test.ts (nhom2-hinh, nhom1).
 */
export const LO_PRESETS: Readonly<Record<string, string>> = {
  "f2f11cb1c6bccf6a":"accentBorderCallout1","6dd6dcb8b990dbb7":"accentBorderCallout2","657cf8190d5744ce":"accentBorderCallout3",
  "6d8d4779f4e65f7c":"accentCallout1","2efb4d1c67bc6d81":"accentCallout2","b8ce3cad92f315a8":"accentCallout3",
  "f9a44324d95bc763":"actionButtonBackPrevious","a9a1cdd824d16bf3":"actionButtonBeginning","17220f1ff96a21c8":"actionButtonBlank",
  "b8bf8bfec8b7fbfb":"actionButtonDocument","d24c463d13a096ce":"actionButtonEnd","03543046f80523e1":"actionButtonForwardNext",
  "8f908c10903d25bb":"actionButtonHelp","d704b6e1a9bd2538":"actionButtonHome","c28ddd6783e92892":"actionButtonInformation",
  "4dc5c280071461a3":"actionButtonMovie","1fce4d473b6a7c88":"actionButtonReturn","3a72f333c0553eb8":"actionButtonSound","063d180b912ac2e2":"arc",
  "03a8d8c65bbeaf35":"bentArrow","753543541576f9b9":"bentUpArrow","2e705ebd6004684c":"bevel","45d866925184e9e9":"blockArc",
  "6f9dda2e7f332ef1":"borderCallout1","9d498dc797e6c6e8":"borderCallout2","2dd3619abdf55c01":"borderCallout3","2b7e168b8884cf3e":"bracePair",
  "e0938ec0ed669df9":"bracketPair","1137c116d90cd797":"callout1","89b4eddb031d15f6":"callout2","1875a3ae310f3f2f":"callout3","4ff5dc0e06376023":"can",
  "383592cfaa97af72":"chartPlus","61bccd2bfb952a6e":"chartStar","05ecf17fe48438e2":"chartX","37cf21bc85af76e5":"chevron","684b818505e75926":"chord",
  "1e874b2fa095cdc4":"circularArrow","753aab6286066e17":"cloud","1ba0115610ca6687":"cloudCallout","eab591f01bb6ba29":"corner",
  "19131700f2279deb":"cornerTabs","dd2029632049333e":"cube","cc7d5693bebb44dc":"curvedDownArrow","e52bfc92b867638b":"curvedLeftArrow",
  "92de0ae148c9197a":"curvedRightArrow","d40ab79fb709b68e":"curvedUpArrow","6f3b1d5a440db5cb":"decagon","820b0a3d30cc03c0":"diagStripe",
  "b9b5bb861fc761d5":"diamond","5acc56c9dfc66ea6":"dodecagon","5278dc5ce4d53e7b":"donut","c476b8537bc546a8":"doubleWave","b069d08ca51e597b":"downArrow",
  "23d0ce3665669c8f":"downArrowCallout","cb8456f6224adecb":"ellipse","5b7ca946295f1031":"ellipseRibbon","7fdf2ebda76c929a":"ellipseRibbon2",
  "bc6fa436cbc49d83":"flowChartAlternateProcess","00c5dafa6416af7f":"flowChartCollate","9bb8f5374bd1b594":"flowChartDecision",
  "8d509d0751c79b72":"flowChartDelay","d9cad1514377683c":"flowChartDisplay","1db807872097c2d6":"flowChartDocument",
  "c4db6dca866403c7":"flowChartExtract","3a00e72138876de8":"flowChartInputOutput","99f6fb525618aae3":"flowChartInternalStorage",
  "7b5ea606d655adeb":"flowChartMagneticDisk","0146809f42d0e0ee":"flowChartMagneticDrum","529dfb1969789338":"flowChartMagneticTape",
  "1717dddb65fbe5bc":"flowChartManualInput","92b14a42f8f01c67":"flowChartManualOperation","bd26b3f3f64a806e":"flowChartMerge",
  "654890e8beaabfdd":"flowChartMultidocument","323d207c39574c0b":"flowChartOfflineStorage","ba0295b4fb959d1d":"flowChartOffpageConnector",
  "7c90154a0b1618fb":"flowChartOnlineStorage","4306a9741d5b9049":"flowChartOr","47dc842cb867f1a1":"flowChartPredefinedProcess",
  "60b25b8d81370516":"flowChartPreparation","55c60f5798eed968":"flowChartProcess","ede650cb9b9a73a6":"flowChartPunchedCard",
  "ee92f64c0c5885d9":"flowChartPunchedTape","8bf2c7fc291cfa05":"flowChartSort","5a390bcda6efc5f0":"flowChartSummingJunction",
  "06968053f5484046":"flowChartTerminator","e34ceda252c2b7fd":"frame","f1d5d9bb17f51272":"funnel","b6c631c482531af3":"gear6","8dedefa50bdc71e6":"gear9",
  "4cc20253297cc274":"halfFrame","44bd4a82069d93cf":"heart","cb9f35a3830552ce":"heptagon","9dfc25704d0beccf":"hexagon","0e11c475b0c6f17c":"homePlate",
  "2b57c2eecff28c03":"horizontalScroll","d42fbd31779f4c9e":"irregularSeal1","76b49222c93c3d61":"irregularSeal2","24b9583ae77f8bcf":"leftArrow",
  "48a487cbcd50ec4c":"leftArrowCallout","8c84ec6dca6f6e1e":"leftBrace","b61ae5d5bff2b674":"leftBracket","55482f54ef7b39f7":"leftCircularArrow",
  "f5b4e99470106073":"leftRightArrow","03a75dc73753f050":"leftRightArrowCallout","86f9a09f44ce01fc":"leftRightCircularArrow",
  "980644535d304ca2":"leftRightRibbon","dbbbe35235fd5df3":"leftRightUpArrow","0ce7f1854ff1a4a6":"leftUpArrow","748273c92f849cd6":"lightningBolt",
  "8a04fd2232b49aa5":"lineInv","f12151dbcf9e9ef6":"mathDivide","92650c3e7620705f":"mathEqual","c1369d341a2f019f":"mathMinus",
  "1d856543e665fe7a":"mathMultiply","55e68aa5a472935c":"mathNotEqual","7f9d19bd4a7bfd5a":"mathPlus","3d13530f304fba8c":"moon",
  "6119431cf94190e7":"noSmoking","5bc1baacfdb756f3":"nonIsoscelesTrapezoid","2351a07d71a9abb8":"notchedRightArrow","18d3fee887949443":"octagon",
  "64f99bbce0746019":"parallelogram","6e25da707f816f01":"pentagon","c88a9bc2cc910a93":"pie","db88235f150f92f8":"pieWedge","e4e2db6b395369b2":"plaque",
  "37e66a77480bfe0a":"plaqueTabs","be516d06dd03c391":"plus","3683e54039abfa7f":"quadArrow","a3917cb8bce9aa1d":"quadArrowCallout",
  "f9a052e721af7e08":"rect","acd4a166533eb04d":"ribbon","fab285baf75ac111":"ribbon2","858f30fc9a734e8b":"rightArrow",
  "32d28ae62a1741af":"rightArrowCallout","b07c9d402fa8e8c3":"rightBrace","c4e0897aaf9378c1":"rightBracket","a5fe0e0a20118293":"round1Rect",
  "55acffbb4da1608c":"round2DiagRect","1c53d090279ceae3":"round2SameRect","23288c8b8e0cc3ca":"roundRect","0f959287b0fe4f48":"rtTriangle",
  "0e00088d654b263a":"smileyFace","c096c08042e03d53":"snip1Rect","7cfdcf2de810aff6":"snip2DiagRect","7211397e1de398c7":"snip2SameRect",
  "e5aa5d0027ef14a3":"snipRoundRect","e9191dfc82fd8347":"squareTabs","376331052253eb96":"star10","ee87b55d61bba448":"star12",
  "d1b25c4902ac8d00":"star16","9ffe0cbc23d20f31":"star24","efe8ab028c4f2307":"star32","3dc4554d77a6f1cc":"star4","3b841b694f357d68":"star5",
  "63fb9f59fb0c4eac":"star6","b16843072f229e0a":"star7","c125de3c86f0f545":"star8","6a35a5e29f3b9caf":"stripedRightArrow","47b3c30ca83441df":"sun",
  "ac8e25475c311296":"swooshArrow","59d20ef0e4c42931":"teardrop","8ec2dfed8ad5dafa":"trapezoid","a88d9c8abdb3bdeb":"triangle",
  "dbceb1ca665bc11f":"upArrow","7604faf3f51c698c":"upArrowCallout","ea3882b0869990f5":"upDownArrow","fb56289fd0104370":"upDownArrowCallout",
  "96e3c5d5795d465e":"uturnArrow","efd621a2308d83ed":"verticalScroll","cfa5bf01912092f6":"wave","66af82696080dc3e":"wedgeEllipseCallout",
  "eb1954928f846d05":"wedgeRectCallout","d3fd89cc95d378e5":"wedgeRoundRectCallout",
};
