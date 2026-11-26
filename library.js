/* Библиотека формулировок для формы отчёта.
   Здесь всё, что выбирается галочками. Дописывать можно прямо в этом файле.
   star: true  — механическое повреждение, в тексте получает «*» и включает «Примечание».
   lead: true  — фраза ставится в начало («проблем не обнаружено», «рабочее состояние»).
   sentence: true — отдельное предложение после основной части (с заглавной буквы). */

window.LIB = {
  devices: {
    XLGO: {
      name: 'XL Go / XL Go+',
      unit: { label: 'Ручной блок', parts: ['XLGOC6130', 'XLGOC6145', 'XLGOC6150'], size: '6,1мм / 4,5 м', withSize: true },
      probe: null,
      batteryParts: ['XLGOABATTA', 'XLGOABATTB'],
      chargerParts: ['XLGOACHGR', 'MVIQBCHARGER'],
      editions: [],
      lenses: 'XLGO',
      accessories: [
        'XLGOAHEADSET',
        'XLGOAMOUNTKIT (малое крепление ручного блока)',
        'GTR6-KIT',
        'GTR603-S (жесткая направляющая)',
        'GTR-603S + XA118 (жесткая направляющая)',
        'VGA кабель',
        'Внешний монитор'
      ]
    },
    XLVIEW: {
      name: 'XL View',
      unit: { label: 'Ручной блок', parts: [], size: '6,1мм / 4,5 м', withSize: true },
      probe: null,
      batteryParts: ['XLGOABATTA', 'XLGOABATTB'],
      chargerParts: ['XLGOACHGR'],
      editions: [],
      lenses: 'XLGO',
      accessories: ['XLGOAHEADSET', 'XLGOAMOUNTKIT (малое крепление ручного блока)', 'GTR6-KIT', 'GTR603-S (жесткая направляющая)']
    },
    MVIQ: {
      name: 'Mentor Visual iQ',
      unit: { label: 'Ручной Блок', parts: ['MVIQAH', 'MVIQBH'], withSize: false },
      probe: { label: 'Зонд', parts: ['MVIQAP6130', 'MVIQBP6130'], size: '6,1мм / 3,0 м' },
      batteryParts: ['MVIQABATT', 'MVIQBBATT'],
      chargerParts: ['MVIQBCHARGER'],
      editions: ['Touch', 'Inspect', 'Analyze'],
      lenses: 'MVIQ',
      accessories: [
        'MVIQAMOUNTKIT (малое крепление ручного блока)',
        'MVIQAMAGICARM',
        'MVIQBHOLDER',
        'MVIQALANYARD (наплечный ремень)',
        'GTR6-KIT',
        'GTR605-S',
        'GTR-603S + XA118 (жесткая направляющая)',
        'PROBE-HOLDER (красный фиксатор зонда)',
        'MVIQAUSB A-B (USB кабель)'
      ]
    }
  },

  wear: ['рабочий износ', 'износ'],
  dirt: ['небольшое загрязнение', 'загрязнение', 'сильное загрязнение'],

  /* Пункты осмотра в порядке отчёта Sulzer.
     kit: пункт есть, только если отмечен в комплектации.
     mode 'wear' — «Название – износ, загрязнение, …»; mode 'state' — «Название <состояние>». */
  nodes: [
    { id: 'case', name: 'Транспортировочный кейс', kit: true, mode: 'wear',
      flags: [{ t: 'проблем не обнаружено', lead: true }, { t: 'рабочее состояние', lead: true }] },
    { id: 'body', name: 'Корпус прибора и зонда', mode: 'wear',
      flags: [
        { t: 'повреждение резинового покрытия рукоятки' },
        { t: 'повреждение джойстика' },
        { t: 'отломаны крепления левой и правой боковой крышки' },
        { t: 'Система не сохраняет новые настройки, дату и время – требуется замена элемента питания (CMOS).', sentence: true }
      ] },
    { id: 'cleankit', name: 'XA-CLEANKIT (набор для чистки объективов)', kit: true, mode: 'wear',
      flags: [{ t: 'проблем не обнаружено', lead: true }, { t: 'требуется дополнить' }] },
    { id: 'batteries' },   /* сюда встают аккумуляторы из комплектации */
    { id: 'charger' },     /* и зарядное устройство */
    { id: 'head', name: 'Головка камеры', mode: 'wear',
      flags: [{ t: 'имеется вмятина', star: true }] },
    { id: 'image', name: 'Изображение с камеры', mode: 'state',
      states: ['в пределах нормы', 'в норме', 'расфокусировано/искажено'],
      flags: [
        { t: 'изображение повернуто на 90° в прямом положении зонда' },
        { t: 'Тест более часа активной работы, ухудшений не обнаружено.', sentence: true }
      ] },
    { id: 'distal', name: 'Дистальная часть зонда', mode: 'wear',
      flags: [{ t: 'повреждена, обнаружена вмятина', star: true }, { t: 'небольшие вмятины', star: true }, { t: 'обнаружено повреждение', star: true }] },
    { id: 'main', name: 'Основная часть зонда', mode: 'wear',
      flags: [{ t: 'обнаружены повреждения', star: true }, { t: 'имеются множественные замятия', star: true }, { t: 'повреждена уплотнительная манжета' }] },
    { id: 'cables', name: 'Артикуляционные тросики', mode: 'state',
      states: ['не вытянуты, в пределах нормы', 'вытянулись, что ухудшает артикуляцию'], flags: [] },
    { id: 'center', name: 'Центральное положение', mode: 'state',
      states: ['в пределах нормы', 'соответствует норме', 'не соответствует норме', '– отклонение выше нормы'],
      flags: [{ t: 'Камера не возвращается в центральное положение.', sentence: true }] },
    { id: 'light', name: 'Световой поток на выходе из зонда', mode: 'state', optional: true,
      states: ['соответствует норме', 'не соответствует норме'], flags: [] },
    { id: 'accessories' }  /* аксессуары из комплектации */
  ],

  batteryFlags: [
    { t: 'Неисправен возвратный механизм крепления аккумулятора к блоку, аккумулятор не фиксируется.', sentence: true },
    { t: 'Разъём изношен, из-за чего батарея заряжается только в определенных положениях вставленного коннектора зарядного устройства.', sentence: true },
    { t: 'Не держит заряд.', sentence: true }
  ],
  chargerFlags: [{ t: 'проблем не обнаружено', lead: true }],
  accessoryFlags: [{ t: 'проблем не обнаружено', lead: true }],

  lensFlags: [
    { t: 'изображение в норме' },
    { t: 'изображение в пределах нормы' },
    { t: 'вмятина на резьбовой части, заедание при накручивании' },
    { t: 'прокладка O-Ring повреждена' },
    { t: 'между линзами обнаружен конденсат' },
    { t: 'на фокусном расстоянии 120 мм появляется мутность изображения' },
    { t: 'Нарушена герметичность объектива, имеется трещина, попадание рабочих жидкостей и конденсата под линзу, рекомендуется замена.', sentence: true }
  ],
  /* Вторая строка у измерительных объективов */
  measureStates: {
    'Стерео': ['Изображение в норме. Стерео измерения в норме.', 'Изображение в норме. Стерео измерения в пределах нормы.', 'Стерео измерения – отклонение выше нормы.', 'Калибровка не выполнена.'],
    '3D Phase': ['Изображение в норме. 3D измерения в норме.', '3D измерения – отклонение выше нормы.', 'Калибровка не выполнена.'],
    'Теневое': ['Устаревший тип объективов (больше не калибруются).']
  },
  caseFlags: [{ t: 'проблем не обнаружено', lead: true }, { t: 'крышка неплотно прилегает' }, { t: 'повреждена крышка' }],
  tipCases: ['MVIQATIPCASE-61 (футляр)', 'XLATIPCASE-61 (футляр)'],

  /* Работы в заключении — в этом порядке. always: отмечено сразу. ifLenses: только если есть объективы. */
  works: [
    { t: 'Заменить элемент питания (CMOS) на материнской плате.' },
    { t: 'Замена резиновой оболочки дистальной части зонда.' },
    { t: 'Замена вольфрамовой оплетки дистальной части зонда.' },
    { t: 'Замена оболочки и оплетки основной части зонда.' },
    { t: 'Обрезка, натяжка и опрессовка артикуляционных тросиков.' },
    { t: 'Механическая настройка натяжения тросиков и крепежной арматуры.' },
    { t: 'Механическая и программная настройка углов артикуляции дистальной части зонда.' },
    { t: 'Механическая и программная настройка центрального положения.' },
    { t: 'Настройка видеоизображения.' },
    { t: 'Обрезка оптоволоконного кабеля светопередачи.' },
    { t: 'Замена шлейфа ручного блока.' },
    { t: 'Полная разборка, сборка и монтаж всех внутренних частей зонда.' },
    { t: 'Чистка/Протяжка винтовых соединений корпуса прибора, зонда, батарей и аксессуаров.', always: true },
    { t: 'Чистка/Протяжка винтовых соединений корпуса и рабочей части зонда.' },
    { t: 'Первичная и финальная диагностика прибора.', always: true },
    { t: 'Профессиональная чистка оптических объективов (под микроскопом).', ifLenses: true }
  ],

  colorsRu: {
    None: 'без цвета', White: 'Белый', Black: 'Черный', Orange: 'Оранжевый', Yellow: 'Желтый',
    Purple: 'Фиолетовый', Brown: 'Коричневый', Green: 'Зеленый', Blue: 'Синий', Red: 'Красный',
    Gray: 'Серый', 'Orange&Blue': 'Оранжевый/Синий'
  },
  /* Каталоги объективов 6.1 мм (с наклеек футляров). guard: защитный наконечник. */
  lenses: {
    XLGO: [
      { part: 'XLG3T6150FF', color: 'None', type: 'Прямой', guard: true },
      { part: 'XLG3T6150FG', color: 'White', type: 'Прямой' },
      { part: 'XLG3T61120FG', color: 'Black', type: 'Прямой' },
      { part: 'XLG3T6180FN', color: 'Orange', type: 'Прямой' },
      { part: 'XLG3T6190FF', color: 'Yellow', type: 'Прямой' },
      { part: 'XLG3T6150FB', color: 'Purple', type: 'Прямой' },
      { part: 'XLG3T6150SF', color: 'Brown', type: 'Боковой' },
      { part: 'XLG3T6150SG', color: 'Green', type: 'Боковой' },
      { part: 'XLG3T61120SG', color: 'Blue', type: 'Боковой' },
      { part: 'XLG3T6180SN', color: 'Red', type: 'Боковой' },
      { part: 'XL4TM61105FG', color: 'Black', type: 'Прямой', measure: '3D Phase' },
      { part: 'XL4TM61105SG', color: 'Blue', type: 'Боковой', measure: '3D Phase' },
      { part: 'XLG3TM6150FG', color: 'White', type: 'Прямой', measure: 'Теневое' },
      { part: 'XLG3TM6150SG', color: 'Blue', type: 'Боковой', measure: 'Теневое' },
      { part: 'XLG3TM616060FG', color: 'Black', type: 'Прямой', measure: 'Стерео' },
      { part: 'XLG3TM615050SG', color: 'Blue', type: 'Боковой', measure: 'Стерео' }
    ],
    MVIQ: [
      { part: 'T6150FF', color: 'None', type: 'Прямой', guard: true },
      { part: 'XLG3T6150FG', color: 'White', type: 'Прямой' },
      { part: 'XLG3T61120FG', color: 'Black', type: 'Прямой' },
      { part: 'XLG3T6180FN', color: 'Orange', type: 'Прямой' },
      { part: 'XLG3T6190FF', color: 'Yellow', type: 'Прямой' },
      { part: 'XLG3T6150FB', color: 'Purple', type: 'Прямой' },
      { part: 'T6165FF', color: 'Orange&Blue', type: 'Прямой' },
      { part: 'T61120FF', color: 'Gray', type: 'Прямой' },
      { part: 'XLG3T6150SF', color: 'Brown', type: 'Боковой' },
      { part: 'XLG3T6150SG', color: 'Green', type: 'Боковой' },
      { part: 'XLG3T61120SG', color: 'Blue', type: 'Боковой' },
      { part: 'XLG3T6180SN', color: 'Red', type: 'Боковой' },
      { part: 'XL4TM61105FG', color: 'Black', type: 'Прямой', measure: '3D Phase' },
      { part: 'XL4TM61105SG', color: 'Blue', type: 'Боковой', measure: '3D Phase' },
      { part: 'XL4TM61105SF', color: 'Green', type: 'Боковой', measure: '3D Phase' },
      { part: 'XL4TM61105FN', color: 'Orange', type: 'Прямой', measure: '3D Phase' },
      { part: 'XLG3TM616060FG', color: 'Black', type: 'Прямой', measure: 'Стерео' },
      { part: 'XLG3TM615050SG', color: 'Blue', type: 'Боковой', measure: 'Стерео' }
    ]
  }
};
