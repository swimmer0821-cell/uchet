/**
 * ============================================================
 *  Учёт доходов и расходов SUB PROFI — серверная часть (версия 5)
 *  (Google Apps Script над Google Таблицей)
 * ============================================================
 *
 *  Что делает этот код:
 *   1. Функция setup() один раз создаёт в таблице листы
 *      «Операции», «Справочники», «Отчёты» и заполняет справочник статей.
 *   2. Функция doPost() принимает запросы от приложения (index.html):
 *      записать, изменить, отменить операцию, показать историю, посчитать отчёт.
 *
 *  Все расчёты отчётов делаются здесь, в приложение приходит готовый результат.
 */

// ===================== НАСТРОЙКИ =====================
const SHEET_OPS = 'Операции';
const SHEET_REF = 'Справочники';
const SHEET_REP = 'Отчёты';

const CANCEL_MINUTES = 10;          // сколько минут сотрудник может отменить свою запись (изменять — в любое время)
const HISTORY_LIMIT = 50;           // сколько записей показывать в истории
const MAX_AMOUNT = 10000000000;     // 10 млрд сум: больше не принимаем (защита от лишних нулей)
const TYPICAL_DAYS = 120;           // за сколько дней смотреть «обычную сумму» статьи
const TIMEZONE = 'Asia/Tashkent';

const TYPES = ['Расход', 'Доход', 'Вложение', 'Перевод', 'Возврат'];   // «Возврат» — возврат вложений и займов (с 24.11.2026)
const STATUS_CANCELLED = 'Отменена';
const ROLE_BOSS = 'Руководитель';
const BOSS_NAMES = ['елена'];   // учредители: права руководителя, даже если в «Справочниках» стоит «Сотрудник» (с 18.11.2026)
const STAFF_TYPES = ['Расход', 'Доход', 'Возврат'];   // что может записывать сотрудник

// Колонки листа «Операции»
const OPS_HEADERS = ['ID', 'Дата', 'Тип', 'Статья', 'Подстатья', 'Сумма', 'Способ оплаты',
  'Контрагент', 'Комментарий', 'Кто внёс', 'Время записи', 'Статус', 'Изменено',
  'Наименование', 'Количество', 'Ед.', 'Куда (для перевода)'];

// Единицы измерения для количества
const UNITS = [['кг', 'kg'], ['г', 'g'], ['л', 'l'], ['шт', 'dona'], ['пачка', 'pachka'], ['рулон', 'rulon'], ['м', 'm']];

// Колонки листа «Справочники»: статьи A:H, способы оплаты J:K, начальный остаток L, контрагенты M, пользователи O:Q
const REF_HEADERS = ['Тип', 'Статья', 'Статья (узб)', 'Подстатья', 'Подстатья (узб)',
  'Быстрая плитка №', 'Надпись плитки', 'Надпись плитки (узб)'];

// ===================== СПРАВОЧНИК ПО УМОЛЧАНИЮ =====================
// [Тип, Статья, Статья узб, Подстатья, Подстатья узб, № быстрой плитки, Надпись, Надпись узб]
// Быстрые плитки — частые траты, которые сотрудник видит сразу на первом экране.
const DEFAULT_ARTICLES = [
  ['Расход', 'Сырьё', 'Xom ashyo', 'Фрукты и ягоды', 'Mevalar va rezavorlar', 8, 'Фрукты и ягоды', 'Mevalar'],
  ['Расход', 'Сырьё', 'Xom ashyo', 'Молочное', 'Sut mahsulotlari', '', '', ''],
  ['Расход', 'Сырьё', 'Xom ashyo', 'Шоколад, орехи, добавки', 'Shokolad, yongʻoq, qoʻshimchalar', '', '', ''],
  ['Расход', 'Сырьё', 'Xom ashyo', 'Курут', 'Qurut', '', '', ''],
  ['Расход', 'Сырьё', 'Xom ashyo', 'Сулугуни', 'Suluguni', '', '', ''],
  ['Расход', 'Сырьё', 'Xom ashyo', 'Услуга сублимации', 'Sublimatsiya xizmati', '', '', ''],
  ['Расход', 'Сырьё', 'Xom ashyo', 'Образцы', 'Namunalar', 7, 'Образцы', 'Namunalar'],

  ['Расход', 'Упаковка', 'Qadoqlash', 'Банки и контейнеры', 'Bankalar va idishlar', '', '', ''],
  ['Расход', 'Упаковка', 'Qadoqlash', 'Этикетки и стикеры', 'Etiketka va stikerlar', '', '', ''],
  ['Расход', 'Упаковка', 'Qadoqlash', 'Пакеты и плёнка', 'Paketlar va plyonka', '', '', ''],
  ['Расход', 'Упаковка', 'Qadoqlash', 'Коробки', 'Qutilar', '', '', ''],
  ['Расход', 'Упаковка', 'Qadoqlash', 'Ложки и мелочи', 'Qoshiqlar va mayda narsalar', '', '', ''],

  ['Расход', 'Зарплата', 'Ish haqi', 'Аванс на карты', 'Kartaga avans', '', '', ''],
  ['Расход', 'Зарплата', 'Ish haqi', 'Наличная часть', 'Naqd qism', '', '', ''],
  ['Расход', 'Зарплата', 'Ish haqi', 'Еженедельные выплаты', 'Haftalik toʻlovlar', '', '', ''],
  ['Расход', 'Зарплата', 'Ish haqi', 'Наёмные рабочие', 'Yollanma ishchilar', 9, 'ЗП наёмным', 'Yollanma ishchilarga'],
  ['Расход', 'Зарплата', 'Ish haqi', 'Премии и переработки', 'Mukofot va qoʻshimcha ish', '', '', ''],

  ['Расход', 'Аренда', 'Ijara', 'Помещение и офис', 'Bino va ofis', '', '', ''],
  ['Расход', 'Аренда', 'Ijara', 'Прочая аренда', 'Boshqa ijara', '', '', ''],

  ['Расход', 'Коммунальные', 'Kommunal', 'Электричество', 'Elektr energiya', '', '', ''],
  ['Расход', 'Коммунальные', 'Kommunal', 'Газ', 'Gaz', '', '', ''],
  ['Расход', 'Коммунальные', 'Kommunal', 'Вода', 'Suv', '', '', ''],
  ['Расход', 'Коммунальные', 'Kommunal', 'Вывоз мусора', 'Chiqindi olib ketish', 6, 'Вывоз мусора', 'Chiqindi'],
  ['Расход', 'Коммунальные', 'Kommunal', 'Связь и интернет', 'Aloqa va internet', '', '', ''],

  ['Расход', 'Транспорт и логистика', 'Transport va logistika', 'Доставка', 'Yetkazib berish', 2, 'Доставка', 'Yetkazib berish'],
  ['Расход', 'Транспорт и логистика', 'Transport va logistika', 'Такси', 'Taksi', 3, 'Такси', 'Taksi'],
  ['Расход', 'Транспорт и логистика', 'Transport va logistika', 'Бензин', 'Benzin', 5, 'Бензин', 'Benzin'],
  ['Расход', 'Транспорт и логистика', 'Transport va logistika', 'Стоянка', 'Avtoturargoh', 4, 'Стоянка', 'Turargoh'],
  ['Расход', 'Транспорт и логистика', 'Transport va logistika', 'Сухой лёд и термотара', 'Quruq muz va termoidish', '', '', ''],
  ['Расход', 'Транспорт и логистика', 'Transport va logistika', 'Машины: кредит, страховка, ремонт', 'Mashinalar: kredit, sugʻurta, taʼmir', '', '', ''],

  ['Расход', 'Оборудование и ремонт', 'Uskuna va taʼmir', 'Покупка оборудования', 'Uskuna sotib olish', '', '', ''],
  ['Расход', 'Оборудование и ремонт', 'Uskuna va taʼmir', 'Морозильная камера', 'Muzlatish kamerasi', '', '', ''],
  ['Расход', 'Оборудование и ремонт', 'Uskuna va taʼmir', 'Ремонт и запчасти', 'Taʼmir va ehtiyot qismlar', '', '', ''],
  ['Расход', 'Оборудование и ремонт', 'Uskuna va taʼmir', 'Расходники производства', 'Ishlab chiqarish sarf materiallari', '', '', ''],

  ['Расход', 'Налоги и сборы', 'Soliq va yigʻimlar', 'Налоги с зарплаты', 'Ish haqi soliqlari', '', '', ''],
  ['Расход', 'Налоги и сборы', 'Soliq va yigʻimlar', 'Налог на аренду', 'Ijara soligʻi', '', '', ''],
  ['Расход', 'Налоги и сборы', 'Soliq va yigʻimlar', 'Прочие налоги', 'Boshqa soliqlar', '', '', ''],
  ['Расход', 'Налоги и сборы', 'Soliq va yigʻimlar', 'Госуслуги и проверки', 'Davlat xizmatlari va tekshiruvlar', '', '', ''],
  ['Расход', 'Налоги и сборы', 'Soliq va yigʻimlar', 'Комиссии банка', 'Bank komissiyasi', '', '', ''],

  ['Расход', 'Реклама и продвижение', 'Reklama', 'СММ и таргет', 'SMM va target', '', '', ''],
  ['Расход', 'Реклама и продвижение', 'Reklama', 'Блогеры', 'Blogerlar', '', '', ''],
  ['Расход', 'Реклама и продвижение', 'Reklama', 'Фото, видео, дизайн', 'Foto, video, dizayn', '', '', ''],
  ['Расход', 'Реклама и продвижение', 'Reklama', 'Печать', 'Bosma mahsulot', '', '', ''],
  ['Расход', 'Реклама и продвижение', 'Reklama', 'Выставки и мерч', 'Koʻrgazma va merch', '', '', ''],

  ['Расход', 'Прочее', 'Boshqa', 'Питание персонала', 'Xodimlar ovqati', 1, 'Хлеб и питание', 'Non va ovqat'],
  ['Расход', 'Прочее', 'Boshqa', 'Хозтовары и уборка', 'Xoʻjalik mollari', 10, 'Хозтовары', 'Xoʻjalik mollari'],
  ['Расход', 'Прочее', 'Boshqa', 'Программы и сервисы', 'Dasturlar va xizmatlar', '', '', ''],
  ['Расход', 'Прочее', 'Boshqa', 'Бухгалтерия', 'Buxgalteriya', '', '', ''],
  ['Расход', 'Прочее', 'Boshqa', 'Поиск персонала', 'Xodim qidirish', '', '', ''],
  ['Расход', 'Прочее', 'Boshqa', 'Другое', 'Boshqa', '', '', ''],

  ['Доход', 'Продажи оптом', 'Ulgurji savdo', 'Дистрибьютор', 'Distribyutor', '', '', ''],
  ['Доход', 'Продажи оптом', 'Ulgurji savdo', 'Другие оптовые покупатели', 'Boshqa ulgurji xaridorlar', '', '', ''],
  ['Доход', 'Прочие поступления', 'Boshqa tushumlar', 'Продажа имущества', 'Mol-mulk sotish', '', '', ''],
  ['Доход', 'Прочие поступления', 'Boshqa tushumlar', 'Возмещения', 'Qoplamalar', '', '', ''],
  ['Доход', 'Прочие поступления', 'Boshqa tushumlar', 'Другое', 'Boshqa', '', '', ''],

  ['Вложение', 'Вложения и займы', 'Investitsiya va qarzlar', 'Деньги от АЛ', 'AL dan pul', '', '', ''],
  ['Вложение', 'Вложения и займы', 'Investitsiya va qarzlar', 'Займ у Бест биотик', 'Best biotikdan qarz', '', '', ''],
  ['Вложение', 'Вложения и займы', 'Investitsiya va qarzlar', 'Другие займы', 'Boshqa qarzlar', '', '', ''],

  ['Возврат', 'Возврат вложений', 'Investitsiyani qaytarish', 'Возврат АЛ', 'AL ga qaytarish', '', '', ''],
  ['Возврат', 'Возврат вложений', 'Investitsiyani qaytarish', 'Возврат займа Бест биотик', 'Best biotikka qarzni qaytarish', '', '', ''],
  ['Возврат', 'Возврат вложений', 'Investitsiyani qaytarish', 'Другие займы', 'Boshqa qarzlar', '', '', ''],

  ['Перевод', 'Перевод между своими', 'Oʻz hisoblar oʻrtasida', 'Инкассация (сдали в банк)', 'Inkassatsiya (bankka topshirildi)', '', '', ''],
  ['Перевод', 'Перевод между своими', 'Oʻz hisoblar oʻrtasida', 'Сняли с карты или счёта', 'Karta yoki hisobdan yechildi', '', '', ''],
  ['Перевод', 'Перевод между своими', 'Oʻz hisoblar oʻrtasida', 'Пополнили счёт', 'Hisob toʻldirildi', '', '', ''],
  ['Перевод', 'Перевод между своими', 'Oʻz hisoblar oʻrtasida', 'Уставной фонд', 'Ustav fondi', '', '', '']
];

const DEFAULT_PAYS = [['Наличные', 'Naqd'], ['Карта', 'Karta'], ['Перечисление', 'Bank orqali']];

const DEFAULT_PARTIES = ['Дистрибьютор (Баходыр)', 'АЛ', 'Бест биотик', 'Бест пласт', 'Мирворис',
  'Хикмат', 'Секта', 'Илья (СММ)', 'Чагай плюс', 'Фуд пак'];

// [Имя, Роль, PIN]. PIN можно оставить пустым — тогда вход по нажатию на имя.
const DEFAULT_USERS = [['Руководитель', ROLE_BOSS, ''], ['Шахноза', 'Сотрудник', ''], ['Елена', 'Сотрудник', '']];


// ===================== МЕНЮ В ТАБЛИЦЕ =====================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Учёт')
    .addItem('Настроить таблицу', 'setup')
    .addToUi();
}


// ===================== НАСТРОЙКА ТАБЛИЦЫ (запустить один раз) =====================
function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TIMEZONE);
  ss.setSpreadsheetLocale('ru_RU');

  // --- Лист «Операции» ---
  const ops = ss.getSheetByName(SHEET_OPS) || ss.insertSheet(SHEET_OPS);
  if (ops.getLastRow() === 0) {
    ops.getRange(1, 1, 1, OPS_HEADERS.length).setValues([OPS_HEADERS]).setFontWeight('bold').setBackground('#e8eef3');
    ops.setFrozenRows(1);
  }
  ops.getRange('B2:B').setNumberFormat('dd.mm.yyyy');
  ops.getRange('F2:F').setNumberFormat('#,##0');
  ops.getRange('K2:K').setNumberFormat('dd.mm.yyyy hh:mm');
  ops.setColumnWidth(1, 90);
  [4, 5, 9].forEach(c => ops.setColumnWidth(c, 200));
  ensureCancelFormat_(ops);
  ops.getRange('C2:C').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(TYPES, true).setAllowInvalid(false).build());

  // --- Лист «Справочники» (заполняется, только если пустой) ---
  const ref = ss.getSheetByName(SHEET_REF) || ss.insertSheet(SHEET_REF);
  if (ref.getLastRow() === 0) {
    ref.getRange(1, 1, 1, REF_HEADERS.length).setValues([REF_HEADERS]);
    ref.getRange(2, 1, DEFAULT_ARTICLES.length, REF_HEADERS.length).setValues(DEFAULT_ARTICLES);
    ref.getRange(1, 10, 1, 2).setValues([['Способ оплаты', 'Способ оплаты (узб)']]);
    ref.getRange(2, 10, DEFAULT_PAYS.length, 2).setValues(DEFAULT_PAYS);
    ref.getRange(1, 13).setValue('Контрагенты');
    ref.getRange(2, 13, DEFAULT_PARTIES.length, 1).setValues(DEFAULT_PARTIES.map(p => [p]));
    ref.getRange(1, 15, 1, 3).setValues([['Пользователь', 'Роль', 'PIN (необязательно)']]);
    ref.getRange(2, 15, DEFAULT_USERS.length, 3).setValues(DEFAULT_USERS);
    ref.getRange('Q2:Q').setNumberFormat('@'); // PIN хранится как текст, чтобы не терялись нули
    ref.getRange('1:1').setFontWeight('bold').setBackground('#e8eef3');
    ref.setFrozenRows(1);
    [2, 4, 5].forEach(c => ref.setColumnWidth(c, 210));
    ref.getRange('P2:P').setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList([ROLE_BOSS, 'Сотрудник'], true).build());
  }
  ops.getRange('G2:G').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInRange(ref.getRange('J2:J'), true).setAllowInvalid(false).build());
  ops.getRange('Q2:Q').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInRange(ref.getRange('J2:J'), true).setAllowInvalid(false).build());
  ensureHeaders_(ops);
  // Начальный остаток по каждой кассе (колонка L рядом со способами оплаты) — вписывает руководитель
  if (String(ref.getRange('L1').getValue()).trim() === '') {
    ref.getRange('L1').setValue('Остаток на начало учёта, сум').setFontWeight('bold').setBackground('#fff8d6');
    ref.setColumnWidth(12, 200);
  }
  ref.getRange('L2:L').setNumberFormat('#,##0');

  // --- Лист «Отчёты» (перезаписывается целиком, только формулы) ---
  const rep = ss.getSheetByName(SHEET_REP) || ss.insertSheet(SHEET_REP);
  rep.clear();
  buildReportSheet_(rep);

  // Убираем пустой стартовый лист, если он есть
  ['Лист1', 'Sheet1'].forEach(n => {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });

  ss.toast('Листы «Операции», «Справочники», «Отчёты» готовы.', 'Готово', 10);
  Logger.log('Готово. Таблица настроена.');
}

// Формулы листа «Отчёты». Менять руками можно только даты в C3 и C4.
// Записывает формулу. В таблицах с русскими настройками разделитель — «;», а не «,»:
// если формула с запятыми дала ошибку, пишем её же с точками с запятой.
function setF_(sh, a1, formula) {
  const r = sh.getRange(a1);
  r.setFormula(formula);
  SpreadsheetApp.flush();
  if (/^#(ERROR|ОШИБКА)/i.test(String(r.getDisplayValue()))) r.setFormula(formula.replace(/,/g, ';'));
  return r;
}

function buildReportSheet_(rep) {
  const base = (type) =>
    `SUMIFS(${SHEET_OPS}!$F:$F,${SHEET_OPS}!$C:$C,"${type}",${SHEET_OPS}!$B:$B,">="&$C$3,${SHEET_OPS}!$B:$B,"<="&$C$4,${SHEET_OPS}!$L:$L,"<>${STATUS_CANCELLED}")`;

  rep.getRange('A1').setValue('Отчёт считается сам. Руками можно менять только даты в C3 и C4.').setFontWeight('bold');
  rep.getRange('B3:C4').setValues([['С', ''], ['По', '']]);
  setF_(rep, 'C3', '=DATE(YEAR(TODAY()),MONTH(TODAY()),1)');
  setF_(rep, 'C4', '=TODAY()');
  rep.getRange('C3:C4').setNumberFormat('dd.mm.yyyy').setBackground('#fff8d6');

  rep.getRange('B6:B10').setValues([['Доходы'], ['Расходы'], ['Разница'], ['Вложения и займы (не доход)'], ['Переводы между своими (не расход)']]);
  setF_(rep, 'C6', '=' + base('Доход'));
  setF_(rep, 'C7', '=' + base('Расход'));
  setF_(rep, 'C8', '=C6-C7');
  setF_(rep, 'C9', '=' + base('Вложение'));
  setF_(rep, 'C10', '=' + base('Перевод'));
  rep.getRange('C6:C10').setNumberFormat('#,##0').setFontWeight('bold');

  const byCat = (type, catCol, totalCell) =>
    `=MAP(${catCol}14:${catCol}60,LAMBDA(k,IF(k="","",SUMIFS(${SHEET_OPS}!$F:$F,${SHEET_OPS}!$C:$C,"${type}",${SHEET_OPS}!$D:$D,k,${SHEET_OPS}!$B:$B,">="&$C$3,${SHEET_OPS}!$B:$B,"<="&$C$4,${SHEET_OPS}!$L:$L,"<>${STATUS_CANCELLED}"))))`;

  rep.getRange('A12').setValue('Расходы по статьям').setFontWeight('bold');
  rep.getRange('A13:C13').setValues([['Статья', 'Сумма', 'Доля']]).setFontWeight('bold');
  setF_(rep, 'A14', `=UNIQUE(FILTER(${SHEET_REF}!$B$2:$B,${SHEET_REF}!$A$2:$A="Расход"))`);
  setF_(rep, 'B14', byCat('Расход', 'A'));
  setF_(rep, 'C14', '=ARRAYFORMULA(IF(A14:A60="","",IFERROR(B14:B60/$C$7,0)))');

  rep.getRange('E12').setValue('Доходы по статьям').setFontWeight('bold');
  rep.getRange('E13:G13').setValues([['Статья', 'Сумма', 'Доля']]).setFontWeight('bold');
  setF_(rep, 'E14', `=UNIQUE(FILTER(${SHEET_REF}!$B$2:$B,${SHEET_REF}!$A$2:$A="Доход"))`);
  setF_(rep, 'F14', byCat('Доход', 'E'));
  setF_(rep, 'G14', '=ARRAYFORMULA(IF(E14:E60="","",IFERROR(F14:F60/$C$6,0)))');

  rep.getRange('I12').setValue('По способу оплаты').setFontWeight('bold');
  rep.getRange('I13:K13').setValues([['Способ', 'Расход', 'Доход']]).setFontWeight('bold');
  setF_(rep, 'I14', `=FILTER(${SHEET_REF}!$J$2:$J,${SHEET_REF}!$J$2:$J<>"")`);
  const byPay = (type) =>
    `=MAP(I14:I30,LAMBDA(k,IF(k="","",SUMIFS(${SHEET_OPS}!$F:$F,${SHEET_OPS}!$C:$C,"${type}",${SHEET_OPS}!$G:$G,k,${SHEET_OPS}!$B:$B,">="&$C$3,${SHEET_OPS}!$B:$B,"<="&$C$4,${SHEET_OPS}!$L:$L,"<>${STATUS_CANCELLED}"))))`;
  setF_(rep, 'J14', byPay('Расход'));
  setF_(rep, 'K14', byPay('Доход'));

  rep.getRange('B14:B60').setNumberFormat('#,##0');
  rep.getRange('F14:F60').setNumberFormat('#,##0');
  rep.getRange('J14:K30').setNumberFormat('#,##0');
  rep.getRange('C14:C60').setNumberFormat('0%');
  rep.getRange('G14:G60').setNumberFormat('0%');
  rep.setColumnWidth(1, 220); rep.setColumnWidth(2, 260); rep.setColumnWidth(5, 220); rep.setColumnWidth(9, 150);
  rep.protect().setWarningOnly(true).setDescription('Отчёт считается формулами');
}


// ===================== ПРИЁМ ЗАПРОСОВ ОТ ПРИЛОЖЕНИЯ =====================
function doGet() {
  return out_({ ok: true, message: 'Учёт SUB PROFI работает' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); }
  catch (err) { return out_({ ok: false, error: 'ERR_DATA' }); }

  try {
    // Список пользователей нужен до входа, поэтому без проверки
    if (req.action === 'users') return out_({ ok: true, data: listUsers_() });
    // С 09.11.2026 PIN сам себе не задают: временный PIN вписывает руководитель, при входе его сразу меняют (changePin)
    if (req.action === 'setPin') throw new Error('ERR_NO_PIN');
    if (req.action === 'changePin') return out_({ ok: true, data: changePin_(req.user, req.pin, req.newPin) });

    const user = auth_(req.user, req.pin);
    let data;
    switch (req.action) {
      case 'init':    data = init_(user); break;
      case 'add':     data = addOp_(user, req.op); break;
      case 'history': data = history_(user, req.filter || {}); break;
      case 'cancel':  data = cancel_(user, req.id); break;
      case 'edit':    data = editOp_(user, req.id, req.op); break;
      case 'report':  data = report_(user, req.from, req.to); break;
      case 'balance': data = balance_(user); break;
      case 'kztAdd':  data = kztAdd_(user, req.op); break;      // расход в тенге (с 10.12.2026)
      case 'kztCancel': data = kztCancel_(user, req.id); break;
      default: throw new Error('ERR_DATA');
    }
    return out_({ ok: true, data: data });
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}


// ===================== ПОЛЬЗОВАТЕЛИ =====================
function listUsers_() {
  return readRef_().users.map(u => ({ name: u.name }));   // без роли и признака «PIN задан» (защита, 09.11.2026)
}

// Проверяем, что пользователь есть в справочнике и PIN верный.
// Без PIN войти нельзя: сначала его нужно придумать (setPin_).
// С 26.10.2026: PIN хранится в таблице только «отпечатком» (sha256), а после 5 неверных
// попыток вход этого пользователя закрыт на 10 минут (защита от перебора 10 000 вариантов).
// Старые PIN открытым текстом переводятся в отпечаток сами при первом успешном входе.
const PIN_MAX_FAILS = 5;
function pinHash_(name, pin) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'uchet:' + name + ':' + pin, Utilities.Charset.UTF_8);
  return b.map(x => ('0' + ((x + 256) % 256).toString(16)).slice(-2)).join('');
}
function isPinHash_(v) { return /^[0-9a-f]{64}$/.test(String(v || '')); }
// С 09.11.2026: новый PIN из 6 цифр хранится как «v2:<отпечаток>». Старый (без v2:) годится только чтобы сразу сменить PIN.
function isNewPin_(v) { return /^v2:[0-9a-f]{64}$/.test(String(v || '')); }
function pinMatch_(u, p) {
  if (isNewPin_(u.pin)) return 'v2:' + pinHash_(u.name, p) === u.pin;
  return isPinHash_(u.pin) ? pinHash_(u.name, p) === u.pin : p === u.pin;
}

function auth_(name, pin) {
  const u = readRef_().users.find(x => x.name === String(name || '').trim());
  if (!u) throw new Error('ERR_USER');
  if (!u.pin) throw new Error('ERR_NO_PIN');
  const cache = CacheService.getScriptCache();
  const key = 'pinfail_' + pinHash_(u.name, '').slice(0, 16);
  const fails = Number(cache.get(key) || 0);
  if (fails >= PIN_MAX_FAILS) throw new Error('ERR_LOCKED');
  const p = String(pin || '');
  if (!pinMatch_(u, p)) { cache.put(key, String(fails + 1), 600); throw new Error('ERR_PIN'); }
  if (fails) cache.remove(key);
  if (!isNewPin_(u.pin)) throw new Error('ERR_NEW_PIN');   // старый PIN: пустить только после смены на новый
  return u;
}

// Записать отпечаток PIN в лист «Справочники» (колонка Q) вместо открытого PIN
function storePinHash_(name, hash) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SHEET_REF);
    const v = sh.getDataRange().getValues();
    for (let r = 1; r < v.length; r++) {
      if (String(v[r][14] || '').trim() === name) { sh.getRange(r + 1, 17).setNumberFormat('@').setValue(hash); return; }
    }
  } finally {
    lock.releaseLock();
  }
}

// Смена PIN (09.11.2026): текущий PIN (старый или новый) + новый из 6 цифр. Хранится только «v2:отпечаток».
function changePin_(name, oldPin, newPin) {
  const pin = String(newPin || '');
  if (!/^\d{6}$/.test(pin)) throw new Error('ERR_PIN_FORMAT');
  const u = readRef_().users.find(x => x.name === String(name || '').trim());
  if (!u) throw new Error('ERR_USER');
  if (!u.pin) throw new Error('ERR_NO_PIN');
  const cache = CacheService.getScriptCache();
  const key = 'pinfail_' + pinHash_(u.name, '').slice(0, 16);
  const fails = Number(cache.get(key) || 0);
  if (fails >= PIN_MAX_FAILS) throw new Error('ERR_LOCKED');
  if (!pinMatch_(u, String(oldPin || ''))) { cache.put(key, String(fails + 1), 600); throw new Error('ERR_PIN'); }
  if (fails) cache.remove(key);
  if (pinMatch_(u, pin)) throw new Error('ERR_PIN_SAME');
  storePinHash_(u.name, 'v2:' + pinHash_(u.name, pin));
  SpreadsheetApp.flush();
  return { ok: true };
}


// ===================== ЧТЕНИЕ СПРАВОЧНИКОВ =====================
function readRef_() {
  const v = sheet_(SHEET_REF).getDataRange().getValues();
  const s = (x) => String(x === null || x === undefined ? '' : x).trim();
  const articles = [], pays = [], parties = [], users = [];
  for (let r = 1; r < v.length; r++) {
    const row = v[r];
    if (s(row[0]) && s(row[1]) && s(row[3])) {
      articles.push({
        type: s(row[0]), cat: s(row[1]), catUz: s(row[2]) || s(row[1]),
        sub: s(row[3]), subUz: s(row[4]) || s(row[3]),
        quick: Number(row[5]) || 0, tile: s(row[6]) || s(row[3]), tileUz: s(row[7]) || s(row[4]) || s(row[6]) || s(row[3])
      });
    }
    if (s(row[9])) pays.push({ ru: s(row[9]), uz: s(row[10]) || s(row[9]), start: Number(row[11]) || 0 });
    if (s(row[12])) parties.push(s(row[12]));
    if (s(row[14])) users.push({ name: s(row[14]), role: (s(row[15]) === ROLE_BOSS || BOSS_NAMES.indexOf(s(row[14]).toLowerCase()) >= 0) ? 'boss' : 'staff', pin: s(row[16]) });
  }
  return { articles, pays, parties, users };
}


// ===================== ДАННЫЕ ДЛЯ ЗАПУСКА ПРИЛОЖЕНИЯ =====================
function init_(user) {
  ensureReturn_();
  const ref = readRef_();
  const allowed = user.role === 'boss' ? TYPES : STAFF_TYPES;
  return {
    user: { name: user.name, role: user.role },
    articles: ref.articles.filter(a => allowed.indexOf(a.type) >= 0),
    pays: ref.pays,
    parties: ref.parties,
    typical: typical_(),
    names: recentNames_(),
    units: UNITS.map(u => ({ ru: u[0], uz: u[1] })),
    today: today_(),
    cancelMinutes: CANCEL_MINUTES
  };
}

// «Обычная сумма» по каждой подстатье — медиана за последние TYPICAL_DAYS дней.
// Нужна, чтобы предупредить, если сумма в 5 раз больше обычной.
function typical_() {
  const since = addDays_(today_(), -TYPICAL_DAYS);
  const groups = {};
  readOps_(3000).forEach(o => {
    if (o.status === STATUS_CANCELLED || o.date < since) return;
    const k = o.type + '|' + o.cat + '|' + o.sub;
    (groups[k] = groups[k] || []).push(o.sum);
  });
  const res = {};
  Object.keys(groups).forEach(k => {
    const a = groups[k].sort((x, y) => x - y);
    if (a.length >= 3) res[k] = a[Math.floor(a.length / 2)];
  });
  return res;
}


// Последние названия по каждой подстатье (до 6 штук) — для подсказок кнопками
function recentNames_() {
  const res = {};
  readOps_(3000).reverse().forEach(o => {
    if (!o.name || o.status === STATUS_CANCELLED) return;
    const k = o.type + '|' + o.cat + '|' + o.sub;
    const list = res[k] = res[k] || [];
    if (list.length < 6 && !list.some(x => x.name.toLowerCase() === o.name.toLowerCase())) list.push({ name: o.name, unit: o.unit });
  });
  return res;
}

// Отменённые записи подсвечиваются красным и зачёркиваются (условное форматирование)
function ensureCancelFormat_(sh) {
  const formula = '=$L2="' + STATUS_CANCELLED + '"';
  const rules = sh.getConditionalFormatRules();
  const width = String.fromCharCode(64 + OPS_HEADERS.length);   // последняя колонка, например Q
  const same = (r) => { const c = r.getBooleanCondition(); return c && c.getCriteriaValues && String(c.getCriteriaValues()[0]) === formula; };
  const old = rules.filter(same);
  if (old.length === 1 && old[0].getRanges && old[0].getRanges()[0].getA1Notation() === 'A2:' + width) return;
  const rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(formula)
    .setBackground('#f4cccc').setFontColor('#990000').setStrikethrough(true)
    .setRanges([sh.getRange('A2:' + width)]).build();
  sh.setConditionalFormatRules(rules.filter(r => !same(r)).concat([rule]));
}

// Заголовки новых колонок, если таблица создана старой версией
function ensureHeaders_(sh) {
  if (sh.getRange(1, OPS_HEADERS.length).getValue() !== OPS_HEADERS[OPS_HEADERS.length - 1]) {
    sh.getRange(1, 1, 1, OPS_HEADERS.length).setValues([OPS_HEADERS]).setFontWeight('bold').setBackground('#e8eef3');
  }
}


// ===================== ЗАПИСЬ ОПЕРАЦИИ =====================
function addOp_(user, op) {
  if (!op) throw new Error('ERR_DATA');

  // ID создаёт приложение. Повторная отправка с тем же ID не создаст дубль.
  const id = String(op.id || '').trim();
  if (!/^[A-Za-z0-9-]{8,64}$/.test(id)) throw new Error('ERR_DATA');

  const v = validateOp_(user, op);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (readOps_(1000).some(o => o.id === id)) return { id: id, duplicate: true };
    const sh = sheet_(SHEET_OPS);
    ensureHeaders_(sh);
    sh.appendRow([
      id, dateSerial_(v.date), v.type, v.cat, v.sub, v.amount, v.pay,
      v.party, v.comment, user.name, new Date(), '', '', v.name, v.qty, v.unit, v.payTo
    ]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { id: id, duplicate: false };
}


// Проверка полей операции — общая для записи и изменения
function validateOp_(user, op) {
  if (!op) throw new Error('ERR_DATA');
  const type = String(op.type || '');
  if (TYPES.indexOf(type) < 0) throw new Error('ERR_DATA');
  if (user.role !== 'boss' && STAFF_TYPES.indexOf(type) < 0) throw new Error('ERR_ROLE');

  const amount = Math.round(Number(op.amount));
  if (!isFinite(amount) || amount <= 0) throw new Error('ERR_AMOUNT');
  if (amount > MAX_AMOUNT) throw new Error('ERR_AMOUNT_BIG');

  const ref = readRef_();
  if (!ref.articles.some(a => a.type === type && a.cat === op.cat && a.sub === op.sub)) throw new Error('ERR_ARTICLE');
  if (!ref.pays.some(p => p.ru === op.pay)) throw new Error('ERR_PAY');
  // Перевод: откуда (pay) → куда (payTo), разные кассы
  let payTo = '';
  if (type === 'Перевод') {
    payTo = String(op.payTo || '');
    if (!ref.pays.some(p => p.ru === payTo) || payTo === op.pay) throw new Error('ERR_PAY_TO');
  }

  const date = String(op.date || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('ERR_DATE');
  if (date > today_()) throw new Error('ERR_DATE_FUTURE');

  // Наименование обязательно для расхода. Количество — по желанию, но если есть, то больше нуля и с единицей.
  const name = safeText_(op.name, 100);
  if (type === 'Расход' && !name) throw new Error('ERR_NAME');
  let qty = '', unit = '';
  if (op.qty !== undefined && op.qty !== null && String(op.qty).trim() !== '') {
    qty = Number(String(op.qty).replace(',', '.'));
    if (!isFinite(qty) || qty <= 0 || qty > 1000000000) throw new Error('ERR_QTY');
    unit = String(op.unit || '');
    if (!UNITS.some(u => u[0] === unit)) throw new Error('ERR_QTY');
  }

  return { type: type, cat: op.cat, sub: op.sub, amount: amount, pay: op.pay, date: date,
    party: safeText_(op.party, 100), comment: safeText_(op.comment, 500), name: name, qty: qty, unit: unit, payTo: payTo };
}

// Изменить: руководитель — любую запись, сотрудник — свою. В любое время.
function canEdit_(user, o) {
  if (o.status === STATUS_CANCELLED) return false;
  return user.role === 'boss' || o.who === user.name;
}

// Отменить: руководитель — любую в любое время,
// сотрудник — только свою и только CANCEL_MINUTES минут после записи.
function canCancel_(user, o, now) {
  if (!canEdit_(user, o)) return false;
  return user.role === 'boss' || now - o.created <= CANCEL_MINUTES * 60000;
}


// ===================== ИЗМЕНЕНИЕ ЗАПИСИ =====================
// Меняет дату, тип, статью, сумму, оплату, контрагента и комментарий.
// В колонке «Изменено» остаётся отметка: кто и когда исправил.
function editOp_(user, id, op) {
  const v = validateOp_(user, op);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const o = readOps_(5000).find(x => x.id === String(id));
    if (!o) throw new Error('ERR_NOT_FOUND');
    if (o.status === STATUS_CANCELLED) throw new Error('ERR_CANCELLED');
    if (!canEdit_(user, o)) throw new Error('ERR_ROLE');
    const sh = sheet_(SHEET_OPS);
    ensureHeaders_(sh);
    sh.getRange(o.row, 2).setNumberFormat('dd.mm.yyyy');
    sh.getRange(o.row, 2, 1, 8).setValues([[dateSerial_(v.date), v.type, v.cat, v.sub, v.amount, v.pay, v.party, v.comment]]);
    sh.getRange(o.row, 13, 1, 5).setValues([[user.name + ', ' + Utilities.formatDate(new Date(), TIMEZONE, 'dd.MM.yyyy HH:mm'), v.name, v.qty, v.unit, v.payTo]]);
    SpreadsheetApp.flush();
    return { id: o.id };
  } finally {
    lock.releaseLock();
  }
}


// ===================== ИСТОРИЯ =====================
// Руководитель видит все записи, сотрудник — свои и приходы из продаж (CRM).
// Поиск в истории (с 17.11.2026): по наименованию, контрагенту, комментарию (там № заказа), статье, кассе, кто внёс, сумме, дате.
// Несколько слов — должны найтись все. Цифры ищутся и без пробелов в сумме («250000» найдёт 250 000).
function histMatch_(o, q) {
  q = String(q || '').toLowerCase().replace(/ё/g, 'е').trim().slice(0, 80);
  if (!q) return true;
  const d = String(o.date || ''), dm = d.length >= 10 ? d.slice(8, 10) + '.' + d.slice(5, 7) + '.' + d.slice(0, 4) : d;
  const hay = [o.name, o.party, o.comment, o.cat, o.sub, o.pay, o.payTo, o.who, o.type, o.id, dm, String(o.sum || '')]
    .map(x => String(x || '')).join(' ').toLowerCase().replace(/ё/g, 'е');
  const flat = hay.replace(/(\d)[\s\u00a0](?=\d)/g, '$1');
  return q.split(/\s+/).every(w => { const wf = w.replace(/^№/, ''); return hay.indexOf(w) >= 0 || flat.indexOf(wf) >= 0; });
}
function history_(user, filter) {
  const now = Date.now();
  const res = [];
  const ops = readOps_(5000).reverse();
  for (let i = 0; i < ops.length && res.length < HISTORY_LIMIT; i++) {
    const o = ops[i];
    if (user.role !== 'boss' && o.who !== user.name && o.who !== SALES_WHO) continue;
    if (filter.type && o.type !== filter.type) continue;
    if (filter.cat && o.cat !== filter.cat) continue;
    if (!histMatch_(o, filter.q)) continue;   // строка поиска (с 17.11.2026)
    res.push({
      id: o.id, date: o.date, type: o.type, cat: o.cat, sub: o.sub, sum: o.sum, pay: o.pay,
      party: o.party, comment: o.comment, who: o.who, created: o.created,
      cancelled: o.status === STATUS_CANCELLED, edited: o.edited, name: o.name, qty: o.qty, unit: o.unit, payTo: o.payTo,
      canEdit: canEdit_(user, o),
      canCancel: canCancel_(user, o, now)
    });
  }
  return { items: res, now: now };
}


// ===================== ОТМЕНА ЗАПИСИ =====================
// Строка не удаляется, а получает статус «Отменена» и не попадает в отчёты.
function cancel_(user, id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const o = readOps_(5000).find(x => x.id === String(id));
    if (!o) throw new Error('ERR_NOT_FOUND');
    if (o.status === STATUS_CANCELLED) return { id: o.id };
    if (!canEdit_(user, o)) throw new Error('ERR_ROLE');
    if (!canCancel_(user, o, Date.now())) throw new Error('ERR_CANCEL_TIME');
    const sh = sheet_(SHEET_OPS);
    sh.getRange(o.row, OPS_HEADERS.indexOf('Статус') + 1).setValue(STATUS_CANCELLED);
    ensureCancelFormat_(sh);
    return { id: o.id };
  } finally {
    lock.releaseLock();
  }
}


// ===================== ОСТАТОК СРЕДСТВ =====================
// По каждой кассе: начальный остаток (Справочники, колонка L)
// + доходы и вложения − расходы; перевод уменьшает кассу «откуда» и увеличивает «куда».
// Отменённые записи не считаются. Видят все пользователи.
function balance_(user) {
  const ref = readRef_();
  const map = {}, order = [];
  const box = (ru) => { if (!map[ru]) { const p = ref.pays.find(x => x.ru === ru); map[ru] = { ru: ru, uz: p ? p.uz : ru, start: p ? p.start : 0, sum: p ? p.start : 0 }; order.push(ru); } return map[ru]; };
  ref.pays.forEach(p => box(p.ru));
  let last = '';
  readOps_(0).forEach(o => {
    if (o.status === STATUS_CANCELLED || !o.pay) return;
    if (o.type === 'Доход' || o.type === 'Вложение') box(o.pay).sum += o.sum;
    else if (o.type === 'Расход' || o.type === 'Возврат') box(o.pay).sum -= o.sum;
    else if (o.type === 'Перевод') { box(o.pay).sum -= o.sum; if (o.payTo) box(o.payTo).sum += o.sum; }
    if (o.date > last) last = o.date;
  });
  const items = order.map(k => map[k]);
  return { items: items, total: items.reduce((a, x) => a + x.sum, 0), lastDate: last, today: today_(), kzt: kztBalance_(), kztOps: kztList_(user), kztCats: KZT_CATS };
}

// Касса в тенге (с 08.12.2026): оплаты продаж в Казахстане пишет бот продаж на лист «Касса KZT» (не «Операции»),
// чтобы тенге не складывались с сумами — ни в остатке, ни в отчётах. Здесь только показываем итог отдельной строкой.
function kztBalance_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Касса KZT');
  if (!sh || sh.getLastRow() < 2) return null;
  let sum = 0, n = 0;
  sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues().forEach(r => {
    if (!r[0] || String(r[8]).trim() === STATUS_CANCELLED) return;
    const v = Math.round(Number(r[3])) || 0;
    if (String(r[2]).trim() === 'Расход') sum -= v; else sum += v;
    n++;
  });
  return { sum: sum, count: n };
}


// ===================== КАССА В ТЕНГЕ: РАСХОДЫ (с 10.12.2026) =====================
// Сотрудники записывают расходы в тенге (Казахстан) прямо в «Касса KZT»: в сумы, отчёты и прибыль не входят.
// Колонки листа: ID, Дата, Тип, Сумма ₸, Способ (у расхода — статья), Контрагент, Комментарий (что за расход), Кто, Статус, Время записи.
// Отмена — как у обычных записей: сотрудник — свою CANCEL_MINUTES минут, руководитель — любую; строка не удаляется.
// Оплаты из бота продаж (ID kz-pay-…) здесь не отменяются — они снимаются в боте/таблице заказов.
const KZT_SHEET = 'Касса KZT';
const KZT_HEADERS = ['ID', 'Дата', 'Тип', 'Сумма ₸', 'Способ', 'Контрагент', 'Комментарий', 'Кто', 'Статус', 'Время записи'];
const KZT_CATS = ['Доставка / транспорт', 'Таможня, документы', 'Склад в Шымкенте (аренда, грузчики)', 'Передано в Узбекистан / инкассация'];
const KZT_MAX = 1000000000;   // 1 млрд ₸ — больше не принимаем (лишние нули)

function kztSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(KZT_SHEET);
  if (!sh) { sh = ss.insertSheet(KZT_SHEET); sh.appendRow(KZT_HEADERS); sh.setFrozenRows(1); }
  if (String(sh.getRange(1, 10).getValue()) === '') sh.getRange(1, 10).setValue('Время записи');
  return sh;
}

function kztRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(KZT_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().map((r, i) => ({
    row: i + 2, id: String(r[0]), date: r[1] instanceof Date ? Utilities.formatDate(r[1], TIMEZONE, 'yyyy-MM-dd') : String(r[1]).replace(/^'/, '').slice(0, 10),
    type: String(r[2]).trim(), sum: Math.round(Number(r[3])) || 0, cat: String(r[4]), party: String(r[5]), comment: String(r[6]),
    who: String(r[7]), status: String(r[8]).trim(), created: r[9] instanceof Date ? r[9].getTime() : 0
  })).filter(o => o.id);
}

function kztCanCancel_(user, o, now) {
  if (o.status === STATUS_CANCELLED || o.type !== 'Расход' || o.id.indexOf('kz-pay-') === 0) return false;
  if (user.role === 'boss') return true;
  return o.who === user.name && o.created && now - o.created <= CANCEL_MINUTES * 60000;
}

function kztList_(user) {
  const now = Date.now();
  return kztRows_().slice(-20).reverse().map(o => ({ id: o.id, date: o.date, type: o.type, sum: o.sum,
    cat: o.cat, party: o.party, comment: o.comment, who: o.who, cancelled: o.status === STATUS_CANCELLED,
    canCancel: !!user && kztCanCancel_(user, o, now) }));
}

function kztAdd_(user, op) {
  if (!op) throw new Error('ERR_DATA');
  const id = String(op.id || '').trim();
  if (!/^[A-Za-z0-9-]{8,64}$/.test(id)) throw new Error('ERR_DATA');
  const amount = Math.round(Number(op.amount));
  if (!isFinite(amount) || amount <= 0) throw new Error('ERR_AMOUNT');
  if (amount > KZT_MAX) throw new Error('ERR_AMOUNT_BIG');
  const cat = String(op.cat || '');
  if (KZT_CATS.indexOf(cat) < 0) throw new Error('ERR_ARTICLE');
  const name = safeText_(op.name, 200);
  if (!name) throw new Error('ERR_NAME');
  const date = String(op.date || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('ERR_DATE');
  if (date > today_()) throw new Error('ERR_DATE_FUTURE');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = kztSheet_();
    if (kztRows_().some(o => o.id === id)) return { id: id, duplicate: true };
    sh.appendRow([id, "'" + date, 'Расход', amount, cat, '', name, user.name, '', new Date()]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { id: id, duplicate: false };
}

function kztCancel_(user, id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const o = kztRows_().find(x => x.id === String(id));
    if (!o) throw new Error('ERR_NOT_FOUND');
    if (o.status === STATUS_CANCELLED) return { id: o.id };
    if (o.type !== 'Расход' || o.id.indexOf('kz-pay-') === 0) throw new Error('ERR_ROLE');
    if (user.role !== 'boss' && o.who !== user.name) throw new Error('ERR_ROLE');
    if (!kztCanCancel_(user, o, Date.now())) throw new Error('ERR_CANCEL_TIME');
    kztSheet_().getRange(o.row, 9).setValue(STATUS_CANCELLED);
    return { id: o.id };
  } finally {
    lock.releaseLock();
  }
}


// ===================== ОТЧЁТ =====================
// Считает выбранный период и такой же по длине период перед ним (для «Динамики»).
function report_(user, from, to) {
  if (user.role !== 'boss') throw new Error('ERR_ROLE');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to) || from > to) throw new Error('ERR_DATE');

  const days = Math.round((Date.UTC(+to.slice(0, 4), +to.slice(5, 7) - 1, +to.slice(8)) -
    Date.UTC(+from.slice(0, 4), +from.slice(5, 7) - 1, +from.slice(8))) / 86400000) + 1;
  // Если период начинается с 1-го числа и не длиннее месяца — сравниваем с теми же днями прошлого месяца.
  // Иначе — с таким же по длине периодом прямо перед выбранным.
  let prevFrom, prevTo;
  if (from.slice(8) === '01' && days <= 31) {
    prevFrom = shiftMonth_(from);
    prevTo = shiftMonth_(to);
  } else {
    prevTo = addDays_(from, -1);
    prevFrom = addDays_(prevTo, -(days - 1));
  }

  const ops = readOps_(0).filter(o => o.status !== STATUS_CANCELLED);
  const cur = aggregate_(ops, from, to);
  const prev = aggregate_(ops, prevFrom, prevTo);

  const toList = (obj, total) => Object.keys(obj)
    .map(k => ({ name: k, sum: obj[k], share: total ? obj[k] / total : 0 }))
    .sort((a, b) => b.sum - a.sum);

  const cats = {};
  Object.keys(cur.expByCat).concat(Object.keys(prev.expByCat)).forEach(k => { cats[k] = true; });
  const dynamics = Object.keys(cats).map(k => {
    const now = cur.expByCat[k] || 0, before = prev.expByCat[k] || 0;
    return { name: k, now: now, before: before, diff: now - before, pct: before ? (now - before) / before : null };
  }).sort((a, b) => Math.abs(b.diff) - Math.abs(a.diff));

  const pays = {};
  Object.keys(cur.payExp).concat(Object.keys(cur.payInc)).forEach(k => { pays[k] = true; });

  return {
    from: from, to: to, prevFrom: prevFrom, prevTo: prevTo, count: cur.count,
    totals: { income: cur.income, expense: cur.expense, diff: cur.income - cur.expense, invest: cur.invest, transfer: cur.transfer, payback: cur.payback },
    prevTotals: { income: prev.income, expense: prev.expense, diff: prev.income - prev.expense },
    expByCat: toList(cur.expByCat, cur.expense),
    incByCat: toList(cur.incByCat, cur.income),
    dynamics: dynamics,
    byPay: Object.keys(pays).map(k => ({ name: k, expense: cur.payExp[k] || 0, income: cur.payInc[k] || 0 }))
  };
}

function aggregate_(ops, from, to) {
  const a = { income: 0, expense: 0, invest: 0, transfer: 0, payback: 0, count: 0, expByCat: {}, incByCat: {}, payExp: {}, payInc: {} };
  ops.forEach(o => {
    if (o.date < from || o.date > to) return;
    a.count++;
    if (o.type === 'Расход') {
      a.expense += o.sum;
      a.expByCat[o.cat] = (a.expByCat[o.cat] || 0) + o.sum;
      a.payExp[o.pay] = (a.payExp[o.pay] || 0) + o.sum;
    } else if (o.type === 'Доход') {
      a.income += o.sum;
      a.incByCat[o.cat] = (a.incByCat[o.cat] || 0) + o.sum;
      a.payInc[o.pay] = (a.payInc[o.pay] || 0) + o.sum;
    } else if (o.type === 'Вложение') {
      a.invest += o.sum;
    } else if (o.type === 'Перевод') {
      a.transfer += o.sum;
    } else if (o.type === 'Возврат') {
      a.payback += o.sum;
    }
  });
  return a;
}


// ===================== ВОЗВРАТ ВЛОЖЕНИЙ (с 24.11.2026) =====================
// Тип «Возврат»: деньги уходят из кассы (остаток уменьшается), но это не расход — как «Вложение» не доход.
// Один раз (при первом входе после обновления) дописывает статьи в «Справочники», строку в «Отчёты» и значение в колонку «Тип».
function ensureReturn_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('RETURN_SETUP') === '1') return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    if (props.getProperty('RETURN_SETUP') === '1') return;
    const ss = SpreadsheetApp.getActive(), ref = sheet_(SHEET_REF);
    const colA = ref.getRange(1, 1, Math.max(ref.getLastRow(), 1), 1).getValues();
    if (!colA.some(r => String(r[0]).trim() === 'Возврат')) {
      let last = 1;
      colA.forEach((r, i) => { if (String(r[0]).trim()) last = i + 1; });
      const rows = DEFAULT_ARTICLES.filter(a => a[0] === 'Возврат');
      ref.getRange(last + 1, 1, rows.length, rows[0].length).setValues(rows);
    }
    const ops = ss.getSheetByName(SHEET_OPS);
    if (ops) ops.getRange('C2:C').setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(TYPES, true).setAllowInvalid(false).build());
    const rep = ss.getSheetByName(SHEET_REP);
    if (rep && !String(rep.getRange('B11').getValue()).trim()) {
      rep.getRange('B11').setValue('Возврат вложений (не расход)');
      setF_(rep, 'C11', `=SUMIFS(${SHEET_OPS}!$F:$F,${SHEET_OPS}!$C:$C,"Возврат",${SHEET_OPS}!$B:$B,">="&$C$3,${SHEET_OPS}!$B:$B,"<="&$C$4,${SHEET_OPS}!$L:$L,"<>${STATUS_CANCELLED}")`);
      rep.getRange('C11').setNumberFormat('#,##0').setFontWeight('bold');
    }
    SpreadsheetApp.flush();
    props.setProperty('RETURN_SETUP', '1');
  } finally {
    lock.releaseLock();
  }
}


// ===================== ВСПОМОГАТЕЛЬНОЕ =====================
function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('ERR_SETUP');
  return sh;
}

// Читает последние `limit` строк листа «Операции» (0 = все строки)
function readOps_(limit) {
  const sh = sheet_(SHEET_OPS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const start = limit ? Math.max(2, last - limit + 1) : 2;
  const vals = sh.getRange(start, 1, last - start + 1, OPS_HEADERS.length).getValues();
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const s = (x) => String(x === null || x === undefined ? '' : x).trim();
  const out = [];
  vals.forEach((r, i) => {
    if (!s(r[0])) return;
    out.push({
      row: start + i, id: s(r[0]),
      date: r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd')
        : typeof r[1] === 'number' ? serialToDate_(r[1]) : s(r[1]),
      type: s(r[2]), cat: s(r[3]), sub: s(r[4]), sum: Number(r[5]) || 0, pay: s(r[6]),
      party: s(r[7]), comment: s(r[8]), who: s(r[9]),
      created: r[10] instanceof Date ? r[10].getTime() : 0, status: s(r[11]), edited: s(r[12]),
      name: s(r[13]), qty: r[14] === '' || r[14] === null ? '' : Number(r[14]), unit: s(r[15]), payTo: s(r[16])
    });
  });
  return out;
}

function today_() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
}

// Прибавить n дней к дате 'yyyy-MM-dd'
function addDays_(s, n) {
  const d = new Date(Date.UTC(+s.slice(0, 4), +s.slice(5, 7) - 1, +s.slice(8, 10) + n));
  return d.toISOString().slice(0, 10);
}

// Та же дата месяцем раньше (31 марта → 28/29 февраля)
function shiftMonth_(s) {
  const y = +s.slice(0, 4), m = +s.slice(5, 7) - 1, d = +s.slice(8, 10);
  const last = new Date(Date.UTC(y, m, 0)).getUTCDate(); // дней в прошлом месяце
  return new Date(Date.UTC(y, m - 1, Math.min(d, last))).toISOString().slice(0, 10);
}

// Дата как число дней (так её хранит Google Таблица) — не зависит от часового пояса
function dateSerial_(s) {
  return (Date.UTC(+s.slice(0, 4), +s.slice(5, 7) - 1, +s.slice(8, 10)) - Date.UTC(1899, 11, 30)) / 86400000;
}

// Обратно: число дней → 'yyyy-MM-dd' (если в ячейке дата сохранилась как число)
function serialToDate_(n) {
  return new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000).toISOString().slice(0, 10);
}

// Обрезает текст и не даёт ему стать формулой в таблице
function safeText_(x, max) {
  let t = String(x === null || x === undefined ? '' : x).trim().slice(0, max);
  if (/^[=+\-@]/.test(t)) t = "'" + t;
  return t;
}


// ===================== ПРОДАЖИ → ПРИХОД (автоматически) =====================
// Оплаченный заказ сам становится доходом «Продажи оптом».
//  • Заказы из Telegram-бота берутся из таблицы «Заказы — LAZA (из бота)»: статус «Оплачен» или
//    «Отправлен» — доход; «Отменён» или возврат к «Новый/Подтверждён/Собран» — доход отменяется.
//  • Касса заказа из бота — из колонки N «Оплата» (менеджер выбирает в боте при «Оплачен»: Наличные / Перечисление).
//  • Заказы, внесённые в CRM руками, и выбранная в CRM касса приходят файлами из служебной папки.
// Запускается сама каждые 5 минут. Включить один раз: выбрать функцию installSalesSync → «Выполнить».
// Запись можно поправить в приложении «Деньги» (например, кассу) — автоматика её не перезапишет.
const SALES_ORDERS_SHEET_ID = '1C5picUyFWGUyaTPOMhZssAfjyMRb5RNtljDWpZDNFa0';   // «Заказы — LAZA (из бота)»
const SALES_INBOX_FOLDER_ID = '1VEhAIuiLhAoU0RHH7joGcHw-TyMcNiwm';            // «LAZA продажи → деньги (служебная)»
const SALES_FROM = '2026-10-01';             // заказы, оплаченные раньше этой даты, не берём (начало учёта)
const SALES_DEFAULT_PAY = 'Перечисление';    // касса для заказов из бота, если в CRM не выбрали другую
const SALES_WHO = 'Продажи (CRM)';
const SALES_PAID = ['Оплачен', 'Отправлен'];
// Цены в заказах — без НДС. При «Перечислении» покупатель платит с НДС 12% → в «Деньги» пишем сумму с НДС (решение 23.10.2026).
// Наличные и карта — без НДС.
const SALES_VAT = 12, SALES_VAT_PAYS = ['Перечисление'];
function saleAmt_(total, pay) {
  total = Math.round(Number(total)) || 0;
  return SALES_VAT_PAYS.indexOf(pay) >= 0 ? Math.round(total * (100 + SALES_VAT) / 100) : total;
}

function installSalesSync() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'syncSales').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncSales').timeBased().everyMinutes(5).create();
  const r = syncSales();
  Logger.log('Включено: доход от продаж записывается каждые 5 минут. Сейчас: ' + JSON.stringify(r));
}

function syncSales() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { busy: true };
  const res = { added: 0, updated: 0, cancelled: 0 };
  try {
    const ref = readRef_();
    const props = PropertiesService.getScriptProperties();
    const ops = readOps_(0);
    const byOpId = {};
    ops.forEach(o => { byOpId[o.id] = o; });

    // 1) файлы от CRM: заказы, внесённые руками, и выбранная касса
    const files = DriveApp.getFolderById(SALES_INBOX_FOLDER_ID).getFiles();
    const inbox = [];
    while (files.hasNext()) {
      const f = files.next();
      if (f.getName().indexOf('sale-') !== 0) continue;
      try { inbox.push({ f: f, d: JSON.parse(f.getBlob().getDataAsString('UTF-8')) }); } catch (err) { f.setName('error-' + f.getName()); }
    }
    inbox.sort((a, b) => String(a.d.at || '').localeCompare(String(b.d.at || '')));
    inbox.forEach(x => {
      const d = x.d;
      if (d.source === 'bot' && d.num) {
        // касса для заказа из бота
        const pay = salePay_(ref, d.pay);
        props.setProperty('PAY_bot_' + d.num, pay);
        const o = byOpId['sale-bot-' + d.num];
        if (o && o.status !== STATUS_CANCELLED && o.pay !== pay) { saleWrite_(o.row, { pay: pay }); res.updated++; }
      } else if (d.source === 'crm' && d.orderId) {
        const id = 'sale-crm-' + String(d.orderId).replace(/[^A-Za-z0-9-]/g, '');
        const o = byOpId[id];
        if (SALES_PAID.indexOf(d.status) >= 0 && Number(d.total) > 0) {
          const v = saleValues_(ref, { num: d.num, client: d.client, total: d.total, date: d.date, pay: d.pay, crm: true });
          if (!o) { saleAppend_(id, v); res.added++; }
          else { saleWrite_(o.row, v, true); res.updated++; }
        } else if (o && o.status !== STATUS_CANCELLED) { saleCancel_(o.row); res.cancelled++; }
      }
      x.f.setTrashed(true);
    });

    // 2) заказы из бота — по таблице заказов
    const ordersSs = SpreadsheetApp.openById(SALES_ORDERS_SHEET_ID);
    const sh = ordersSs.getSheets()[0];
    const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 15).getDisplayValues() : [];
    const fresh = readOps_(0); fresh.forEach(o => { byOpId[o.id] = o; });

    // 2а) частичные оплаты (с 10.11.2026): лист «Оплаты» таблицы заказов, одна строка — одна оплата.
    // Каждая оплата — свой доход 'sale-pay-<ID>' на сумму, которая реально пришла (при перечислении — уже с НДС).
    // paidNet[№] — сколько долга без НДС закрыто оплатами; доход по самому заказу пишется только на остаток.
    const paidNet = {}, seenPay = {};
    const paySh = ordersSs.getSheetByName('Оплаты');
    const payRows = paySh && paySh.getLastRow() > 1 ? paySh.getRange(2, 1, paySh.getLastRow() - 1, 8).getValues() : [];
    payRows.forEach(p => {
      const pid = Math.round(Number(p[0])) || 0, num = String(Math.round(Number(p[1])) || ''), got = Math.round(Number(p[4])) || 0, net = Math.round(Number(p[6])) || 0;
      if (!pid || !num || got <= 0 || net <= 0) return;
      paidNet[num] = (paidNet[num] || 0) + net;
      const id = 'sale-pay-' + pid;
      seenPay[id] = 1;
      // наличные, которые агент взял частью долга (с 17.11.2026): долг уменьшен, но доход — только после сдачи денег в офис
      // (руководитель подтверждает в «Агенте LAZA» → способ становится «Наличные» → запись появится)
      if (String(p[5] || '').trim().indexOf('Наличные у агента') === 0) {
        const oa = byOpId[id]; if (oa && oa.row && oa.status !== STATUS_CANCELLED) { saleCancel_(oa.row); res.cancelled++; }
        return;
      }
      if (byOpId[id]) return;   // уже записана (правки руководителя в «Деньгах» не трогаем)
      const date = ruDate_(p[2]) || today_();
      if (date < SALES_FROM) return;
      const v = saleValues_(ref, { num: num, client: p[3], total: net, date: date, pay: String(p[5] || '').trim() });
      v.amount = got;
      v.comment = 'Частичная оплата заказа №' + num + ' из Telegram-бота, записано автоматически' +
        (got !== net ? ' · в счёт долга без НДС ' + net.toLocaleString('ru-RU') + ' сум' : '');
      saleAppend_(id, v);
      byOpId[id] = { id: id };
      res.added++;
    });
    // оплату удалили с листа «Оплаты» (ошибка, с 17.11.2026) — её доход отменяем (записи не удаляются, только «Отменена»)
    if (paySh) Object.keys(byOpId).forEach(k => {
      const o = byOpId[k];
      if (k.indexOf('sale-pay-') === 0 && !seenPay[k] && o && o.row && o.status !== STATUS_CANCELLED) { saleCancel_(o.row); res.cancelled++; }
    });

    rows.forEach(r => {
      const num = String(r[0]).trim();
      if (!/^\d+$/.test(num)) return;
      const status = String(r[8]).trim(), fullTotal = Math.round(Number(String(r[7]).replace(/[^\d.,]/g, '').replace(',', '.'))) || 0;
      const total = Math.max(0, fullTotal - (paidNet[num] || 0));   // остаток после частичных оплат
      const id = 'sale-bot-' + num, o = byOpId[id];
      if (paidNet[num] && total <= 0) {   // долг закрыт частичными оплатами целиком — отдельной записи по заказу нет
        if (o && o.status !== STATUS_CANCELLED) { saleCancel_(o.row); res.cancelled++; }
        return;
      }
      const sheetPay = String(r[13] || '').trim();   // колонка N «Оплата»: менеджер выбрал в боте при «Оплачен»
      // Долг торгового агента (с 28.10.2026): «Отправлен», а «Оплата» пустая — денег ещё нет, доход не пишем.
      // Когда менеджер нажмёт «Оплачен», в колонке N появится способ оплаты — тогда запишем.
      if (status === 'Отправлен' && !sheetPay && String(r[14] || '').trim().indexOf('Торговый агент') === 0) {   // и «(с машины)»
        // оплату с заказа сняли (снова долг, с 17.11.2026) — записанный ранее доход по заказу отменяем
        if (o && o.status !== STATUS_CANCELLED) { saleCancel_(o.row); res.cancelled++; }
        return;
      }
      // Наличные у торгового агента (с 16.11.2026): деньги ещё у агента — доход не пишем (а записанный отменяем).
      // Руководитель подтвердит сдачу в «Агенте LAZA» → в колонке N станет «Наличные» → запись появится (или вернётся).
      if (sheetPay.indexOf('Наличные у агента') === 0) {
        if (o && o.status !== STATUS_CANCELLED) { saleCancel_(o.row); res.cancelled++; }
        return;
      }
      if (SALES_PAID.indexOf(status) >= 0 && total > 0) {
        const date = ruDate_(r[9]) || ruDate_(r[1]) || today_();
        if (date < SALES_FROM) return;
        if (!o) {
          const nv = saleValues_(ref, { num: num, client: r[2], total: total, date: date, pay: props.getProperty('PAY_bot_' + num) || sheetPay });
          if (paidNet[num]) nv.comment += ' · остаток после частичных оплат';
          saleAppend_(id, nv);
          if (sheetPay) props.setProperty('SHEETPAY_bot_' + num, sheetPay);
          res.added++;
          return;
        }
        // способ оплаты из бота появился или поменялся — переносим один раз (ручную правку в «Деньгах» потом не трогаем)
        if (sheetPay && props.getProperty('SHEETPAY_bot_' + num) !== sheetPay) {
          props.setProperty('SHEETPAY_bot_' + num, sheetPay);
          const pay = salePay_(ref, sheetPay);
          if (o.status !== STATUS_CANCELLED && o.pay !== pay) { saleWrite_(o.row, { pay: pay }); o.pay = pay; res.updated++; }
        }
        const cur = o;
        const want = saleAmt_(total, cur.pay), note = saleNote_(num, total, cur.pay, false) + (paidNet[num] ? ' · остаток после частичных оплат' : '');
        if (cur.status === STATUS_CANCELLED) {
          saleWrite_(cur.row, { amount: want, comment: note }, true); res.updated++;   // заказ снова оплачен
        } else if (cur.sum !== want) {
          saleWrite_(cur.row, { amount: want, comment: note }); res.updated++;          // состав заказа или касса поменялись
        }
      } else if (o && o.status !== STATUS_CANCELLED) {
        saleCancel_(o.row); res.cancelled++;
      }
    });
    return res;
  } finally {
    lock.releaseLock();
  }
}

function salePay_(ref, pay) {
  if (pay && ref.pays.some(p => p.ru === pay)) return pay;
  if (ref.pays.some(p => p.ru === SALES_DEFAULT_PAY)) return SALES_DEFAULT_PAY;
  return ref.pays.length ? ref.pays[0].ru : SALES_DEFAULT_PAY;
}

// Статья: «Продажи оптом» → «Дистрибьютор» (если клиент — дистрибьютор) или «Другие оптовые покупатели»
function saleValues_(ref, x) {
  const inc = ref.articles.filter(a => a.type === 'Доход');
  const want = /дистрибьют/i.test(String(x.client || '')) ? 'Дистрибьютор' : 'Другие оптовые покупатели';
  const art = inc.find(a => a.cat === 'Продажи оптом' && a.sub === want) || inc.find(a => a.cat === 'Продажи оптом') || inc[0] || { cat: 'Продажи оптом', sub: want };
  const date = /^\d{4}-\d{2}-\d{2}$/.test(String(x.date || '')) ? (x.date > today_() ? today_() : x.date) : today_();
  const pay = salePay_(ref, x.pay);
  return { date: date, cat: art.cat, sub: art.sub, amount: saleAmt_(x.total, pay), pay: pay,
    party: safeText_(x.client, 100), comment: saleNote_(x.num, x.total, pay, x.crm),
    name: 'Заказ №' + (x.num || '—') };
}
function saleNote_(num, total, pay, crm) {
  total = Math.round(Number(total)) || 0;
  return (crm ? 'Заказ №' + (num || '—') + ' (внесён в CRM)' : 'Заказ №' + num + ' из Telegram-бота') + ', записано автоматически' +
    (SALES_VAT_PAYS.indexOf(pay) >= 0 ? ' · с НДС ' + SALES_VAT + '%, без НДС ' + total.toLocaleString('ru-RU') + ' сум' : '');
}

function saleAppend_(id, v) {
  const sh = sheet_(SHEET_OPS);
  ensureHeaders_(sh);
  sh.appendRow([id, dateSerial_(v.date), 'Доход', v.cat, v.sub, v.amount, v.pay, v.party, v.comment, SALES_WHO, new Date(), '', '', v.name, '', '', '']);
}

// Меняет только переданные поля. revive — снять отметку «Отменена».
function saleWrite_(row, v, revive) {
  const sh = sheet_(SHEET_OPS);
  const col = (h) => OPS_HEADERS.indexOf(h) + 1;
  if (v.date) sh.getRange(row, col('Дата')).setValue(dateSerial_(v.date)).setNumberFormat('dd.mm.yyyy');
  if (v.cat) sh.getRange(row, col('Статья'), 1, 2).setValues([[v.cat, v.sub]]);
  if (v.amount) sh.getRange(row, col('Сумма')).setValue(v.amount);
  if (v.pay) sh.getRange(row, col('Способ оплаты')).setValue(v.pay);
  if (v.party !== undefined) sh.getRange(row, col('Контрагент')).setValue(v.party);
  if (v.comment) sh.getRange(row, col('Комментарий')).setValue(v.comment);
  if (revive) sh.getRange(row, col('Статус')).setValue('');
  sh.getRange(row, col('Изменено')).setValue(SALES_WHO + ', ' + Utilities.formatDate(new Date(), TIMEZONE, 'dd.MM.yyyy HH:mm'));
}

function saleCancel_(row) {
  const sh = sheet_(SHEET_OPS);
  sh.getRange(row, OPS_HEADERS.indexOf('Статус') + 1).setValue(STATUS_CANCELLED);
  sh.getRange(row, OPS_HEADERS.indexOf('Изменено') + 1).setValue(SALES_WHO + ': заказ отменён, ' + Utilities.formatDate(new Date(), TIMEZONE, 'dd.MM.yyyy HH:mm'));
  ensureCancelFormat_(sh);
}

// «16.10.2026 18:08» → «2026-10-16»
function ruDate_(s) {
  const m = /^(\d{2})\.(\d{2})\.(\d{4})/.exec(String(s || '').trim());
  return m ? m[3] + '-' + m[2] + '-' + m[1] : '';
}
