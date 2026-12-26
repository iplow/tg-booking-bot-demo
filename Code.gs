/**
 * Telegram-бот для онлайн-запису клієнтів зі збереженням у Google Таблиці.
 * Працює повністю безкоштовно ($0) на Google Apps Script (V8 Runtime).
 *
 * UX та кнопки оформлені з урахуванням Bot API 10.x:
 * - одна основна CTA-кнопка зі стилем primary на екран, нейтральна навігація;
 * - повна навігація «Назад» і скасування на кожному кроці;
 * - режим DEMO_MODE для перемикання сфер (вимикається перед передачею клієнту).
 */

const CONFIG = {
  // 1. Токен від @BotFather (вставляти лише у себе в Google Apps Script, не комітити на GitHub!)
  BOT_TOKEN: 'PASTE_YOUR_BOT_TOKEN_HERE',

  // 2. Ваш Telegram chat_id для сповіщень про нові заявки (дізнатися командою /myid у боті)
  ADMIN_CHAT_ID: '',

  // 3. URL розгорнутого вебзастосунку Google Apps Script (отримаєте після «Почати розгортання»)
  WEBHOOK_URL: 'PASTE_YOUR_WEB_APP_URL_HERE',

  // 4. Режим вітрини портфоліо: true — показує кнопку зміни сфери; для реального клієнта поставте false
  DEMO_MODE: true,

  // 5. Назва бізнесу, аркуша та часовий пояс (використовується при DEMO_MODE: false)
  BUSINESS_NAME: 'Barbershop & Studio Demo',
  SHEET_NAME: 'Заявки',
  TIMEZONE: 'Europe/Kyiv',

  // 6. Базовий список послуг (використовується при DEMO_MODE: false)
  SERVICES: [
    { id: 'svc_1', name: 'Консультація / Стрижка', price: '500 грн', duration: '45 хв' },
    { id: 'svc_2', name: 'Комплекс (Стрижка + Борода)', price: '800 грн', duration: '75 хв' },
    { id: 'svc_3', name: 'Догляд / Укладка', price: '400 грн', duration: '30 хв' },
    { id: 'svc_4', name: 'Експрес-оформлення', price: '350 грн', duration: '25 хв' },
  ],

  // 7. Базові робочі слоти часу (використовується при DEMO_MODE: false)
  TIME_SLOTS: ['10:00', '12:00', '14:00', '16:00', '18:00', '19:30'],

  // 8. Приклади сфер для деморежиму (синхронізовані з візиткою docs/index.html)
  DEMO_NICHES: {
    barber: {
      label: 'Барбершоп',
      businessName: 'Barbershop & Studio Demo',
      slots: ['10:00', '12:00', '14:00', '16:00', '18:00', '19:30'],
      services: [
        { id: 'svc_1', name: 'Консультація / Стрижка', price: '500 грн', duration: '45 хв' },
        { id: 'svc_2', name: 'Комплекс (Стрижка + Борода)', price: '800 грн', duration: '75 хв' },
        { id: 'svc_3', name: 'Догляд / Укладка', price: '400 грн', duration: '30 хв' },
        { id: 'svc_4', name: 'Експрес-оформлення', price: '350 грн', duration: '25 хв' },
      ],
    },
    beauty: {
      label: 'Бʼюті-майстер',
      businessName: 'Nail & Brow Studio',
      slots: ['09:30', '11:30', '13:30', '15:30', '17:30', '19:00'],
      services: [
        { id: 'svc_1', name: 'Манікюр + гель-лак', price: '700 грн', duration: '90 хв' },
        { id: 'svc_2', name: 'Зняття + однотонне покриття', price: '650 грн', duration: '80 хв' },
        { id: 'svc_3', name: 'Корекція та фарбування брів', price: '450 грн', duration: '45 хв' },
        { id: 'svc_4', name: 'Комплекс брови + ламінування', price: '850 грн', duration: '70 хв' },
      ],
    },
    tutor: {
      label: 'Репетитор',
      businessName: 'English & Math Online',
      slots: ['11:00', '14:00', '16:00', '17:30', '19:00', '20:30'],
      services: [
        { id: 'svc_1', name: 'Пробне заняття + тест рівня', price: '300 грн', duration: '45 хв' },
        { id: 'svc_2', name: 'Індивідуальний урок (60 хв)', price: '550 грн', duration: '60 хв' },
        { id: 'svc_3', name: 'Підготовка до НМТ / іспиту', price: '650 грн', duration: '75 хв' },
        { id: 'svc_4', name: 'Розмовний клуб (мінігрупа)', price: '350 грн', duration: '60 хв' },
      ],
    },
    auto: {
      label: 'СТО',
      businessName: 'AutoService & Detailing',
      slots: ['09:00', '11:00', '13:00', '15:00', '17:00', '18:30'],
      services: [
        { id: 'svc_1', name: 'Компʼютерна діагностика', price: '600 грн', duration: '40 хв' },
        { id: 'svc_2', name: 'Заміна оливи та фільтрів', price: '900 грн', duration: '60 хв' },
        { id: 'svc_3', name: 'Сезонний шиномонтаж R16–R18', price: '1 100 грн', duration: '50 хв' },
        { id: 'svc_4', name: 'Комплексна хімчистка салону', price: '2 400 грн', duration: '180 хв' },
      ],
    },
  },
};

// =========================
// Налаштування таблиці, команд і вебхука (запускати вручну з редактора Apps Script)
// =========================

/**
 * Створює аркуш "Заявки" та оформлює шапку таблиці.
 */
function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
  }

  const headers = [
    'Дата створення',
    'Послуга',
    'Ціна',
    'День',
    'Час',
    "Ім'я клієнта",
    'Телефон',
    'Telegram',
    'Статус',
  ];

  const firstRow = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  const isEmptyHeader = firstRow.every((cell) => String(cell).trim() === '');

  if (isEmptyHeader) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }

  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange
    .setFontWeight('bold')
    .setBackground('#1f2937')
    .setFontColor('#ffffff');

  sheet.setFrozenRows(1);
  for (let i = 1; i <= headers.length; i++) {
    sheet.setColumnWidth(i, 160);
  }

  Logger.log('Аркуш "' + CONFIG.SHEET_NAME + '" успішно налаштовано.');
}

/**
 * Реєструє команди меню бота в Telegram Bot API (/start, /cancel, /myid).
 */
function setupBotCommands() {
  if (!isConfigured_(CONFIG.BOT_TOKEN)) {
    throw new Error('Заповніть CONFIG.BOT_TOKEN перед запуском setupBotCommands().');
  }

  const result = callTelegramApi_('setMyCommands', {
    commands: [
      { command: 'start', description: 'Відкрити меню запису' },
      { command: 'cancel', description: 'Скасувати поточний запис' },
      { command: 'myid', description: 'Дізнатися свій Telegram ID для сповіщень' },
    ],
  });

  Logger.log('setupBotCommands response: ' + result);
}

/**
 * Реєструє Webhook у Telegram Bot API.
 */
function setWebhook() {
  if (!isConfigured_(CONFIG.BOT_TOKEN) || !isConfigured_(CONFIG.WEBHOOK_URL)) {
    throw new Error('Заповніть CONFIG.BOT_TOKEN та CONFIG.WEBHOOK_URL перед запуском setWebhook().');
  }

  const responseText = callTelegramApi_('setWebhook', {
    url: CONFIG.WEBHOOK_URL,
    allowed_updates: ['message', 'callback_query'],
    drop_pending_updates: true,
  });

  Logger.log('setWebhook response: ' + responseText);
}

/**
 * Видаляє Webhook (корисно під час налагодження або перенесення бота).
 */
function removeWebhook() {
  if (!isConfigured_(CONFIG.BOT_TOKEN)) {
    throw new Error('Заповніть CONFIG.BOT_TOKEN.');
  }

  const url = 'https://api.telegram.org/bot' + CONFIG.BOT_TOKEN + '/deleteWebhook';
  const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  Logger.log('removeWebhook response: ' + response.getContentText());
}

// =========================
// Точка входу Web App
// =========================

function doGet() {
  return ContentService.createTextOutput('Telegram Booking Bot is running.');
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return ContentService.createTextOutput('OK');
    }

    const update = JSON.parse(e.postData.contents);

    if (update.callback_query) {
      handleCallbackQuery_(update.callback_query);
    } else if (update.message) {
      handleMessage_(update.message);
    }
  } catch (err) {
    Logger.log('doPost error: ' + err + '\n' + (err.stack || ''));
  }

  return ContentService.createTextOutput('OK');
}

// =========================
// Обробка повідомлень і кнопок
// =========================

function handleMessage_(message) {
  const chatId = message.chat.id;
  const text = (message.text || '').trim();

  if (text.startsWith('/start')) {
    clearState_(chatId);
    sendMainMenu_(chatId, message.from);
    return;
  }

  if (text === '/myid') {
    const username = message.from && message.from.username ? '@' + message.from.username : 'не вказано';
    sendMessage_(
      chatId,
      'Ваш <b>chat_id</b>: <code>' + chatId + '</code>\nUsername: ' + escapeHtml_(username) +
      '\n\nВставте це число в <code>CONFIG.ADMIN_CHAT_ID</code>, щоб отримувати сповіщення про заявки.',
      { remove_keyboard: true }
    );
    return;
  }

  if (text === '/cancel' || text === '❌ Скасувати') {
    clearState_(chatId);
    sendMessage_(chatId, 'Запис скасовано.', { remove_keyboard: true });
    sendMainMenu_(chatId, message.from);
    return;
  }

  const state = getState_(chatId);
  if (!state || state.step !== 'contact') {
    sendMainMenu_(chatId, message.from);
    return;
  }

  // Обробка контакту (кнопка «Поділитися номером») або текстового введення
  let clientName = '';
  let phone = '';

  if (message.contact && message.contact.phone_number) {
    phone = String(message.contact.phone_number);
    clientName = [message.contact.first_name, message.contact.last_name].filter(Boolean).join(' ').trim();
    if (!clientName) {
      clientName = message.from ? [message.from.first_name, message.from.last_name].filter(Boolean).join(' ').trim() : 'Клієнт';
    }
  } else if (text) {
    const digits = text.replace(/\D/g, '');
    if (digits.length < 7) {
      sendMessage_(
        chatId,
        'Вкажіть коректний номер телефону (щонайменше 7 цифр), наприклад:\n<code>Анна, +380 99 123 45 67</code>\n\nАбо натисніть кнопку <b>«📱 Поділитися номером»</b> нижче.'
      );
      return;
    }

    const parsed = parseNameAndPhone_(text, message.from);
    clientName = parsed.name;
    phone = parsed.phone;
  } else {
    sendMessage_(chatId, 'Напишіть імʼя та номер телефону текстом або натисніть кнопку «📱 Поділитися номером».');
    return;
  }

  finalizeBooking_(chatId, message.from, state, clientName, phone);
}

function handleCallbackQuery_(cq) {
  const chatId = cq.message.chat.id;
  const messageId = cq.message.message_id;
  const data = cq.data || '';
  const profile = getActiveProfile_(chatId);

  if (data === 'action:book') {
    answerCallbackQuery_(cq.id);
    setState_(chatId, { step: 'service' });
    showServicesStep_(chatId, messageId, profile);
    return;
  }

  if (data === 'action:price') {
    answerCallbackQuery_(cq.id);
    showPriceList_(chatId, messageId, profile);
    return;
  }

  if (data === 'action:niches') {
    if (!CONFIG.DEMO_MODE) {
      answerCallbackQuery_(cq.id, 'Перемикання сфер доступне лише в деморежимі');
      editToMainMenu_(chatId, messageId, cq.from, profile);
      return;
    }
    answerCallbackQuery_(cq.id);
    showNichesStep_(chatId, messageId, profile);
    return;
  }

  if (data.startsWith('niche:')) {
    if (!CONFIG.DEMO_MODE) {
      answerCallbackQuery_(cq.id, 'Перемикання сфер вимкнено');
      editToMainMenu_(chatId, messageId, cq.from, profile);
      return;
    }
    const nicheKey = data.slice(6);
    const niche = CONFIG.DEMO_NICHES && CONFIG.DEMO_NICHES[nicheKey];
    if (!niche) {
      answerCallbackQuery_(cq.id, 'Сферу не знайдено');
      return;
    }
    setUserNiche_(chatId, nicheKey);
    clearState_(chatId);
    answerCallbackQuery_(cq.id, 'Сфера: ' + niche.label);
    editToMainMenu_(chatId, messageId, cq.from, getActiveProfile_(chatId));
    return;
  }

  if (data === 'action:back_menu') {
    answerCallbackQuery_(cq.id);
    clearState_(chatId);
    editToMainMenu_(chatId, messageId, cq.from, profile);
    return;
  }

  if (data === 'action:back_days') {
    const state = getState_(chatId);
    if (!state || !state.serviceId || !state.serviceName) {
      answerCallbackQuery_(cq.id, 'Сесія застаріла — відкрив головне меню');
      clearState_(chatId);
      editToMainMenu_(chatId, messageId, cq.from, profile);
      return;
    }
    state.step = 'day';
    setState_(chatId, state);
    answerCallbackQuery_(cq.id);
    showDaysStep_(chatId, messageId, { name: state.serviceName, price: state.servicePrice });
    return;
  }

  if (data === 'action:cancel') {
    answerCallbackQuery_(cq.id, 'Запис скасовано');
    clearState_(chatId);
    editMessageText_(
      chatId,
      messageId,
      '<b>Запис скасовано</b>\n\nВи можете обрати послугу заново в будь-який момент.',
      {
        inline_keyboard: [
          [{ text: '📅 Записатися онлайн', callback_data: 'action:book', style: 'primary' }],
          [{ text: '⬅️ До головного меню', callback_data: 'action:back_menu' }],
        ],
      }
    );
    return;
  }

  if (data.startsWith('svc:')) {
    const svcId = data.slice(4);
    const service = profile.services.find((item) => item.id === svcId);
    if (!service) {
      answerCallbackQuery_(cq.id, 'Список послуг оновився — оберіть знову');
      clearState_(chatId);
      editToMainMenu_(chatId, messageId, cq.from, profile);
      return;
    }

    setState_(chatId, {
      step: 'day',
      serviceId: service.id,
      serviceName: service.name,
      servicePrice: service.price,
    });
    answerCallbackQuery_(cq.id, service.name);
    showDaysStep_(chatId, messageId, service);
    return;
  }

  if (data.startsWith('day:')) {
    const offset = Number(data.slice(4));
    const state = getState_(chatId);
    if (!state || !state.serviceName || Number.isNaN(offset)) {
      answerCallbackQuery_(cq.id, 'Сесія застаріла — відкрив головне меню');
      clearState_(chatId);
      editToMainMenu_(chatId, messageId, cq.from, profile);
      return;
    }

    const dayInfo = getDayOption_(offset);
    state.step = 'time';
    state.dayLabel = dayInfo.fullLabel;
    setState_(chatId, state);
    answerCallbackQuery_(cq.id, dayInfo.fullLabel);
    showTimeStep_(chatId, messageId, state, profile);
    return;
  }

  if (data.startsWith('time:')) {
    const slot = data.slice(5);
    const state = getState_(chatId);
    if (!state || !state.dayLabel || !profile.timeSlots.includes(slot)) {
      answerCallbackQuery_(cq.id, 'Сесія застаріла — відкрив головне меню');
      clearState_(chatId);
      editToMainMenu_(chatId, messageId, cq.from, profile);
      return;
    }

    state.step = 'contact';
    state.timeSlot = slot;
    setState_(chatId, state);
    answerCallbackQuery_(cq.id, 'Час: ' + slot);

    editMessageText_(
      chatId,
      messageId,
      '✅ <b>Деталі обрано:</b>\n' +
      '• Послуга: <b>' + escapeHtml_(state.serviceName) + '</b> (' + escapeHtml_(state.servicePrice) + ')\n' +
      '• Дата: <b>' + escapeHtml_(state.dayLabel) + '</b>\n' +
      '• Час: <b>' + escapeHtml_(state.timeSlot) + '</b>'
    );

    sendMessage_(
      chatId,
      '<b>Крок 4 із 4. Контакт для звʼязку</b>\n\n' +
      'Напишіть ваше <b>імʼя та номер телефону</b> одним повідомленням (наприклад: <code>Максим, +380991234567</code>)\n' +
      'або натисніть кнопку нижче, щоб надіслати номер автоматично:',
      {
        keyboard: [
          [{ text: '📱 Поділитися номером', request_contact: true }],
          [{ text: '❌ Скасувати' }],
        ],
        resize_keyboard: true,
        one_time_keyboard: true,
      }
    );
    return;
  }

  answerCallbackQuery_(cq.id, 'Сесія застаріла — відкрив головне меню');
  clearState_(chatId);
  editToMainMenu_(chatId, messageId, cq.from, profile);
}

// =========================
// Кроки меню (Bot API 10.x: 1 primary CTA на екран, нейтральна навігація)
// =========================

function getMainMenuText_(user, profile) {
  const firstName = user && user.first_name ? escapeHtml_(user.first_name) : 'друже';
  const nicheHint = profile.nicheLabel
    ? '\n<i>Демосфера: ' + escapeHtml_(profile.nicheLabel) + '</i>'
    : '';

  return (
    '<b>' + escapeHtml_(profile.businessName) + '</b>' +
    nicheHint +
    '\n\nВітаю, <b>' + firstName + '</b>! Запис займає менше хвилини — оберіть послугу, день і зручний час.\n\n' +
    'Оберіть дію нижче:'
  );
}

function getMainMenuKeyboard_() {
  const rows = [
    [{ text: '📅 Записатися онлайн', callback_data: 'action:book', style: 'primary' }],
    [{ text: '💰 Прайс-лист', callback_data: 'action:price' }],
  ];

  if (CONFIG.DEMO_MODE) {
    rows.push([{ text: '🔄 Приміряти під свою сферу', callback_data: 'action:niches' }]);
  }

  return { inline_keyboard: rows };
}

function sendMainMenu_(chatId, user) {
  const profile = getActiveProfile_(chatId);
  sendMessage_(chatId, getMainMenuText_(user, profile), getMainMenuKeyboard_());
}

function editToMainMenu_(chatId, messageId, user, profile) {
  const activeProfile = profile || getActiveProfile_(chatId);
  editMessageText_(chatId, messageId, getMainMenuText_(user, activeProfile), getMainMenuKeyboard_());
}

function showNichesStep_(chatId, messageId, profile) {
  const keys = Object.keys(CONFIG.DEMO_NICHES || {});
  const rows = keys.map((key) => {
    const niche = CONFIG.DEMO_NICHES[key];
    const isCurrent = profile.nicheKey === key;
    return [
      {
        text: (isCurrent ? '✓ ' : '') + niche.label + ' · ' + niche.businessName,
        callback_data: 'niche:' + key,
      },
    ];
  });
  rows.push([{ text: '⬅️ Назад', callback_data: 'action:back_menu' }]);

  editMessageText_(
    chatId,
    messageId,
    '<b>Примірка під вашу сферу бізнесу</b>\n\n' +
    'Один і той самий скрипт легко налаштовується під будь-яку нішу за 2 хвилини. Оберіть варіант, щоб переглянути послуги та ціни для нього:',
    { inline_keyboard: rows }
  );
}

function showPriceList_(chatId, messageId, profile) {
  const lines = profile.services.map(
    (s) => '• <b>' + escapeHtml_(s.name) + '</b> — ' + escapeHtml_(s.price) + ' <i>(' + escapeHtml_(s.duration) + ')</i>'
  );

  const text =
    '<b>Прайс-лист · ' + escapeHtml_(profile.businessName) + '</b>\n\n' +
    lines.join('\n') +
    '\n\nГотові обрати зручний час?';

  editMessageText_(chatId, messageId, text, {
    inline_keyboard: [
      [{ text: '📅 Записатися онлайн', callback_data: 'action:book', style: 'primary' }],
      [{ text: '⬅️ Назад', callback_data: 'action:back_menu' }],
    ],
  });
}

function showServicesStep_(chatId, messageId, profile) {
  const rows = profile.services.map((s) => [
    { text: s.name + ' • ' + s.price, callback_data: 'svc:' + s.id },
  ]);
  rows.push([{ text: '⬅️ Назад', callback_data: 'action:back_menu' }]);

  editMessageText_(
    chatId,
    messageId,
    '<b>Крок 1 із 4. Вибір послуги</b>\n\nОберіть потрібний варіант:',
    { inline_keyboard: rows }
  );
}

function showDaysStep_(chatId, messageId, service) {
  const dayButtons = [0, 1, 2].map((offset) => {
    const day = getDayOption_(offset);
    return [{ text: day.buttonLabel, callback_data: 'day:' + offset }];
  });
  dayButtons.push([{ text: '⬅️ Назад до послуг', callback_data: 'action:book' }]);

  editMessageText_(
    chatId,
    messageId,
    '<b>Крок 2 із 4. Вибір дня</b>\nПослуга: <b>' + escapeHtml_(service.name) + '</b>\n\nОберіть зручний день:',
    { inline_keyboard: dayButtons }
  );
}

function showTimeStep_(chatId, messageId, state, profile) {
  const rows = [];
  for (let i = 0; i < profile.timeSlots.length; i += 2) {
    const row = [{ text: '🕒 ' + profile.timeSlots[i], callback_data: 'time:' + profile.timeSlots[i] }];
    if (profile.timeSlots[i + 1]) {
      row.push({ text: '🕒 ' + profile.timeSlots[i + 1], callback_data: 'time:' + profile.timeSlots[i + 1] });
    }
    rows.push(row);
  }
  rows.push([
    { text: '⬅️ До вибору дня', callback_data: 'action:back_days' },
    { text: '❌ Скасувати', callback_data: 'action:cancel' },
  ]);

  editMessageText_(
    chatId,
    messageId,
    '<b>Крок 3 із 4. Вибір часу</b>\n' +
    'Послуга: <b>' + escapeHtml_(state.serviceName) + '</b>\n' +
    'День: <b>' + escapeHtml_(state.dayLabel) + '</b>\n\n' +
    'Оберіть вільний час:',
    { inline_keyboard: rows }
  );
}

// =========================
// Збереження заявки та сповіщення
// =========================

function finalizeBooking_(chatId, user, state, clientName, phone) {
  const profile = getActiveProfile_(chatId);
  const nowStr = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd.MM.yyyy HH:mm');
  const tgLink = user && user.username ? '@' + user.username : 'id:' + chatId;

  saveBookingToSheet_([
    nowStr,
    state.serviceName,
    state.servicePrice,
    state.dayLabel,
    state.timeSlot,
    clientName,
    phone,
    tgLink,
    'Нова',
  ]);

  clearState_(chatId);

  sendMessage_(
    chatId,
    '🎉 <b>Ви успішно записані!</b>\n\n' +
    '• Послуга: <b>' + escapeHtml_(state.serviceName) + '</b> (' + escapeHtml_(state.servicePrice) + ')\n' +
    '• Дата: <b>' + escapeHtml_(state.dayLabel) + '</b>\n' +
    '• Час: <b>' + escapeHtml_(state.timeSlot) + '</b>\n' +
    "• Ім'я: <b>" + escapeHtml_(clientName) + '</b>\n' +
    '• Телефон: <b>' + escapeHtml_(phone) + '</b>\n\n' +
    'Адміністратор уже отримав заявку, а запис додано в таблицю.',
    { remove_keyboard: true }
  );

  sendMessage_(chatId, 'Що далі?', {
    inline_keyboard: [
      [{ text: '📅 Новий запис', callback_data: 'action:book', style: 'primary' }],
      [{ text: '⬅️ До головного меню', callback_data: 'action:back_menu' }],
    ],
  });

  if (CONFIG.ADMIN_CHAT_ID) {
    const sphereLine = profile.nicheLabel
      ? '• Сфера демо: <b>' + escapeHtml_(profile.nicheLabel) + '</b>\n'
      : '';
    sendMessage_(
      CONFIG.ADMIN_CHAT_ID,
      '🔔 <b>Нова заявка з бота!</b>\n\n' +
      sphereLine +
      '• Послуга: <b>' + escapeHtml_(state.serviceName) + '</b> (' + escapeHtml_(state.servicePrice) + ')\n' +
      '• Коли: <b>' + escapeHtml_(state.dayLabel) + ' о ' + escapeHtml_(state.timeSlot) + '</b>\n' +
      '• Клієнт: <b>' + escapeHtml_(clientName) + '</b>\n' +
      '• Телефон: <code>' + escapeHtml_(phone) + '</code>\n' +
      '• Telegram: ' + escapeHtml_(tgLink)
    );
  }
}

function saveBookingToSheet_(rowValues) {
  const lock = LockService.getScriptLock();
  lock.tryLock(5000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
    if (!sheet) {
      setupSheet();
      sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
    }
    const safeRow = rowValues.map((val) => {
      const s = String(val == null ? '' : val);
      return /^[=+\-]/.test(s) ? "'" + s : s;
    });
    const nextRow = sheet.getLastRow() + 1;
    const range = sheet.getRange(nextRow, 1, 1, safeRow.length);
    range.setNumberFormat('@');
    range.setValues([safeRow]);
  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

// =========================
// Допоміжні функції
// =========================

function getActiveProfile_(chatId) {
  if (CONFIG.DEMO_MODE && CONFIG.DEMO_NICHES) {
    const savedKey = getUserNiche_(chatId);
    const key = CONFIG.DEMO_NICHES[savedKey] ? savedKey : 'barber';
    const niche = CONFIG.DEMO_NICHES[key];
    if (niche) {
      return {
        nicheKey: key,
        nicheLabel: niche.label,
        businessName: niche.businessName,
        services: niche.services,
        timeSlots: niche.slots,
      };
    }
  }

  return {
    nicheKey: null,
    nicheLabel: null,
    businessName: CONFIG.BUSINESS_NAME,
    services: CONFIG.SERVICES,
    timeSlots: CONFIG.TIME_SLOTS,
  };
}

function getUserNiche_(chatId) {
  return PropertiesService.getScriptProperties().getProperty('niche_' + chatId) || '';
}

function setUserNiche_(chatId, nicheKey) {
  PropertiesService.getScriptProperties().setProperty('niche_' + chatId, nicheKey);
}

function getDayOption_(offset) {
  const date = new Date(Date.now() + offset * 24 * 60 * 60 * 1000);
  const formatted = Utilities.formatDate(date, CONFIG.TIMEZONE, 'dd.MM');
  const names = ['Сьогодні', 'Завтра', 'Післязавтра'];
  const title = names[offset] || formatted;

  return {
    buttonLabel: title + ' (' + formatted + ')',
    fullLabel: title + ', ' + formatted,
  };
}

function parseNameAndPhone_(text, user) {
  const phoneMatch = text.match(/(\+?\d[\d\s\-()]{6,}\d)/);
  const phone = phoneMatch ? phoneMatch[1].trim() : text;
  let name = phoneMatch ? text.replace(phoneMatch[0], '').replace(/[,;:\-]+/g, ' ').trim() : '';

  if (!name) {
    name = user ? [user.first_name, user.last_name].filter(Boolean).join(' ').trim() : 'Клієнт';
  }

  return { name: name || 'Клієнт', phone: phone };
}

function getState_(chatId) {
  const raw = PropertiesService.getScriptProperties().getProperty('state_' + chatId);
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch (e) {
    return null;
  }
}

function setState_(chatId, stateObj) {
  PropertiesService.getScriptProperties().setProperty('state_' + chatId, JSON.stringify(stateObj));
}

function clearState_(chatId) {
  PropertiesService.getScriptProperties().deleteProperty('state_' + chatId);
}

function sendMessage_(chatId, text, replyMarkup) {
  const payload = {
    chat_id: chatId,
    text: text,
    parse_mode: 'HTML',
  };
  if (replyMarkup) {
    payload.reply_markup = replyMarkup;
  }
  return callTelegramApi_('sendMessage', payload);
}

function editMessageText_(chatId, messageId, text, replyMarkup) {
  const payload = {
    chat_id: chatId,
    message_id: messageId,
    text: text,
    parse_mode: 'HTML',
  };
  if (replyMarkup) {
    payload.reply_markup = replyMarkup;
  }
  return callTelegramApi_('editMessageText', payload);
}

function answerCallbackQuery_(callbackQueryId, toastText) {
  const payload = {
    callback_query_id: callbackQueryId,
  };
  if (toastText) {
    payload.text = toastText;
  }
  return callTelegramApi_('answerCallbackQuery', payload);
}

function callTelegramApi_(method, payload) {
  const url = 'https://api.telegram.org/bot' + CONFIG.BOT_TOKEN + '/' + method;
  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });

  const body = response.getContentText();
  if (response.getResponseCode() >= 400) {
    Logger.log('Telegram API error (' + method + '): ' + body);
  }
  return body;
}

function isConfigured_(value) {
  return Boolean(value) && !String(value).startsWith('PASTE_');
}

function escapeHtml_(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}
