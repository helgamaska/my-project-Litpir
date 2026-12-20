let scriptAccessKeys_;

function requireScriptAccessKey_(property) {
  if (!scriptAccessKeys_) scriptAccessKeys_ = PropertiesService.getScriptProperties().getProperties();
  const value = String(scriptAccessKeys_[property] || "").trim();
  if (!value) throw new Error("Укажите свойство скрипта " + property + " в настройках Apps Script.");
  return value;
}

const APP = Object.freeze({
  eventId: 'literary-pies-pilot',
  slideId: 'question-1',
  title: 'Литературные пироги — пилот',
  question: 'Какого книжного ингредиента сегодня хочется больше всего?',
  options: ['Тайна', 'Приключение', 'Юмор', 'Любовь'],
  get hostToken() { return requireScriptAccessKey_('KP_LEGACY_HOST_TOKEN'); },
  get displayToken() { return requireScriptAccessKey_('KP_LEGACY_DISPLAY_TOKEN'); }
});

const RECIPE_BOOK_OPTIONS = Object.freeze([
  'Тайна', 'Дружба', 'Любовь', 'Юмор', 'Приключение',
  'Магия', 'Семья', 'Надежда', 'Путешествие', 'Взросление'
]);

const BOOK_AFTERTASTE_OPTIONS = Object.freeze([
  'Тепло', 'Радость', 'Надежда', 'Удивление',
  'Вдохновение', 'Восхищение', 'Желание перечитать', 'Желание обсудить'
]);

const SHEETS = Object.freeze({
  events: ['event_id', 'title', 'date', 'status', 'host_token', 'display_token', 'created_at', 'show_results', 'active_slide_id'],
  slides: ['event_id', 'slide_id', 'order_no', 'type', 'title', 'content/config', 'image_file_id'],
  participants: ['event_id', 'participant_id', 'participant_token', 'joined_at'],
  responses: ['event_id', 'slide_id', 'participant_id', 'answer', 'submitted_at', 'updated_at']
});

function legacyDoGet_(e) {
  const params = (e && e.parameter) || {};
  const requestedMode = String(params.mode || '').toLowerCase();
  const key = String(params.key || '');
  let mode = 'landing';

  if (requestedMode === 'host' && key === APP.hostToken) mode = 'host';
  if (requestedMode === 'join') mode = 'join';
  if (requestedMode === 'display' && key === APP.displayToken) mode = 'display';

  const template = HtmlService.createTemplateFromFile('Index');
  template.clientConfig = JSON.stringify({ mode: mode, key: key })
    .replace(/</g, '\\u003c');
  template.qrSvg = HtmlService.createHtmlOutputFromFile('Qr').getContent();
  return template.evaluate()
    .setTitle('Книжный пульт')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function legacyBootstrap_(client) {
  const mode = String((client && client.mode) || '');
  const key = String((client && client.key) || '');
  ensureStore_();

  if (mode === 'host') {
    requireHost_(key);
    return { mode: mode, state: buildHostState_(), links: buildLinks_() };
  }
  if (mode === 'display') {
    requireDisplay_(key);
    return { mode: mode, state: buildState_(null, true), links: buildLinks_() };
  }
  if (mode === 'join') {
    return { mode: mode, state: buildState_() };
  }
  return { mode: 'landing' };
}

function legacyJoinParticipant_(existingToken) {
  const db = ensureStore_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = db.getSheetByName('Participants');
    const token = String(existingToken || '');
    const values = getBodyValues_(sheet);
    const existing = token && values.find(function(row) {
      return row[0] === APP.eventId && row[2] === token;
    });

    if (existing) {
      return participantPayload_(Number(existing[1]), token);
    }

    const nextNumber = values
      .filter(function(row) { return row[0] === APP.eventId; })
      .reduce(function(maximum, row) {
        return Math.max(maximum, Number(row[1]) || 0);
      }, 0) + 1;
    const newToken = Utilities.getUuid();
    sheet.appendRow([APP.eventId, nextNumber, newToken, new Date()]);
    return participantPayload_(nextNumber, newToken);
  } finally {
    lock.releaseLock();
  }
}

function legacyGetParticipantState_(participantToken) {
  const db = ensureStore_();
  const participant = findParticipant_(db, participantToken);
  if (!participant) throw new Error('Участник не найден. Откройте ссылку заново.');
  const state = buildState_(db);
  const response = findResponse_(db, participant.number, state.slideId);
  return {
    participantNumber: participant.number,
    answer: response ? responseAnswerForClient_(response.answer, state.type) : emptyAnswerForType_(state.type),
    state: state
  };
}

function legacySubmitAnswer_(participantToken, answer) {
  const db = ensureStore_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const event = readEvent_(db);
    const slide = readSlide_(db, event.activeSlideId);
    if (!acceptsAnswers_(slide.type)) throw new Error('На текстовом слайде нет ответа для отправки.');
    const storedAnswer = normalizeSubmittedAnswer_(answer, slide);
    if (event.status !== 'open') throw new Error('Голосование уже закрыто.');
    const participant = findParticipant_(db, participantToken);
    if (!participant) throw new Error('Участник не найден. Откройте ссылку заново.');

    const sheet = db.getSheetByName('Responses');
    const values = getBodyValues_(sheet);
    const rowIndex = values.findIndex(function(row) {
      return row[0] === APP.eventId && row[1] === slide.id && Number(row[2]) === participant.number;
    });
    const now = new Date();
    if (rowIndex >= 0) {
      sheet.getRange(rowIndex + 2, 4, 1, 3).setValues([[storedAnswer, values[rowIndex][4] || now, now]]);
    } else {
      sheet.appendRow([APP.eventId, slide.id, participant.number, storedAnswer, now, now]);
    }
    return getParticipantState(participantToken);
  } finally {
    lock.releaseLock();
  }
}

function legacyAddAnswerOption_(hostToken, label) {
  requireHost_(hostToken);
  const option = String(label || '').replace(/\s+/g, ' ').trim();
  if (!option) throw new Error('Введите вариант ответа.');
  if (option.length > 60) throw new Error('Сократите вариант до 60 символов.');

  const db = ensureStore_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = db.getSheetByName('Slides');
    const event = readEvent_(db);
    const slide = readSlide_(db, event.activeSlideId);
    if (!isChoiceSlideType_(slide.type)) throw new Error('Варианты можно добавлять только к вопросу.');
    const rowNumber = findSlideRow_(sheet, slide.id);
    const duplicate = slide.options.some(function(existing) {
      return existing.toLowerCase() === option.toLowerCase();
    });
    if (duplicate) throw new Error('Такой вариант уже есть.');
    if (slide.options.length >= optionLimitForSlideType_(slide.type)) {
      throw new Error(slide.type === 'recipe_book'
        ? 'Для «Рецепта книги» можно использовать до 20 ингредиентов.'
        : (slide.type === 'book_aftertaste'
          ? 'Для «Послевкусия книги» можно использовать до 20 эмоций.'
          : 'В первой версии можно использовать до 10 вариантов.'));
    }

    const options = slide.options.concat([option]);
    sheet.getRange(rowNumber, 6).setValue(JSON.stringify({ options: options }));
    return buildHostState_(db);
  } finally {
    lock.releaseLock();
  }
}

function legacyRemoveAnswerOption_(hostToken, label) {
  requireHost_(hostToken);
  const option = String(label || '').trim();
  const db = ensureStore_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = db.getSheetByName('Slides');
    const event = readEvent_(db);
    const slide = readSlide_(db, event.activeSlideId);
    if (!isChoiceSlideType_(slide.type)) throw new Error('На текстовом слайде нет вариантов ответа.');
    const rowNumber = findSlideRow_(sheet, slide.id);
    if (slide.options.length <= 2) throw new Error('Нужно оставить минимум два варианта ответа.');
    if (slide.options.indexOf(option) === -1) throw new Error('Такого варианта уже нет.');

    const hasResponses = getBodyValues_(db.getSheetByName('Responses')).some(function(row) {
      return row[0] === APP.eventId && row[1] === slide.id &&
        parseResponseAnswer_(row[3], slide.type).indexOf(option) !== -1;
    });
    if (hasResponses) throw new Error('Этот вариант уже выбрали. Удалять вариант с полученными ответами нельзя.');

    const options = slide.options.filter(function(existing) { return existing !== option; });
    sheet.getRange(rowNumber, 6).setValue(JSON.stringify({ options: options }));
    return buildHostState_(db);
  } finally {
    lock.releaseLock();
  }
}

function legacyAddSlide_(hostToken, type) {
  requireHost_(hostToken);
  const slideType = normalizeSlideType_(type);
  const db = ensureStore_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = db.getSheetByName('Slides');
    const slides = listSlides_(db);
    const slideId = 'slide-' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    const orderNo = slides.reduce(function(maximum, slide) {
      return Math.max(maximum, slide.orderNo);
    }, 0) + 1;
    let title = 'Новый вопрос';
    if (slideType === 'text') title = 'Новый текстовый слайд';
    if (slideType === 'multiple_choice') title = 'Новый вопрос с несколькими вариантами';
    if (slideType === 'free_text') title = 'Новый вопрос со свободным ответом';
    if (slideType === 'word_cloud') title = 'Новое облако слов';
    if (slideType === 'recipe_book') title = 'Рецепт книги';
    if (slideType === 'book_aftertaste') title = 'Послевкусие книги';

    let config = { options: ['Вариант 1', 'Вариант 2'] };
    if (slideType === 'text') config = { text: 'Введите текст слайда.' };
    if (slideType === 'free_text' || slideType === 'word_cloud') config = {};
    if (slideType === 'recipe_book') config = { options: RECIPE_BOOK_OPTIONS.slice() };
    if (slideType === 'book_aftertaste') config = { options: BOOK_AFTERTASTE_OPTIONS.slice() };
    sheet.appendRow([APP.eventId, slideId, orderNo, slideType, title, JSON.stringify(config), '']);
    return { state: buildHostState_(db), slideId: slideId };
  } finally {
    lock.releaseLock();
  }
}

function legacySaveSlide_(hostToken, draft) {
  requireHost_(hostToken);
  const payload = draft || {};
  const slideId = String(payload.id || '');
  const slideType = normalizeSlideType_(payload.type);
  const title = String(payload.title || '').replace(/\s+/g, ' ').trim();
  if (!title) throw new Error('Введите заголовок слайда.');
  if (title.length > 160) throw new Error('Сократите заголовок до 160 символов.');

  const db = ensureStore_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = db.getSheetByName('Slides');
    const rowNumber = findSlideRow_(sheet, slideId);
    const previous = readSlide_(db, slideId);
    const slideResponses = getBodyValues_(db.getSheetByName('Responses'))
      .filter(function(row) { return row[0] === APP.eventId && row[1] === slideId; });
    if (previous.type !== slideType && slideResponses.length) {
      throw new Error('Нельзя менять тип слайда, пока у него есть ответы.');
    }
    let config;
    if (slideType === 'text') {
      const text = String(payload.content || '').trim();
      if (!text) throw new Error('Введите текст слайда.');
      if (text.length > 3000) throw new Error('Сократите текст слайда до 3000 символов.');
      config = { text: text };
    } else if (isChoiceSlideType_(slideType)) {
      const options = normalizeOptions_(payload.options, slideType);
      const usedAnswers = slideResponses.reduce(function(all, row) {
        return all.concat(parseResponseAnswer_(row[3], previous.type));
      }, []);
      const removedUsedOption = previous.options.some(function(option) {
        return options.indexOf(option) === -1 && usedAnswers.indexOf(option) !== -1;
      });
      if (removedUsedOption) throw new Error('Нельзя удалить или переименовать вариант, за который уже голосовали.');
      config = { options: options };
    } else {
      config = {};
    }
    sheet.getRange(rowNumber, 4, 1, 3).setValues([[slideType, title, JSON.stringify(config)]]);
    return buildHostState_(db);
  } finally {
    lock.releaseLock();
  }
}

function legacyDeleteSlide_(hostToken, slideId) {
  requireHost_(hostToken);
  const id = String(slideId || '');
  const db = ensureStore_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const slides = listSlides_(db);
    if (slides.length <= 1) throw new Error('Нужно оставить минимум один слайд.');
    const sheet = db.getSheetByName('Slides');
    sheet.deleteRow(findSlideRow_(sheet, id));
    deleteResponsesForSlide_(db, id);
    renumberSlides_(db);

    const event = readEvent_(db);
    const remaining = listSlides_(db);
    if (event.activeSlideId === id) {
      db.getSheetByName('Events').getRange(findEventRow_(db.getSheetByName('Events')), 9)
        .setValue(remaining[0].id);
    }
    const state = buildHostState_(db);
    return { state: state, selectedSlideId: state.activeSlideId };
  } finally {
    lock.releaseLock();
  }
}

function legacyMoveSlide_(hostToken, slideId, direction) {
  requireHost_(hostToken);
  const id = String(slideId || '');
  const step = Number(direction) < 0 ? -1 : 1;
  const db = ensureStore_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const slides = listSlides_(db);
    const index = slides.findIndex(function(slide) { return slide.id === id; });
    if (index < 0) throw new Error('Слайд не найден.');
    const otherIndex = index + step;
    if (otherIndex < 0 || otherIndex >= slides.length) return buildHostState_(db);
    const sheet = db.getSheetByName('Slides');
    const firstRow = findSlideRow_(sheet, slides[index].id);
    const secondRow = findSlideRow_(sheet, slides[otherIndex].id);
    sheet.getRange(firstRow, 3).setValue(slides[otherIndex].orderNo);
    sheet.getRange(secondRow, 3).setValue(slides[index].orderNo);
    return buildHostState_(db);
  } finally {
    lock.releaseLock();
  }
}

function legacyActivateSlide_(hostToken, slideId) {
  requireHost_(hostToken);
  const id = String(slideId || '');
  const db = ensureStore_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    readSlide_(db, id);
    const events = db.getSheetByName('Events');
    events.getRange(findEventRow_(events), 9).setValue(id);
    return buildHostState_(db);
  } finally {
    lock.releaseLock();
  }
}

function legacyGetHostState_(hostToken) {
  requireHost_(hostToken);
  return buildHostState_();
}

function legacyGetDisplayState_(displayToken) {
  requireDisplay_(displayToken);
  return buildState_(null, true);
}

function legacySetVotingState_(hostToken, action) {
  requireHost_(hostToken);
  const allowed = ['open', 'close', 'results'];
  if (allowed.indexOf(action) === -1) throw new Error('Неизвестная команда.');

  const db = ensureStore_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const event = readEvent_(db);
    const slide = readSlide_(db, event.activeSlideId);
    if (!acceptsAnswers_(slide.type)) throw new Error('У текстового слайда нет режима голосования.');
    const sheet = db.getSheetByName('Events');
    const eventRow = findEventRow_(sheet);
    const status = action === 'open' ? 'open' : 'closed';
    const showResults = action === 'results';
    sheet.getRange(eventRow, 4).setValue(status);
    sheet.getRange(eventRow, 8).setValue(showResults);
    return buildHostState_(db);
  } finally {
    lock.releaseLock();
  }
}

function buildLinks_() {
  const base = ScriptApp.getService().getUrl();
  return {
    host: base + '?mode=host&key=' + encodeURIComponent(APP.hostToken),
    participant: base + '?mode=join',
    display: base + '?mode=display&key=' + encodeURIComponent(APP.displayToken)
  };
}

function buildState_(db, includeTextResponses) {
  const store = db || ensureStore_();
  const event = readEvent_(store);
  const slide = readSlide_(store, event.activeSlideId);
  const participants = getBodyValues_(store.getSheetByName('Participants'))
    .filter(function(row) { return row[0] === APP.eventId; });
  const responses = getBodyValues_(store.getSheetByName('Responses'))
    .filter(function(row) { return row[0] === APP.eventId && row[1] === slide.id; });
  const counts = {};
  slide.options.forEach(function(option) { counts[option] = 0; });
  responses.forEach(function(row) {
    parseResponseAnswer_(row[3], slide.type).forEach(function(answer) {
      if (Object.prototype.hasOwnProperty.call(counts, answer)) counts[answer] += 1;
    });
  });
  const textResponses = includeTextResponses && slide.type === 'free_text'
    ? responses.map(function(row) {
        return { participantNumber: Number(row[2]), answer: String(row[3] || '') };
      }).sort(function(first, second) { return first.participantNumber - second.participantNumber; })
    : [];
  const wordCloud = includeTextResponses && slide.type === 'word_cloud'
    ? buildWordCloud_(responses)
    : [];

  return {
    eventId: APP.eventId,
    eventTitle: APP.title,
    activeSlideId: slide.id,
    slideId: slide.id,
    type: slide.type,
    title: slide.title,
    question: slide.title,
    content: slide.content,
    options: slide.options,
    status: event.status,
    showResults: event.showResults,
    participantCount: participants.length,
    responseCount: responses.length,
    counts: counts,
    textResponses: textResponses,
    wordCloud: wordCloud
  };
}

function buildHostState_(db) {
  const store = db || ensureStore_();
  const state = buildState_(store, true);
  state.slides = listSlides_(store).map(function(slide) {
    return {
      id: slide.id,
      orderNo: slide.orderNo,
      type: slide.type,
      title: slide.title,
      content: slide.content,
      options: slide.options,
      responseCount: slide.responseCount,
      active: slide.id === state.activeSlideId
    };
  });
  return state;
}

function listSlides_(db) {
  const sheet = db.getSheetByName('Slides');
  const responseRows = getBodyValues_(db.getSheetByName('Responses'));
  return getBodyValues_(sheet)
    .filter(function(row) { return row[0] === APP.eventId; })
    .map(function(row) {
      const slide = parseSlideRow_(row);
      slide.responseCount = responseRows.filter(function(response) {
        return response[0] === APP.eventId && response[1] === slide.id;
      }).length;
      return slide;
    })
    .sort(function(first, second) { return first.orderNo - second.orderNo; });
}

function readSlide_(db, slideId) {
  const id = String(slideId || readEvent_(db).activeSlideId || APP.slideId);
  const row = getBodyValues_(db.getSheetByName('Slides')).find(function(item) {
    return item[0] === APP.eventId && item[1] === id;
  });
  if (!row) throw new Error('Слайд не найден.');
  return parseSlideRow_(row);
}

function parseSlideRow_(row) {
  let config = {};
  try { config = JSON.parse(String(row[5] || '{}')); } catch (_) {}
  const storedType = String(row[3]);
  const type = ['text', 'multiple_choice', 'free_text', 'word_cloud', 'recipe_book', 'book_aftertaste'].indexOf(storedType) !== -1
    ? storedType
    : 'single_choice';
  const choiceSlide = isChoiceSlideType_(type);
  const options = choiceSlide && Array.isArray(config.options)
    ? config.options.map(function(item) { return String(item).trim(); }).filter(Boolean)
    : (choiceSlide ? defaultOptionsForSlideType_(type) : []);
  return {
    id: String(row[1]),
    orderNo: Number(row[2]) || 0,
    type: type,
    title: String(row[4] || (type === 'text' ? 'Текстовый слайд' : APP.question)),
    content: type === 'text' ? String(config.text || '') : '',
    options: choiceSlide && options.length ? options : [],
    responseCount: 0
  };
}

function findSlideRow_(sheet, slideId) {
  const id = String(slideId || APP.slideId);
  const values = getBodyValues_(sheet);
  const index = values.findIndex(function(row) {
    return row[0] === APP.eventId && row[1] === id;
  });
  if (index < 0) throw new Error('Слайд не найден.');
  return index + 2;
}

function normalizeSlideType_(type) {
  const value = String(type || '');
  if (['text', 'single_choice', 'multiple_choice', 'free_text', 'word_cloud', 'recipe_book', 'book_aftertaste'].indexOf(value) === -1) {
    throw new Error('Неизвестный тип слайда.');
  }
  return value;
}

function isChoiceSlideType_(type) {
  return type === 'single_choice' || isMultiChoiceSlideType_(type);
}

function isMultiChoiceSlideType_(type) {
  return type === 'multiple_choice' || type === 'recipe_book' || type === 'book_aftertaste';
}

function acceptsAnswers_(type) {
  return isChoiceSlideType_(type) || type === 'free_text' || type === 'word_cloud';
}

function emptyAnswerForType_(type) {
  return isMultiChoiceSlideType_(type) ? [] : '';
}

function responseAnswerForClient_(stored, type) {
  const values = parseResponseAnswer_(stored, type);
  return isMultiChoiceSlideType_(type) ? values : (values[0] || '');
}

function parseResponseAnswer_(stored, type) {
  if (!isMultiChoiceSlideType_(type)) {
    const value = String(stored || '');
    return value ? [value] : [];
  }
  let values = stored;
  if (!Array.isArray(values)) {
    try { values = JSON.parse(String(stored || '[]')); } catch (_) { values = []; }
  }
  if (!Array.isArray(values)) return [];
  return values.map(function(value) { return String(value); }).filter(Boolean);
}

function normalizeSubmittedAnswer_(answer, slide) {
  if (slide.type === 'word_cloud') {
    const word = normalizeWordCloudAnswer_(answer);
    if (!word) throw new Error('Введите слово или короткую фразу.');
    if (word.length > 40) throw new Error('Сократите ответ до 40 символов.');
    return word;
  }
  if (slide.type === 'free_text') {
    const text = String(answer || '').trim();
    if (!text) throw new Error('Введите ответ.');
    if (text.length > 200) throw new Error('Сократите ответ до 200 символов.');
    return text;
  }
  if (slide.type === 'single_choice') {
    const selected = String(answer || '');
    if (slide.options.indexOf(selected) === -1) throw new Error('Выберите один вариант ответа.');
    return selected;
  }
  const requested = Array.isArray(answer)
    ? answer.map(function(value) { return String(value); })
    : [];
  if (!requested.length) throw new Error('Выберите хотя бы один вариант ответа.');
  const selected = slide.options.filter(function(option) {
    return requested.indexOf(option) !== -1;
  });
  if (!selected.length || requested.some(function(option) { return slide.options.indexOf(option) === -1; })) {
    throw new Error('Выберите варианты из списка.');
  }
  return JSON.stringify(selected);
}

function normalizeWordCloudAnswer_(answer) {
  return String(answer || '').replace(/\s+/g, ' ').trim();
}

function defaultOptionsForSlideType_(type) {
  if (type === 'recipe_book') return RECIPE_BOOK_OPTIONS.slice();
  if (type === 'book_aftertaste') return BOOK_AFTERTASTE_OPTIONS.slice();
  return APP.options.slice();
}

function optionLimitForSlideType_(type) {
  return type === 'recipe_book' || type === 'book_aftertaste' ? 20 : 10;
}

function wordCloudSize_(count, maximum) {
  const safeCount = Math.max(1, Number(count) || 1);
  const safeMaximum = Math.max(1, Number(maximum) || 1);
  if (safeMaximum <= 1) return 34;
  return Math.round(28 + (safeCount - 1) * 36 / (safeMaximum - 1));
}

function buildWordCloud_(responses) {
  const grouped = {};
  responses.forEach(function(row) {
    const word = normalizeWordCloudAnswer_(row[3]);
    if (!word) return;
    const key = word.toLowerCase();
    if (!grouped[key]) grouped[key] = { text: word, count: 0 };
    grouped[key].count += 1;
  });
  const words = Object.keys(grouped).map(function(key) { return grouped[key]; });
  const maximum = words.reduce(function(value, item) { return Math.max(value, item.count); }, 1);
  return words.map(function(item) {
    return { text: item.text, count: item.count, size: wordCloudSize_(item.count, maximum) };
  }).sort(function(first, second) {
    if (second.count !== first.count) return second.count - first.count;
    const firstKey = first.text.toLowerCase();
    const secondKey = second.text.toLowerCase();
    return firstKey < secondKey ? -1 : (firstKey > secondKey ? 1 : 0);
  });
}

function normalizeOptions_(items, type) {
  const options = (Array.isArray(items) ? items : [])
    .map(function(item) { return String(item || '').replace(/\s+/g, ' ').trim(); })
    .filter(Boolean);
  if (options.length < 2) throw new Error('У вопроса должно быть минимум два варианта ответа.');
  const limit = optionLimitForSlideType_(type);
  if (options.length > limit) {
    throw new Error(type === 'recipe_book'
      ? 'Для «Рецепта книги» можно использовать до 20 ингредиентов.'
      : (type === 'book_aftertaste'
        ? 'Для «Послевкусия книги» можно использовать до 20 эмоций.'
        : 'В первой версии можно использовать до 10 вариантов.'));
  }
  if (options.some(function(option) { return option.length > 60; })) {
    throw new Error('Сократите каждый вариант до 60 символов.');
  }
  const normalized = options.map(function(option) { return option.toLowerCase(); });
  if (normalized.some(function(option, index) { return normalized.indexOf(option) !== index; })) {
    throw new Error('Варианты ответа не должны повторяться.');
  }
  return options;
}

function renumberSlides_(db) {
  const sheet = db.getSheetByName('Slides');
  listSlides_(db).forEach(function(slide, index) {
    sheet.getRange(findSlideRow_(sheet, slide.id), 3).setValue(index + 1);
  });
}

function deleteResponsesForSlide_(db, slideId) {
  const sheet = db.getSheetByName('Responses');
  for (let row = sheet.getLastRow(); row >= 2; row -= 1) {
    const values = sheet.getRange(row, 1, 1, 2).getValues()[0];
    if (values[0] === APP.eventId && values[1] === slideId) sheet.deleteRow(row);
  }
}

function participantPayload_(number, token) {
  return {
    participantNumber: number,
    participantToken: token,
    state: buildState_()
  };
}

function readEvent_(db) {
  const sheet = db.getSheetByName('Events');
  const row = sheet.getRange(findEventRow_(sheet), 1, 1, SHEETS.events.length).getValues()[0];
  return {
    status: String(row[3]),
    showResults: String(row[7]).toLowerCase() === 'true' || row[7] === true,
    activeSlideId: String(row[8] || APP.slideId)
  };
}

function findEventRow_(sheet) {
  const values = getBodyValues_(sheet);
  const index = values.findIndex(function(row) { return row[0] === APP.eventId; });
  if (index < 0) throw new Error('Мероприятие не найдено.');
  return index + 2;
}

function findParticipant_(db, token) {
  const value = String(token || '');
  const row = getBodyValues_(db.getSheetByName('Participants')).find(function(item) {
    return item[0] === APP.eventId && item[2] === value;
  });
  return row ? { number: Number(row[1]), token: row[2] } : null;
}

function findResponse_(db, participantNumber, slideId) {
  const id = String(slideId || readEvent_(db).activeSlideId);
  const row = getBodyValues_(db.getSheetByName('Responses')).find(function(item) {
    return item[0] === APP.eventId && item[1] === id && Number(item[2]) === participantNumber;
  });
  return row ? { answer: String(row[3]) } : null;
}

function getBodyValues_(sheet) {
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
}

function ensureStore_() {
  const properties = PropertiesService.getScriptProperties();
  const existingId = properties.getProperty('KP_SPREADSHEET_ID');
  if (existingId) {
    let existing;
    try {
      existing = SpreadsheetApp.openById(existingId);
    } catch (error) { properties.deleteProperty('KP_SPREADSHEET_ID'); }
    if (existing) {
      migrateStore_(existing);
      return existing;
    }
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const repeatedId = properties.getProperty('KP_SPREADSHEET_ID');
    if (repeatedId) {
      const repeated = SpreadsheetApp.openById(repeatedId);
      migrateStore_(repeated);
      return repeated;
    }

    const db = SpreadsheetApp.create('Книжный пульт — данные пилота');
    const events = db.getSheets()[0];
    events.setName('Events');
    const slides = db.insertSheet('Slides');
    const participants = db.insertSheet('Participants');
    const responses = db.insertSheet('Responses');

    writeHeader_(events, SHEETS.events);
    writeHeader_(slides, SHEETS.slides);
    writeHeader_(participants, SHEETS.participants);
    writeHeader_(responses, SHEETS.responses);

    events.appendRow([
      APP.eventId, APP.title, new Date(), 'open', APP.hostToken,
      APP.displayToken, new Date(), false, APP.slideId
    ]);
    slides.appendRow([
      APP.eventId, APP.slideId, 1, 'single_choice', APP.question,
      JSON.stringify({ options: APP.options }), ''
    ]);
    properties.setProperty('KP_SPREADSHEET_ID', db.getId());
    return db;
  } finally {
    lock.releaseLock();
  }
}

function migrateStore_(db) {
  const events = db.getSheetByName('Events');
  const slides = db.getSheetByName('Slides');
  if (!events || !slides) throw new Error('Хранилище Книжного пульта повреждено.');
  if (String(events.getRange(1, 9).getValue()) !== 'active_slide_id') {
    events.getRange(1, 9).setValue('active_slide_id');
  }

  const eventRow = findEventRow_(events);
  const slideIds = getBodyValues_(slides)
    .filter(function(row) { return row[0] === APP.eventId; })
    .map(function(row) { return String(row[1]); });
  if (!slideIds.length) {
    slides.appendRow([
      APP.eventId, APP.slideId, 1, 'single_choice', APP.question,
      JSON.stringify({ options: APP.options }), ''
    ]);
    slideIds.push(APP.slideId);
  }
  const currentActive = String(events.getRange(eventRow, 9).getValue() || '');
  if (slideIds.indexOf(currentActive) === -1) {
    events.getRange(eventRow, 9).setValue(
      slideIds.indexOf(APP.slideId) !== -1 ? APP.slideId : slideIds[0]
    );
  }
}

function writeHeader_(sheet, columns) {
  sheet.getRange(1, 1, 1, columns.length).setValues([columns]);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, columns.length)
    .setFontWeight('bold')
    .setBackground('#efe7db');
  sheet.autoResizeColumns(1, columns.length);
}

function requireHost_(token) {
  if (String(token || '') !== APP.hostToken) throw new Error('Ссылка ведущего недействительна.');
}

function requireDisplay_(token) {
  if (String(token || '') !== APP.displayToken) throw new Error('Ссылка экрана недействительна.');
}

// ===== MVP v0.2: несколько мероприятий и отдельные простые страницы =====
// Новые публичные функции ниже намеренно перекрывают одноимённые функции
// первой версии. Старый код сохранён как безопасная точка миграции данных.

const V2_APP = Object.freeze({
  legacyEventId: 'literary-pies-pilot',
  legacySlideId: 'question-1',
  legacyTitle: 'Литературные пироги — пилот',
  legacyQuestion: 'Какого книжного ингредиента сегодня хочется больше всего?',
  legacyOptions: ['Тайна', 'Приключение', 'Юмор', 'Любовь'],
  get adminToken() { return requireScriptAccessKey_('KP_ADMIN_TOKEN'); },
  get legacyDisplayToken() { return requireScriptAccessKey_('KP_LEGACY_DISPLAY_TOKEN'); }
});

const V2_SHEETS = Object.freeze({
  events: [
    'event_id', 'title', 'event_date', 'description', 'status',
    'admin_token', 'join_token', 'display_token', 'active_slide_id',
    'show_results', 'answers_open', 'created_at', 'updated_at', 'event_mode',
    'quiz_result_view', 'music_enabled', 'music_revision',
    'book_phase', 'active_book_number', 'book_step', 'book_reactions_visible',
    'book_count', 'book_module_progress', 'auto_book_voting', 'book_vote_options'
  ],
  slides: ['event_id', 'slide_id', 'order_no', 'type', 'title', 'content/config', 'image_file_id'],
  participants: [
    'event_id', 'participant_id', 'participant_token', 'joined_at', 'participant_name',
    'device_key', 'device_label', 'last_seen_at'
  ],
  responses: ['event_id', 'slide_id', 'participant_id', 'answer', 'submitted_at', 'updated_at', 'other_answer_json'],
  media: ['media_id', 'event_id', 'slide_id', 'role', 'mime_type', 'part_no', 'data_chunk', 'created_at'],
  bookCards: [
    'event_id', 'book_number', 'participant_id', 'participant_token', 'participant_name',
    'presentation_mode', 'ingredients_json', 'aftertaste', 'read_if', 'avoid_if',
    'one_word', 'book_title', 'book_author', 'status', 'created_at', 'updated_at',
    'as_drink', 'as_weather', 'as_season', 'as_music', 'as_color', 'as_place',
    'module_slide_id', 'extra_answers_json'
  ],
  bookReactions: ['event_id', 'book_number', 'participant_id', 'reaction', 'submitted_at', 'module_slide_id']
});

const V2_SCHEMA_VERSION = '19-other-answer-text';
const V2_SCHEMA_VERSION_PROPERTY = 'KP_SCHEMA_VERSION';
const V2_SUPPORTED_SLIDE_TYPES = Object.freeze([
  'title', 'interstitial', 'full_image', 'single_choice', 'multiple_choice', 'free_text', 'image_choice',
  'visual_blitz', 'quiz_single', 'quiz_multiple', 'quiz_free_text', 'quiz_image_choice',
  'quiz_visual_blitz', 'quiz_results', 'book_card_module'
]);
const V2_DEFAULT_COLORS = Object.freeze({ title: '#372c21', question: '#372c21', answer: '#372c21' });
const V2_DEFAULT_WELCOME_TEXT = 'Добро пожаловать!';
const V2_RUNTIME_LOCK_TIMEOUT_MS = 1500;
const V2_ANSWER_LOCK_TIMEOUT_MS = 4500;
const V2_RUNTIME_BUSY_MESSAGE = 'Данные сейчас обновляются. Повторите действие.';
const V2_LIVE_CACHE_TTL_SECONDS = 21600;
const V2_LIVE_CACHE_PREFIX = 'kp-live-runtime-v1-';
const V2_LIVE_REVISION_PREFIX = 'KP_LIVE_REVISION_V2_';
const V2_RECONNECT_QR_PREFIX = 'KP_RECONNECT_QR_OPEN_V2_';
// A larger chunk keeps an ordinary 15-30 person event in one cache value.
// This matters because every extra chunk adds another CacheService read on
// every phone and on the public screen.
const V2_LIVE_CACHE_CHUNK_LENGTH = 50000;

function withRuntimeLockV2_(operation, timeoutMs) {
  const lock = LockService.getScriptLock();
  const acquired = timeoutMs === undefined
    ? lock.tryLock(V2_RUNTIME_LOCK_TIMEOUT_MS)
    : lock.tryLock(timeoutMs);
  if (!acquired) throw new Error(V2_RUNTIME_BUSY_MESSAGE);
  try {
    return operation();
  } finally {
    lock.releaseLock();
  }
}

// Polling can serve a current runtime snapshot without opening the spreadsheet.
// The usual storage checks still run before the first sheet read.
function lazyRuntimeStoreV2_() {
  let spreadsheet;
  return {
    getSheetByName: function(name) {
      if (!spreadsheet) spreadsheet = ensureStoreV2_();
      return spreadsheet.getSheetByName(name);
    }
  };
}

function liveRuntimeCacheKeyV2_(eventId) {
  return V2_LIVE_CACHE_PREFIX + String(eventId || '');
}

function liveRuntimeRevisionKeyV2_(eventId) {
  return V2_LIVE_REVISION_PREFIX + String(eventId || '');
}

function publishLiveRuntimeRevisionV2_(eventId, revision) {
  try {
    PropertiesService.getScriptProperties().setProperty(
      liveRuntimeRevisionKeyV2_(eventId), String(Number(revision) || Date.now())
    );
  } catch (_) {}
}

function publishedLiveRuntimeRevisionV2_(eventId) {
  try {
    return Number(PropertiesService.getScriptProperties().getProperty(liveRuntimeRevisionKeyV2_(eventId))) || 0;
  } catch (_) { return 0; }
}

function readEventRuntimeSnapshotV2_(db, eventId) {
  const id = String(eventId || '');
  return {
    revision: Date.now(),
    // Live pages need only one event. Reading every column of every historic
    // row made polling progressively slower as completed events accumulated.
    // Scan the narrow event-id column first, then read only matching blocks.
    events: getEventBodyValuesV2_(db.getSheetByName('Events'), id),
    slides: getEventBodyValuesV2_(db.getSheetByName('Slides'), id),
    participants: getEventBodyValuesV2_(db.getSheetByName('Participants'), id),
    responses: getEventBodyValuesV2_(db.getSheetByName('Responses'), id),
    bookCards: getEventBodyValuesV2_(db.getSheetByName('BookCards'), id),
    bookReactions: getEventBodyValuesV2_(db.getSheetByName('BookReactions'), id)
  };
}

function cacheLiveRuntimeSnapshotV2_(snapshot, eventId, bumpRevision) {
  if (!snapshot) return snapshot;
  const previousRevision = Number(snapshot.revision || 0);
  snapshot.revision = bumpRevision === false
    ? (previousRevision || Date.now())
    : Math.max(Date.now(), previousRevision + 1);
  try {
    const cache = CacheService.getScriptCache();
    const baseKey = liveRuntimeCacheKeyV2_(eventId);
    const serialized = JSON.stringify(snapshot);
    if (serialized.length <= V2_LIVE_CACHE_CHUNK_LENGTH) {
      cache.put(baseKey, serialized, V2_LIVE_CACHE_TTL_SECONDS);
    } else {
      const chunks = {};
      const partKeys = [];
      for (let offset = 0, part = 0; offset < serialized.length; offset += V2_LIVE_CACHE_CHUNK_LENGTH, part += 1) {
        const partKey = baseKey + '-p-' + snapshot.revision + '-' + part;
        partKeys.push(partKey);
        chunks[partKey] = serialized.slice(offset, offset + V2_LIVE_CACHE_CHUNK_LENGTH);
      }
      cache.putAll(chunks, V2_LIVE_CACHE_TTL_SECONDS);
      cache.put(baseKey, JSON.stringify({ revision: snapshot.revision, partKeys: partKeys }), V2_LIVE_CACHE_TTL_SECONDS);
    }
  } catch (_) {}
  if (bumpRevision !== false) publishLiveRuntimeRevisionV2_(eventId, snapshot.revision);
  return snapshot;
}

function getLiveRuntimeSnapshotV2_(db, eventId) {
  const id = String(eventId || '');
  try {
    const cache = CacheService.getScriptCache();
    const cached = cache.get(liveRuntimeCacheKeyV2_(id));
    if (cached) {
      let snapshot = JSON.parse(cached);
      if (snapshot && Array.isArray(snapshot.partKeys)) {
        const values = cache.getAll(snapshot.partKeys);
        const complete = snapshot.partKeys.every(function(key) { return typeof values[key] === 'string'; });
        snapshot = complete ? JSON.parse(snapshot.partKeys.map(function(key) { return values[key]; }).join('')) : null;
      }
      if (snapshot && Array.isArray(snapshot.events) && Array.isArray(snapshot.bookCards) && Array.isArray(snapshot.bookReactions) && snapshot.events.some(function(row) {
        return String(row[0]) === id;
      })) return snapshot;
    }
  } catch (_) {}
  return cacheLiveRuntimeSnapshotV2_(readEventRuntimeSnapshotV2_(db, id), id, false);
}

function refreshLiveRuntimeSnapshotV2_(db, eventId) {
  return cacheLiveRuntimeSnapshotV2_(readEventRuntimeSnapshotV2_(db, eventId), eventId, true);
}

function refreshLiveRuntimeSnapshotIfChangedV2_(db, eventId, snapshot) {
  const current = snapshot || getLiveRuntimeSnapshotV2_(db, eventId);
  const publishedRevision = publishedLiveRuntimeRevisionV2_(eventId);
  return publishedRevision > Number(current.revision || 0)
    ? refreshLiveRuntimeSnapshotV2_(db, eventId)
    : current;
}

function refreshLiveAudienceSnapshotV2_(db, eventId, snapshot, includeBookData, publishSnapshot) {
  const id = String(eventId || '');
  const fresh = snapshot || getLiveRuntimeSnapshotV2_(db, id);
  fresh.participants = getEventBodyValuesV2_(db.getSheetByName('Participants'), id);
  fresh.responses = getEventBodyValuesV2_(db.getSheetByName('Responses'), id);
  if (includeBookData) {
    fresh.bookCards = getEventBodyValuesV2_(db.getSheetByName('BookCards'), id);
    fresh.bookReactions = getEventBodyValuesV2_(db.getSheetByName('BookReactions'), id);
  }
  // Reading fresher counters does not change the slide revision. A poll can
  // read those counters while a presenter command is updating the slide.
  if (publishSnapshot === false) return fresh;
  return cacheLiveRuntimeSnapshotV2_(fresh, id, true);
}

function removeLiveRuntimeSnapshotV2_(eventId) {
  try { CacheService.getScriptCache().remove(liveRuntimeCacheKeyV2_(eventId)); }
  catch (_) {}
  try { PropertiesService.getScriptProperties().deleteProperty(liveRuntimeRevisionKeyV2_(eventId)); }
  catch (_) {}
}

function doGet(e) {
  const params = (e && e.parameter) || {};
  const requestedMode = String(params.mode || '').toLowerCase();
  const key = String(params.key || '');
  let mode = 'landing';
  if (requestedMode === 'host' && key === V2_APP.adminToken) mode = 'host';
  if (requestedMode === 'join') mode = 'join';
  if (requestedMode === 'display') mode = 'display';
  const template = HtmlService.createTemplateFromFile('Index');
  // Сохраняем совместимость с исторической строкой шаблона; V2 строит QR динамически.
  template.qrSvg = '';
  template.clientConfig = JSON.stringify({
    mode: mode,
    key: key,
    token: String(params.token || ''),
    eventId: String(params.event || ''),
    page: String(params.page || ''),
    slideId: String(params.slide || '')
  }).replace(/</g, '\\u003c');
  return template.evaluate().setTitle('Книжный пульт')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function bootstrap(client) {
  const request = client || {};
  const mode = String(request.mode || '');
  const eventId = String(request.eventId || '');
  const db = ensureStoreV2_();
  if (mode === 'host') {
    requireAdminV2_(request.key);
    if (!eventId) return { mode: 'events', events: listEventSummariesV2_(db), links: adminLinksV2_() };
    const event = requireAdminEventV2_(db, eventId);
    const page = String(request.page || '');
    if (page === 'run') {
      if (event.status !== 'running') throw new Error('Мероприятие сейчас не проводится.');
      return { mode: 'conduct', state: buildConductStateV2_(db, event.id), links: buildLinksV2_(event) };
    }
    if (page === 'slide') {
      if (event.status === 'running') throw new Error('Во время проведения редактирование слайдов заблокировано.');
      const slides = listSlidesV2_(db, event.id);
      const slideId = String(request.slideId || '');
      const isNew = !slideId || slideId === 'new';
      return {
        mode: 'slide_editor',
        event: eventForAdminV2_(db, event),
        slide: isNew ? newSlideDraftV2_(slides, event.mode) : readSlideV2_(db, event.id, slideId),
        slides: slides.map(slideForAdminV2_),
        isNew: isNew,
        links: buildLinksV2_(event)
      };
    }
    return {
      mode: 'event_editor',
      event: eventForAdminV2_(db, event),
      slides: listSlidesV2_(db, event.id).map(slideForAdminV2_),
      links: buildLinksV2_(event)
    };
  }
  if (mode === 'join') {
    const event = readEventV2_(db, eventId);
    requireJoinV2_(event, request.token);
    return event.status === 'running'
      ? { mode: 'join', eventId: event.id, eventTitle: event.title, eventMode: event.mode }
      : { mode: 'ended', eventTitle: event.title };
  }
  if (mode === 'display') {
    const event = readEventV2_(db, eventId);
    requireDisplayV2_(event, request.key);
    const state = event.status === 'running'
      ? buildPresentationStateV2_(db, event.id, true)
      : buildDisplayWaitingStateV2_(event);
    state.reconnectQrVisible = isReconnectQrVisibleV2_(event);
    const result = {
      mode: 'display',
      state: state,
      links: buildLinksV2_(event)
    };
    // For every public title screen return the small background with the first
    // response. This avoids a second cold Apps Script call before anything can
    // be painted, including ordinary poll and quiz events.
    if (event.status === 'running' &&
        (state.type === 'title' || state.type === 'book_card_module') && state.slideId) {
      // The title must paint immediately. Audio can be up to 10 MiB and is
      // intentionally excluded from this first response; the display requests
      // it in parallel after the lightweight background is already visible.
      result.initialMedia = buildSlideMediaResponseV2_(db, event, state.slideId, 'display', '', '', true);
    }
    return result;
  }
  return { mode: 'landing' };
}

function getAdminHomeState(adminToken) {
  requireAdminV2_(adminToken);
  return { events: listEventSummariesV2_(ensureStoreV2_()), links: adminLinksV2_() };
}

function createEvent(adminToken, draft) {
  requireAdminV2_(adminToken);
  const payload = normalizeEventDraftV2_(draft);
  const db = ensureStoreV2_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const now = new Date();
    const eventId = 'event-' + compactUuidV2_();
    db.getSheetByName('Events').appendRow([
      eventId, payload.title, payload.date, payload.description, 'draft',
      V2_APP.adminToken, randomTokenV2_('kp-join'), randomTokenV2_('kp-display'), '',
      false, false, now, now, payload.mode, 'all', false, 0,
      'collecting', '', 0, false, payload.bookCount, '', payload.mode === 'poll' && payload.autoBookVoting, ''
    ]);
    const titleSlideId = 'slide-' + compactUuidV2_();
    db.getSheetByName('Slides').appendRow([
      eventId, titleSlideId, 1, 'title', payload.title,
      JSON.stringify({
        applyBackgroundAll: false, backgroundFileId: '', backgroundDisabled: false,
        audioFileId: '', audioMode: 'title', welcomeText: V2_DEFAULT_WELCOME_TEXT,
        titleColor: V2_DEFAULT_COLORS.title, questionColor: V2_DEFAULT_COLORS.question,
        answerColor: V2_DEFAULT_COLORS.answer
      }), ''
    ]);
    if (payload.mode === 'quiz') {
      db.getSheetByName('Slides').appendRow([
        eventId, 'slide-' + compactUuidV2_(), 2, 'quiz_results', 'Итоги викторины',
        JSON.stringify({
          titleColor: V2_DEFAULT_COLORS.title, questionColor: V2_DEFAULT_COLORS.question,
          answerColor: V2_DEFAULT_COLORS.answer, backgroundDisabled: false, audioFileId: ''
        }), ''
      ]);
    }
    const event = readEventV2_(db, eventId);
    return { event: eventForAdminV2_(db, event), links: buildLinksV2_(event) };
  } finally { lock.releaseLock(); }
}

function saveEvent(adminToken, eventId, draft) {
  requireAdminV2_(adminToken);
  const payload = normalizeEventDraftV2_(draft);
  const db = ensureStoreV2_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const event = requireAdminEventV2_(db, eventId);
    requireEditableEventV2_(event);
    const bookCountChanged = payload.bookCount !== event.bookCount;
    if (bookCountChanged) {
      const hasResponses = getBodyValuesV2_(db.getSheetByName('Responses')).some(function(row) { return String(row[0]) === String(event.id); });
      const hasBookParticipation = getBodyValuesV2_(db.getSheetByName('BookCards')).some(function(row) { return String(row[0]) === String(event.id); });
      if (hasResponses || hasBookParticipation) {
        throw new Error('Количество книг можно менять только до начала заполнения. Сначала очистите результаты мероприятия.');
      }
    }
    const sheet = db.getSheetByName('Events');
    const row = findEventRowV2_(sheet, event.id);
    sheet.getRange(row, 2, 1, 3).setValues([[payload.title, payload.date, payload.description]]);
    sheet.getRange(row, 13).setValue(new Date());
    sheet.getRange(row, 22).setValue(payload.bookCount);
    if (event.mode === 'poll' && draft && Object.prototype.hasOwnProperty.call(draft, 'autoBookVoting')) {
      sheet.getRange(row, 24).setValue(payload.autoBookVoting);
    }
    if (bookCountChanged) updateBoundBookNumberSlidesV2_(db, event.id, payload.bookCount);
    const titleSlide = listSlidesV2_(db, event.id).find(function(slide) { return slide.type === 'title'; });
    if (titleSlide) {
      db.getSheetByName('Slides').getRange(findSlideRowV2_(db.getSheetByName('Slides'), event.id, titleSlide.id), 5)
        .setValue(payload.title);
    }
    return eventForAdminV2_(db, readEventV2_(db, event.id));
  } finally { lock.releaseLock(); }
}

function updateBoundBookNumberSlidesV2_(db, eventId, bookCount) {
  const sheet = db.getSheetByName('Slides');
  const options = bookNumberOptionsV2_(bookCount);
  const rows = getBodyValuesV2_(sheet);
  rows.forEach(function(row, index) {
    if (String(row[0]) !== String(eventId)) return;
    const type = normalizeSlideTypeV2_(row[3]);
    if (['single_choice', 'multiple_choice'].indexOf(type) === -1) return;
    let config = {};
    try { config = JSON.parse(String(row[5] || '{}')); } catch (_) {}
    if (!asBooleanV2_(config.useEventBookCount)) return;
    config.options = options.slice();
    sheet.getRange(index + 2, 6).setValue(JSON.stringify(config));
  });
}

function migrateBoundBookNumberSlidesV2_(eventsSheet, slidesSheet) {
  const eventCounts = {};
  getBodyValuesV2_(eventsSheet).forEach(function(row) {
    eventCounts[String(row[0] || '')] = normalizeEventBookCountV2_(row[21]);
  });
  const legacyOptions = bookNumberOptionsV2_(V2_BOOK_MAX_NUMBER);
  getBodyValuesV2_(slidesSheet).forEach(function(row, index) {
    const type = normalizeStoredSlideTypeV2_(row[3]);
    if (['single_choice', 'multiple_choice'].indexOf(type) === -1) return;
    let config = {};
    try { config = JSON.parse(String(row[5] || '{}')); } catch (_) {}
    const storedOptions = Array.isArray(config.options) ? config.options.map(String) : [];
    const legacyNumberSlide = storedOptions.length === legacyOptions.length &&
      storedOptions.every(function(option, optionIndex) { return option === legacyOptions[optionIndex]; });
    if (!asBooleanV2_(config.useEventBookCount) && !legacyNumberSlide) return;
    config.useEventBookCount = true;
    config.options = bookNumberOptionsV2_(eventCounts[String(row[0] || '')]);
    slidesSheet.getRange(index + 2, 6).setValue(JSON.stringify(config));
  });
}

function deleteEvent(adminToken, eventId) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const event = requireAdminEventV2_(db, eventId);
    if (event.status === 'running') throw new Error('Сначала завершите мероприятие.');
    listSlidesV2_(db, event.id).forEach(function(slide) { trashSlideMediaV2_(db, slide); });
    deleteRowsByEventV2_(db.getSheetByName('Responses'), event.id);
    deleteRowsByEventV2_(db.getSheetByName('Participants'), event.id);
    deleteRowsByEventV2_(db.getSheetByName('BookCards'), event.id);
    deleteRowsByEventV2_(db.getSheetByName('BookReactions'), event.id);
    clearReconnectQrV2_(event.id);
    deleteRowsByEventV2_(db.getSheetByName('Media'), event.id, 2);
    deleteRowsByEventV2_(db.getSheetByName('Slides'), event.id);
    db.getSheetByName('Events').deleteRow(findEventRowV2_(db.getSheetByName('Events'), event.id));
    return { events: listEventSummariesV2_(db) };
  } finally { lock.releaseLock(); }
}

function getAdminEventState(adminToken, eventId) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  const event = requireAdminEventV2_(db, eventId);
  return {
    event: eventForAdminV2_(db, event),
    slides: listSlidesV2_(db, event.id).map(slideForAdminV2_),
    links: buildLinksV2_(event)
  };
}

function createSlide(adminToken, eventId, draft) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const event = requireAdminEventV2_(db, eventId);
    requireEditableEventV2_(event);
    const slides = listSlidesV2_(db, event.id);
    const prepared = normalizeSlideDraftV2_(draft, null, [], event);
    requireSlideAllowedForEventV2_(event, prepared.type, false);
    if (prepared.type === 'title' && slides.some(function(slide) { return slide.type === 'title'; })) {
      throw new Error('В мероприятии уже есть титульный слайд.');
    }
    const slideId = 'slide-' + compactUuidV2_();
    const media = storeSlideMediaV2_(db, event.id, slideId, draft || {}, null);
    const config = Object.assign({}, prepared.config, media.config);
    db.getSheetByName('Slides').appendRow([
      event.id, slideId, slides.length + 1, prepared.type, prepared.title,
      JSON.stringify(config), media.photoFileId
    ]);
    if (draft && draft.applyColorsAll) applySlideColorsToAllV2_(db, event.id, prepared.config);
    const requestedPosition = prepared.type === 'title' ? '' : String((draft && draft.positionAfterId) || '__end__');
    reorderSlideAfterV2_(db, event.id, slideId, requestedPosition);
    if (prepared.type === 'title') {
      db.getSheetByName('Events').getRange(findEventRowV2_(db.getSheetByName('Events'), event.id), 2).setValue(prepared.title);
    }
    touchEventV2_(db, event.id);
    return { slideId: slideId, slides: listSlidesV2_(db, event.id).map(slideForAdminV2_) };
  } finally { lock.releaseLock(); }
}

function saveSlide(adminToken, eventId, draft) {
  requireAdminV2_(adminToken);
  const payload = draft || {};
  const slideId = String(payload.id || '');
  const db = ensureStoreV2_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const event = requireAdminEventV2_(db, eventId);
    requireEditableEventV2_(event);
    const previous = readSlideV2_(db, event.id, slideId);
    const responseRows = responsesForSlideV2_(db, event.id, slideId);
    const prepared = normalizeSlideDraftV2_(payload, previous, responseRows, event);
    if (previous.type === 'quiz_results' && prepared.type !== 'quiz_results') {
      throw new Error('Итоговый экран викторины изменять нельзя.');
    }
    requireSlideAllowedForEventV2_(event, prepared.type,
      previous.type === 'quiz_results' || (event.mode === 'book_card' && previous.type === 'title'));
    if (prepared.type === 'title' && listSlidesV2_(db, event.id).some(function(slide) {
      return slide.type === 'title' && slide.id !== slideId;
    })) throw new Error('В мероприятии уже есть титульный слайд.');
    const bookQuestionSlide = previous.type === 'book_card_module' ||
      (event.mode === 'book_card' && previous.type === 'title');
    if (bookQuestionSlide && !sameBookQuestionsV2_(previous.bookQuestions, prepared.config.bookQuestions)) {
      const hasSubmittedCards = getBodyValuesV2_(db.getSheetByName('BookCards')).some(function(row) {
        if (String(row[0]) !== String(event.id) || !bookCardIsFilledV2_(row)) return false;
        const storedModule = String(row[22] || '');
        return storedModule === String(previous.id) || (event.mode === 'book_card' && !storedModule);
      });
      if (hasSubmittedCards) {
        throw new Error('Состав вопросов нельзя менять после отправки первой визитки. Сначала очистите результаты мероприятия.');
      }
    }
    const media = storeSlideMediaV2_(db, event.id, slideId, payload, previous);
    const config = Object.assign({}, prepared.config, media.config);
    const sheet = db.getSheetByName('Slides');
    sheet.getRange(findSlideRowV2_(sheet, event.id, slideId), 4, 1, 4)
      .setValues([[prepared.type, prepared.title, JSON.stringify(config), media.photoFileId]]);
    if (payload.applyColorsAll) applySlideColorsToAllV2_(db, event.id, prepared.config);
    reorderSlideAfterV2_(db, event.id, slideId, prepared.type === 'title' ? '' : String(payload.positionAfterId || ''));
    if (prepared.type === 'title') {
      db.getSheetByName('Events').getRange(findEventRowV2_(db.getSheetByName('Events'), event.id), 2).setValue(prepared.title);
    }
    touchEventV2_(db, event.id);
    return {
      event: eventForAdminV2_(db, readEventV2_(db, event.id)),
      slide: slideForAdminV2_(readSlideV2_(db, event.id, slideId)),
      slides: listSlidesV2_(db, event.id).map(slideForAdminV2_)
    };
  } finally { lock.releaseLock(); }
}

function deleteSlide(adminToken, eventId, slideId) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const event = requireAdminEventV2_(db, eventId);
    requireEditableEventV2_(event);
    const id = String(slideId || '');
    const removedSlide = readSlideV2_(db, event.id, id);
    if (removedSlide.type === 'quiz_results') throw new Error('Итоговый экран викторины удалять нельзя.');
    if (removedSlide.type === 'book_card_module') {
      deleteRowsByModuleSlideV2_(db.getSheetByName('BookCards'), event.id, id, 23);
      deleteRowsByModuleSlideV2_(db.getSheetByName('BookReactions'), event.id, id, 6);
    }
    trashSlideMediaV2_(db, removedSlide);
    const sheet = db.getSheetByName('Slides');
    sheet.deleteRow(findSlideRowV2_(sheet, event.id, id));
    deleteResponsesForSlideV2_(db, event.id, id);
    renumberSlidesV2_(db, event.id);
    const remaining = listSlidesV2_(db, event.id);
    if (event.activeSlideId === id) setEventRuntimeV2_(db, event.id, { activeSlideId: remaining.length ? remaining[0].id : '' });
    touchEventV2_(db, event.id);
    return { event: eventForAdminV2_(db, readEventV2_(db, event.id)), slides: remaining.map(slideForAdminV2_) };
  } finally { lock.releaseLock(); }
}

function deleteRowsByModuleSlideV2_(sheet, eventId, slideId, moduleColumn) {
  for (let row = sheet.getLastRow(); row >= 2; row -= 1) {
    const values = sheet.getRange(row, 1, 1, Math.max(moduleColumn, 1)).getValues()[0];
    if (String(values[0]) === String(eventId) && String(values[moduleColumn - 1] || '') === String(slideId)) sheet.deleteRow(row);
  }
}

function moveSlide(adminToken, eventId, slideId, direction) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const event = requireAdminEventV2_(db, eventId);
    requireEditableEventV2_(event);
    const slides = listSlidesV2_(db, event.id);
    const index = slides.findIndex(function(slide) { return slide.id === String(slideId || ''); });
    if (index < 0) throw new Error('Слайд не найден.');
    if (slides[index].type === 'title' || slides[index].type === 'quiz_results') return { slides: slides.map(slideForAdminV2_) };
    const otherIndex = index + (Number(direction) < 0 ? -1 : 1);
    if (otherIndex >= 0 && slides[otherIndex] && slides[otherIndex].type === 'title') {
      return { slides: slides.map(slideForAdminV2_) };
    }
    if (otherIndex >= 0 && otherIndex < slides.length && slides[otherIndex].type !== 'quiz_results') {
      const sheet = db.getSheetByName('Slides');
      sheet.getRange(findSlideRowV2_(sheet, event.id, slides[index].id), 3).setValue(slides[otherIndex].orderNo);
      sheet.getRange(findSlideRowV2_(sheet, event.id, slides[otherIndex].id), 3).setValue(slides[index].orderNo);
      touchEventV2_(db, event.id);
    }
    return { slides: listSlidesV2_(db, event.id).map(slideForAdminV2_) };
  } finally { lock.releaseLock(); }
}

function startEvent(adminToken, eventId) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  let runningEvent;
  withRuntimeLockV2_(function() {
    const event = requireAdminEventV2_(db, eventId);
    if (event.status === 'running') {
      runningEvent = event;
      return;
    }
    const slides = listSlidesV2_(db, event.id);
    if (!slides.length) throw new Error('Сначала добавьте хотя бы один слайд.');
    if (event.mode === 'quiz' && !slides.some(function(slide) { return isQuizQuestionV2_(slide.type); })) {
      throw new Error('Добавьте хотя бы один вопрос викторины.');
    }
    // Новый запуск всегда начинается с чистой нумерацией и без старых ответов.
    clearReconnectQrV2_(event.id);
    deleteRowsByEventV2_(db.getSheetByName('Participants'), event.id);
    deleteRowsByEventV2_(db.getSheetByName('Responses'), event.id);
    deleteRowsByEventV2_(db.getSheetByName('BookCards'), event.id);
    deleteRowsByEventV2_(db.getSheetByName('BookReactions'), event.id);
    const changes = {
      status: 'running', activeSlideId: slides[0].id,
      showResults: false, answersOpen: true, quizResultView: 'all',
      musicEnabled: false, musicRevision: Number(event.musicRevision || 0) + 1,
      bookPhase: 'collecting', activeBookNumber: '', bookStep: 0,
      bookReactionsVisible: false, bookModuleProgress: '', bookVoteOptions: '',
      updatedAt: new Date()
    };
    prepareAutomaticBookVoteV2_({ bookCards: [] }, Object.assign({}, event, { bookVoteOptions: {} }), slides, slides[0], changes);
    setEventRuntimeV2_(db, event.id, changes);
    removeLiveRuntimeSnapshotV2_(event.id);
    runningEvent = readEventV2_(db, event.id);
  });
  const snapshot = refreshLiveRuntimeSnapshotV2_(db, runningEvent.id);
  runningEvent = readEventFromSnapshotV2_(snapshot, runningEvent.id);
  return { state: buildConductStateV2_(db, runningEvent.id, snapshot), links: buildLinksV2_(runningEvent) };
}

function finishEvent(adminToken, eventId) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  withRuntimeLockV2_(function() {
    const event = requireAdminEventV2_(db, eventId);
    if (event.status === 'completed') return;
    requireRunningEventV2_(event);
    setEventRuntimeV2_(db, event.id, {
      status: 'completed', showResults: false,
      answersOpen: false, musicEnabled: false,
      musicRevision: Number(event.musicRevision || 0) + 1, updatedAt: new Date()
    });
    clearReconnectQrV2_(event.id);
    // Keep the completed meeting's participants and answers for analysis.
    // A new run still starts clean: startEvent removes the old live data.
    removeLiveRuntimeSnapshotV2_(event.id);
  });
  refreshLiveRuntimeSnapshotV2_(db, eventId);
  return {
    event: eventForAdminV2_(db, readEventV2_(db, eventId)),
    slides: listSlidesV2_(db, eventId).map(slideForAdminV2_)
  };
}

function resetEventResults(adminToken, eventId) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const event = requireAdminEventV2_(db, eventId);
    if (event.status === 'running') throw new Error('Сначала завершите мероприятие.');

    deleteRowsByEventV2_(db.getSheetByName('Participants'), event.id);
    deleteRowsByEventV2_(db.getSheetByName('Responses'), event.id);
    deleteRowsByEventV2_(db.getSheetByName('BookCards'), event.id);
    deleteRowsByEventV2_(db.getSheetByName('BookReactions'), event.id);

    const slides = listSlidesV2_(db, event.id);
    setEventRuntimeV2_(db, event.id, {
      status: 'draft',
      activeSlideId: slides.length ? slides[0].id : '',
      showResults: false,
      answersOpen: true,
      quizResultView: 'all',
      musicEnabled: false,
      musicRevision: Number(event.musicRevision || 0) + 1,
      bookPhase: 'collecting',
      activeBookNumber: '',
      bookStep: 0,
      bookReactionsVisible: false,
      bookModuleProgress: '',
      bookVoteOptions: '',
      updatedAt: new Date()
    });
    removeLiveRuntimeSnapshotV2_(event.id);

    const updated = readEventV2_(db, event.id);
    return {
      event: eventForAdminV2_(db, updated),
      slides: listSlidesV2_(db, event.id).map(slideForAdminV2_),
      links: buildLinksV2_(updated)
    };
  } finally {
    lock.releaseLock();
  }
}

function getConductState(adminToken, eventId, forceAuthoritative) {
  requireAdminV2_(adminToken);
  const db = lazyRuntimeStoreV2_();
  const id = String(eventId || '');
  const snapshot = refreshLiveRuntimeSnapshotIfChangedV2_(db, id, getLiveRuntimeSnapshotV2_(db, id));
  const event = readEventFromSnapshotV2_(snapshot, id);
  if (event.adminToken !== V2_APP.adminToken) throw new Error('Нет доступа к мероприятию.');
  requireRunningEventV2_(event);
  // The display and the administrator can be served by different Apps Script
  // instances. ScriptCache is fast, but a just-joined participant may be
  // visible on one instance a few seconds before another. The administrator is
  // the single reader that needs authoritative counters, so refresh only the
  // two small live sheets here instead of forcing every phone to bypass cache.
  const current = forceAuthoritative
    ? refreshLiveAudienceSnapshotV2_(db, id, snapshot, false, false)
    : snapshot;
  return { state: buildConductStateV2_(db, event.id, current), links: buildLinksV2_(event) };
}

// Для экрана администратора книжной визитки берём два быстро меняющихся
// списка прямо из таблиц. CacheService может на разных устройствах короткое
// время отдавать разные копии кэша: доска уже видит новую визитку, а ведущий —
// ещё нет. Прямое чтение только Participants и BookCards устраняет рассинхрон,
// не затрагивая быстрый опрос телефонов и смарт-доски.
function getBookAdminLiveState(adminToken, eventId, forceAuthoritative) {
  requireAdminV2_(adminToken);
  const db = lazyRuntimeStoreV2_();
  const id = String(eventId || '');
  const snapshot = refreshLiveRuntimeSnapshotIfChangedV2_(db, id, getLiveRuntimeSnapshotV2_(db, id));
  const event = readEventFromSnapshotV2_(snapshot, id);
  if (event.adminToken !== V2_APP.adminToken) throw new Error('Нет доступа к мероприятию.');
  requireRunningEventV2_(event);
  const current = forceAuthoritative && bookFlowContextV2_(snapshot, event)
    ? refreshLiveAudienceSnapshotV2_(db, id, snapshot, true, false)
    : snapshot;
  return { state: buildConductStateV2_(db, event.id, current), links: buildLinksV2_(event) };
}

function activateSlide(adminToken, eventId, slideId, fromBookModule) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = refreshLiveRuntimeSnapshotIfChangedV2_(db, eventId);
    const eventRowIndex = snapshot.events.findIndex(function(row) { return String(row[0]) === String(eventId || ''); });
    if (eventRowIndex < 0) throw new Error('Мероприятие не найдено.');
    const event = parseEventRowV2_(snapshot.events[eventRowIndex]);
    if (event.adminToken !== V2_APP.adminToken) throw new Error('Нет доступа к мероприятию.');
    requireRunningEventV2_(event);
    const slides = listSlidesFromSnapshotV2_(snapshot, event.id);
    const slide = slides.find(function(item) { return item.id === String(slideId || ''); });
    if (!slide) throw new Error('Слайд не найден.');
    const currentSlide = slides.find(function(item) { return item.id === event.activeSlideId; });
    // Команда перехода может быть повторно отправлена браузером после временной
    // задержки связи. Если первый вызов уже открыл нужный слайд, повторный
    // вызов должен быть полностью безопасным: не закрывать ответы, не скрывать
    // результаты и не сбрасывать состояние книжного модуля.
    if (currentSlide && currentSlide.id === slide.id) {
      return buildConductStateV2_(db, event.id, snapshot);
    }
    if (fromBookModule) {
      if (!currentSlide || currentSlide.type !== 'book_card_module' ||
          bookViewKeyV2_(event, currentSlide.id) !== fromBookModule.viewKey) {
        return buildConductStateV2_(db, event.id, snapshot);
      }
      const pending = unfinishedBookNumbersV2_(snapshot, event, currentSlide.id);
      if (JSON.stringify(pending) !== JSON.stringify(fromBookModule.pendingBookNumbers)) {
        throw new Error('Список незавершённых книг изменился. Проверьте его и снова нажмите «Продолжить мероприятие».');
      }
    }
    const changes = Object.assign({
      activeSlideId: slide.id, showResults: false,
      answersOpen: acceptsAnswersV2_(slide.type) && (!currentSlide || slide.orderNo > currentSlide.orderNo),
      updatedAt: new Date()
    }, prepareBookModuleNavigationV2_(db, snapshot, event, currentSlide, slide));
    prepareAutomaticBookVoteV2_(snapshot, event, slides, slide, changes);
    setEventRuntimeV2_(db, event.id, changes, eventRowIndex + 2);
    applyEventRuntimeToSnapshotV2_(snapshot, eventRowIndex, changes);
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    return buildConductStateV2_(db, event.id, snapshot);
  });
}

function prepareBookModuleNavigationV2_(db, snapshot, event, fromSlide, toSlide) {
  const initial = { bookPhase: 'collecting', activeBookNumber: '', bookStep: 0, bookReactionsVisible: false };
  const leaving = fromSlide && fromSlide.type === 'book_card_module' && event.bookPhase !== 'collecting';
  const entering = toSlide.type === 'book_card_module';
  if (!leaving && !entering) return initial;

  let saved = {};
  if (event.bookModuleProgress) {
    try { saved = JSON.parse(event.bookModuleProgress) || {}; } catch (_) {}
  }
  if (leaving && event.bookPhase === 'revealed') {
    returnRevealedBookToQueueV2_(db, snapshot, event, fromSlide.id, event.activeBookNumber);
    delete saved[fromSlide.id];
  } else if (leaving) {
    saved[fromSlide.id] = {
      bookPhase: event.bookPhase, activeBookNumber: event.activeBookNumber,
      bookStep: event.bookStep, bookReactionsVisible: event.bookReactionsVisible
    };
  }
  const resume = entering ? saved[toSlide.id] : null;
  if (resume) delete saved[toSlide.id];
  if (!leaving && !resume) return initial;
  // Recover visits already saved in the revealed phase by an earlier release.
  if (resume && resume.bookPhase === 'revealed') {
    returnRevealedBookToQueueV2_(db, snapshot, event, toSlide.id, resume.activeBookNumber);
  } else if (resume) {
    Object.assign(initial, resume);
  }
  return Object.assign(initial, { bookModuleProgress: Object.keys(saved).length ? JSON.stringify(saved) : '' });
}

function returnRevealedBookToQueueV2_(db, snapshot, event, moduleId, bookNumber) {
  const index = snapshot.bookCards.findIndex(function(row) {
    return bookCardRowMatchesModuleV2_(row, event, moduleId) &&
      Number(row[1]) === Number(bookNumber) && row[13] === 'presenting';
  });
  if (index >= 0) updateBookCardStatusV2_(db, snapshot, index, 'submitted', moduleId);
}

function applyEventRuntimeToSnapshotV2_(snapshot, eventRowIndex, changes) {
  const row = snapshot.events[eventRowIndex];
  if (!row) return;
  if (Object.prototype.hasOwnProperty.call(changes, 'status')) row[4] = changes.status;
  if (Object.prototype.hasOwnProperty.call(changes, 'activeSlideId')) row[8] = changes.activeSlideId;
  if (Object.prototype.hasOwnProperty.call(changes, 'showResults')) row[9] = Boolean(changes.showResults);
  if (Object.prototype.hasOwnProperty.call(changes, 'answersOpen')) row[10] = Boolean(changes.answersOpen);
  if (Object.prototype.hasOwnProperty.call(changes, 'updatedAt')) row[12] = changes.updatedAt;
  if (Object.prototype.hasOwnProperty.call(changes, 'quizResultView')) row[14] = normalizeQuizResultViewV2_(changes.quizResultView);
  if (Object.prototype.hasOwnProperty.call(changes, 'musicEnabled')) row[15] = Boolean(changes.musicEnabled);
  if (Object.prototype.hasOwnProperty.call(changes, 'musicRevision')) row[16] = Number(changes.musicRevision || 0);
  if (Object.prototype.hasOwnProperty.call(changes, 'bookPhase')) row[17] = normalizeBookPhaseV2_(changes.bookPhase);
  if (Object.prototype.hasOwnProperty.call(changes, 'activeBookNumber')) row[18] = changes.activeBookNumber === '' ? '' : Number(changes.activeBookNumber || 0);
  if (Object.prototype.hasOwnProperty.call(changes, 'bookStep')) row[19] = Math.max(0, Number(changes.bookStep || 0));
  if (Object.prototype.hasOwnProperty.call(changes, 'bookReactionsVisible')) row[20] = Boolean(changes.bookReactionsVisible);
  if (Object.prototype.hasOwnProperty.call(changes, 'bookModuleProgress')) row[22] = changes.bookModuleProgress;
  if (Object.prototype.hasOwnProperty.call(changes, 'bookVoteOptions')) row[24] = changes.bookVoteOptions;
}

function setMusicState(adminToken, eventId, enabled) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = getLiveRuntimeSnapshotV2_(db, eventId);
    const eventRowIndex = snapshot.events.findIndex(function(row) { return String(row[0]) === String(eventId || ''); });
    if (eventRowIndex < 0) throw new Error('Мероприятие не найдено.');
    const event = parseEventRowV2_(snapshot.events[eventRowIndex]);
    requireRunningEventV2_(event);
    const state = buildPresentationStateFromSnapshotV2_(snapshot, event.id, true);
    const turnOn = Boolean(enabled);
    if (turnOn && !state.audioAvailable) throw new Error('Для текущего слайда музыка не добавлена.');
    if (turnOn && !isDisplayAudioReadyV2_(event.id)) {
      throw new Error('Сначала нажмите «Подготовить звук» на экране смарт-доски.');
    }
    const changes = {
      musicEnabled: turnOn,
      musicRevision: Number(event.musicRevision || 0) + 1,
      updatedAt: new Date()
    };
    setEventRuntimeV2_(db, event.id, changes, eventRowIndex + 2);
    applyEventRuntimeToSnapshotV2_(snapshot, eventRowIndex, changes);
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    if (turnOn) clearDisplayAudioErrorV2_(event.id);
    return buildConductStateV2_(db, event.id, snapshot);
  });
}

function setQuizResultView(adminToken, eventId, view) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = getLiveRuntimeSnapshotV2_(db, eventId);
    const eventRowIndex = snapshot.events.findIndex(function(row) { return String(row[0]) === String(eventId || ''); });
    if (eventRowIndex < 0) throw new Error('Мероприятие не найдено.');
    const event = parseEventRowV2_(snapshot.events[eventRowIndex]);
    if (event.adminToken !== V2_APP.adminToken) throw new Error('Нет доступа к мероприятию.');
    requireRunningEventV2_(event);
    const slides = listSlidesFromSnapshotV2_(snapshot, event.id);
    const activeIndex = slides.findIndex(function(slide) { return slide.id === event.activeSlideId; });
    const activeSlide = activeIndex >= 0 ? slides[activeIndex] : null;
    const followingSlide = activeIndex >= 0 ? slides[activeIndex + 1] : null;
    const canChooseResultView = Boolean(activeSlide && (
      activeSlide.type === 'quiz_results' || (followingSlide && followingSlide.type === 'quiz_results')
    ));
    if (!canChooseResultView) throw new Error('Выбор доступен перед итогами и на итоговом экране викторины.');
    const changes = { quizResultView: normalizeQuizResultViewV2_(view), updatedAt: new Date() };
    setEventRuntimeV2_(db, event.id, changes, eventRowIndex + 2);
    applyEventRuntimeToSnapshotV2_(snapshot, eventRowIndex, changes);
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    return buildConductStateV2_(db, event.id, snapshot);
  });
}

function setVotingState(adminToken, eventId, action) {
  requireAdminV2_(adminToken);
  if (action !== 'results') throw new Error('Неизвестная команда.');
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    // Results are a deliberate, infrequent action. Read the authoritative
    // audience rows once here so every accepted answer is included even if a
    // public-screen cache instance briefly lagged behind.
    const snapshot = refreshLiveAudienceSnapshotV2_(db, eventId, null, false);
    const eventRowIndex = snapshot.events.findIndex(function(row) { return String(row[0]) === String(eventId || ''); });
    if (eventRowIndex < 0) throw new Error('Мероприятие не найдено.');
    const event = parseEventRowV2_(snapshot.events[eventRowIndex]);
    if (event.adminToken !== V2_APP.adminToken) throw new Error('Нет доступа к мероприятию.');
    requireRunningEventV2_(event);
    const slide = listSlidesFromSnapshotV2_(snapshot, event.id).find(function(item) {
      return item.id === event.activeSlideId;
    });
    if (!slide) throw new Error('Слайд не найден.');
    if (!acceptsAnswersV2_(slide.type)) throw new Error('Этот тип слайда не принимает ответы.');
    const bookOptions = frozenBookVoteOptionsV2_(event, slide);
    if (bookOptions && !bookOptions.length) throw new Error('Для этого голосования нет книг.');
    const changes = {
      answersOpen: !isQuizQuestionV2_(slide.type),
      showResults: true,
      updatedAt: new Date()
    };
    setEventRuntimeV2_(db, event.id, changes, eventRowIndex + 2);
    applyEventRuntimeToSnapshotV2_(snapshot, eventRowIndex, changes);
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    return buildConductStateV2_(db, event.id, snapshot);
  });
}

function cleanParticipantDeviceKeyV2_(value) {
  const key = String(value || '').trim();
  return /^kp-device-v1-[a-f0-9]{16,64}$/i.test(key) ? key.toLowerCase() : '';
}

function cleanParticipantDeviceLabelV2_(value) {
  return cleanTextV2_(value).slice(0, 80);
}

function findParticipantSheetRowV2_(sheet, eventId, participantToken) {
  const token = String(participantToken || '');
  const rows = getBodyValuesV2_(sheet);
  const index = rows.findIndex(function(row) {
    return String(row[0]) === String(eventId || '') && String(row[2]) === token;
  });
  return index < 0 ? 0 : index + 2;
}

function updateParticipantDeviceV2_(sheet, snapshot, event, participantRow, deviceKey, deviceLabel, now) {
  if (!participantRow) return;
  const token = String(participantRow[2] || '');
  const sheetRow = findParticipantSheetRowV2_(sheet, event.id, token);
  if (!sheetRow) return;
  const nextKey = deviceKey || String(participantRow[5] || '');
  const nextLabel = deviceLabel || String(participantRow[6] || '');
  sheet.getRange(sheetRow, 6, 1, 3).setValues([[nextKey, nextLabel, now]]);
  participantRow[5] = nextKey;
  participantRow[6] = nextLabel;
  participantRow[7] = now;
}

function joinParticipant(eventId, joinToken, existingToken, requestedName, participantDeviceKey, participantDeviceLabel) {
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = getLiveRuntimeSnapshotV2_(db, eventId);
    const event = readEventFromSnapshotV2_(snapshot, eventId);
    requireJoinV2_(event, joinToken);
    requireRunningEventV2_(event);
    const sheet = db.getSheetByName('Participants');
    const token = String(existingToken || '');
    const deviceKey = cleanParticipantDeviceKeyV2_(participantDeviceKey);
    const deviceLabel = cleanParticipantDeviceLabelV2_(participantDeviceLabel);
    const now = new Date();
    const existing = token && snapshot.participants.find(function(row) {
      return row[0] === event.id && row[2] === token;
    });
    if (existing) {
      const participantNumber = Number(existing[1]);
      const participantName = String(existing[4] || ('Участник №' + participantNumber));
      updateParticipantDeviceV2_(sheet, snapshot, event, existing, deviceKey, deviceLabel, now);
      cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
      return participantPayloadFromSnapshotV2_(snapshot, event, participantNumber, token, participantName);
    }
    const deviceMatch = deviceKey && snapshot.participants.find(function(row) {
      return row[0] === event.id && String(row[5] || '') === deviceKey;
    });
    if (deviceMatch) {
      const participantNumber = Number(deviceMatch[1]);
      const participantToken = String(deviceMatch[2] || '');
      const participantName = String(deviceMatch[4] || ('Участник №' + participantNumber));
      updateParticipantDeviceV2_(sheet, snapshot, event, deviceMatch, deviceKey, deviceLabel, now);
      cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
      const payload = participantPayloadFromSnapshotV2_(snapshot, event, participantNumber, participantToken, participantName);
      payload.reconnected = true;
      return payload;
    }
    const nextNumber = snapshot.participants.filter(function(row) { return row[0] === event.id; })
      .reduce(function(maximum, row) { return Math.max(maximum, Number(row[1]) || 0); }, 0) + 1;
    const newToken = token || Utilities.getUuid();
    const name = event.mode === 'quiz' ? cleanParticipantNameV2_(requestedName) : ('Участник №' + nextNumber);
    if (event.mode === 'quiz') {
      const duplicate = snapshot.participants.some(function(row) {
        return row[0] === event.id && String(row[4] || '').toLowerCase() === name.toLowerCase();
      });
      if (duplicate) throw new Error('Это имя уже занято. Добавьте фамилию или другую букву.');
    }
    const participantRow = [event.id, nextNumber, newToken, now, name, deviceKey, deviceLabel, now];
    sheet.appendRow(participantRow);
    snapshot.participants.push(participantRow);
    const joinedAsLateListener = assignLateEmbeddedBookListenerV2_(db, snapshot, event, {
      number: nextNumber, token: newToken, name: name
    });
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    const payload = participantPayloadFromSnapshotV2_(snapshot, event, nextNumber, newToken, name);
    if (joinedAsLateListener) payload.joinedAsLateListener = true;
    return payload;
  });
}

function getParticipantState(eventId, joinToken, participantToken) {
  const db = lazyRuntimeStoreV2_();
  const snapshot = getLiveRuntimeSnapshotV2_(db, eventId);
  const event = readEventFromSnapshotV2_(snapshot, eventId);
  requireJoinV2_(event, joinToken);
  if (event.status !== 'running') return { ended: true, eventTitle: event.title };
  const participant = findParticipantFromSnapshotV2_(snapshot, event.id, participantToken);
  if (!participant) throw new Error('Участник не найден. Откройте ссылку заново.');
  return participantPayloadFromSnapshotV2_(snapshot, event, participant.number, participant.token, participant.name);
}

function participantActivityCountV2_(snapshot, eventId, participantNumber) {
  const eventKey = String(eventId || '');
  const number = Number(participantNumber || 0);
  return snapshot.responses.filter(function(row) {
    return String(row[0]) === eventKey && Number(row[2]) === number;
  }).length + snapshot.bookCards.filter(function(row) {
    return String(row[0]) === eventKey && Number(row[2]) === number;
  }).length + snapshot.bookReactions.filter(function(row) {
    return String(row[0]) === eventKey && Number(row[2]) === number;
  }).length;
}

function replaceSheetBodyV2_(sheet, rows, columnCount) {
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) sheet.getRange(2, 1, lastRow - 1, Math.max(columnCount, sheet.getLastColumn())).clearContent();
  if (rows.length) {
    const normalized = rows.map(function(row) {
      const copy = row.slice(0, columnCount);
      while (copy.length < columnCount) copy.push('');
      return copy;
    });
    sheet.getRange(2, 1, normalized.length, columnCount).setValues(normalized);
  }
}

function participantMergeTimestampV2_(value) {
  const date = value instanceof Date ? value : new Date(value || 0);
  return isNaN(date.getTime()) ? 0 : date.getTime();
}

function mergeParticipantRowsV2_(rows, eventId, sourceNumber, targetNumber, participantIndex, keyIndexes, updatedIndex, mutate) {
  const eventKey = String(eventId || '');
  const output = [];
  const positions = {};
  rows.forEach(function(row) {
    const copy = row.slice();
    if (String(copy[0]) !== eventKey) {
      output.push(copy);
      return;
    }
    const originalNumber = Number(copy[participantIndex]);
    if (originalNumber !== sourceNumber && originalNumber !== targetNumber) {
      output.push(copy);
      return;
    }
    if (originalNumber === sourceNumber) {
      copy[participantIndex] = targetNumber;
      if (mutate) mutate(copy);
    }
    const key = keyIndexes.map(function(index) { return String(copy[index] || ''); }).join('|');
    if (!Object.prototype.hasOwnProperty.call(positions, key)) {
      positions[key] = output.length;
      output.push(copy);
      return;
    }
    const position = positions[key];
    if (participantMergeTimestampV2_(copy[updatedIndex]) >= participantMergeTimestampV2_(output[position][updatedIndex])) {
      output[position] = copy;
    }
  });
  return output;
}

function participantAdminResultV2_(db, event) {
  const snapshot = refreshLiveRuntimeSnapshotV2_(db, event.id);
  return { state: buildConductStateV2_(db, event.id, snapshot), links: buildLinksV2_(event) };
}

function removeParticipantConnection(adminToken, eventId, participantNumber) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = refreshLiveAudienceSnapshotV2_(db, eventId, getLiveRuntimeSnapshotV2_(db, eventId), true, false);
    const event = readEventFromSnapshotV2_(snapshot, eventId);
    requireRunningEventV2_(event);
    const number = Number(participantNumber || 0);
    if (!snapshot.participants.some(function(row) { return String(row[0]) === String(event.id) && Number(row[1]) === number; })) {
      throw new Error('Подключение участника уже отсутствует.');
    }
    if (participantActivityCountV2_(snapshot, event.id, number) > 0) {
      throw new Error('У этого участника уже есть ответы. Используйте объединение, чтобы их не потерять.');
    }
    const rows = getBodyValuesV2_(db.getSheetByName('Participants')).filter(function(row) {
      return !(String(row[0]) === String(event.id) && Number(row[1]) === number);
    });
    replaceSheetBodyV2_(db.getSheetByName('Participants'), rows, V2_SHEETS.participants.length);
    return participantAdminResultV2_(db, event);
  });
}

function mergeParticipantConnections(adminToken, eventId, sourceParticipantNumber, targetParticipantNumber) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = refreshLiveAudienceSnapshotV2_(db, eventId, getLiveRuntimeSnapshotV2_(db, eventId), true, false);
    const event = readEventFromSnapshotV2_(snapshot, eventId);
    requireRunningEventV2_(event);
    const sourceNumber = Number(sourceParticipantNumber || 0);
    const targetNumber = Number(targetParticipantNumber || 0);
    if (!sourceNumber || !targetNumber || sourceNumber === targetNumber) throw new Error('Выберите два разных подключения.');
    const source = snapshot.participants.find(function(row) {
      return String(row[0]) === String(event.id) && Number(row[1]) === sourceNumber;
    });
    const target = snapshot.participants.find(function(row) {
      return String(row[0]) === String(event.id) && Number(row[1]) === targetNumber;
    });
    if (!source || !target) throw new Error('Одно из подключений уже отсутствует.');

    const targetToken = String(target[2] || '');
    const targetName = String(target[4] || ('Участник №' + targetNumber));
    const responseSheet = db.getSheetByName('Responses');
    const responses = mergeParticipantRowsV2_(
      getBodyValuesV2_(responseSheet), event.id, sourceNumber, targetNumber, 2, [1, 2], 5
    );
    replaceSheetBodyV2_(responseSheet, responses, V2_SHEETS.responses.length);

    const bookCardSheet = db.getSheetByName('BookCards');
    const bookCards = mergeParticipantRowsV2_(
      getBodyValuesV2_(bookCardSheet), event.id, sourceNumber, targetNumber, 2, [2, 22], 15,
      function(row) { row[3] = targetToken; row[4] = targetName; }
    );
    replaceSheetBodyV2_(bookCardSheet, bookCards, V2_SHEETS.bookCards.length);

    const reactionSheet = db.getSheetByName('BookReactions');
    const reactions = mergeParticipantRowsV2_(
      getBodyValuesV2_(reactionSheet), event.id, sourceNumber, targetNumber, 2, [1, 2, 5], 4
    );
    replaceSheetBodyV2_(reactionSheet, reactions, V2_SHEETS.bookReactions.length);

    const participantSheet = db.getSheetByName('Participants');
    const participantRows = getBodyValuesV2_(participantSheet);
    const mergedParticipants = participantRows.filter(function(row) {
      return !(String(row[0]) === String(event.id) && Number(row[1]) === sourceNumber);
    }).map(function(row) {
      if (String(row[0]) !== String(event.id) || Number(row[1]) !== targetNumber) return row;
      const copy = row.slice();
      copy[5] = String(copy[5] || source[5] || '');
      copy[6] = String(copy[6] || source[6] || '');
      const sourceSeen = participantMergeTimestampV2_(source[7] || source[3]);
      const targetSeen = participantMergeTimestampV2_(copy[7] || copy[3]);
      if (sourceSeen > targetSeen) copy[7] = source[7] || source[3];
      return copy;
    });
    replaceSheetBodyV2_(participantSheet, mergedParticipants, V2_SHEETS.participants.length);
    return participantAdminResultV2_(db, event);
  });
}

function submitAnswer(eventId, joinToken, participantToken, answer, expectedSlideId, otherAnswer) {
  const db = ensureStoreV2_();
  const saved = withRuntimeLockV2_(function() {
    const snapshot = getLiveRuntimeSnapshotV2_(db, eventId);
    const event = readEventFromSnapshotV2_(snapshot, eventId);
    requireJoinV2_(event, joinToken);
    requireRunningEventV2_(event);
    const slides = listSlidesFromSnapshotV2_(snapshot, event.id);
    const slide = slides
      .find(function(item) { return item.id === event.activeSlideId; });
    if (!slide) throw new Error('Слайд не найден.');
    if (expectedSlideId && String(expectedSlideId) !== slide.id) {
      throw new Error('Ведущий уже переключил слайд. Ответьте на новый вопрос.');
    }
    if (!acceptsAnswersV2_(slide.type)) throw new Error('Этот тип слайда не принимает ответы.');
    if (!event.answersOpen) throw new Error('Ответы сейчас закрыты.');
    const participant = findParticipantFromSnapshotV2_(snapshot, event.id, participantToken);
    if (!participant) throw new Error('Участник не найден. Откройте ссылку заново.');
    assertParticipantBookChoiceAllowedV2_(snapshot, event, slides, slide, participant.number, answer);
    const bookOptions = frozenBookVoteOptionsV2_(event, slide);
    const activeSlide = bookOptions ? Object.assign({}, slide, { options: bookOptions }) : slide;
    const storedAnswer = normalizeSubmittedAnswerV2_(answer, activeSlide);
    const existingResponse = snapshot.responses.find(function(row) {
      return row[0] === event.id && row[1] === slide.id && Number(row[2]) === participant.number;
    });
    if (!existingResponse) {
      const otherOption = otherAnswerOptionV2_(activeSlide.type, activeSlide.options);
      const choseOther = otherOption && parseResponseAnswerV2_(storedAnswer, activeSlide.type).indexOf(otherOption) !== -1;
      const text = choseOther ? cleanTextV2_(otherAnswer) : '';
      if (choseOther && !text) throw new Error('Впишите свой вариант или снимите отметку «Другое».');
      if (text.length > 200) throw new Error('Сократите свой вариант до 200 символов.');
      const now = new Date();
      // Quoted JSON keeps user text literal even when it begins with "=" in Sheets.
      const responseRow = [event.id, slide.id, participant.number, storedAnswer, now, now, text ? JSON.stringify(text) : ''];
      db.getSheetByName('Responses').appendRow(responseRow);
      snapshot.responses.push(responseRow);
      cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    }
    return { snapshot: snapshot, event: event, participant: participant };
  }, V2_ANSWER_LOCK_TIMEOUT_MS);
  // No shared storage is touched while preparing the response for the phone.
  const participant = saved.participant;
  return participantPayloadFromSnapshotV2_(
    saved.snapshot, saved.event, participant.number, participant.token, participant.name
  );
}

function getDisplayState(eventId, displayToken, audioPrepared) {
  const db = lazyRuntimeStoreV2_();
  const snapshot = refreshLiveRuntimeSnapshotIfChangedV2_(db, eventId, getLiveRuntimeSnapshotV2_(db, eventId));
  const event = readEventFromSnapshotV2_(snapshot, eventId);
  requireDisplayV2_(event, displayToken);
  if (audioPrepared) markDisplayAudioReadyV2_(event.id);
  const state = event.status === 'running'
    ? buildPresentationStateFromSnapshotV2_(snapshot, event.id, true)
    : buildDisplayWaitingStateV2_(event, snapshot.revision);
  state.reconnectQrVisible = isReconnectQrVisibleV2_(event);
  return state;
}

function reconnectQrPropertyKeyV2_(eventId) {
  return V2_RECONNECT_QR_PREFIX + String(eventId || '');
}

function isReconnectQrVisibleV2_(event) {
  return event.status === 'running' &&
    PropertiesService.getScriptProperties().getProperty(reconnectQrPropertyKeyV2_(event.id)) === '1';
}

function clearReconnectQrV2_(eventId) {
  PropertiesService.getScriptProperties().deleteProperty(reconnectQrPropertyKeyV2_(eventId));
}

function setReconnectQrVisibility(adminToken, eventId, visible) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const event = requireAdminEventV2_(db, eventId);
    requireRunningEventV2_(event);
    const show = visible === true;
    if (show) {
      PropertiesService.getScriptProperties().setProperty(reconnectQrPropertyKeyV2_(event.id), '1');
    } else {
      clearReconnectQrV2_(event.id);
    }
    return { visible: show };
  });
}

function bookFlowContextV2_(snapshot, event) {
  const slides = listSlidesFromSnapshotV2_(snapshot, event.id);
  if (event.mode === 'book_card') {
    const title = slides.find(function(slide) { return slide.type === 'title'; }) || slides[0] || null;
    return title ? { slide: title, moduleId: title.id, embedded: false } : null;
  }
  const active = slides.find(function(slide) { return slide.id === event.activeSlideId; });
  return active && active.type === 'book_card_module'
    ? { slide: active, moduleId: active.id, embedded: true }
    : null;
}

function requireBookFlowContextV2_(snapshot, event) {
  const context = bookFlowContextV2_(snapshot, event);
  if (!context) throw new Error('Сейчас модуль «Книжная визитка» не открыт.');
  return context;
}

function bookViewKeyV2_(event, moduleId) {
  return 'book-' + moduleId + '-' + event.bookPhase + '-' + String(event.activeBookNumber || 'all') +
    '-' + event.bookStep + '-' + String(event.bookReactionsVisible);
}

function matchesBookAdminViewV2_(snapshot, event, expectedViewKey) {
  if (!expectedViewKey) return true;
  const context = bookFlowContextV2_(snapshot, event);
  return Boolean(context && bookViewKeyV2_(event, context.moduleId) === expectedViewKey);
}

function unfinishedBookNumbersV2_(snapshot, event, moduleId) {
  return snapshot.bookCards.filter(function(row) {
    return bookCardRowMatchesModuleV2_(row, event, moduleId) &&
      ['reserved', 'submitted', 'presenting'].indexOf(String(row[13] || '')) !== -1;
  }).map(function(row) { return Number(row[1]); }).sort(function(a, b) { return a - b; });
}

function earlyBookRegistrationV2_(slides, event) {
  if (!event.autoBookVoting || !slides.some(function(slide) {
    return slide.id === event.activeSlideId && slide.type === 'title';
  })) return null;
  const moduleSlide = slides.find(function(slide) { return slide.type === 'book_card_module'; });
  if (!moduleSlide || slides.some(function(slide) {
    return slide.orderNo < moduleSlide.orderNo && frozenBookVoteOptionsV2_(event, slide) !== null;
  })) return null;
  return { slide: moduleSlide, moduleId: moduleSlide.id, embedded: true, early: true };
}

function requireBookRoleContextV2_(snapshot, event) {
  return earlyBookRegistrationV2_(listSlidesFromSnapshotV2_(snapshot, event.id), event) ||
    requireBookFlowContextV2_(snapshot, event);
}

function frozenBookVoteOptionsV2_(event, slide) {
  const options = slide && slide.useEventBookCount && event.bookVoteOptions && event.bookVoteOptions[slide.id];
  return Array.isArray(options) ? options : null;
}

function prepareAutomaticBookVoteV2_(snapshot, event, slides, slide, changes) {
  if (!event.autoBookVoting || !slide.useEventBookCount) return;
  let options = frozenBookVoteOptionsV2_(event, slide);
  if (!options) {
    const preceding = precedingBookModuleForSlideV2_(slides, event, slide);
    const moduleSlide = preceding || slides.find(function(item) {
      return item.type === 'book_card_module' && item.orderNo > slide.orderNo;
    });
    if (!moduleSlide) return;
    options = preceding
      ? snapshot.bookCards.filter(function(row) {
        return bookCardRowMatchesModuleV2_(row, event, moduleSlide.id) && row[13] === 'presented';
      }).map(function(row) { return Number(row[1]); }).sort(function(a, b) { return a - b; })
      : occupiedBookNumbersV2_(snapshot, event, moduleSlide.id, 0);
    options = options.map(String);
    const votes = Object.assign({}, event.bookVoteOptions);
    votes[slide.id] = options;
    changes.bookVoteOptions = JSON.stringify(votes);
  }
  if (!options.length) changes.answersOpen = false;
}

function bookCardRowMatchesModuleV2_(row, event, moduleId) {
  if (String(row[0]) !== String(event.id)) return false;
  const stored = String(row[22] || '');
  return stored === String(moduleId || '') || (event.mode === 'book_card' && !stored);
}

function bookReactionRowMatchesModuleV2_(row, event, moduleId) {
  if (String(row[0]) !== String(event.id)) return false;
  const stored = String(row[5] || '');
  return stored === String(moduleId || '') || (event.mode === 'book_card' && !stored);
}

const V2_BOOK_REACTIONS = Object.freeze([
  'want_read', 'want_more', 'already_read', 'not_now'
]);
const V2_BOOK_MAX_NUMBER = 15;
const V2_BOOK_FILLED_STATUSES = Object.freeze(['submitted', 'presenting', 'presented']);

function bookNumberLimitV2_(event) {
  return event.autoBookVoting ? V2_BOOK_MAX_NUMBER : event.bookCount;
}

function normalizeEventBookCountV2_(value) {
  const number = Math.floor(Number(value));
  return number >= 1 && number <= V2_BOOK_MAX_NUMBER ? number : V2_BOOK_MAX_NUMBER;
}

function bookNumberOptionsV2_(count) {
  return Array.from({ length: normalizeEventBookCountV2_(count) }, function(_, index) { return String(index + 1); });
}
const V2_BOOK_QUESTION_DEFAULTS = Object.freeze([
  { id: 'between_lines', title: 'Вопрос между строк', prompt: 'На какой вопрос Ваша книга ищет ответ и находит ли его?', kind: 'long_text', maxLength: 300, enabled: true },
  { id: 'ingredients', title: 'Ингредиенты книги', prompt: 'Выберите до трёх ингредиентов вашей книги', kind: 'ingredients', maxLength: 0, enabled: true },
  { id: 'aftertaste', title: 'Послевкусие', prompt: 'Какое послевкусие оставляет эта книга?', kind: 'aftertaste', maxLength: 0, enabled: true },
  { id: 'metaphors', title: 'Если бы моя книга была...', prompt: 'Продолжите книжные ассоциации', kind: 'metaphors', maxLength: 0, enabled: true },
  { id: 'read_if', title: 'Кому подойдёт книга', prompt: 'Эту книгу стоит прочитать, если вы...', kind: 'read_if', maxLength: 150, enabled: true },
  { id: 'avoid_if', title: 'Кому лучше не открывать', prompt: 'Не открывайте эту книгу, если вы...', kind: 'avoid_if', maxLength: 150, enabled: true },
  { id: 'one_word', title: 'Одним словом', prompt: 'Опишите эту книгу одним словом', kind: 'one_word', maxLength: 40, enabled: true }
]);

function defaultBookQuestionsV2_() {
  return V2_BOOK_QUESTION_DEFAULTS.map(function(item) { return Object.assign({}, item, { system: true }); });
}

function normalizeBookQuestionsV2_(questions) {
  if (!Array.isArray(questions) || !questions.length) return defaultBookQuestionsV2_();
  const defaults = defaultBookQuestionsV2_();
  const defaultById = {};
  defaults.forEach(function(item) { defaultById[item.id] = item; });
  const seen = {};
  const result = [];
  questions.slice(0, 20).forEach(function(raw, index) {
    const value = raw || {};
    let id = cleanTextV2_(value.id).replace(/[^a-z0-9_-]/gi, '').slice(0, 64);
    const builtIn = defaultById[id];
    if (!builtIn && !/^extra-[a-z0-9_-]+$/i.test(id)) id = 'extra-' + String(index + 1);
    if (seen[id]) return;
    seen[id] = true;
    const base = builtIn || { id: id, title: 'Дополнительный вопрос', prompt: 'Введите вопрос', kind: 'long_text', maxLength: 200, enabled: true, system: false };
    const title = cleanTextV2_(value.title || base.title).slice(0, 80) || base.title;
    const prompt = cleanTextV2_(value.prompt || base.prompt).slice(0, 300) || base.prompt;
    const maxLength = base.kind === 'long_text'
      ? Math.max(40, Math.min(500, Math.floor(Number(value.maxLength || base.maxLength || 200))))
      : Number(base.maxLength || 0);
    result.push({
      id: id, title: title, prompt: prompt, kind: base.kind,
      maxLength: maxLength, enabled: value.enabled !== false, system: Boolean(builtIn)
    });
  });
  defaults.forEach(function(item) {
    if (!seen[item.id]) result.push(Object.assign({}, item, { enabled: false, system: true }));
  });
  return result;
}

function sameBookQuestionsV2_(left, right) {
  return JSON.stringify(normalizeBookQuestionsV2_(left)) === JSON.stringify(normalizeBookQuestionsV2_(right));
}

function bookCardIsFilledV2_(cardOrRow) {
  const status = Array.isArray(cardOrRow)
    ? String(cardOrRow[13] || '')
    : String((cardOrRow || {}).status || '');
  return V2_BOOK_FILLED_STATUSES.indexOf(status) !== -1;
}

function occupiedBookNumbersV2_(snapshot, event, moduleId, exceptParticipantId) {
  return snapshot.bookCards.filter(function(row) {
    return bookCardRowMatchesModuleV2_(row, event, moduleId) &&
      String(row[13] || '') !== 'listener' && Number(row[1]) >= 1 &&
      Number(row[2]) !== Number(exceptParticipantId || 0);
  }).map(function(row) { return Number(row[1]); })
    .filter(function(number, index, values) {
      return number <= bookNumberLimitV2_(event) && values.indexOf(number) === index;
    }).sort(function(a, b) { return a - b; });
}

function normalizeBookNumberChoiceV2_(value, limit) {
  const maximum = normalizeEventBookCountV2_(limit);
  const number = Math.floor(Number(value));
  if (!number || number < 1 || number > maximum) {
    throw new Error('Выберите номер книги от 1 до ' + maximum + '.');
  }
  return number;
}

function blankBookParticipationRowV2_(event, context, participant, role, bookNumber, now) {
  return [
    event.id, role === 'presenter' ? bookNumber : '', participant.number, participant.token,
    '', 'self', '[]', '', '', '', '', '', '', role === 'presenter' ? 'reserved' : 'listener',
    now, now, '', '', '', '', '', '', context.moduleId, '{}'
  ];
}

function saveBookParticipationRowV2_(db, snapshot, index, row) {
  const sheet = db.getSheetByName('BookCards');
  if (index >= 0) {
    const event = readEventFromSnapshotV2_(snapshot, row[0]);
    const sheetRow = findBookCardRowV2_(sheet, event, row[3], row[22]);
    sheet.getRange(sheetRow, 1, 1, V2_SHEETS.bookCards.length).setValues([row]);
    snapshot.bookCards[index] = row;
  } else {
    sheet.appendRow(row);
    snapshot.bookCards.push(row);
  }
}

function assignLateEmbeddedBookListenerV2_(db, snapshot, event, participant) {
  const context = bookFlowContextV2_(snapshot, event);
  if (!context || !context.embedded || !participant) return false;
  const existing = snapshot.bookCards.some(function(row) {
    return bookCardRowMatchesModuleV2_(row, event, context.moduleId) &&
      Number(row[2]) === Number(participant.number);
  });
  if (existing) return false;
  const now = new Date();
  saveBookParticipationRowV2_(db, snapshot, -1,
    blankBookParticipationRowV2_(event, context, participant, 'listener', '', now));
  return true;
}

function chooseBookParticipationRole(eventId, joinToken, participantToken, role, bookNumber) {
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = getLiveRuntimeSnapshotV2_(db, eventId);
    const event = readEventFromSnapshotV2_(snapshot, eventId);
    requireJoinV2_(event, joinToken);
    requireRunningEventV2_(event);
    const context = requireBookRoleContextV2_(snapshot, event);
    if (event.bookPhase !== 'collecting') throw new Error('Выбор роли уже завершён. Обратитесь к ведущему.');
    const participant = findParticipantFromSnapshotV2_(snapshot, event.id, participantToken);
    if (!participant) throw new Error('Участник не найден. Откройте ссылку заново.');
    const existing = snapshot.bookCards.some(function(row) {
      return bookCardRowMatchesModuleV2_(row, event, context.moduleId) && Number(row[2]) === participant.number;
    });
    if (existing) throw new Error('Роль уже выбрана. Изменить её может только ведущий.');
    const selectedRole = String(role || '');
    if (['presenter', 'listener'].indexOf(selectedRole) === -1) throw new Error('Выберите способ участия.');
    const selectedNumber = selectedRole === 'presenter' ? normalizeBookNumberChoiceV2_(bookNumber, bookNumberLimitV2_(event)) : '';
    if (selectedRole === 'presenter' && occupiedBookNumbersV2_(snapshot, event, context.moduleId, participant.number).indexOf(selectedNumber) !== -1) {
      throw new Error('Этот номер уже выбран другим участником. Проверьте номер, полученный вами.');
    }
    const now = new Date();
    saveBookParticipationRowV2_(db, snapshot, -1,
      blankBookParticipationRowV2_(event, context, participant, selectedRole, selectedNumber, now));
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    if (context.early) return participantPayloadFromSnapshotV2_(snapshot, event, participant.number, participant.token, participant.name);
    return buildBookParticipantPayloadV2_(snapshot, event, participant);
  });
}

function setBookParticipantRole(adminToken, eventId, participantNumber, role, bookNumber) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = getLiveRuntimeSnapshotV2_(db, eventId);
    const event = readEventFromSnapshotV2_(snapshot, eventId);
    requireRunningEventV2_(event);
    const context = requireBookRoleContextV2_(snapshot, event);
    if (event.bookPhase !== 'collecting') throw new Error('Роли можно менять только на экране сбора визиток.');
    const participantRow = snapshot.participants.find(function(row) {
      return String(row[0]) === String(event.id) && Number(row[1]) === Number(participantNumber);
    });
    if (!participantRow) throw new Error('Участник не найден.');
    const participant = {
      number: Number(participantRow[1]), token: String(participantRow[2]),
      name: String(participantRow[4] || ('Участник №' + Number(participantRow[1])))
    };
    const existingIndex = snapshot.bookCards.findIndex(function(row) {
      return bookCardRowMatchesModuleV2_(row, event, context.moduleId) && Number(row[2]) === participant.number;
    });
    const existing = existingIndex >= 0 ? parseBookCardRowV2_(snapshot.bookCards[existingIndex]) : null;
    if (existing && bookCardIsFilledV2_(existing)) {
      throw new Error('Визитка уже отправлена. Роль и номер этой книги менять нельзя.');
    }
    const selectedRole = String(role || '');
    if (['presenter', 'listener'].indexOf(selectedRole) === -1) throw new Error('Выберите роль участника.');
    const selectedNumber = selectedRole === 'presenter' ? normalizeBookNumberChoiceV2_(bookNumber, bookNumberLimitV2_(event)) : '';
    if (selectedRole === 'presenter' && occupiedBookNumbersV2_(snapshot, event, context.moduleId, participant.number).indexOf(selectedNumber) !== -1) {
      throw new Error('Этот номер уже занят другим участником.');
    }
    const now = new Date();
    const createdAt = existingIndex >= 0 ? (snapshot.bookCards[existingIndex][14] || now) : now;
    const row = blankBookParticipationRowV2_(event, context, participant, selectedRole, selectedNumber, now);
    row[14] = createdAt;
    saveBookParticipationRowV2_(db, snapshot, existingIndex, row);
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    return buildConductStateV2_(db, event.id, snapshot);
  });
}

function submitBookCard(eventId, joinToken, participantToken, draft) {
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = getLiveRuntimeSnapshotV2_(db, eventId);
    const event = readEventFromSnapshotV2_(snapshot, eventId);
    requireJoinV2_(event, joinToken);
    requireRunningEventV2_(event);
    const context = requireBookFlowContextV2_(snapshot, event);
    const participant = findParticipantFromSnapshotV2_(snapshot, event.id, participantToken);
    if (!participant) throw new Error('Участник не найден. Откройте ссылку заново.');
    const existingIndex = snapshot.bookCards.findIndex(function(row) {
      return bookCardRowMatchesModuleV2_(row, event, context.moduleId) && String(row[3]) === participant.token;
    });
    const existing = existingIndex >= 0 ? parseBookCardRowV2_(snapshot.bookCards[existingIndex]) : null;
    if (!existing) throw new Error('Сначала выберите роль и подтвердите выданный вам номер книги.');
    if (existing.status === 'listener') throw new Error('Вы участвуете как слушатель. Изменить роль может только ведущий.');
    if (['reserved', 'submitted'].indexOf(existing.status) === -1) {
      throw new Error('Эта книга уже представляется или была представлена. Изменить визитку нельзя.');
    }
    const prepared = normalizeBookCardDraftV2_(draft, context.slide.bookQuestions, bookNumberLimitV2_(event));
    if (prepared.bookNumber !== existing.bookNumber) throw new Error('Проверьте номер, полученный вами.');
    const duplicate = snapshot.bookCards.some(function(row, index) {
      return index !== existingIndex && bookCardRowMatchesModuleV2_(row, event, context.moduleId) && Number(row[1]) === prepared.bookNumber;
    });
    if (duplicate) throw new Error('Этот номер книги уже занят. Выберите номер с физической карточки другой книги.');
    const now = new Date();
    const row = [
      event.id, prepared.bookNumber, participant.number, participant.token,
      prepared.participantName,
      prepared.presentationMode, JSON.stringify(prepared.ingredients), prepared.aftertaste,
      prepared.readIf, prepared.avoidIf, prepared.oneWord, prepared.title, prepared.author,
      'submitted', existing ? existing.createdAt : now, now,
      prepared.asDrink, prepared.asWeather, prepared.asSeason,
      prepared.asMusic, prepared.asColor, prepared.asPlace, context.moduleId,
      JSON.stringify(prepared.extraAnswers)
    ];
    const sheet = db.getSheetByName('BookCards');
    if (existingIndex >= 0) {
      const sheetRow = findBookCardRowV2_(sheet, event, participant.token, context.moduleId);
      sheet.getRange(sheetRow, 1, 1, V2_SHEETS.bookCards.length).setValues([row]);
      snapshot.bookCards[existingIndex] = row;
    } else {
      sheet.appendRow(row);
      snapshot.bookCards.push(row);
    }
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    return buildBookParticipantPayloadV2_(snapshot, event, participant);
  });
}

function startBookPresentation(adminToken, eventId, bookNumber, expectedViewKey) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = refreshLiveRuntimeSnapshotIfChangedV2_(db, eventId);
    const eventRowIndex = snapshot.events.findIndex(function(row) { return String(row[0]) === String(eventId || ''); });
    if (eventRowIndex < 0) throw new Error('Мероприятие не найдено.');
    const event = parseEventRowV2_(snapshot.events[eventRowIndex]);
    requireRunningEventV2_(event);
    if (!matchesBookAdminViewV2_(snapshot, event, expectedViewKey)) return buildConductStateV2_(db, event.id, snapshot);
    const context = requireBookFlowContextV2_(snapshot, event);
    const index = snapshot.bookCards.findIndex(function(row) {
      return bookCardRowMatchesModuleV2_(row, event, context.moduleId) && Number(row[1]) === Number(bookNumber);
    });
    if (index < 0) throw new Error('Визитка этой книги ещё не заполнена.');
    const card = parseBookCardRowV2_(snapshot.bookCards[index]);
    if (card.status !== 'submitted') throw new Error('Эта книга уже была представлена.');
    updateBookCardStatusV2_(db, snapshot, index, 'presenting');
    deleteBookReactionsV2_(db, snapshot, event, context.moduleId, card.bookNumber);
    const changes = {
      bookPhase: 'presenting', activeBookNumber: card.bookNumber,
      bookStep: 0, bookReactionsVisible: false, updatedAt: new Date()
    };
    setEventRuntimeV2_(db, event.id, changes, eventRowIndex + 2);
    applyEventRuntimeToSnapshotV2_(snapshot, eventRowIndex, changes);
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    return buildConductStateV2_(db, event.id, snapshot);
  });
}

function navigateBookPresentation(adminToken, eventId, direction, fromQuestion) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = refreshLiveRuntimeSnapshotIfChangedV2_(db, eventId);
    const eventRowIndex = snapshot.events.findIndex(function(row) { return String(row[0]) === String(eventId || ''); });
    if (eventRowIndex < 0) throw new Error('Мероприятие не найдено.');
    const event = parseEventRowV2_(snapshot.events[eventRowIndex]);
    requireRunningEventV2_(event);
    const context = bookFlowContextV2_(snapshot, event);
    // A repeat may arrive after the host has already changed question or book.
    if (fromQuestion && (!context || event.bookPhase !== 'presenting' ||
        String(fromQuestion.slideId) !== context.moduleId ||
        Number(fromQuestion.bookNumber) !== Number(event.activeBookNumber) ||
        Number(fromQuestion.step) !== event.bookStep)) {
      return buildConductStateV2_(db, event.id, snapshot);
    }
    if (!context || event.bookPhase !== 'presenting') throw new Error('Сейчас книга не представляется.');
    const card = findBookCardFromSnapshotV2_(snapshot, event, context.moduleId, event.activeBookNumber);
    if (!card) throw new Error('Визитка книги не найдена.');
    const steps = bookCardStepsV2_(card, context.slide && context.slide.bookQuestions);
    const next = Math.max(0, Math.min(Math.max(steps.length - 1, 0), event.bookStep + (Number(direction) < 0 ? -1 : 1)));
    if (next === event.bookStep) return buildConductStateV2_(db, event.id, snapshot);
    const changes = { bookStep: next, updatedAt: new Date() };
    setEventRuntimeV2_(db, event.id, changes, eventRowIndex + 2);
    applyEventRuntimeToSnapshotV2_(snapshot, eventRowIndex, changes);
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    return buildConductStateV2_(db, event.id, snapshot);
  });
}

function revealBook(adminToken, eventId, expectedViewKey) {
  return setBookRuntimePhaseV2_(adminToken, eventId, 'revealed', false, expectedViewKey);
}

function openBookReactions(adminToken, eventId, expectedViewKey) {
  return setBookRuntimePhaseV2_(adminToken, eventId, 'reaction', false, expectedViewKey);
}

function showBookReactionResults(adminToken, eventId, expectedViewKey) {
  return setBookRuntimePhaseV2_(adminToken, eventId, 'reaction', true, expectedViewKey);
}

function setBookRuntimePhaseV2_(adminToken, eventId, phase, reactionsVisible, expectedViewKey) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = refreshLiveRuntimeSnapshotIfChangedV2_(db, eventId);
    const eventRowIndex = snapshot.events.findIndex(function(row) { return String(row[0]) === String(eventId || ''); });
    if (eventRowIndex < 0) throw new Error('Мероприятие не найдено.');
    const event = parseEventRowV2_(snapshot.events[eventRowIndex]);
    requireRunningEventV2_(event);
    if (!matchesBookAdminViewV2_(snapshot, event, expectedViewKey)) return buildConductStateV2_(db, event.id, snapshot);
    requireBookFlowContextV2_(snapshot, event);
    if (event.activeBookNumber === '') throw new Error('Сначала выберите заполненную визитку.');
    const changes = {
      bookPhase: phase, bookReactionsVisible: Boolean(reactionsVisible), updatedAt: new Date()
    };
    setEventRuntimeV2_(db, event.id, changes, eventRowIndex + 2);
    applyEventRuntimeToSnapshotV2_(snapshot, eventRowIndex, changes);
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    return buildConductStateV2_(db, event.id, snapshot);
  });
}

function submitBookReaction(eventId, joinToken, participantToken, reaction) {
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = getLiveRuntimeSnapshotV2_(db, eventId);
    const event = readEventFromSnapshotV2_(snapshot, eventId);
    requireJoinV2_(event, joinToken);
    requireRunningEventV2_(event);
    const context = requireBookFlowContextV2_(snapshot, event);
    if (event.bookPhase !== 'reaction') throw new Error('Реакции сейчас недоступны.');
    const participant = findParticipantFromSnapshotV2_(snapshot, event.id, participantToken);
    const card = findBookCardFromSnapshotV2_(snapshot, event, context.moduleId, event.activeBookNumber);
    if (!participant || !card) throw new Error('Не удалось определить участника или книгу.');
    if (participant.number === card.participantId) throw new Error('Автор визитки не голосует за свою книгу.');
    const value = String(reaction || '');
    if (V2_BOOK_REACTIONS.indexOf(value) === -1) throw new Error('Выберите один вариант.');
    const exists = snapshot.bookReactions.some(function(row) {
      return bookReactionRowMatchesModuleV2_(row, event, context.moduleId) && Number(row[1]) === card.bookNumber && Number(row[2]) === participant.number;
    });
    if (!exists) {
      const row = [event.id, card.bookNumber, participant.number, value, new Date(), context.moduleId];
      db.getSheetByName('BookReactions').appendRow(row);
      snapshot.bookReactions.push(row);
      cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    }
    return buildBookParticipantPayloadV2_(snapshot, event, participant);
  });
}

function finishBookPresentation(adminToken, eventId, expectedViewKey) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = refreshLiveRuntimeSnapshotIfChangedV2_(db, eventId);
    const eventRowIndex = snapshot.events.findIndex(function(row) { return String(row[0]) === String(eventId || ''); });
    if (eventRowIndex < 0) throw new Error('Мероприятие не найдено.');
    const event = parseEventRowV2_(snapshot.events[eventRowIndex]);
    requireRunningEventV2_(event);
    if (!matchesBookAdminViewV2_(snapshot, event, expectedViewKey)) return buildConductStateV2_(db, event.id, snapshot);
    const context = requireBookFlowContextV2_(snapshot, event);
    if (event.bookPhase !== 'revealed' && event.bookPhase !== 'reaction') throw new Error('Сначала раскройте книгу.');
    const index = snapshot.bookCards.findIndex(function(row) {
      return bookCardRowMatchesModuleV2_(row, event, context.moduleId) && Number(row[1]) === Number(event.activeBookNumber);
    });
    if (index < 0) throw new Error('Визитка представляемой книги не найдена.');
    updateBookCardStatusV2_(db, snapshot, index, 'presented');
    const changes = {
      bookPhase: 'collecting', activeBookNumber: '', bookStep: 0,
      bookReactionsVisible: false, updatedAt: new Date()
    };
    setEventRuntimeV2_(db, event.id, changes, eventRowIndex + 2);
    applyEventRuntimeToSnapshotV2_(snapshot, eventRowIndex, changes);
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    return buildConductStateV2_(db, event.id, snapshot);
  });
}

function advanceBookPresentation(adminToken, eventId) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = getLiveRuntimeSnapshotV2_(db, eventId);
    const eventRowIndex = snapshot.events.findIndex(function(row) { return String(row[0]) === String(eventId || ''); });
    if (eventRowIndex < 0) throw new Error('Мероприятие не найдено.');
    const event = parseEventRowV2_(snapshot.events[eventRowIndex]);
    requireRunningEventV2_(event);
    const context = requireBookFlowContextV2_(snapshot, event);
    if (['revealed', 'reaction'].indexOf(event.bookPhase) === -1) {
      throw new Error('Сначала раскройте книгу.');
    }
    const activeIndex = snapshot.bookCards.findIndex(function(row) {
      return bookCardRowMatchesModuleV2_(row, event, context.moduleId) &&
        Number(row[1]) === Number(event.activeBookNumber);
    });
    if (activeIndex < 0) throw new Error('Визитка представляемой книги не найдена.');
    updateBookCardStatusV2_(db, snapshot, activeIndex, 'presented');

    const remainingReady = snapshot.bookCards.filter(function(row) {
      return bookCardRowMatchesModuleV2_(row, event, context.moduleId) &&
        bookCardIsFilledV2_(row) && String(row[13] || '') !== 'presented';
    });
    const remainingFilling = snapshot.bookCards.filter(function(row) {
      return bookCardRowMatchesModuleV2_(row, event, context.moduleId) &&
        String(row[13] || '') === 'reserved';
    });
    const slides = listSlidesFromSnapshotV2_(snapshot, event.id);
    const moduleIndex = slides.findIndex(function(slide) { return slide.id === context.moduleId; });
    const nextSlide = moduleIndex >= 0 && moduleIndex + 1 < slides.length ? slides[moduleIndex + 1] : null;
    const hasMoreBooks = remainingReady.length > 0 || remainingFilling.length > 0;
    let changes;
    if (!hasMoreBooks && context.embedded && nextSlide) {
      changes = Object.assign({
        activeSlideId: nextSlide.id,
        showResults: false,
        answersOpen: acceptsAnswersV2_(nextSlide.type),
        updatedAt: new Date()
      }, prepareBookModuleNavigationV2_(db, snapshot, event, null, nextSlide));
      prepareAutomaticBookVoteV2_(snapshot, event, slides, nextSlide, changes);
    } else {
      changes = {
        bookPhase: 'collecting', activeBookNumber: '', bookStep: 0,
        bookReactionsVisible: false, updatedAt: new Date()
      };
    }
    setEventRuntimeV2_(db, event.id, changes, eventRowIndex + 2);
    applyEventRuntimeToSnapshotV2_(snapshot, eventRowIndex, changes);
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    return buildConductStateV2_(db, event.id, snapshot);
  });
}

function showBookSummary(adminToken, eventId, expectedViewKey) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = refreshLiveRuntimeSnapshotIfChangedV2_(db, eventId);
    const eventRowIndex = snapshot.events.findIndex(function(row) { return String(row[0]) === String(eventId || ''); });
    if (eventRowIndex < 0) throw new Error('Мероприятие не найдено.');
    const event = parseEventRowV2_(snapshot.events[eventRowIndex]);
    requireRunningEventV2_(event);
    if (!matchesBookAdminViewV2_(snapshot, event, expectedViewKey)) return buildConductStateV2_(db, event.id, snapshot);
    requireBookFlowContextV2_(snapshot, event);
    const changes = { bookPhase: 'summary', activeBookNumber: '', bookStep: 0, bookReactionsVisible: false, updatedAt: new Date() };
    setEventRuntimeV2_(db, event.id, changes, eventRowIndex + 2);
    applyEventRuntimeToSnapshotV2_(snapshot, eventRowIndex, changes);
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    return buildConductStateV2_(db, event.id, snapshot);
  });
}

function returnToBookCollection(adminToken, eventId, expectedViewKey) {
  requireAdminV2_(adminToken);
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = refreshLiveRuntimeSnapshotIfChangedV2_(db, eventId);
    const eventRowIndex = snapshot.events.findIndex(function(row) { return String(row[0]) === String(eventId || ''); });
    if (eventRowIndex < 0) throw new Error('Мероприятие не найдено.');
    const event = parseEventRowV2_(snapshot.events[eventRowIndex]);
    requireRunningEventV2_(event);
    if (!matchesBookAdminViewV2_(snapshot, event, expectedViewKey)) return buildConductStateV2_(db, event.id, snapshot);
    requireBookFlowContextV2_(snapshot, event);
    const changes = { bookPhase: 'collecting', activeBookNumber: '', bookStep: 0, bookReactionsVisible: false, updatedAt: new Date() };
    setEventRuntimeV2_(db, event.id, changes, eventRowIndex + 2);
    applyEventRuntimeToSnapshotV2_(snapshot, eventRowIndex, changes);
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    return buildConductStateV2_(db, event.id, snapshot);
  });
}

function normalizeBookCardDraftV2_(draft, questions, limit) {
  const value = draft || {};
  const maximum = normalizeEventBookCountV2_(limit);
  const bookNumber = Math.floor(Number(value.bookNumber));
  if (!bookNumber || bookNumber < 1 || bookNumber > maximum) {
    throw new Error('Проверьте номер, полученный вами. Допустимы номера от 1 до ' + maximum + '.');
  }
  const short = function(text, limit, message) {
    const result = cleanTextV2_(text);
    if (result.length > limit) throw new Error(message);
    return result;
  };
  const ingredients = (Array.isArray(value.ingredients) ? value.ingredients : [])
    .map(function(item) { return cleanTextV2_(item).slice(0, 50); }).filter(Boolean);
  if (value.otherIngredient != null) {
    const otherIngredient = short(value.otherIngredient, 50, 'Сократите свой ингредиент до 50 символов.');
    if (!otherIngredient) throw new Error('Напишите свой ингредиент или снимите отметку «Другое».');
    ingredients.push(otherIngredient);
  }
  if (ingredients.length > 3) throw new Error('Выберите не больше трёх ингредиентов.');
  const aftertaste = short(value.otherAftertaste ?? value.aftertaste, 80, 'Сократите послевкусие до 80 символов.');
  if (value.otherAftertaste != null && !aftertaste) {
    throw new Error('Напишите своё послевкусие, выберите готовый вариант или пропустите вопрос.');
  }
  const mode = ['self', 'host'].indexOf(String(value.presentationMode || '')) !== -1
    ? String(value.presentationMode) : 'self';
  const rawExtra = value.extraAnswers && typeof value.extraAnswers === 'object' ? value.extraAnswers : {};
  const extraAnswers = {};
  normalizeBookQuestionsV2_(questions).forEach(function(question) {
    if (!question.enabled || question.kind !== 'long_text') return;
    extraAnswers[question.id] = short(
      rawExtra[question.id], question.maxLength,
      'Сократите ответ на вопрос «' + question.title + '» до ' + question.maxLength + ' символов.'
    );
  });
  return {
    bookNumber: bookNumber,
    participantName: short(value.participantName, 40, 'Сократите имя до 40 символов.'),
    presentationMode: mode,
    ingredients: ingredients,
    aftertaste: aftertaste,
    asDrink: short(value.asDrink, 60, 'Сократите ответ про напиток до 60 символов.'),
    asWeather: short(value.asWeather, 60, 'Сократите ответ про погоду до 60 символов.'),
    asSeason: short(value.asSeason, 60, 'Сократите ответ про время года до 60 символов.'),
    asMusic: short(value.asMusic, 60, 'Сократите ответ про музыку до 60 символов.'),
    asColor: short(value.asColor, 60, 'Сократите ответ про цвет до 60 символов.'),
    asPlace: short(value.asPlace, 150, 'Сократите ответ про место до 150 символов.'),
    readIf: short(value.readIf, 150, 'Сократите ответ до 150 символов.'),
    avoidIf: short(value.avoidIf, 150, 'Сократите ответ до 150 символов.'),
    oneWord: short(value.oneWord, 40, 'Сократите ответ до 40 символов.'),
    title: short(value.title, 160, 'Сократите название книги до 160 символов.'),
    author: short(value.author, 120, 'Сократите имя автора до 120 символов.'),
    extraAnswers: extraAnswers
  };
}

function parseBookCardRowV2_(row) {
  let ingredients = [];
  try { ingredients = JSON.parse(String(row[6] || '[]')); } catch (_) {}
  let extraAnswers = {};
  try { extraAnswers = JSON.parse(String(row[23] || '{}')); } catch (_) {}
  return {
    eventId: String(row[0] || ''), bookNumber: Number(row[1]), participantId: Number(row[2]),
    participantToken: String(row[3] || ''), participantName: String(row[4] || ''),
    presentationMode: ['self', 'host'].indexOf(String(row[5] || '')) !== -1 ? String(row[5]) : 'host', ingredients: Array.isArray(ingredients) ? ingredients : [],
    aftertaste: String(row[7] || ''), readIf: String(row[8] || ''), avoidIf: String(row[9] || ''),
    oneWord: String(row[10] || ''), title: String(row[11] || ''), author: String(row[12] || ''),
    status: String(row[13] || 'submitted'),
    createdAt: bookCardClientDateV2_(row[14]), updatedAt: bookCardClientDateV2_(row[15]),
    asDrink: String(row[16] || ''), asWeather: String(row[17] || ''),
    asSeason: String(row[18] || ''), asMusic: String(row[19] || ''),
    asColor: String(row[20] || ''), asPlace: String(row[21] || ''),
    moduleSlideId: String(row[22] || ''),
    extraAnswers: extraAnswers && typeof extraAnswers === 'object' ? extraAnswers : {}
  };
}

function bookCardClientDateV2_(value) {
  if (!value) return '';
  const date = value instanceof Date ? value : new Date(value);
  return isNaN(date.getTime()) ? String(value) : date.toISOString();
}

function findBookCardFromSnapshotV2_(snapshot, event, moduleId, bookNumber) {
  const row = snapshot.bookCards.find(function(item) {
    return bookCardRowMatchesModuleV2_(item, event, moduleId) && Number(item[1]) === Number(bookNumber);
  });
  return row ? parseBookCardRowV2_(row) : null;
}

function findBookCardRowV2_(sheet, event, participantToken, moduleId) {
  const rows = getBodyValuesV2_(sheet);
  const index = rows.findIndex(function(row) {
    return bookCardRowMatchesModuleV2_(row, event, moduleId) && String(row[3]) === String(participantToken);
  });
  if (index < 0) throw new Error('Визитка не найдена.');
  return index + 2;
}

function updateBookCardStatusV2_(db, snapshot, index, status, moduleId) {
  const row = snapshot.bookCards[index].slice(0, V2_SHEETS.bookCards.length);
  row[13] = status;
  row[15] = new Date();
  const sheet = db.getSheetByName('BookCards');
  const event = readEventFromSnapshotV2_(snapshot, row[0]);
  const bookModuleId = moduleId || requireBookFlowContextV2_(snapshot, event).moduleId;
  const sheetRow = findBookCardRowV2_(sheet, event, row[3], bookModuleId);
  sheet.getRange(sheetRow, 1, 1, V2_SHEETS.bookCards.length).setValues([row]);
  snapshot.bookCards[index] = row;
}

function deleteBookReactionsV2_(db, snapshot, event, moduleId, bookNumber) {
  const sheet = db.getSheetByName('BookReactions');
  const rows = getBodyValuesV2_(sheet);
  const remaining = rows.filter(function(row) {
    return !(bookReactionRowMatchesModuleV2_(row, event, moduleId) && Number(row[1]) === Number(bookNumber));
  });
  if (remaining.length !== rows.length) {
    sheet.getRange(2, 1, rows.length, V2_SHEETS.bookReactions.length).clearContent();
    if (remaining.length) sheet.getRange(2, 1, remaining.length, V2_SHEETS.bookReactions.length).setValues(remaining);
  }
  snapshot.bookReactions = snapshot.bookReactions.filter(function(row) {
    return !(bookReactionRowMatchesModuleV2_(row, event, moduleId) && Number(row[1]) === Number(bookNumber));
  });
}

function bookCardStepsV2_(card, questions) {
  const steps = [];
  normalizeBookQuestionsV2_(questions).forEach(function(question) {
    if (!question.enabled) return;
    if (question.kind === 'long_text') {
      const answer = cleanTextV2_((card.extraAnswers || {})[question.id]);
      if (answer) steps.push({ kind: 'long_text', heading: question.title, prompt: question.prompt, text: answer });
      return;
    }
    if (question.kind === 'ingredients' && card.ingredients.length) {
      steps.push({ kind: 'ingredients', heading: question.title, prompt: question.prompt, items: card.ingredients });
      return;
    }
    if (question.kind === 'aftertaste' && card.aftertaste) {
      steps.push({ kind: 'aftertaste', heading: question.title, prompt: question.prompt, text: card.aftertaste });
      return;
    }
    if (question.kind === 'metaphors') {
      const metaphors = [
        { label: 'Напитком', text: card.asDrink },
        { label: 'Погодой', text: card.asWeather },
        { label: 'Временем года', text: card.asSeason },
        { label: 'Музыкой', text: card.asMusic },
        { label: 'Цветом', text: card.asColor },
        { label: 'Атмосфера книги — место', text: card.asPlace }
      ].filter(function(item) { return item.text; });
      if (metaphors.length) steps.push({ kind: 'metaphors', heading: question.title, prompt: question.prompt, fields: metaphors });
      return;
    }
    const textByKind = {
      read_if: card.readIf,
      avoid_if: card.avoidIf,
      one_word: card.oneWord
    };
    if (textByKind[question.kind]) {
      steps.push({ kind: question.kind, heading: question.title, prompt: question.prompt, text: textByKind[question.kind] });
    }
  });
  return steps.length ? steps : [{ kind: 'empty', heading: 'Книжная визитка', text: 'Книга готова к раскрытию' }];
}

function bookReactionCountsV2_(snapshot, event, moduleId, bookNumber) {
  const counts = { want_read: 0, want_more: 0, already_read: 0, not_now: 0 };
  snapshot.bookReactions.forEach(function(row) {
    if (bookReactionRowMatchesModuleV2_(row, event, moduleId) && Number(row[1]) === Number(bookNumber) && Object.prototype.hasOwnProperty.call(counts, row[3])) counts[row[3]] += 1;
  });
  return counts;
}

function buildBookSummaryV2_(snapshot, event, moduleId) {
  const ingredientCounts = {};
  const aftertasteCounts = {};
  const words = {};
  const moduleRows = snapshot.bookCards.filter(function(row) {
    return bookCardRowMatchesModuleV2_(row, event, moduleId) && bookCardIsFilledV2_(row);
  });
  moduleRows.map(parseBookCardRowV2_).forEach(function(card) {
    card.ingredients.forEach(function(value) { ingredientCounts[value] = (ingredientCounts[value] || 0) + 1; });
    if (card.aftertaste) aftertasteCounts[card.aftertaste] = (aftertasteCounts[card.aftertaste] || 0) + 1;
    if (card.oneWord) words[card.oneWord] = (words[card.oneWord] || 0) + 1;
  });
  const ranked = function(map) {
    return Object.keys(map).map(function(label) { return { label: label, count: map[label] }; })
      .sort(function(a, b) { return b.count - a.count || a.label.localeCompare(b.label); });
  };
  const wordItems = ranked(words);
  const maximum = wordItems.reduce(function(max, item) { return Math.max(max, item.count); }, 1);
  return {
    bookCount: moduleRows.length,
    ingredients: ranked(ingredientCounts), aftertastes: ranked(aftertasteCounts),
    words: wordItems.map(function(item) {
      return { text: item.label, count: item.count, size: maximum <= 1 ? 34 : Math.round(28 + (item.count - 1) * 28 / (maximum - 1)) };
    })
  };
}

function buildBookPresentationStateV2_(snapshot, event, preparedContext) {
  const context = preparedContext || requireBookFlowContextV2_(snapshot, event);
  const slides = listSlidesFromSnapshotV2_(snapshot, event.id);
  const moduleSlide = context.slide;
  const titleSlide = slides.find(function(slide) { return slide.type === 'title'; });
  const cards = snapshot.bookCards.filter(function(row) {
    return bookCardRowMatchesModuleV2_(row, event, context.moduleId) && bookCardIsFilledV2_(row);
  }).map(parseBookCardRowV2_)
    .sort(function(a, b) { return a.bookNumber - b.bookNumber; });
  const card = event.activeBookNumber === '' ? null : findBookCardFromSnapshotV2_(snapshot, event, context.moduleId, event.activeBookNumber);
  const bookQuestions = normalizeBookQuestionsV2_(moduleSlide && moduleSlide.bookQuestions);
  const steps = card ? bookCardStepsV2_(card, bookQuestions) : [];
  const step = steps.length ? steps[Math.min(event.bookStep, steps.length - 1)] : null;
  const reactionCounts = card ? bookReactionCountsV2_(snapshot, event, context.moduleId, card.bookNumber) : { want_read: 0, want_more: 0, already_read: 0, not_now: 0 };
  const participantCount = snapshot.participants.filter(function(row) { return row[0] === event.id; }).length;
  const reactionResponseCount = Object.keys(reactionCounts).reduce(function(total, key) {
    return total + Number(reactionCounts[key] || 0);
  }, 0);
  // Реагировать на раскрытую книгу могут все подключённые участники,
  // кроме автора текущей визитки.
  const reactionEligibleCount = Math.max(0, participantCount - (card ? 1 : 0));
  const slideIndex = slides.findIndex(function(slide) { return slide.id === moduleSlide.id; });
  const nextSlide = slideIndex >= 0 && slideIndex + 1 < slides.length ? slides[slideIndex + 1] : null;
  const ownAudio = Boolean(moduleSlide && moduleSlide.audioFileId);
  const globalAudio = Boolean(titleSlide && titleSlide.audioMode === 'all' && titleSlide.audioFileId);
  return {
    liveRevision: Number(snapshot.revision || 0), eventId: event.id, eventTitle: event.title,
    eventDate: event.date, eventStatus: event.status, eventMode: event.mode,
    bookModule: Boolean(context.embedded), bookModuleSlideId: context.moduleId,
    bookModuleTitle: moduleSlide ? moduleSlide.title : event.title,
    type: event.bookPhase === 'collecting' ? (context.embedded ? 'book_card_module' : 'title') : (event.bookPhase === 'summary' ? 'book_summary' : 'book_card'),
    slideId: moduleSlide ? moduleSlide.id : '',
    bookViewKey: bookViewKeyV2_(event, context.moduleId),
    activeSlideId: moduleSlide ? moduleSlide.id : '', title: moduleSlide ? moduleSlide.title : event.title,
    welcomeText: moduleSlide ? moduleSlide.welcomeText : V2_DEFAULT_WELCOME_TEXT,
    titleColor: moduleSlide ? moduleSlide.titleColor : V2_DEFAULT_COLORS.title,
    questionColor: moduleSlide ? moduleSlide.questionColor : V2_DEFAULT_COLORS.question,
    answerColor: moduleSlide ? moduleSlide.answerColor : V2_DEFAULT_COLORS.answer,
    hasBackground: Boolean(moduleSlide && (moduleSlide.backgroundFileId || effectiveEventBackgroundFileIdV2_(slides, moduleSlide))), hasPhoto: false,
    hasAudio: ownAudio,
    audioAvailable: Boolean((ownAudio && (event.bookPhase === 'collecting' || moduleSlide.audioMode === 'all')) || (!ownAudio && globalAudio)),
    musicEnabled: event.musicEnabled, musicRevision: event.musicRevision,
    slideIndex: slideIndex, slideNumber: slideIndex + 1, slideCount: slides.length,
    nextSlideId: nextSlide ? nextSlide.id : '', nextSlideType: nextSlide ? nextSlide.type : '',
    participantCount: participantCount,
    // В режиме «Книжная визитка» счётчик «Ответили» всегда означает
    // количество полностью отправленных визиток, а не количество реакций.
    responseCount: cards.length,
    status: 'open', showResults: event.bookReactionsVisible,
    bookPhase: event.bookPhase, activeBookNumber: event.activeBookNumber,
    bookStep: event.bookStep, bookStepCount: steps.length, bookStepData: step,
    bookQuestions: bookQuestions,
    book: card ? {
      bookNumber: card.bookNumber,
      title: event.bookPhase === 'revealed' || event.bookPhase === 'reaction' ? card.title : '',
      author: event.bookPhase === 'revealed' || event.bookPhase === 'reaction' ? card.author : '',
      presentationMode: card.presentationMode
    } : null,
    bookCards: cards.map(function(item) {
      return {
        bookNumber: item.bookNumber, status: item.status,
        participantName: item.participantName,
        presentationMode: item.presentationMode
      };
    }),
    reactionCounts: reactionCounts,
    reactionResponseCount: reactionResponseCount,
    reactionEligibleCount: reactionEligibleCount,
    bookReactionsVisible: event.bookReactionsVisible,
    bookSummary: event.bookPhase === 'summary' ? buildBookSummaryV2_(snapshot, event, context.moduleId) : null
  };
}

function buildBookParticipantPayloadV2_(snapshot, event, participant) {
  const context = requireBookFlowContextV2_(snapshot, event);
  const state = buildBookPresentationStateV2_(snapshot, event, context);
  const participation = bookParticipationDetailsV2_(snapshot, event, context, participant.number);
  const ownCard = participation.bookCard;
  const activeCard = event.activeBookNumber === '' ? null : findBookCardFromSnapshotV2_(snapshot, event, context.moduleId, event.activeBookNumber);
  const reactionRow = activeCard && snapshot.bookReactions.find(function(row) {
    return bookReactionRowMatchesModuleV2_(row, event, context.moduleId) && Number(row[1]) === activeCard.bookNumber && Number(row[2]) === participant.number;
  });
  return Object.assign(participation, {
    participantNumber: participant.number, participantName: participant.name, participantToken: participant.token,
    state: state,
    bookCardEditable: Boolean(ownCard && ['reserved', 'submitted'].indexOf(ownCard.status) !== -1),
    isActiveBookOwner: Boolean(activeCard && activeCard.participantId === participant.number),
    reaction: reactionRow ? String(reactionRow[3] || '') : '',
    reactionSubmitted: Boolean(reactionRow)
  });
}

function bookParticipationDetailsV2_(snapshot, event, context, participantNumber) {
  const ownRow = snapshot.bookCards.find(function(row) {
    return bookCardRowMatchesModuleV2_(row, event, context.moduleId) && Number(row[2]) === participantNumber;
  });
  const card = ownRow ? parseBookCardRowV2_(ownRow) : null;
  return {
    bookCard: card,
    bookParticipationRole: card ? (card.status === 'listener' ? 'listener' : 'presenter') : '',
    occupiedBookNumbers: occupiedBookNumbersV2_(snapshot, event, context.moduleId, participantNumber),
    bookNumberLimit: bookNumberLimitV2_(event)
  };
}

function precedingBookModuleForSlideV2_(slides, event, slide) {
  const candidates = (slides || []).filter(function(item) {
    const isBookModule = item.type === 'book_card_module' || (event.mode === 'book_card' && item.type === 'title');
    return isBookModule && Number(item.orderNo) < Number(slide.orderNo);
  }).sort(function(left, right) { return Number(right.orderNo) - Number(left.orderNo); });
  return candidates[0] || null;
}

function participantOwnBookNumberForSlideV2_(snapshot, event, slides, slide, participantNumber) {
  if (!slide || !slide.useEventBookCount) return '';
  let moduleSlide = slide.excludeOwnBook ? precedingBookModuleForSlideV2_(slides, event, slide) : null;
  if (!moduleSlide && event.autoBookVoting) {
    // At the first vote the book numbers are already confirmed for the upcoming module.
    const firstModule = slides.find(function(item) { return item.type === 'book_card_module'; });
    const firstVote = firstModule && slides.find(function(item) {
      return item.useEventBookCount && item.orderNo < firstModule.orderNo;
    });
    if (firstVote && firstVote.id === slide.id) moduleSlide = firstModule;
  }
  if (!moduleSlide) return '';
  const row = snapshot.bookCards.find(function(item) {
    return bookCardRowMatchesModuleV2_(item, event, moduleSlide.id) && Number(item[2]) === Number(participantNumber);
  });
  if (!row || String(row[13] || '') === 'listener') return '';
  const number = Number(row[1]);
  return number >= 1 && number <= bookNumberLimitV2_(event) ? number : '';
}

function assertParticipantBookChoiceAllowedV2_(snapshot, event, slides, slide, participantNumber, answer) {
  const ownBookNumber = participantOwnBookNumberForSlideV2_(snapshot, event, slides, slide, participantNumber);
  if (ownBookNumber === '') return;
  const selected = Array.isArray(answer) ? answer.map(String) : [String(answer || '')];
  if (selected.indexOf(String(ownBookNumber)) !== -1) {
    throw new Error('Свою книгу выбирать нельзя. Отметьте книгу другого участника.');
  }
}

function prepareDisplayAudio(eventId, displayToken) {
  const db = ensureStoreV2_();
  const event = readEventV2_(db, eventId);
  requireDisplayV2_(event, displayToken);
  markDisplayAudioReadyV2_(event.id);
  clearDisplayAudioErrorV2_(event.id);
  return { ready: true };
}

function reportDisplayAudioPlayback(eventId, displayToken, succeeded, message) {
  const db = ensureStoreV2_();
  const event = readEventV2_(db, eventId);
  requireDisplayV2_(event, displayToken);
  markDisplayAudioReadyV2_(event.id);
  if (succeeded) clearDisplayAudioErrorV2_(event.id);
  else CacheService.getScriptCache().put(displayAudioErrorKeyV2_(event.id), String(message || 'Браузер смарт-доски заблокировал звук.'), 120);
  return true;
}

function displayAudioReadyKeyV2_(eventId) {
  return 'kp-display-audio-ready-' + String(eventId || '');
}

function displayAudioErrorKeyV2_(eventId) {
  return 'kp-display-audio-error-' + String(eventId || '');
}

function markDisplayAudioReadyV2_(eventId) {
  CacheService.getScriptCache().put(displayAudioReadyKeyV2_(eventId), '1', 90);
}

function isDisplayAudioReadyV2_(eventId) {
  return CacheService.getScriptCache().get(displayAudioReadyKeyV2_(eventId)) === '1';
}

function getDisplayAudioErrorV2_(eventId) {
  return String(CacheService.getScriptCache().get(displayAudioErrorKeyV2_(eventId)) || '');
}

function clearDisplayAudioErrorV2_(eventId) {
  CacheService.getScriptCache().remove(displayAudioErrorKeyV2_(eventId));
}

function buildDisplayWaitingStateV2_(event, liveRevision) {
  return {
    liveRevision: Number(liveRevision || 0),
    waiting: true,
    eventId: event.id,
    eventTitle: event.title,
    eventStatus: event.status,
    participantCount: 0,
    responseCount: 0
  };
}

// Старые операции без event_id закрыты после миграции.
function getHostState() { throw new Error('Откройте мероприятие из страницы «Мои мероприятия».'); }
function addSlide() { throw new Error('Создайте слайд на странице мероприятия.'); }
function addAnswerOption() { throw new Error('Измените варианты на странице слайда.'); }
function removeAnswerOption() { throw new Error('Измените варианты на странице слайда.'); }

function buildConductStateV2_(db, eventId, preparedSnapshot) {
  const snapshot = preparedSnapshot || getLiveRuntimeSnapshotV2_(db, eventId);
  const slides = listSlidesFromSnapshotV2_(snapshot, eventId);
  const state = buildPresentationStateFromSnapshotV2_(snapshot, eventId, true, slides);
  if (state.otherOption && state.showResults) {
    state.otherResponses = snapshot.responses.filter(function(row) {
      return row[0] === eventId && row[1] === state.slideId && row[6] &&
        parseResponseAnswerV2_(row[3], state.type).indexOf(state.otherOption) !== -1;
    }).map(function(row) {
      return { answer: readOtherAnswerV2_(row[6]) };
    }).filter(function(response) { return Boolean(response.answer); });
  }
  state.slides = slides.map(function(slide) {
    return { id: slide.id, orderNo: slide.orderNo, type: slide.type, title: slide.title };
  });
  state.displayAudioReady = isDisplayAudioReadyV2_(eventId);
  state.audioPlaybackError = getDisplayAudioErrorV2_(eventId);
  const event = readEventFromSnapshotV2_(snapshot, eventId);
  state.reconnectQrVisible = isReconnectQrVisibleV2_(event);
  state.participantConnections = buildParticipantConnectionsV2_(snapshot, event);
  state.duplicateParticipantCount = state.participantConnections.filter(function(item) {
    return Boolean(item.duplicateOf);
  }).length;
  const earlyRegistration = earlyBookRegistrationV2_(slides, event);
  const bookContext = earlyRegistration || bookFlowContextV2_(snapshot, event);
  if (bookContext) {
    state.bookParticipants = buildBookParticipantRolesV2_(snapshot, event, bookContext.moduleId);
    state.occupiedBookNumbers = occupiedBookNumbersV2_(snapshot, event, bookContext.moduleId, 0);
    state.bookNumberLimit = bookNumberLimitV2_(event);
    state.bookRegistrationOpen = Boolean(earlyRegistration);
    if (state.bookModule) {
      const next = slides[state.slideIndex + 1];
      state.nextSlideIsBookVote = Boolean(event.autoBookVoting && next && next.useEventBookCount);
      state.pendingBookNumbers = unfinishedBookNumbersV2_(snapshot, event, bookContext.moduleId);
    }
  }
  return state;
}

function buildParticipantConnectionsV2_(snapshot, event) {
  const responseCounts = {};
  const bookCardCounts = {};
  const reactionCounts = {};
  snapshot.responses.forEach(function(row) {
    if (String(row[0]) !== String(event.id)) return;
    const number = Number(row[2]);
    responseCounts[number] = Number(responseCounts[number] || 0) + 1;
  });
  snapshot.bookCards.forEach(function(row) {
    if (String(row[0]) !== String(event.id)) return;
    const number = Number(row[2]);
    bookCardCounts[number] = Number(bookCardCounts[number] || 0) + 1;
  });
  snapshot.bookReactions.forEach(function(row) {
    if (String(row[0]) !== String(event.id)) return;
    const number = Number(row[2]);
    reactionCounts[number] = Number(reactionCounts[number] || 0) + 1;
  });
  const deviceGroups = {};
  snapshot.participants.forEach(function(row) {
    if (String(row[0]) !== String(event.id)) return;
    const key = String(row[5] || '');
    if (!key) return;
    if (!deviceGroups[key]) deviceGroups[key] = [];
    deviceGroups[key].push(Number(row[1]));
  });
  Object.keys(deviceGroups).forEach(function(key) {
    deviceGroups[key].sort(function(a, b) { return a - b; });
  });
  return snapshot.participants.filter(function(row) {
    return String(row[0]) === String(event.id);
  }).map(function(row) {
    const number = Number(row[1]);
    const deviceKey = String(row[5] || '');
    const group = deviceKey ? (deviceGroups[deviceKey] || []) : [];
    const duplicateOf = group.length > 1 && group[0] !== number ? group[0] : 0;
    const responses = Number(responseCounts[number] || 0);
    const bookCards = Number(bookCardCounts[number] || 0);
    const reactions = Number(reactionCounts[number] || 0);
    return {
      participantNumber: number,
      participantName: String(row[4] || ('Участник №' + number)),
      joinedAt: bookCardClientDateV2_(row[3]),
      lastSeenAt: bookCardClientDateV2_(row[7] || row[3]),
      deviceLabel: String(row[6] || ''),
      hasDeviceKey: Boolean(deviceKey),
      duplicateOf: duplicateOf,
      responseCount: responses,
      bookCardCount: bookCards,
      reactionCount: reactions,
      activityCount: responses + bookCards + reactions
    };
  }).sort(function(a, b) { return a.participantNumber - b.participantNumber; });
}

function buildBookParticipantRolesV2_(snapshot, event, moduleId) {
  const moduleRows = snapshot.bookCards.filter(function(row) {
    return bookCardRowMatchesModuleV2_(row, event, moduleId);
  });
  return snapshot.participants.filter(function(row) {
    return String(row[0]) === String(event.id);
  }).map(function(participantRow) {
    const participantNumber = Number(participantRow[1]);
    const cardRow = moduleRows.find(function(row) { return Number(row[2]) === participantNumber; });
    const card = cardRow ? parseBookCardRowV2_(cardRow) : null;
    return {
      participantNumber: participantNumber,
      participantName: String(participantRow[4] || ('Участник №' + participantNumber)),
      role: card ? (card.status === 'listener' ? 'listener' : 'presenter') : 'undecided',
      bookNumber: card && card.status !== 'listener' ? card.bookNumber : '',
      status: card ? card.status : 'undecided'
    };
  }).sort(function(a, b) { return a.participantNumber - b.participantNumber; });
}

function buildPresentationStateV2_(db, eventId, includeTextResponses) {
  const snapshot = getLiveRuntimeSnapshotV2_(db, eventId);
  return buildPresentationStateFromSnapshotV2_(snapshot, eventId, includeTextResponses);
}

function readRuntimeSnapshotV2_(db) {
  return {
    events: getBodyValuesV2_(db.getSheetByName('Events')),
    slides: getBodyValuesV2_(db.getSheetByName('Slides')),
    participants: getBodyValuesV2_(db.getSheetByName('Participants')),
    responses: getBodyValuesV2_(db.getSheetByName('Responses')),
    bookCards: getBodyValuesV2_(db.getSheetByName('BookCards')),
    bookReactions: getBodyValuesV2_(db.getSheetByName('BookReactions'))
  };
}

function readEventFromSnapshotV2_(snapshot, eventId) {
  const id = String(eventId || '');
  const row = snapshot.events.find(function(item) { return String(item[0]) === id; });
  if (!row) throw new Error('Мероприятие не найдено.');
  return parseEventRowV2_(row);
}

function findParticipantFromSnapshotV2_(snapshot, eventId, token) {
  const value = String(token || '');
  const row = snapshot.participants.find(function(item) {
    return item[0] === eventId && item[2] === value;
  });
  return row ? {
    number: Number(row[1]), token: String(row[2]),
    name: String(row[4] || ('Участник №' + Number(row[1])))
  } : null;
}

function findResponseFromSnapshotV2_(snapshot, eventId, participantNumber, slideId) {
  const row = snapshot.responses.find(function(item) {
    return item[0] === eventId && item[1] === slideId && Number(item[2]) === participantNumber;
  });
  return row ? { answer: String(row[3]), submittedAt: row[4], otherAnswer: readOtherAnswerV2_(row[6]) } : null;
}

function listSlidesFromSnapshotV2_(snapshot, eventId) {
  const id = String(eventId || '');
  const eventResponses = snapshot.responses.filter(function(row) { return row[0] === id; });
  return snapshot.slides
    .filter(function(row) { return row[0] === id; })
    .map(function(row) {
      const slide = parseSlideRowV2_(row);
      slide.responseCount = slide.type === 'book_card_module'
        ? snapshot.bookCards.filter(function(card) {
          return card[0] === id && String(card[22] || '') === slide.id && bookCardIsFilledV2_(card);
        }).length
        : eventResponses.filter(function(response) { return response[1] === slide.id; }).length;
      return slide;
    })
    .sort(function(a, b) { return a.orderNo - b.orderNo; });
}

function buildPresentationStateFromSnapshotV2_(snapshot, eventId, includeTextResponses, preparedSlides) {
  const event = readEventFromSnapshotV2_(snapshot, eventId);
  const slides = preparedSlides || listSlidesFromSnapshotV2_(snapshot, event.id);
  if (!slides.length) throw new Error('В мероприятии нет слайдов.');
  const activeId = slides.some(function(slide) { return slide.id === event.activeSlideId; })
    ? event.activeSlideId : slides[0].id;
  const slide = slides.find(function(item) { return item.id === activeId; });
  const bookContext = bookFlowContextV2_(snapshot, event);
  if (bookContext) return buildBookPresentationStateV2_(snapshot, event, bookContext);
  const bookVoteOptions = frozenBookVoteOptionsV2_(event, slide);
  const options = bookVoteOptions || slide.options;
  const participantRows = snapshot.participants.filter(function(row) { return row[0] === event.id; });
  const participants = participantRows.map(function(row) {
    return {
      number: Number(row[1]),
      name: String(row[4] || ('Участник №' + Number(row[1])))
    };
  });
  const responses = snapshot.responses.filter(function(row) {
    return row[0] === event.id && row[1] === slide.id;
  });
  const uniqueResponseParticipants = {};
  responses.forEach(function(row) { uniqueResponseParticipants[Number(row[2])] = true; });
  const counts = {};
  options.forEach(function(option) { counts[option] = 0; });
  responses.forEach(function(row) {
    parseResponseAnswerV2_(row[3], slide.type).forEach(function(answer) {
      if (Object.prototype.hasOwnProperty.call(counts, answer)) counts[answer] += 1;
    });
  });
  const textResponses = includeTextResponses && slide.type === 'free_text'
    ? responses.map(function(row) { return { participantNumber: Number(row[2]), answer: String(row[3] || '') }; })
      .sort(function(a, b) { return a.participantNumber - b.participantNumber; })
    : [];
  const quizResults = isQuizQuestionV2_(slide.type)
    ? quizSlideResultsV2_(responses, slide, participants)
    : { correctResponders: [], correctCount: 0 };
  const leaderboard = event.mode === 'quiz' && slide.type === 'quiz_results'
    ? buildQuizLeaderboardV2_(snapshot, event.id, slides, participants)
    : [];
  const slideIndex = slides.findIndex(function(item) { return item.id === slide.id; });
  const nextSlide = slideIndex >= 0 && slideIndex + 1 < slides.length ? slides[slideIndex + 1] : null;
  const titleSlide = slides.find(function(item) { return item.type === 'title'; });
  const globalAudio = titleSlide && titleSlide.audioMode === 'all' && titleSlide.audioFileId;
  const interstitialContinuousAudio = precedingContinuousInterstitialAudioV2_(slides, slide);
  const audioAvailable = slide.videoFileId ? false : (slide.type === 'quiz_results'
    ? Boolean(slide.audioFileId)
    : Boolean((slide.type === 'interstitial' && slide.audioFileId) || interstitialContinuousAudio || globalAudio || (supportsSlideAudioV2_(slide.type) && slide.audioFileId)));
  return {
    liveRevision: Number(snapshot.revision || 0),
    eventId: event.id,
    eventTitle: event.title,
    eventDate: event.date,
    eventStatus: event.status,
    eventMode: event.mode,
    quizResultView: event.quizResultView,
    activeSlideId: slide.id,
    slideId: slide.id,
    slideIndex: slideIndex,
    slideNumber: slideIndex + 1,
    slideCount: slides.length,
    nextSlideId: nextSlide ? nextSlide.id : '',
    nextSlideType: nextSlide ? nextSlide.type : '',
    type: slide.type,
    title: slide.title,
    welcomeText: slide.welcomeText,
    content: slide.content,
    mainText: slide.mainText,
    commentText: slide.commentText,
    options: options,
    otherOption: otherAnswerOptionV2_(slide.type, options),
    maxSelections: bookVoteOptions ? normalizeStoredMaxSelectionsV2_(slide.maxSelections, options.length, slide.type) : slide.maxSelections,
    emptyBookVote: Boolean(bookVoteOptions && !bookVoteOptions.length),
    optionExplanations: slide.optionExplanations,
    blitzMode: slide.blitzMode,
    correctAnswers: event.showResults && (isVisualBlitzSlideTypeV2_(slide.type) || (includeTextResponses && isQuizQuestionV2_(slide.type)))
      ? slide.correctAnswers : [],
    highlightPopular: slide.highlightPopular,
    useEventBookCount: slide.useEventBookCount,
    excludeOwnBook: slide.excludeOwnBook,
    titleColor: slide.titleColor,
    questionColor: slide.questionColor,
    answerColor: slide.answerColor,
    bookQuestions: slide.bookQuestions,
    hasPhoto: Boolean(slide.photoFileId),
    softPhotoEdges: Boolean(slide.softPhotoEdges),
    hasBackground: slide.type !== 'full_image' && Boolean(slide.backgroundFileId || effectiveEventBackgroundFileIdV2_(slides, slide)),
    hasAudio: supportsSlideAudioV2_(slide.type) && Boolean(slide.audioFileId),
    hasVideo: Boolean(slide.videoFileId),
    audioAvailable: audioAvailable,
    musicEnabled: event.musicEnabled,
    musicRevision: event.musicRevision,
    status: event.answersOpen ? 'open' : 'closed',
    showResults: event.showResults,
    participantCount: participants.length,
    responseCount: isQuizQuestionV2_(slide.type) ? Object.keys(uniqueResponseParticipants).length : responses.length,
    counts: counts,
    textResponses: textResponses,
    correctResponders: includeTextResponses && event.showResults ? quizResults.correctResponders : [],
    correctCount: event.showResults ? quizResults.correctCount : 0,
    leaderboard: includeTextResponses ? leaderboard : []
  };
}

function quizSlideResultsV2_(responseRows, slide, participants) {
  const names = {};
  participants.forEach(function(participant) { names[participant.number] = participant.name; });
  const answered = responseRows.map(function(row) {
    return {
      participantNumber: Number(row[2]),
      participantName: names[Number(row[2])] || ('Участник №' + Number(row[2])),
      answer: String(row[3] || ''),
      submittedAt: row[4],
      submittedTime: new Date(row[4]).getTime() || 0
    };
  }).sort(function(a, b) {
    return a.submittedTime - b.submittedTime || a.participantNumber - b.participantNumber;
  });
  const seen = {};
  const unique = answered.filter(function(item) {
    if (seen[item.participantNumber]) return false;
    seen[item.participantNumber] = true;
    return true;
  });
  const scored = unique.map(function(item) {
    const points = quizAnswerScoreV2_(item.answer, slide);
    return Object.assign({}, item, {
      points: points,
      perfect: quizAnswerCorrectV2_(item.answer, slide)
    });
  }).filter(function(item) { return item.points > 0; });
  const fastestPerfect = scored.find(function(item) { return item.perfect; });
  return {
    correctCount: scored.length,
    correctResponders: scored.map(function(item) {
      return {
        participantNumber: item.participantNumber,
        name: item.participantName,
        points: item.points,
        first: Boolean(fastestPerfect && fastestPerfect.participantNumber === item.participantNumber)
      };
    })
  };
}

function quizAnswerCorrectV2_(storedAnswer, slide) {
  if (!isQuizQuestionV2_(slide.type)) return false;
  if (slide.type === 'quiz_free_text') {
    return (Array.isArray(slide.correctAnswers) ? slide.correctAnswers : []).some(function(answer) {
      return quizTextAnswersMatchV2_(storedAnswer, answer);
    });
  }
  const selected = parseResponseAnswerV2_(storedAnswer, slide.type);
  const correct = Array.isArray(slide.correctAnswers) ? slide.correctAnswers : [];
  return selected.length === correct.length && correct.every(function(answer) {
    return selected.indexOf(answer) !== -1;
  });
}

function quizAnswerScoreV2_(storedAnswer, slide) {
  if (!isQuizQuestionV2_(slide.type)) return 0;
  if (slide.type === 'quiz_free_text' || slide.type === 'quiz_single' || slide.type === 'quiz_image_choice') {
    return quizAnswerCorrectV2_(storedAnswer, slide) ? 1 : 0;
  }
  const selected = parseResponseAnswerV2_(storedAnswer, slide.type);
  const correct = Array.isArray(slide.correctAnswers) ? slide.correctAnswers : [];
  const correctSelections = selected.filter(function(answer) { return correct.indexOf(answer) !== -1; }).length;
  const incorrectSelections = selected.length - correctSelections;
  return Math.max(0, correctSelections - incorrectSelections);
}

function normalizeQuizTextForComparisonV2_(value) {
  return String(value || '').toLowerCase().replace(/ё/g, 'е').replace(/[^a-zа-я0-9]+/gi, '');
}

function quizTextAnswersMatchV2_(submitted, expected) {
  const actual = normalizeQuizTextForComparisonV2_(submitted);
  const correct = normalizeQuizTextForComparisonV2_(expected);
  if (!actual || !correct) return false;
  if (actual === correct) return true;
  const longest = Math.max(actual.length, correct.length);
  const allowedDistance = longest <= 3 ? 0 : (longest <= 9 ? 1 : 2);
  if (!allowedDistance || Math.abs(actual.length - correct.length) > allowedDistance) return false;
  return damerauLevenshteinV2_(actual, correct, allowedDistance) <= allowedDistance;
}

function damerauLevenshteinV2_(left, right, maximum) {
  const previous = [];
  const current = [];
  const beforePrevious = [];
  for (let column = 0; column <= right.length; column += 1) previous[column] = column;
  for (let row = 1; row <= left.length; row += 1) {
    current[0] = row;
    let rowMinimum = current[0];
    for (let column = 1; column <= right.length; column += 1) {
      const cost = left.charAt(row - 1) === right.charAt(column - 1) ? 0 : 1;
      let distance = Math.min(previous[column] + 1, current[column - 1] + 1, previous[column - 1] + cost);
      if (row > 1 && column > 1 && left.charAt(row - 1) === right.charAt(column - 2) && left.charAt(row - 2) === right.charAt(column - 1)) {
        distance = Math.min(distance, beforePrevious[column - 2] + 1);
      }
      current[column] = distance;
      rowMinimum = Math.min(rowMinimum, distance);
    }
    if (rowMinimum > maximum) return rowMinimum;
    for (let column = 0; column <= right.length; column += 1) {
      beforePrevious[column] = previous[column];
      previous[column] = current[column];
    }
  }
  return previous[right.length];
}

function buildQuizLeaderboardV2_(snapshot, eventId, slides, participants) {
  const scores = {};
  participants.forEach(function(participant) {
    scores[participant.number] = {
      participantNumber: participant.number,
      name: participant.name,
      points: 0,
      speedWins: 0
    };
  });
  slides.filter(function(slide) { return isQuizQuestionV2_(slide.type); }).forEach(function(slide) {
    const rows = snapshot.responses.filter(function(row) {
      return row[0] === eventId && row[1] === slide.id;
    });
    quizSlideResultsV2_(rows, slide, participants).correctResponders.forEach(function(item) {
      if (!scores[item.participantNumber]) return;
      scores[item.participantNumber].points += Number(item.points || 0);
      if (item.first) scores[item.participantNumber].speedWins += 1;
    });
  });
  const ordered = Object.keys(scores).map(function(key) { return scores[key]; })
    .sort(function(a, b) {
      return b.points - a.points || b.speedWins - a.speedWins || a.participantNumber - b.participantNumber;
    });
  let previousPoints = null;
  let previousSpeedWins = null;
  let previousPlace = 0;
  return ordered.map(function(item, index) {
    const tied = previousPoints === item.points && previousSpeedWins === item.speedWins;
    const place = tied ? previousPlace : previousPlace + 1;
    previousPoints = item.points;
    previousSpeedWins = item.speedWins;
    previousPlace = place;
    return {
      place: place,
      participantNumber: item.participantNumber,
      name: item.name,
      points: item.points,
      speedWins: item.speedWins
    };
  });
}

function quizParticipantFeedbackV2_(snapshot, event, state, participant, response) {
  if (event.mode !== 'quiz') return null;
  const slides = listSlidesFromSnapshotV2_(snapshot, event.id);
  if (state.type === 'quiz_results') {
    const participants = snapshot.participants.filter(function(row) { return row[0] === event.id; }).map(function(row) {
      return { number: Number(row[1]), name: String(row[4] || ('Участник №' + Number(row[1]))) };
    });
    const entry = buildQuizLeaderboardV2_(snapshot, event.id, slides, participants)
      .find(function(item) { return item.participantNumber === participant.number; });
    return entry ? { final: true, place: entry.place, points: entry.points, speedWins: entry.speedWins } : null;
  }
  if (!state.showResults || !response || !isQuizQuestionV2_(state.type)) return null;
  const slide = slides.find(function(item) { return item.id === state.slideId; });
  const participants = snapshot.participants.filter(function(row) { return row[0] === event.id; }).map(function(row) {
    return { number: Number(row[1]), name: String(row[4] || ('Участник №' + Number(row[1]))) };
  });
  const rows = snapshot.responses.filter(function(row) { return row[0] === event.id && row[1] === state.slideId; });
  const result = quizSlideResultsV2_(rows, slide, participants).correctResponders
    .find(function(item) { return item.participantNumber === participant.number; });
  return result
    ? { final: false, correct: true, points: result.points, first: result.first, correctAnswers: slide.correctAnswers }
    : { final: false, correct: false, points: 0, first: false, correctAnswers: slide.correctAnswers };
}

function listEventSummariesV2_(db) {
  return listEventsV2_(db).map(function(event) { return eventForAdminV2_(db, event); });
}

function eventForAdminV2_(db, event) {
  const slides = listSlidesV2_(db, event.id);
  const participants = getBodyValuesV2_(db.getSheetByName('Participants')).filter(function(row) { return row[0] === event.id; });
  const responses = getBodyValuesV2_(db.getSheetByName('Responses')).filter(function(row) { return row[0] === event.id; });
  const bookCards = getBodyValuesV2_(db.getSheetByName('BookCards')).filter(function(row) {
    return row[0] === event.id && bookCardIsFilledV2_(row);
  });
  return {
    id: event.id,
    title: event.title,
    date: event.date,
    description: event.description,
    status: event.status,
    statusLabel: eventStatusLabelV2_(event.status),
    activeSlideId: event.activeSlideId,
    showResults: event.showResults,
    answersOpen: event.answersOpen,
    quizResultView: event.quizResultView,
    mode: event.mode,
    bookCount: event.bookCount,
    autoBookVoting: event.autoBookVoting,
    slideCount: slides.length,
    participantCount: participants.length,
    responseCount: event.mode === 'book_card' ? bookCards.length : responses.length + bookCards.length,
    editable: event.status !== 'running'
  };
}

function slideForAdminV2_(slide) {
  return {
    id: slide.id,
    orderNo: slide.orderNo,
    type: slide.type,
    title: slide.title,
    welcomeText: slide.welcomeText,
    audioMode: slide.audioMode,
    content: slide.content,
    mainText: slide.mainText,
    commentText: slide.commentText,
    options: slide.options,
    optionImageIds: slide.optionImageIds,
    optionExplanations: slide.optionExplanations,
    blitzMode: slide.blitzMode,
    correctAnswers: slide.correctAnswers,
    maxSelections: slide.maxSelections,
    highlightPopular: slide.highlightPopular,
    useEventBookCount: slide.useEventBookCount,
    excludeOwnBook: slide.excludeOwnBook,
    titleColor: slide.titleColor,
    questionColor: slide.questionColor,
    answerColor: slide.answerColor,
    bookQuestions: slide.bookQuestions,
    hasPhoto: Boolean(slide.photoFileId),
    softPhotoEdges: Boolean(slide.softPhotoEdges),
    hasBackground: Boolean(slide.backgroundFileId),
    hasAudio: supportsSlideAudioV2_(slide.type) && Boolean(slide.audioFileId),
    hasVideo: Boolean(slide.videoFileId),
    backgroundDisabled: Boolean(slide.backgroundDisabled),
    applyBackgroundAll: Boolean(slide.applyBackgroundAll),
    responseCount: slide.responseCount
  };
}

function listEventsV2_(db) {
  return getBodyValuesV2_(db.getSheetByName('Events')).map(parseEventRowV2_)
    .sort(function(a, b) {
      return String(b.date).localeCompare(String(a.date)) || String(a.createdAt).localeCompare(String(b.createdAt));
    });
}

function readEventV2_(db, eventId) {
  const id = String(eventId || '');
  const row = getBodyValuesV2_(db.getSheetByName('Events')).find(function(item) { return String(item[0]) === id; });
  if (!row) throw new Error('Мероприятие не найдено.');
  return parseEventRowV2_(row);
}

function parseEventRowV2_(row) {
  const mode = normalizeEventModeV2_(row[13]);
  let bookVoteOptions = {};
  if (row[24]) {
    try { bookVoteOptions = JSON.parse(String(row[24])) || {}; } catch (_) {}
  }
  return {
    id: String(row[0] || ''),
    title: String(row[1] || ''),
    date: normalizeStoredDateV2_(row[2]),
    description: String(row[3] || ''),
    status: normalizeEventStatusV2_(row[4]),
    adminToken: String(row[5] || V2_APP.adminToken),
    joinToken: String(row[6] || ''),
    displayToken: String(row[7] || ''),
    activeSlideId: String(row[8] || ''),
    showResults: asBooleanV2_(row[9]),
    answersOpen: asBooleanV2_(row[10]),
    createdAt: row[11] || '',
    updatedAt: row[12] || '',
    mode: mode,
    quizResultView: normalizeQuizResultViewV2_(row[14]),
    musicEnabled: asBooleanV2_(row[15]),
    musicRevision: Number(row[16] || 0),
    bookPhase: normalizeBookPhaseV2_(row[17]),
    activeBookNumber: row[18] === '' ? '' : Number(row[18] || 0),
    bookStep: Math.max(0, Number(row[19] || 0)),
    bookReactionsVisible: asBooleanV2_(row[20]),
    bookCount: normalizeEventBookCountV2_(row[21]),
    bookModuleProgress: String(row[22] || ''),
    autoBookVoting: mode === 'poll' && asBooleanV2_(row[23]),
    bookVoteOptions: bookVoteOptions
  };
}

function listSlidesV2_(db, eventId) {
  const id = String(eventId || '');
  const responseRows = getBodyValuesV2_(db.getSheetByName('Responses'));
  const bookRows = getBodyValuesV2_(db.getSheetByName('BookCards'));
  return getBodyValuesV2_(db.getSheetByName('Slides'))
    .filter(function(row) { return row[0] === id; })
    .map(function(row) {
      const slide = parseSlideRowV2_(row);
      slide.responseCount = slide.type === 'book_card_module'
        ? bookRows.filter(function(card) { return card[0] === id && String(card[22] || '') === slide.id; }).length
        : responseRows.filter(function(response) { return response[0] === id && response[1] === slide.id; }).length;
      return slide;
    })
    .sort(function(a, b) { return a.orderNo - b.orderNo; });
}

function readSlideV2_(db, eventId, slideId) {
  const row = getBodyValuesV2_(db.getSheetByName('Slides')).find(function(item) {
    return item[0] === String(eventId || '') && item[1] === String(slideId || '');
  });
  if (!row) throw new Error('Слайд не найден.');
  return parseSlideRowV2_(row);
}

function parseSlideRowV2_(row) {
  let config = {};
  try { config = JSON.parse(String(row[5] || '{}')); } catch (_) {}
  const type = normalizeStoredSlideTypeV2_(row[3]);
  const choice = isChoiceSlideTypeV2_(type);
  const optionImageIds = isImageChoiceSlideTypeV2_(type) && Array.isArray(config.optionImageIds)
    ? config.optionImageIds.map(String).filter(Boolean).slice(0, 8)
    : [];
  const options = isImageChoiceSlideTypeV2_(type)
    ? optionImageIds.map(function(_, index) { return String(index + 1); })
    : (choice && Array.isArray(config.options)
      ? config.options.map(function(item) { return String(item).trim(); }).filter(Boolean)
      : []);
  const optionExplanations = isVisualBlitzSlideTypeV2_(type) && Array.isArray(config.optionExplanations)
    ? options.map(function(_, index) { return cleanTextV2_(config.optionExplanations[index]).slice(0, 240); })
    : [];
  return {
    id: String(row[1]),
    orderNo: Number(row[2]) || 0,
    type: type,
    title: type === 'interstitial' ? String(row[4] || '') : String(row[4] || (type === 'book_card_module' ? 'Книжная визитка' : 'Новый вопрос')),
    welcomeText: type === 'title' || type === 'book_card_module' ? cleanTextV2_(config.welcomeText) || V2_DEFAULT_WELCOME_TEXT : '',
    audioMode: type === 'title' || type === 'book_card_module' || type === 'interstitial' ? normalizeAudioModeV2_(config.audioMode) : 'slide',
    content: '',
    mainText: type === 'interstitial' ? String(config.mainText || '').replace(/\r\n/g, '\n').trim() : '',
    commentText: type === 'interstitial' ? String(config.commentText || '').replace(/\r\n/g, '\n').trim() : '',
    options: choice ? options : [],
    optionImageIds: optionImageIds,
    optionExplanations: optionExplanations,
    blitzMode: isVisualBlitzSlideTypeV2_(type) ? normalizeVisualBlitzModeV2_(config.blitzMode) : '',
    correctAnswers: (isQuizQuestionV2_(type) || isVisualBlitzSlideTypeV2_(type)) && Array.isArray(config.correctAnswers)
      ? (type === 'quiz_free_text'
        ? config.correctAnswers.map(cleanTextV2_).filter(Boolean)
        : config.correctAnswers.map(String).filter(function(answer) { return options.indexOf(answer) !== -1; }))
      : [],
    maxSelections: normalizeStoredMaxSelectionsV2_(config.maxSelections, options.length, type),
    highlightPopular: choice && asBooleanV2_(config.highlightPopular),
    useEventBookCount: ['single_choice', 'multiple_choice'].indexOf(type) !== -1 && asBooleanV2_(config.useEventBookCount),
    excludeOwnBook: ['single_choice', 'multiple_choice'].indexOf(type) !== -1 && asBooleanV2_(config.useEventBookCount) && asBooleanV2_(config.excludeOwnBook),
    titleColor: normalizeColorV2_(config.titleColor, V2_DEFAULT_COLORS.title),
    questionColor: normalizeColorV2_(config.questionColor, V2_DEFAULT_COLORS.question),
    answerColor: normalizeColorV2_(config.answerColor, V2_DEFAULT_COLORS.answer),
    bookQuestions: type === 'title' || type === 'book_card_module'
      ? normalizeBookQuestionsV2_(config.bookQuestions)
      : [],
    photoFileId: type === 'title' ? '' : String(row[6] || ''),
    softPhotoEdges: config.softPhotoEdges === undefined ? true : asBooleanV2_(config.softPhotoEdges),
    backgroundFileId: String(config.backgroundFileId || ''),
    audioFileId: supportsSlideAudioV2_(type) ? String(config.audioFileId || '') : '',
    videoFileId: type === 'interstitial' ? String(config.videoFileId || '') : '',
    backgroundDisabled: asBooleanV2_(config.backgroundDisabled),
    applyBackgroundAll: type === 'title' && asBooleanV2_(config.applyBackgroundAll),
    responseCount: 0
  };
}

function newSlideDraftV2_(slides, eventMode) {
  const theme = slides.find(function(slide) { return slide.type === 'title'; }) || slides[0] || {};
  return {
    id: '', type: eventMode === 'quiz' ? 'quiz_single' : 'single_choice', title: 'Новый вопрос',
    content: '', mainText: '', commentText: '', welcomeText: V2_DEFAULT_WELCOME_TEXT, audioMode: 'title', options: ['Вариант 1', 'Вариант 2'], highlightPopular: false,
    useEventBookCount: false, excludeOwnBook: false, maxSelections: 0,
    correctAnswers: [], optionImageIds: [], optionExplanations: [], blitzMode: 'find_correct',
    bookQuestions: defaultBookQuestionsV2_(),
    titleColor: normalizeColorV2_(theme.titleColor, V2_DEFAULT_COLORS.title),
    questionColor: normalizeColorV2_(theme.questionColor, V2_DEFAULT_COLORS.question),
    answerColor: normalizeColorV2_(theme.answerColor, V2_DEFAULT_COLORS.answer),
    hasPhoto: false, hasBackground: false, hasAudio: false, hasVideo: false, softPhotoEdges: true, backgroundDisabled: false, applyBackgroundAll: false,
    positionAfterId: slides.filter(function(slide) { return slide.type !== 'quiz_results'; }).length
      ? slides.filter(function(slide) { return slide.type !== 'quiz_results'; }).slice(-1)[0].id : ''
  };
}

function normalizeEventDraftV2_(draft) {
  const payload = draft || {};
  const title = cleanTextV2_(payload.title);
  const date = String(payload.date || '').trim();
  const description = String(payload.description || '').replace(/\r\n/g, '\n').trim();
  if (!title) throw new Error('Введите название мероприятия.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || isNaN(Date.parse(date + 'T00:00:00Z'))) throw new Error('Укажите дату мероприятия.');
  if (!description) throw new Error('Введите описание мероприятия.');
  const requestedBookCount = Math.floor(Number(payload.bookCount));
  if (requestedBookCount < 1 || requestedBookCount > V2_BOOK_MAX_NUMBER) {
    throw new Error('Укажите количество книг от 1 до ' + V2_BOOK_MAX_NUMBER + '.');
  }
  if (title.length > 160) throw new Error('Сократите название до 160 символов.');
  if (description.length > 2000) throw new Error('Сократите описание до 2000 символов.');
  return {
    title: title, date: date, description: description,
    mode: normalizeEventModeV2_(payload.mode),
    bookCount: requestedBookCount,
    autoBookVoting: asBooleanV2_(payload.autoBookVoting)
  };
}

function normalizeSlideDraftV2_(draft, previous, responseRows, event) {
  const payload = draft || {};
  const type = normalizeSlideTypeV2_(payload.type);
  const title = cleanTextV2_(payload.title);
  const mainText = String(payload.mainText || '').replace(/\r\n/g, '\n').trim();
  const commentText = String(payload.commentText || '').replace(/\r\n/g, '\n').trim();
  if (type === 'interstitial') {
    if (!title && !mainText && !commentText) throw new Error('Заполните хотя бы одно текстовое поле.');
    if (mainText.length > 2400) throw new Error('Сократите основной текст до 2400 символов.');
    if (commentText.length > 1200) throw new Error('Сократите комментарий до 1200 символов.');
  } else if (!title) throw new Error('Введите вопрос или заголовок.');
  if (type === 'full_image' && !payload.photoData && !(previous && previous.photoFileId && !payload.photoRemove)) {
    throw new Error('Загрузите картинку для слайда.');
  }
  if (title.length > 160) throw new Error('Сократите заголовок до 160 символов.');
  if (previous && previous.type !== type && responseRows.length) throw new Error('Нельзя менять тип слайда, пока у него есть ответы.');
  let config = {};
  if (isImageChoiceSlideTypeV2_(type)) {
    const imageItems = normalizeImageOptionDraftsV2_(payload.imageOptions);
    const options = imageItems.map(function(_, index) { return String(index + 1); });
    config = { options: options, highlightPopular: false };
    if (type === 'quiz_image_choice') {
      const requestedCorrect = Array.isArray(payload.correctAnswers) ? payload.correctAnswers.map(String) : [];
      const correctAnswers = options.filter(function(option) { return requestedCorrect.indexOf(option) !== -1; });
      if (correctAnswers.length !== 1) throw new Error('Выберите одну правильную картинку.');
      config.correctAnswers = correctAnswers;
    } else if (isVisualBlitzSlideTypeV2_(type)) {
      const requestedCorrect = Array.isArray(payload.correctAnswers) ? payload.correctAnswers.map(String) : [];
      const correctAnswers = options.filter(function(option) { return requestedCorrect.indexOf(option) !== -1; });
      if (!correctAnswers.length) throw new Error('Отметьте хотя бы одну картинку, которую должны выбрать участники.');
      config.correctAnswers = correctAnswers;
      config.blitzMode = normalizeVisualBlitzModeV2_(payload.blitzMode);
      config.optionExplanations = imageItems.map(function(item) {
        const explanation = cleanTextV2_((item || {}).explanation);
        if (explanation.length > 240) throw new Error('Сократите пояснение к картинке до 240 символов.');
        return explanation;
      });
    }
  } else if (isChoiceSlideTypeV2_(type)) {
    const canBindBookCount = ['single_choice', 'multiple_choice'].indexOf(type) !== -1;
    const useEventBookCount = canBindBookCount && Boolean(payload.useEventBookCount);
    const excludeOwnBook = useEventBookCount && Boolean(payload.excludeOwnBook);
    const options = useEventBookCount
      ? bookNumberOptionsV2_(event && event.bookCount)
      : normalizeOptionsV2_(payload.options, type);
    if (previous && responseRows.length && Boolean(previous.useEventBookCount) !== useEventBookCount) {
      throw new Error('Привязку к количеству книг можно менять только до получения ответов.');
    }
    if (previous && responseRows.length && Boolean(previous.excludeOwnBook) !== excludeOwnBook) {
      throw new Error('Запрет выбора своей книги можно менять только до получения ответов. Сначала очистите результаты мероприятия.');
    }
    if (previous && !(useEventBookCount && event && frozenBookVoteOptionsV2_(event, previous))) {
      const used = responseRows.reduce(function(all, row) {
        return all.concat(parseResponseAnswerV2_(row[3], previous.type));
      }, []);
      const removedUsed = previous.options.some(function(option) {
        return options.indexOf(option) === -1 && used.indexOf(option) !== -1;
      });
      if (removedUsed) throw new Error('Нельзя удалить или переименовать вариант, за который уже голосовали.');
    }
    config = {
      options: options,
      highlightPopular: Boolean(payload.highlightPopular),
      useEventBookCount: useEventBookCount,
      excludeOwnBook: excludeOwnBook,
      maxSelections: normalizeMaxSelectionsV2_(payload.maxSelections, options.length, type)
    };
    if (isQuizQuestionV2_(type)) {
      const requestedCorrect = Array.isArray(payload.correctAnswers) ? payload.correctAnswers.map(String) : [];
      const correctAnswers = options.filter(function(option) { return requestedCorrect.indexOf(option) !== -1; });
      if (type === 'quiz_single' && correctAnswers.length !== 1) throw new Error('Выберите один правильный ответ.');
      if (type === 'quiz_multiple' && !correctAnswers.length) throw new Error('Выберите хотя бы один правильный ответ.');
      if (type === 'quiz_multiple' && config.maxSelections && config.maxSelections < correctAnswers.length) {
        throw new Error('Лимит выбора не может быть меньше количества правильных ответов.');
      }
      config.correctAnswers = correctAnswers;
      config.highlightPopular = false;
    }
    if (config.maxSelections && responseRows.some(function(row) {
      return parseResponseAnswerV2_(row[3], previous ? previous.type : type).length > config.maxSelections;
    })) {
      throw new Error('Нельзя установить этот лимит: в сохранённых ответах выбрано больше вариантов.');
    }
  } else if (type === 'quiz_free_text') {
    config.correctAnswers = normalizeQuizTextCorrectAnswersV2_(payload.correctAnswers);
    config.highlightPopular = false;
  }
  if (type === 'interstitial') {
    config.mainText = mainText;
    config.commentText = commentText;
    config.audioMode = normalizeAudioModeV2_(payload.audioMode);
  }
  config.titleColor = normalizeColorV2_(payload.titleColor, previous ? previous.titleColor : V2_DEFAULT_COLORS.title);
  config.questionColor = normalizeColorV2_(payload.questionColor, previous ? previous.questionColor : V2_DEFAULT_COLORS.question);
  config.answerColor = normalizeColorV2_(payload.answerColor, previous ? previous.answerColor : V2_DEFAULT_COLORS.answer);
  if (type === 'title' || type === 'book_card_module') {
    const welcomeText = cleanTextV2_(payload.welcomeText) || V2_DEFAULT_WELCOME_TEXT;
    if (welcomeText.length > 120) throw new Error('Сократите приветствие до 120 символов.');
    config.welcomeText = welcomeText;
    config.audioMode = normalizeAudioModeV2_(payload.audioMode);
    config.applyBackgroundAll = Boolean(payload.applyBackgroundAll);
    if (Array.isArray(payload.bookQuestions)) config.bookQuestions = normalizeBookQuestionsV2_(payload.bookQuestions);
    else if (previous && Array.isArray(previous.bookQuestions)) config.bookQuestions = normalizeBookQuestionsV2_(previous.bookQuestions);
  }
  if (type !== 'title' && type !== 'book_card_module' && type !== 'quiz_results' && !isImageChoiceSlideTypeV2_(type)) {
    config.softPhotoEdges = payload.softPhotoEdges === undefined ? true : Boolean(payload.softPhotoEdges);
  }
  if (type !== 'title') config.backgroundDisabled = Boolean(payload.backgroundDisabled);
  return { type: type, title: title, config: config };
}

function normalizeColorV2_(value, fallback) {
  const color = String(value || '').trim().toLowerCase();
  return /^#[0-9a-f]{6}$/.test(color) ? color : String(fallback || V2_DEFAULT_COLORS.title);
}

function normalizeStoredMaxSelectionsV2_(value, optionCount, type) {
  if (type !== 'multiple_choice' && type !== 'quiz_multiple') return 0;
  const limit = Math.floor(Number(value));
  return limit >= 1 && limit <= Number(optionCount || 0) ? limit : 0;
}

function normalizeMaxSelectionsV2_(value, optionCount, type) {
  if (type !== 'multiple_choice' && type !== 'quiz_multiple') return 0;
  const raw = String(value === undefined || value === null ? '' : value).trim();
  if (!raw || raw === '0') return 0;
  const limit = Math.floor(Number(raw));
  if (!Number.isFinite(limit) || limit < 1 || limit > Number(optionCount || 0)) {
    throw new Error('Укажите лимит выбора от 1 до количества вариантов ответа.');
  }
  return limit;
}

function applySlideColorsToAllV2_(db, eventId, colors) {
  const sheet = db.getSheetByName('Slides');
  if (sheet.getLastRow() < 2) return;
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 7).getValues();
  const titleColor = normalizeColorV2_(colors.titleColor, V2_DEFAULT_COLORS.title);
  const questionColor = normalizeColorV2_(colors.questionColor, V2_DEFAULT_COLORS.question);
  const answerColor = normalizeColorV2_(colors.answerColor, V2_DEFAULT_COLORS.answer);
  let changed = false;
  const updatedConfigs = values.map(function(row) {
    if (String(row[0]) !== String(eventId)) return [row[5]];
    let config = {};
    try { config = JSON.parse(String(row[5] || '{}')); } catch (_) {}
    config.titleColor = titleColor;
    config.questionColor = questionColor;
    config.answerColor = answerColor;
    changed = true;
    return [JSON.stringify(config)];
  });
  if (changed) sheet.getRange(2, 6, updatedConfigs.length, 1).setValues(updatedConfigs);
}

function normalizeSlideTypeV2_(type) {
  const value = String(type || '');
  if (V2_SUPPORTED_SLIDE_TYPES.indexOf(value) === -1) {
    throw new Error('Неизвестный тип слайда.');
  }
  return value;
}

function normalizeStoredSlideTypeV2_(type) {
  try { return normalizeSlideTypeV2_(type); } catch (_) { return 'single_choice'; }
}

function isChoiceSlideTypeV2_(type) {
  return type === 'single_choice' || type === 'quiz_single' || isImageChoiceSlideTypeV2_(type) || isMultiChoiceSlideTypeV2_(type);
}

function isMultiChoiceSlideTypeV2_(type) {
  return type === 'multiple_choice' || type === 'quiz_multiple' || isVisualBlitzSlideTypeV2_(type);
}

function isQuizQuestionV2_(type) {
  return type === 'quiz_single' || type === 'quiz_multiple' || type === 'quiz_free_text' ||
    type === 'quiz_image_choice' || type === 'quiz_visual_blitz';
}

function isImageChoiceSlideTypeV2_(type) {
  return type === 'image_choice' || type === 'quiz_image_choice' || isVisualBlitzSlideTypeV2_(type);
}

function isVisualBlitzSlideTypeV2_(type) {
  return type === 'visual_blitz' || type === 'quiz_visual_blitz';
}

function supportsSlideAudioV2_(type) {
  return type === 'full_image' || type === 'title' || type === 'book_card_module' || type === 'interstitial' || type === 'quiz_results' ||
    (isQuizQuestionV2_(type) && type !== 'quiz_visual_blitz');
}

function normalizeVisualBlitzModeV2_(mode) {
  return String(mode || '').toLowerCase() === 'find_error' ? 'find_error' : 'find_correct';
}

function normalizeAudioModeV2_(mode) {
  return String(mode || '').toLowerCase() === 'all' ? 'all' : 'title';
}

function precedingContinuousInterstitialAudioV2_(slides, slide) {
  const currentIndex = slides.findIndex(function(item) { return item.id === slide.id; });
  if (currentIndex < 0) return '';
  for (let index = currentIndex - 1; index >= 0; index -= 1) {
    const candidate = slides[index];
    if (candidate.type === 'interstitial' && candidate.audioMode === 'all' && candidate.audioFileId) {
      return candidate.audioFileId;
    }
  }
  return '';
}

function normalizeQuizResultViewV2_(view) {
  return String(view || '').toLowerCase() === 'top3' ? 'top3' : 'all';
}

function normalizeEventModeV2_(mode) {
  const value = String(mode || '').toLowerCase();
  return value === 'quiz' || value === 'book_card' ? value : 'poll';
}

function normalizeBookPhaseV2_(phase) {
  const value = String(phase || '').toLowerCase();
  return ['collecting', 'presenting', 'revealed', 'reaction', 'summary'].indexOf(value) !== -1
    ? value : 'collecting';
}

function requireSlideAllowedForEventV2_(event, type, existingSystemSlide) {
  if (event.mode === 'book_card') {
    if (type === 'title' && existingSystemSlide) return;
    throw new Error('В режиме «Книжная визитка» участники заполняют визитки сами. Дополнительные слайды не нужны.');
  }
  if (type === 'book_card_module') {
    if (event.mode === 'poll') return;
    throw new Error('Модуль «Книжная визитка» можно добавить только в мероприятие «Опрос».');
  }
  if (type === 'title' || type === 'interstitial' || type === 'full_image') return;
  if (type === 'quiz_results') {
    if (event.mode === 'quiz' && existingSystemSlide) return;
    throw new Error('Итоговый экран викторины создаётся автоматически.');
  }
  if (event.mode === 'quiz' && !isQuizQuestionV2_(type)) throw new Error('Для викторины выберите тип вопроса викторины.');
  if (event.mode !== 'quiz' && isQuizQuestionV2_(type)) throw new Error('Вопросы викторины доступны только в режиме «Викторина».');
}

function acceptsAnswersV2_(type) {
  return isChoiceSlideTypeV2_(type) || type === 'free_text' || type === 'quiz_free_text';
}

function emptyAnswerForTypeV2_(type) {
  return isMultiChoiceSlideTypeV2_(type) ? [] : '';
}

function responseAnswerForClientV2_(stored, type) {
  const values = parseResponseAnswerV2_(stored, type);
  return isMultiChoiceSlideTypeV2_(type) ? values : (values[0] || '');
}

function parseResponseAnswerV2_(stored, type) {
  if (!isMultiChoiceSlideTypeV2_(type)) {
    const value = String(stored || '');
    return value ? [value] : [];
  }
  let values = stored;
  if (!Array.isArray(values)) {
    try { values = JSON.parse(String(stored || '[]')); } catch (_) { values = []; }
  }
  return Array.isArray(values) ? values.map(String).filter(Boolean) : [];
}

function otherAnswerOptionV2_(type, options) {
  if (['single_choice', 'multiple_choice', 'quiz_single', 'quiz_multiple'].indexOf(type) === -1) return '';
  return options.find(function(option) { return /^другое(?:$|\s*[-–—:;,.!?(])/i.test(option); }) || '';
}

function readOtherAnswerV2_(stored) {
  if (!stored) return '';
  try {
    const text = JSON.parse(String(stored));
    return typeof text === 'string' ? text : '';
  } catch (_) { return ''; }
}

function normalizeSubmittedAnswerV2_(answer, slide) {
  if (slide.type === 'free_text' || slide.type === 'quiz_free_text') {
    const text = String(answer || '').trim();
    if (!text) throw new Error('Введите ответ.');
    if (text.length > 200) throw new Error('Сократите ответ до 200 символов.');
    return text;
  }
  if (slide.type === 'single_choice' || slide.type === 'quiz_single' ||
      (isImageChoiceSlideTypeV2_(slide.type) && !isVisualBlitzSlideTypeV2_(slide.type))) {
    const selected = String(answer || '');
    if (slide.options.indexOf(selected) === -1) throw new Error('Выберите один вариант ответа.');
    return selected;
  }
  const requested = Array.isArray(answer) ? answer.map(String) : [];
  if (!requested.length) throw new Error('Выберите хотя бы один вариант ответа.');
  if (requested.some(function(option) { return slide.options.indexOf(option) === -1; })) throw new Error('Выберите варианты из списка.');
  const selected = slide.options.filter(function(option) { return requested.indexOf(option) !== -1; });
  const maxSelections = normalizeStoredMaxSelectionsV2_(slide.maxSelections, slide.options.length, slide.type);
  if (maxSelections && selected.length > maxSelections) {
    throw new Error('Можно выбрать не больше ' + maxSelections + ' ' + (maxSelections === 1 ? 'варианта' : 'вариантов') + '.');
  }
  return JSON.stringify(selected);
}

function normalizeOptionsV2_(items, type) {
  const options = (Array.isArray(items) ? items : []).map(cleanTextV2_).filter(Boolean);
  if (options.length < 2) throw new Error('У вопроса должно быть минимум два варианта ответа.');
  const limit = 15;
  if (options.length > limit) throw new Error('Можно использовать до 15 вариантов.');
  if (options.some(function(option) { return option.length > 60; })) throw new Error('Сократите каждый вариант до 60 символов.');
  const lower = options.map(function(option) { return option.toLowerCase(); });
  if (lower.some(function(option, index) { return lower.indexOf(option) !== index; })) throw new Error('Варианты ответа не должны повторяться.');
  return options;
}

function normalizeImageOptionDraftsV2_(items) {
  const images = Array.isArray(items) ? items : [];
  if (images.length < 2) throw new Error('Добавьте минимум две картинки-варианта.');
  if (images.length > 8) throw new Error('Можно добавить не более восьми картинок-вариантов.');
  images.forEach(function(item) {
    const entry = item || {};
    if (!String(entry.id || '') && !String(entry.data || '')) throw new Error('Загрузите изображение для каждого варианта.');
  });
  return images;
}

function normalizeQuizTextCorrectAnswersV2_(items) {
  const answers = (Array.isArray(items) ? items : []).map(cleanTextV2_).filter(Boolean);
  if (!answers.length) throw new Error('Добавьте хотя бы один правильный ответ.');
  if (answers.length > 12) throw new Error('Можно добавить до 12 допустимых правильных ответов.');
  if (answers.some(function(answer) { return answer.length > 100; })) throw new Error('Сократите каждый правильный ответ до 100 символов.');
  const normalized = answers.map(normalizeQuizTextForComparisonV2_);
  if (normalized.some(function(answer, index) { return normalized.indexOf(answer) !== index; })) {
    throw new Error('Допустимые правильные ответы не должны повторяться.');
  }
  return answers;
}

function getSlideMedia(eventId, accessToken, slideId, accessMode, knownAudioSourceId, knownBackgroundSourceId) {
  const db = ensureStoreV2_();
  const event = readEventV2_(db, eventId);
  const mode = String(accessMode || 'display');
  if (mode === 'admin') requireAdminV2_(accessToken);
  else if (mode === 'join') requireJoinV2_(event, accessToken);
  else requireDisplayV2_(event, accessToken);
  return buildSlideMediaResponseV2_(db, event, slideId, mode, knownAudioSourceId, knownBackgroundSourceId);
}

function buildSlideMediaResponseV2_(db, event, slideId, mode, knownAudioSourceId, knownBackgroundSourceId, omitAudio) {
  const slides = getBodyValuesV2_(db.getSheetByName('Slides'))
    .filter(function(row) { return row[0] === event.id; })
    .map(parseSlideRowV2_)
    .sort(function(a, b) { return a.orderNo - b.orderNo; });
  const slide = slides.find(function(item) { return item.id === String(slideId || ''); });
  if (!slide) throw new Error('Слайд не найден.');
  if (mode === 'join' && slide.type === 'full_image') {
    // Use the same live state that tells the phone which slide to render.
    const liveEvent = readEventFromSnapshotV2_(getLiveRuntimeSnapshotV2_(db, event.id), event.id);
    if (liveEvent.status !== 'running' || liveEvent.activeSlideId !== slide.id) throw new Error('Этот слайд сейчас не открыт.');
    return { slideId: slide.id, photo: fileDataUrlV2_(db, slide.photoFileId) };
  }
  const backgroundFileId = effectiveEventBackgroundFileIdV2_(slides, slide);
  let audioSourceId = '';
  let audioContinuous = false;
  if (mode === 'display') {
    const titleSlide = slides.find(function(item) { return item.type === 'title'; });
    const globalTitleAudio = titleSlide && titleSlide.audioMode === 'all' && titleSlide.audioFileId;
    const interstitialContinuousAudio = precedingContinuousInterstitialAudioV2_(slides, slide);
    if (slide.videoFileId) audioSourceId = '';
    else if (slide.type === 'quiz_results') audioSourceId = slide.audioFileId;
    else if (slide.type === 'full_image' && slide.audioFileId) audioSourceId = slide.audioFileId;
    else if (slide.type === 'interstitial' && slide.audioFileId) {
      audioSourceId = slide.audioFileId;
      audioContinuous = slide.audioMode === 'all';
    }
    else if (slide.type === 'book_card_module' && slide.audioFileId) {
      audioSourceId = slide.audioFileId;
      audioContinuous = slide.audioMode === 'all';
    }
    else if (interstitialContinuousAudio) {
      audioSourceId = interstitialContinuousAudio;
      audioContinuous = true;
    }
    else if (globalTitleAudio) {
      audioSourceId = titleSlide.audioFileId;
      audioContinuous = true;
    } else if (supportsSlideAudioV2_(slide.type)) audioSourceId = slide.audioFileId;
  } else if (supportsSlideAudioV2_(slide.type)) audioSourceId = slide.audioFileId;
  const keepAudio = Boolean(audioContinuous && audioSourceId && String(knownAudioSourceId || '') === String(audioSourceId));
  const keepBackground = Boolean(backgroundFileId && String(knownBackgroundSourceId || '') === String(backgroundFileId));
  const photoSourceId = slide.type === 'title' || slide.type === 'book_card_module' || isImageChoiceSlideTypeV2_(slide.type) ? '' : slide.photoFileId;
  const optionSourceIds = isImageChoiceSlideTypeV2_(slide.type) ? slide.optionImageIds : [];
  const includeAudio = !Boolean(omitAudio);
  const mediaData = fileDataUrlsV2_(db, []
    .concat(backgroundFileId && !keepBackground ? [backgroundFileId] : [])
    .concat(photoSourceId ? [photoSourceId] : [])
    .concat(includeAudio && audioSourceId && !keepAudio ? [audioSourceId] : [])
    .concat(slide.videoFileId ? [slide.videoFileId] : [])
    .concat(optionSourceIds));
  return {
    slideId: slide.id,
    background: backgroundFileId && !keepBackground ? (mediaData[backgroundFileId] || '') : '',
    backgroundSourceId: String(backgroundFileId || ''),
    backgroundKeepUsing: keepBackground,
    photo: photoSourceId ? (mediaData[photoSourceId] || '') : '',
    optionImages: isImageChoiceSlideTypeV2_(slide.type)
      ? slide.optionImageIds.map(function(mediaId, index) {
        return { id: mediaId, number: index + 1, data: mediaData[mediaId] || '' };
      })
      : [],
    audio: includeAudio && audioSourceId && !keepAudio ? (mediaData[audioSourceId] || '') : '',
    audioSourceId: includeAudio ? String(audioSourceId || '') : '',
    audioContinuous: includeAudio ? audioContinuous : false,
    audioKeepPlaying: keepAudio,
    audioDeferred: Boolean(!includeAudio && audioSourceId),
    video: slide.videoFileId ? (mediaData[slide.videoFileId] || '') : '',
    videoSourceId: String(slide.videoFileId || '')
  };
}

function effectiveEventBackgroundFileIdV2_(slides, slide) {
  if (slide.type === 'full_image') return '';
  const titleSlide = slides.find(function(item) { return item.type === 'title'; });
  // У встроенной «Книжной визитки» может быть собственный титульный фон.
  // Если он задан, он важнее общего фона мероприятия только для этого модуля.
  if (slide.type === 'book_card_module' && slide.backgroundFileId) return slide.backgroundFileId;
  // «Применить ко всем» означает общий фон без исключений, даже если у старого
  // слайда сохранился флаг отключения или прежний индивидуальный фон.
  if (titleSlide && titleSlide.applyBackgroundAll && titleSlide.backgroundFileId) return titleSlide.backgroundFileId;
  if (slide.backgroundFileId) return slide.backgroundFileId;
  if (slide.backgroundDisabled) return '';
  return '';
}

function storeSlideMediaV2_(db, eventId, slideId, payload, previous) {
  const type = normalizeSlideTypeV2_(payload.type);
  let photoFileId = previous ? previous.photoFileId : '';
  let backgroundFileId = previous ? previous.backgroundFileId : '';
  let audioFileId = previous ? previous.audioFileId : '';
  let videoFileId = previous ? previous.videoFileId : '';
  let optionImageIds = previous && Array.isArray(previous.optionImageIds) ? previous.optionImageIds.slice() : [];
  if (type === 'title' || type === 'book_card_module' || isImageChoiceSlideTypeV2_(type)) {
    if (photoFileId) trashFileV2_(db, photoFileId);
    photoFileId = '';
  } else if (payload.photoRemove) {
    trashFileV2_(db, photoFileId);
    photoFileId = '';
  } else if (payload.photoData) {
    const newPhoto = createMediaFileV2_(db, payload.photoData, eventId, slideId, 'photo');
    trashFileV2_(db, photoFileId);
    photoFileId = newPhoto;
  }
  if (payload.backgroundRemove) {
    trashFileV2_(db, backgroundFileId);
    backgroundFileId = '';
  } else if (payload.backgroundData) {
    const newBackground = createMediaFileV2_(db, payload.backgroundData, eventId, slideId, 'background');
    trashFileV2_(db, backgroundFileId);
    backgroundFileId = newBackground;
  }
  if (!supportsSlideAudioV2_(type)) {
    trashFileV2_(db, audioFileId);
    audioFileId = '';
  } else if (payload.audioRemove) {
    trashFileV2_(db, audioFileId);
    audioFileId = '';
  } else if (payload.audioData) {
    const bookCardModuleAudio = type === 'book_card_module';
    const globalTitleAudio = (type === 'title' || bookCardModuleAudio) && normalizeAudioModeV2_(payload.audioMode) === 'all';
    // Base64 is roughly one third larger than the original MP3. A limit of
    // 14,000,000 characters safely accepts a 10 MiB file. The larger limit is
    // isolated to the book-card module, interstitial slides and the already
    // supported continuous title music, so other slides keep smaller payloads.
    const audioMaximumLength = bookCardModuleAudio || type === 'interstitial' || globalTitleAudio ? 14000000 : 7000000;
    const newAudio = createMediaFileV2_(db, payload.audioData, eventId, slideId, 'audio', audioMaximumLength);
    trashFileV2_(db, audioFileId);
    audioFileId = newAudio;
  }
  if (type !== 'interstitial') {
    trashFileV2_(db, videoFileId);
    videoFileId = '';
  } else if (payload.videoRemove) {
    trashFileV2_(db, videoFileId);
    videoFileId = '';
  } else if (payload.videoData) {
    const newVideo = createMediaFileV2_(db, payload.videoData, eventId, slideId, 'video', 11500000);
    trashFileV2_(db, videoFileId);
    videoFileId = newVideo;
  }
  if (!isImageChoiceSlideTypeV2_(type)) {
    optionImageIds.forEach(function(mediaId) { trashFileV2_(db, mediaId); });
    optionImageIds = [];
  } else {
    const imageItems = normalizeImageOptionDraftsV2_(payload.imageOptions);
    const previousIds = optionImageIds.slice();
    const nextIds = imageItems.map(function(item, index) {
      const entry = item || {};
      const existingId = String(entry.id || '');
      if (existingId) {
        if (previousIds.indexOf(existingId) === -1) throw new Error('Одна из картинок больше недоступна. Загрузите её заново.');
        return existingId;
      }
      return createMediaFileV2_(db, entry.data, eventId, slideId, 'option-image-' + (index + 1), 380000);
    });
    previousIds.filter(function(mediaId) { return nextIds.indexOf(mediaId) === -1; })
      .forEach(function(mediaId) { trashFileV2_(db, mediaId); });
    optionImageIds = nextIds;
  }
  return {
    photoFileId: photoFileId,
    config: {
      backgroundFileId: backgroundFileId,
      audioFileId: audioFileId,
      videoFileId: videoFileId,
      optionImageIds: optionImageIds,
      backgroundDisabled: type === 'title' ? false : Boolean(payload.backgroundDisabled),
      applyBackgroundAll: type === 'title' ? Boolean(payload.applyBackgroundAll) : false
    }
  };
}

function createMediaFileV2_(db, dataUrl, eventId, slideId, role, customMaximumLength) {
  const audio = role === 'audio';
  const video = role === 'video';
  const pattern = audio
    ? /^data:(audio\/mpeg);base64,([A-Za-z0-9+/=]+)$/
    : (video
      ? /^data:(video\/(?:mp4|webm));base64,([A-Za-z0-9+/=]+)$/
      : /^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/);
  const match = String(dataUrl || '').match(pattern);
  if (!match) throw new Error(audio ? 'Выберите аудиофайл MP3.' : (video ? 'Выберите видео MP4 или WebM.' : 'Выберите изображение JPG, PNG или WebP.'));
  const maximumLength = audio || video ? Number(customMaximumLength || 7000000) : Number(customMaximumLength || 1800000);
  if (match[2].length > maximumLength) throw new Error(audio
    ? (maximumLength > 7000000 ? 'Аудиофайл слишком большой. Выберите MP3 до 10 МБ.' : 'Аудиофайл слишком большой. Выберите MP3 до 5 МБ.')
    : (video ? 'Видеофайл слишком большой. Выберите видео до 8 МБ.' : 'Изображение слишком большое. Выберите другое изображение.'));
  const mediaId = 'media-' + compactUuidV2_();
  const sheet = db.getSheetByName('Media');
  const chunks = String(match[2]).match(/.{1,45000}/g) || [''];
  const now = new Date();
  const rows = chunks.map(function(chunk, index) {
    return [mediaId, eventId, slideId, role, match[1], index + 1, chunk, now];
  });
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, V2_SHEETS.media.length).setValues(rows);
  cacheImageMediaV2_(mediaId, match[1], chunks);
  return mediaId;
}

function fileDataUrlV2_(db, mediaId) {
  if (!mediaId) return '';
  return fileDataUrlsV2_(db, [mediaId])[String(mediaId)] || '';
}

function fileDataUrlsV2_(db, mediaIds) {
  const ids = (Array.isArray(mediaIds) ? mediaIds : []).map(String).filter(Boolean)
    .filter(function(id, index, all) { return all.indexOf(id) === index; });
  const result = {};
  const missing = [];
  ids.forEach(function(mediaId) {
    const cached = cachedImageMediaV2_(mediaId);
    if (cached) result[mediaId] = cached;
    else missing.push(mediaId);
  });
  if (!missing.length) return result;
  const grouped = {};
  const mediaSheet = db.getSheetByName('Media');
  // Do not read the whole Media sheet to retrieve one small background. A
  // 10 MiB MP3 is stored in hundreds of rows and made every cold title load
  // scan all of that data before the background could be returned.
  missing.forEach(function(mediaId) {
    const sheetLastRow = mediaSheet.getLastRow();
    if (sheetLastRow < 2) return;
    // Search only the ID column. Scanning every cell would inspect the large
    // base64 payload column as well and recreate the original delay.
    const matches = mediaSheet.getRange(2, 1, sheetLastRow - 1, 1)
      .createTextFinder(mediaId).matchEntireCell(true).findAll();
    if (!matches.length) return;
    const rowNumbers = matches.map(function(range) { return range.getRow(); }).sort(function(a, b) { return a - b; });
    const firstRow = rowNumbers[0];
    const lastMatchRow = rowNumbers[rowNumbers.length - 1];
    grouped[mediaId] = mediaSheet.getRange(firstRow, 1, lastMatchRow - firstRow + 1, V2_SHEETS.media.length)
      .getValues()
      .filter(function(row) { return String(row[0] || '') === mediaId; });
  });
  missing.forEach(function(mediaId) {
    const rows = (grouped[mediaId] || []).sort(function(a, b) { return Number(a[5]) - Number(b[5]); });
    if (!rows.length) return;
    const mimeType = String(rows[0][4] || 'image/jpeg');
    const chunks = rows.map(function(row) { return String(row[6] || ''); });
    cacheImageMediaV2_(mediaId, mimeType, chunks);
    result[mediaId] = 'data:' + mimeType + ';base64,' + chunks.join('');
  });
  return result;
}

function mediaCacheKeyV2_(mediaId, suffix) {
  return 'kpv2:media:' + String(mediaId || '') + ':' + String(suffix || '');
}

function cacheImageMediaV2_(mediaId, mimeType, chunks) {
  if (!mediaId || String(mimeType || '').indexOf('image/') !== 0 || !chunks || !chunks.length) return;
  try {
    const values = {};
    chunks.forEach(function(chunk, index) {
      values[mediaCacheKeyV2_(mediaId, 'p' + index)] = String(chunk || '');
    });
    values[mediaCacheKeyV2_(mediaId, 'meta')] = JSON.stringify({ mimeType: mimeType, parts: chunks.length });
    CacheService.getScriptCache().putAll(values, 21600);
  } catch (_) {}
}

function cachedImageMediaV2_(mediaId) {
  try {
    const cache = CacheService.getScriptCache();
    const metaKey = mediaCacheKeyV2_(mediaId, 'meta');
    const rawMeta = cache.get(metaKey);
    if (!rawMeta) return '';
    const meta = JSON.parse(rawMeta);
    const partCount = Number(meta.parts || 0);
    if (!partCount || partCount > 50 || String(meta.mimeType || '').indexOf('image/') !== 0) return '';
    const keys = [];
    for (let index = 0; index < partCount; index += 1) keys.push(mediaCacheKeyV2_(mediaId, 'p' + index));
    const values = cache.getAll(keys);
    const chunks = keys.map(function(key) { return values[key]; });
    if (chunks.some(function(chunk) { return typeof chunk !== 'string'; })) return '';
    return 'data:' + meta.mimeType + ';base64,' + chunks.join('');
  } catch (_) {
    return '';
  }
}

function clearImageMediaCacheV2_(mediaId) {
  if (!mediaId) return;
  try {
    const cache = CacheService.getScriptCache();
    const metaKey = mediaCacheKeyV2_(mediaId, 'meta');
    const rawMeta = cache.get(metaKey);
    const keys = [metaKey];
    if (rawMeta) {
      const partCount = Number((JSON.parse(rawMeta) || {}).parts || 0);
      for (let index = 0; index < Math.min(partCount, 50); index += 1) keys.push(mediaCacheKeyV2_(mediaId, 'p' + index));
    }
    cache.removeAll(keys);
  } catch (_) {}
}

function trashSlideMediaV2_(db, slide) {
  if (!slide) return;
  trashFileV2_(db, slide.photoFileId);
  trashFileV2_(db, slide.backgroundFileId);
  trashFileV2_(db, slide.audioFileId);
  trashFileV2_(db, slide.videoFileId);
  (slide.optionImageIds || []).forEach(function(mediaId) { trashFileV2_(db, mediaId); });
}

function trashFileV2_(db, mediaId) {
  if (!mediaId) return;
  clearImageMediaCacheV2_(mediaId);
  const sheet = db.getSheetByName('Media');
  if (sheet.getLastRow() < 2) return;
  const rows = getBodyValuesV2_(sheet);
  const remaining = rows.filter(function(row) { return String(row[0]) !== String(mediaId); });
  if (remaining.length === rows.length) return;
  const range = sheet.getRange(2, 1, rows.length, V2_SHEETS.media.length);
  range.clearContent();
  if (remaining.length) sheet.getRange(2, 1, remaining.length, V2_SHEETS.media.length).setValues(remaining);
}

function buildWordCloudV2_(responses) {
  const grouped = {};
  responses.forEach(function(row) {
    const word = String(row[3] || '').replace(/\s+/g, ' ').trim();
    if (!word) return;
    const key = word.toLowerCase();
    if (!grouped[key]) grouped[key] = { text: word, count: 0 };
    grouped[key].count += 1;
  });
  const words = Object.keys(grouped).map(function(key) { return grouped[key]; });
  const maximum = words.reduce(function(value, item) { return Math.max(value, item.count); }, 1);
  return words.map(function(item) {
    return { text: item.text, count: item.count, size: maximum <= 1 ? 34 : Math.round(28 + (item.count - 1) * 36 / (maximum - 1)) };
  }).sort(function(a, b) { return b.count - a.count || a.text.toLowerCase().localeCompare(b.text.toLowerCase()); });
}

function buildLinksV2_(event) {
  const base = ScriptApp.getService().getUrl();
  const eventId = encodeURIComponent(event.id);
  const admin = encodeURIComponent(V2_APP.adminToken);
  return {
    home: base + '?mode=host&key=' + admin,
    event: base + '?mode=host&key=' + admin + '&page=event&event=' + eventId,
    slideNew: base + '?mode=host&key=' + admin + '&page=slide&event=' + eventId + '&slide=new',
    conduct: base + '?mode=host&key=' + admin + '&page=run&event=' + eventId,
    participant: base + '?mode=join&event=' + eventId + '&token=' + encodeURIComponent(event.joinToken),
    display: base + '?mode=display&event=' + eventId + '&key=' + encodeURIComponent(event.displayToken)
  };
}

function adminLinksV2_() {
  return { home: ScriptApp.getService().getUrl() + '?mode=host&key=' + encodeURIComponent(V2_APP.adminToken) };
}

function eventStatusLabelV2_(status) {
  if (status === 'running') return 'Идёт';
  if (status === 'completed') return 'Завершено';
  return 'Черновик';
}

function normalizeEventStatusV2_(status) {
  const value = String(status || '');
  return ['draft', 'running', 'completed'].indexOf(value) !== -1 ? value : 'completed';
}

function participantPayloadV2_(db, event, number, token, name) {
  const snapshot = getLiveRuntimeSnapshotV2_(db, event.id);
  return participantPayloadFromSnapshotV2_(snapshot, event, number, token, name);
}

function participantPayloadFromSnapshotV2_(snapshot, event, number, token, name) {
  if (bookFlowContextV2_(snapshot, event)) {
    return buildBookParticipantPayloadV2_(snapshot, event, { number: number, token: token, name: String(name || '') });
  }
  const slides = listSlidesFromSnapshotV2_(snapshot, event.id);
  const state = buildPresentationStateFromSnapshotV2_(snapshot, event.id, false, slides);
  const activeSlide = slides.find(function(slide) { return slide.id === state.slideId; });
  state.excludedBookNumber = participantOwnBookNumberForSlideV2_(snapshot, event, slides, activeSlide, number);
  const participant = { number: number, token: token, name: String(name || ('Участник №' + number)) };
  const response = findResponseFromSnapshotV2_(snapshot, event.id, number, state.slideId);
  const payload = {
    participantNumber: number,
    participantName: participant.name,
    participantToken: token,
    answer: response ? responseAnswerForClientV2_(response.answer, state.type) : emptyAnswerForTypeV2_(state.type),
    otherAnswer: response ? response.otherAnswer : '',
    answered: Boolean(response),
    quizFeedback: quizParticipantFeedbackV2_(snapshot, event, state, participant, response),
    state: state
  };
  const registration = earlyBookRegistrationV2_(slides, event);
  return registration ? Object.assign(payload, { bookRoleRegistration: true },
    bookParticipationDetailsV2_(snapshot, event, registration, number)) : payload;
}

function findParticipantV2_(db, eventId, token) {
  const value = String(token || '');
  const row = getBodyValuesV2_(db.getSheetByName('Participants')).find(function(item) {
    return item[0] === eventId && item[2] === value;
  });
  return row ? {
    number: Number(row[1]), token: String(row[2]),
    name: String(row[4] || ('Участник №' + Number(row[1])))
  } : null;
}

function findResponseV2_(db, eventId, participantNumber, slideId) {
  const row = getBodyValuesV2_(db.getSheetByName('Responses')).find(function(item) {
    return item[0] === eventId && item[1] === slideId && Number(item[2]) === participantNumber;
  });
  return row ? { answer: String(row[3]) } : null;
}

function responsesForSlideV2_(db, eventId, slideId) {
  return getBodyValuesV2_(db.getSheetByName('Responses')).filter(function(row) {
    return row[0] === eventId && row[1] === slideId;
  });
}

function reorderSlideAfterV2_(db, eventId, slideId, positionAfterId) {
  const slides = listSlidesV2_(db, eventId);
  const moving = slides.find(function(slide) { return slide.id === slideId; });
  if (!moving) throw new Error('Слайд не найден.');
  const remaining = slides.filter(function(slide) { return slide.id !== slideId; });
  let index = remaining.length;
  if (positionAfterId === '') index = 0;
  else if (positionAfterId !== '__end__') {
    const afterIndex = remaining.findIndex(function(slide) { return slide.id === positionAfterId; });
    if (afterIndex < 0) throw new Error('Не удалось определить позицию слайда.');
    index = afterIndex + 1;
  }
  remaining.splice(index, 0, moving);
  const titleIndex = remaining.findIndex(function(slide) { return slide.type === 'title'; });
  if (titleIndex > 0) remaining.unshift(remaining.splice(titleIndex, 1)[0]);
  const resultsIndex = remaining.findIndex(function(slide) { return slide.type === 'quiz_results'; });
  if (resultsIndex >= 0 && resultsIndex !== remaining.length - 1) remaining.push(remaining.splice(resultsIndex, 1)[0]);
  const sheet = db.getSheetByName('Slides');
  remaining.forEach(function(slide, order) {
    sheet.getRange(findSlideRowV2_(sheet, eventId, slide.id), 3).setValue(order + 1);
  });
}

function renumberSlidesV2_(db, eventId) {
  const sheet = db.getSheetByName('Slides');
  listSlidesV2_(db, eventId).forEach(function(slide, index) {
    sheet.getRange(findSlideRowV2_(sheet, eventId, slide.id), 3).setValue(index + 1);
  });
}

function deleteResponsesForSlideV2_(db, eventId, slideId) {
  const sheet = db.getSheetByName('Responses');
  for (let row = sheet.getLastRow(); row >= 2; row -= 1) {
    const values = sheet.getRange(row, 1, 1, 2).getValues()[0];
    if (values[0] === eventId && values[1] === slideId) sheet.deleteRow(row);
  }
}

function deleteRowsByEventV2_(sheet, eventId, eventColumn) {
  if (sheet.getLastRow() < 2) return;
  const columnIndex = Number(eventColumn || 1) - 1;
  const rowCount = sheet.getLastRow() - 1;
  const columnCount = sheet.getLastColumn();
  const range = sheet.getRange(2, 1, rowCount, columnCount);
  const values = range.getValues();
  const remaining = values.filter(function(row) { return String(row[columnIndex]) !== String(eventId); });
  if (remaining.length === values.length) return;
  range.clearContent();
  if (remaining.length) sheet.getRange(2, 1, remaining.length, columnCount).setValues(remaining);
}

function setEventRuntimeV2_(db, eventId, changes, preparedRowNumber) {
  const sheet = db.getSheetByName('Events');
  const row = Number(preparedRowNumber) || findEventRowV2_(sheet, eventId);
  const range = sheet.getRange(row, 1, 1, V2_SHEETS.events.length);
  const values = range.getValues()[0];
  if (Object.prototype.hasOwnProperty.call(changes, 'status')) values[4] = changes.status;
  if (Object.prototype.hasOwnProperty.call(changes, 'activeSlideId')) values[8] = changes.activeSlideId;
  if (Object.prototype.hasOwnProperty.call(changes, 'showResults')) values[9] = Boolean(changes.showResults);
  if (Object.prototype.hasOwnProperty.call(changes, 'answersOpen')) values[10] = Boolean(changes.answersOpen);
  if (Object.prototype.hasOwnProperty.call(changes, 'updatedAt')) values[12] = changes.updatedAt;
  if (Object.prototype.hasOwnProperty.call(changes, 'quizResultView')) values[14] = normalizeQuizResultViewV2_(changes.quizResultView);
  if (Object.prototype.hasOwnProperty.call(changes, 'musicEnabled')) values[15] = Boolean(changes.musicEnabled);
  if (Object.prototype.hasOwnProperty.call(changes, 'musicRevision')) values[16] = Number(changes.musicRevision || 0);
  if (Object.prototype.hasOwnProperty.call(changes, 'bookPhase')) values[17] = normalizeBookPhaseV2_(changes.bookPhase);
  if (Object.prototype.hasOwnProperty.call(changes, 'activeBookNumber')) values[18] = changes.activeBookNumber === '' ? '' : Number(changes.activeBookNumber || 0);
  if (Object.prototype.hasOwnProperty.call(changes, 'bookStep')) values[19] = Math.max(0, Number(changes.bookStep || 0));
  if (Object.prototype.hasOwnProperty.call(changes, 'bookReactionsVisible')) values[20] = Boolean(changes.bookReactionsVisible);
  if (Object.prototype.hasOwnProperty.call(changes, 'bookModuleProgress')) values[22] = changes.bookModuleProgress;
  if (Object.prototype.hasOwnProperty.call(changes, 'bookVoteOptions')) values[24] = changes.bookVoteOptions;
  range.setValues([values]);
}

function touchEventV2_(db, eventId) {
  const sheet = db.getSheetByName('Events');
  sheet.getRange(findEventRowV2_(sheet, eventId), 13).setValue(new Date());
}

function findEventRowV2_(sheet, eventId) {
  const id = String(eventId || '');
  const values = getBodyValuesV2_(sheet);
  const index = values.findIndex(function(row) { return String(row[0]) === id; });
  if (index < 0) throw new Error('Мероприятие не найдено.');
  return index + 2;
}

function findSlideRowV2_(sheet, eventId, slideId) {
  const values = getBodyValuesV2_(sheet);
  const index = values.findIndex(function(row) { return row[0] === eventId && row[1] === slideId; });
  if (index < 0) throw new Error('Слайд не найден.');
  return index + 2;
}

function getBodyValuesV2_(sheet) {
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
}

function getEventBodyValuesV2_(sheet, eventId) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  const id = String(eventId || '');
  const firstDataRow = 2;
  const rowCount = sheet.getLastRow() - 1;
  const columnCount = sheet.getLastColumn();
  const ids = sheet.getRange(firstDataRow, 1, rowCount, 1).getDisplayValues();
  const blocks = [];
  let blockStart = -1;
  let blockLength = 0;
  ids.forEach(function(row, index) {
    if (String(row[0]) === id) {
      if (blockStart < 0) blockStart = firstDataRow + index;
      blockLength += 1;
      return;
    }
    if (blockStart >= 0) {
      blocks.push([blockStart, blockLength]);
      blockStart = -1;
      blockLength = 0;
    }
  });
  if (blockStart >= 0) blocks.push([blockStart, blockLength]);
  return blocks.reduce(function(rows, block) {
    return rows.concat(sheet.getRange(block[0], 1, block[1], columnCount).getValues());
  }, []);
}

function ensureStoreV2_() {
  const properties = PropertiesService.getScriptProperties();
  const existingId = properties.getProperty('KP_SPREADSHEET_ID');
  if (existingId) {
    let existing;
    try { existing = SpreadsheetApp.openById(existingId); }
    catch (_) { properties.deleteProperty('KP_SPREADSHEET_ID'); }
    if (existing && properties.getProperty(V2_SCHEMA_VERSION_PROPERTY) === V2_SCHEMA_VERSION) return existing;
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const repeatedId = properties.getProperty('KP_SPREADSHEET_ID');
    if (repeatedId) {
      const repeated = SpreadsheetApp.openById(repeatedId);
      const previousVersion = properties.getProperty(V2_SCHEMA_VERSION_PROPERTY);
      if (previousVersion !== V2_SCHEMA_VERSION) {
        if (previousVersion === '17-book-module-progress' || previousVersion === '18-auto-book-voting') {
          if (previousVersion === '17-book-module-progress') writeHeaderV2_(repeated.getSheetByName('Events'), V2_SHEETS.events);
          writeHeaderV2_(repeated.getSheetByName('Responses'), V2_SHEETS.responses);
        } else migrateStoreV2_(repeated);
        properties.setProperty(V2_SCHEMA_VERSION_PROPERTY, V2_SCHEMA_VERSION);
      }
      return repeated;
    }
    const db = SpreadsheetApp.create('Книжный пульт — данные пилота');
    const events = db.getSheets()[0];
    events.setName('Events');
    const slides = db.insertSheet('Slides');
    const participants = db.insertSheet('Participants');
    const responses = db.insertSheet('Responses');
    const media = db.insertSheet('Media');
    const bookCards = db.insertSheet('BookCards');
    const bookReactions = db.insertSheet('BookReactions');
    writeHeaderV2_(events, V2_SHEETS.events);
    writeHeaderV2_(slides, V2_SHEETS.slides);
    writeHeaderV2_(participants, V2_SHEETS.participants);
    writeHeaderV2_(responses, V2_SHEETS.responses);
    writeHeaderV2_(media, V2_SHEETS.media);
    writeHeaderV2_(bookCards, V2_SHEETS.bookCards);
    writeHeaderV2_(bookReactions, V2_SHEETS.bookReactions);
    const now = new Date();
    events.appendRow([
      V2_APP.legacyEventId, V2_APP.legacyTitle, normalizeStoredDateV2_(now),
      'Сохранённое пилотное мероприятие.', 'completed', V2_APP.adminToken,
      randomTokenV2_('kp-join'), V2_APP.legacyDisplayToken, V2_APP.legacySlideId,
      false, false, now, now, 'poll', 'all', false, 0,
      'collecting', '', 0, false, V2_BOOK_MAX_NUMBER, '', false, ''
    ]);
    slides.appendRow([
      V2_APP.legacyEventId, V2_APP.legacySlideId, 1, 'single_choice', V2_APP.legacyQuestion,
      JSON.stringify({ options: V2_APP.legacyOptions }), ''
    ]);
    properties.setProperty('KP_SPREADSHEET_ID', db.getId());
    properties.setProperty(V2_SCHEMA_VERSION_PROPERTY, V2_SCHEMA_VERSION);
    return db;
  } finally { lock.releaseLock(); }
}

function migrateStoreV2_(db) {
  const events = db.getSheetByName('Events');
  const slides = db.getSheetByName('Slides');
  const participants = db.getSheetByName('Participants');
  const responses = db.getSheetByName('Responses');
  const media = db.getSheetByName('Media') || db.insertSheet('Media');
  const bookCards = db.getSheetByName('BookCards') || db.insertSheet('BookCards');
  const bookReactions = db.getSheetByName('BookReactions') || db.insertSheet('BookReactions');
  if (!events || !slides || !participants || !responses) throw new Error('Хранилище Книжного пульта повреждено.');
  const firstHeader = String(events.getRange(1, 1).getValue() || '');
  const oldHostHeader = String(events.getRange(1, 5).getValue() || '');
  const isLegacy = firstHeader === 'event_id' && oldHostHeader === 'host_token';
  if (isLegacy) {
    const oldRows = events.getLastRow() >= 2
      ? events.getRange(2, 1, events.getLastRow() - 1, Math.max(events.getLastColumn(), 9)).getValues()
      : [];
    writeHeaderV2_(events, V2_SHEETS.events);
    oldRows.forEach(function(row, index) {
      const eventId = String(row[0] || V2_APP.legacyEventId);
      const created = row[6] || new Date();
      events.getRange(index + 2, 1, 1, V2_SHEETS.events.length).setValues([[
        eventId,
        String(row[1] || V2_APP.legacyTitle),
        normalizeStoredDateV2_(row[2] || created),
        eventId === V2_APP.legacyEventId
          ? 'Сохранённое пилотное мероприятие «Литературные пироги».'
          : 'Сохранённое мероприятие.',
        'completed',
        String(row[4] || V2_APP.adminToken),
        randomTokenV2_('kp-join'),
        String(row[5] || V2_APP.legacyDisplayToken),
        String(row[8] || ''),
        asBooleanV2_(row[7]),
        false,
        created,
        new Date(),
        'poll',
        'all',
        false,
        0,
        'collecting',
        '',
        0,
        false,
        V2_BOOK_MAX_NUMBER,
        '',
        false,
        ''
      ]]);
    });
  } else {
    writeHeaderV2_(events, V2_SHEETS.events);
    const rows = getBodyValuesV2_(events);
    rows.forEach(function(row, index) {
      let changed = false;
      const copy = row.slice(0, V2_SHEETS.events.length);
      while (copy.length < V2_SHEETS.events.length) copy.push('');
      if (!copy[3]) { copy[3] = 'Сохранённое мероприятие.'; changed = true; }
      if (!copy[5]) { copy[5] = V2_APP.adminToken; changed = true; }
      if (!copy[6]) { copy[6] = randomTokenV2_('kp-join'); changed = true; }
      if (!copy[7]) { copy[7] = randomTokenV2_('kp-display'); changed = true; }
      if (!copy[11]) { copy[11] = new Date(); changed = true; }
      if (!copy[12]) { copy[12] = copy[11]; changed = true; }
      const mode = normalizeEventModeV2_(copy[13]);
      if (copy[13] !== mode) { copy[13] = mode; changed = true; }
      const resultView = normalizeQuizResultViewV2_(copy[14]);
      if (copy[14] !== resultView) { copy[14] = resultView; changed = true; }
      const musicEnabled = asBooleanV2_(copy[15]);
      if (copy[15] !== musicEnabled) { copy[15] = musicEnabled; changed = true; }
      const musicRevision = Number(copy[16] || 0);
      if (copy[16] !== musicRevision) { copy[16] = musicRevision; changed = true; }
      const bookPhase = normalizeBookPhaseV2_(copy[17]);
      if (copy[17] !== bookPhase) { copy[17] = bookPhase; changed = true; }
      const activeBookNumber = copy[18] === '' ? '' : Number(copy[18] || 0);
      if (copy[18] !== activeBookNumber) { copy[18] = activeBookNumber; changed = true; }
      const bookStep = Math.max(0, Number(copy[19] || 0));
      if (copy[19] !== bookStep) { copy[19] = bookStep; changed = true; }
      const bookReactionsVisible = asBooleanV2_(copy[20]);
      if (copy[20] !== bookReactionsVisible) { copy[20] = bookReactionsVisible; changed = true; }
      const bookCount = normalizeEventBookCountV2_(copy[21]);
      if (copy[21] !== bookCount) { copy[21] = bookCount; changed = true; }
      const status = normalizeEventStatusV2_(copy[4]);
      if (copy[4] !== status) { copy[4] = status; changed = true; }
      if (changed) events.getRange(index + 2, 1, 1, V2_SHEETS.events.length).setValues([copy]);
    });
  }
  writeHeaderV2_(slides, V2_SHEETS.slides);
  migrateBoundBookNumberSlidesV2_(events, slides);
  writeHeaderV2_(participants, V2_SHEETS.participants);
  writeHeaderV2_(responses, V2_SHEETS.responses);
  writeHeaderV2_(media, V2_SHEETS.media);
  writeHeaderV2_(bookCards, V2_SHEETS.bookCards);
  writeHeaderV2_(bookReactions, V2_SHEETS.bookReactions);
  const participantRows = getBodyValuesV2_(participants);
  participantRows.forEach(function(row, index) {
    if (row[4]) return;
    const number = Number(row[1]) || index + 1;
    participants.getRange(index + 2, 5).setValue('Участник №' + number);
  });
  removeUnsupportedSlidesV2_(db);
  listEventsV2_(db).forEach(function(event) {
    let eventSlides = listSlidesV2_(db, event.id);
    if (!eventSlides.some(function(slide) { return slide.type === 'title'; })) {
      const titleSlideId = 'slide-' + compactUuidV2_();
      slides.appendRow([
        event.id, titleSlideId, eventSlides.length + 1, 'title', event.title,
        JSON.stringify({ applyBackgroundAll: false, backgroundFileId: '', backgroundDisabled: false }), ''
      ]);
      reorderSlideAfterV2_(db, event.id, titleSlideId, '');
      eventSlides = listSlidesV2_(db, event.id);
    }
    if (eventSlides.length && !eventSlides.some(function(slide) { return slide.id === event.activeSlideId; })) {
      setEventRuntimeV2_(db, event.id, { activeSlideId: eventSlides[0].id });
    }
    if (!eventSlides.length && event.activeSlideId) setEventRuntimeV2_(db, event.id, { activeSlideId: '' });
  });
}

function removeUnsupportedSlidesV2_(db) {
  const slideSheet = db.getSheetByName('Slides');
  const responseSheet = db.getSheetByName('Responses');
  const removed = {};
  for (let row = slideSheet.getLastRow(); row >= 2; row -= 1) {
    const values = slideSheet.getRange(row, 1, 1, 4).getValues()[0];
    const eventId = String(values[0] || '');
    const slideId = String(values[1] || '');
    const type = String(values[3] || '');
    if (V2_SUPPORTED_SLIDE_TYPES.indexOf(type) !== -1) continue;
    removed[eventId + '\u0000' + slideId] = true;
    slideSheet.deleteRow(row);
  }
  for (let row = responseSheet.getLastRow(); row >= 2; row -= 1) {
    const values = responseSheet.getRange(row, 1, 1, 2).getValues()[0];
    if (removed[String(values[0] || '') + '\u0000' + String(values[1] || '')]) responseSheet.deleteRow(row);
  }
  listEventsV2_(db).forEach(function(event) {
    const remaining = listSlidesV2_(db, event.id);
    remaining.forEach(function(slide, index) {
      slideSheet.getRange(findSlideRowV2_(slideSheet, event.id, slide.id), 3).setValue(index + 1);
    });
    const activeExists = remaining.some(function(slide) { return slide.id === event.activeSlideId; });
    if (!activeExists) {
      const changes = {
        activeSlideId: remaining.length ? remaining[0].id : '',
        showResults: false,
        answersOpen: false,
        updatedAt: new Date()
      };
      if (!remaining.length && event.status === 'running') changes.status = 'completed';
      setEventRuntimeV2_(db, event.id, changes);
      if (!remaining.length && event.status === 'running') {
        deleteRowsByEventV2_(db.getSheetByName('Participants'), event.id);
        deleteRowsByEventV2_(responseSheet, event.id);
      }
    }
  });
}

function writeHeaderV2_(sheet, columns) {
  sheet.getRange(1, 1, 1, columns.length).setValues([columns]);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, columns.length).setFontWeight('bold').setBackground('#efe7db');
}

function requireAdminV2_(token) {
  if (String(token || '') !== V2_APP.adminToken) throw new Error('Ссылка администратора недействительна.');
}

function requireAdminEventV2_(db, eventId) {
  const event = readEventV2_(db, eventId);
  if (event.adminToken !== V2_APP.adminToken) throw new Error('Нет доступа к мероприятию.');
  return event;
}

function requireJoinV2_(event, token) {
  if (!event.joinToken || String(token || '') !== event.joinToken) throw new Error('Ссылка участника недействительна.');
}

function requireDisplayV2_(event, token) {
  if (!event.displayToken || String(token || '') !== event.displayToken) throw new Error('Ссылка экрана недействительна.');
}

function requireEditableEventV2_(event) {
  if (event.status === 'running') throw new Error('Во время проведения редактирование заблокировано.');
}

function requireRunningEventV2_(event) {
  if (event.status !== 'running') throw new Error('Мероприятие сейчас не проводится.');
}

function cleanTextV2_(value) {
  return String(value || '').replace(/\s+/g, ' ').trim();
}

function cleanParticipantNameV2_(value) {
  const name = cleanTextV2_(value);
  if (!name) throw new Error('Введите своё имя.');
  if (name.length > 40) throw new Error('Сократите имя до 40 символов.');
  return name;
}

function asBooleanV2_(value) {
  return value === true || String(value).toLowerCase() === 'true';
}

function normalizeStoredDateV2_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, Session.getScriptTimeZone() || 'Europe/Moscow', 'yyyy-MM-dd');
  }
  const text = String(value || '').trim();
  const match = text.match(/^\d{4}-\d{2}-\d{2}/);
  return match ? match[0] : Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Europe/Moscow', 'yyyy-MM-dd');
}

function compactUuidV2_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 14);
}

function randomTokenV2_(prefix) {
  return prefix + '-' + Utilities.getUuid().replace(/-/g, '').slice(0, 20);
}

// Explicit reopening for Pies polls only. Existing responses are never removed.
function reopenPiesAnswersV176(adminToken, eventId, expectedSlideId) {
  requireAdminV2_(adminToken);
  if (String(eventId || '') !== 'event-8d23f0cea4d646') throw new Error('Повторное открытие доступно только в «Литературных пирогах».');
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = refreshLiveRuntimeSnapshotIfChangedV2_(db, eventId);
    const index = snapshot.events.findIndex(function(row) { return String(row[0]) === String(eventId); });
    if (index < 0) throw new Error('Мероприятие не найдено.');
    const event = parseEventRowV2_(snapshot.events[index]);
    if (event.adminToken !== V2_APP.adminToken) throw new Error('Нет доступа к мероприятию.');
    requireRunningEventV2_(event);
    if (!expectedSlideId || String(expectedSlideId) !== event.activeSlideId) throw new Error('Слайд уже изменился. Проверьте текущий вопрос.');
    const slide = listSlidesFromSnapshotV2_(snapshot, event.id).find(function(item) { return item.id === event.activeSlideId; });
    if (!slide || ['single_choice', 'multiple_choice'].indexOf(slide.type) < 0) throw new Error('Повторно открыть можно только вопрос с выбором ответа.');
    const bookOptions = frozenBookVoteOptionsV2_(event, slide);
    if (bookOptions && !bookOptions.length) throw new Error('Для этого голосования нет книг.');
    if (event.answersOpen && !event.showResults) return buildConductStateV2_(db, event.id, snapshot);
    const changes = {answersOpen:true, showResults:false, updatedAt:new Date()};
    setEventRuntimeV2_(db, event.id, changes, index + 2);
    applyEventRuntimeToSnapshotV2_(snapshot, index, changes);
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    return buildConductStateV2_(db, event.id, snapshot);
  });
}

// Fetch the Pies full-screen picture without reading any audio payload.
function getPiesFullImagePictureV176(eventId, displayToken, slideId) {
  if (String(eventId || '') !== 'event-8d23f0cea4d646' || String(slideId || '') !== 'slide-b41a9dce9f0049') throw new Error('Этот экран недоступен.');
  const db = ensureStoreV2_();
  const event = readEventV2_(db, eventId);
  requireDisplayV2_(event, displayToken);
  const slide = listSlidesV2_(db, event.id).find(function(item) { return item.id === String(slideId); });
  if (!slide || slide.type !== 'full_image') throw new Error('Полноэкранный слайд не найден.');
  return {slideId:slide.id, photo:fileDataUrlV2_(db, slide.photoFileId)};
}

// Text-only correction for one Bingo warmup; keep stored rows and game rules intact.
const slideParserBeforeBingoTenseV176 = parseSlideRowV2_;
parseSlideRowV2_ = function(row) {
  const slide = slideParserBeforeBingoTenseV176(row);
  if (String(row[0]) !== 'event-dec60d1f75df4a' || slide.id !== 'slide-50a5fd2c63694d') return slide;
  slide.title = slide.title.replace('Куда исчезли каникулы?', 'Куда исчезают каникулы?');
  const replacements = [
    ['Как ваша семья провела каникулы?', 'Как ваша семья проводит каникулы?'],
    ['Активно путешествовали и гуляли.', 'Активно путешествуем и гуляем.'],
    ['Читали книги и смотрели фильмы.', 'Читаем книги и смотрим фильмы.'],
    ['Ходили в гости и принимали гостей.', 'Ходим в гости и принимаем гостей.'],
    ['Отдыхали от всего и всех.', 'Отдыхаем от всего и всех.'],
    ['Пока не поняли, куда исчезли каникулы.', 'Пока не понимаем, куда исчезают каникулы.']
  ];
  replacements.forEach(function(pair) { slide.mainText = slide.mainText.replace(pair[0], pair[1]); });
  return slide;
};

// Explicit reopening for Bingo quizzes only. Existing responses are never removed.
function reopenBingoAnswersV176(adminToken, eventId, expectedSlideId) {
  requireAdminV2_(adminToken);
  if (String(eventId || '') !== 'event-dec60d1f75df4a') throw new Error('Повторное открытие доступно только в семейном бинго.');
  const db = ensureStoreV2_();
  return withRuntimeLockV2_(function() {
    const snapshot = refreshLiveRuntimeSnapshotIfChangedV2_(db, eventId);
    const index = snapshot.events.findIndex(function(row) { return String(row[0]) === String(eventId); });
    if (index < 0) throw new Error('Мероприятие не найдено.');
    const event = parseEventRowV2_(snapshot.events[index]);
    if (event.adminToken !== V2_APP.adminToken) throw new Error('Нет доступа к мероприятию.');
    requireRunningEventV2_(event);
    if (!expectedSlideId || String(expectedSlideId) !== event.activeSlideId) throw new Error('Слайд уже изменился. Проверьте текущий вопрос.');
    const slide = listSlidesFromSnapshotV2_(snapshot, event.id).find(function(item) { return item.id === event.activeSlideId; });
    if (!slide || ['quiz_single', 'quiz_multiple', 'quiz_free_text'].indexOf(slide.type) < 0) throw new Error('Повторно открыть можно только вопрос викторины.');
    if (event.answersOpen && !event.showResults) return buildConductStateV2_(db, event.id, snapshot);
    const changes = {answersOpen:true, showResults:false, updatedAt:new Date()};
    setEventRuntimeV2_(db, event.id, changes, index + 2);
    applyEventRuntimeToSnapshotV2_(snapshot, index, changes);
    cacheLiveRuntimeSnapshotV2_(snapshot, event.id, true);
    return buildConductStateV2_(db, event.id, snapshot);
  });
}

// Text override for one unscored family warmup only.
const slideParserBeforeFamilyWarmupV176=parseSlideRowV2_;
parseSlideRowV2_=function(row){
  const slide=slideParserBeforeFamilyWarmupV176(row);
  if(String(row[0])==='event-dec60d1f75df4a'&&slide.id==='slide-266b0b2442c048'){
    slide.title='Кто в вашей семье обычно готовит праздник?';
    slide.mainText='1. Мама\n2. Папа\n3. Бабушка\n4. Дедушка\n5. Дети\n6. Кот\n7. Все вместе';
  }
  return slide;
};

const slideParserBeforeNumbersWordingV176=parseSlideRowV2_;
parseSlideRowV2_=function(row){
  const slide=slideParserBeforeNumbersWordingV176(row);
  if(String(row[0])==='event-dec60d1f75df4a'&&slide.id==='slide-2a70ae16d59141')
    slide.title=slide.title.replace('Подставьте числа из названий.','Подставьте числа из названий и решите пример.');
  return slide;
};
