(function (root) {
  'use strict';

  const latin = "qwertyuiop[]asdfghjkl;'zxcvbnm,.`";
  const russian = 'йцукенгшщзхъфывапролджэячсмитьбюё';
  const latinShift = 'QWERTYUIOP{}ASDFGHJKL:"ZXCVBNM<>~';
  const russianShift = russian.toUpperCase();
  const maxLength = 32;
  const eligible = /^[a-zа-яё0-9\[\]{};:'",.<>`~!?()«»\/-]+$/iu;
  const terminal = /[.,;:!?)]$/u;
  const englishWord = /^[a-z]+(?:'[a-z]+)*$/u;
  const russianWord = /^[а-яё]+$/u;
  const shortEnglish = new Set('a i am an as at be by do go he if in is it me my no of oh on or ox so to up us we'.split(' '));
  const shortRussian = new Set('а в и к о с у я вы да до её ее за из им их ко ли мы на не ни но об он от по со то ты уж'.split(' '));
  const technical = {
    en: new Set('ACL AI API ASCII BIOS CDN CI CLI CPU CRM CSS CSV DB DHCP DNS Docker FAQ FTP FTPS GPU GUI HTML HTTP HTTPS ID IMAP IP IPv4 IPv6 ISO JSON JWT KPI LDAP Linux LTE MAC MFA MQTT NAS NFC NTP OAuth OCR OS OTP PDF PIN POP3 QA RAID RAM README REST RDP ROM RPC SAML SBOM SCP SDK SFTP SHA1 SHA256 SHA512 SIEM SLA SMB SMTP SNMP SQL SSD SSH SSL SSO TCP TFTP TLS TTL TXT UDP UI URI URL USB UTF-8 UTC UUID UX VLAN VM VPN WAN WebDAV Wi-Fi XML YAML'.toLowerCase().split(' ')),
    ru: new Set('АСУ БД ГОСТ ИБ ИБП ИНН ИТ КБ КЭП ЛВС МБ НДС ОЗУ ОС ОТК ПДн ПО ПК РФ СУБД ТЗ УКЭП ФИО ФНС ЦОД ЭВМ ЭДО ЭП'.toLowerCase().split(' ')),
  };
  const russianTechnicalWords = new Set('токен токена токену токеном токене токены токенов токенами кеш кэш кеша кэша бэкап бэкапа деплой деплоя репозиторий репозитория коммит коммита контейнер контейнера кластер кластера'.split(' '));
  const englishTechnicalWords = new Set('runbook runbooks webhook webhooks rollback rollbacks failover failovers checksum checksums subnet subnets runtime retry retries endpoint endpoints timeout timeouts deploy deployment release backup incident dashboard monitoring session request response'.split(' '));
  // Small, curated lists of common prose words used to rank dictionary collisions.
  const common = {
    en: new Set(('a an and are as at be been but by can could did do does for from get give go had has have he her here him his how i if in is it its just know like make may me more most my need no not now of on one only or other our out said same see she should so some than that the their them then there these they this time to too two up us use very want was way we were what when where which who will with work works would yes you your also after before because during until even however').split(' ')),
    ru: new Set(('а без был была были было быть в вам вас весь во вот все всё вы где да даже для до его её ее если ещё еще же за здесь и из или им их к как ко когда кто ли мне мог можно мой мы на над нам нас наш не него неё нее нет ни но ну о об один он она они оно от по под после потому при про с сам себе себя со так там тот тут ты у уже чем через что чтобы это этот я очень надо теперь тоже только об этом').split(' ')),
  };
  const contextualEnglish = new Set('the key log file open run save port send read help use check'.split(' '));
  const contextualRussian = new Set('ищи найди введи нажми открой сохрани запусти укажи проверь выбери отправь'.split(' '));

  function mapping(from, to, shiftedFrom, shiftedTo) {
    const table = Object.create(null);
    for (let i = 0; i < from.length; i++) {
      table[from[i]] = to[i];
      table[shiftedFrom[i]] = shiftedTo[i];
    }
    return table;
  }
  const toRussian = mapping(latin, russian, latinShift, russianShift);
  const toEnglish = mapping(russian, latin, russianShift, latinShift);

  function contains(words, word) {
    let first = 0;
    let last = words.length;
    while (first < last) {
      const middle = (first + last) >>> 1;
      if (words[middle] < word) first = middle + 1;
      else last = middle;
    }
    return words[first] === word;
  }

  function translate(word, table) {
    let result = '';
    for (let i = 0; i < word.length; i++) {
      const char = word[i];
      const letter = table[char] || (/^[0-9-]$/u.test(char) ? char : '');
      if (!letter) return '';
      result += letter;
    }
    return result;
  }

  function createCorrector(words) {
    const morph = words.ruMorph;
    const tests = new Map();
    const morphCache = new Map();

    function matchAffix(word, groups, prefix) {
      for (let length = 0; length <= Math.min(15, word.length); length++) {
        const edge = prefix ? word.slice(0, length) : word.slice(word.length - length);
        const rules = Object.hasOwn(groups, edge) && groups[edge];
        if (!rules) continue;
        const stem = prefix ? word.slice(length) : word.slice(0, word.length - length);
        for (let index = 0; index < rules.length; index += 3) {
          const base = prefix ? rules[index] + stem : stem + rules[index];
          const flags = Object.hasOwn(morph.flags, base) && morph.flags[base];
          if (!flags || !flags.includes(rules[index + 1])) continue;
          const condition = rules[index + 2];
          if (!condition) return true;
          const pattern = prefix ? '^' + condition : condition + '$';
          if (!tests.has(pattern)) tests.set(pattern, new RegExp(pattern, 'u'));
          if (tests.get(pattern).test(base)) return true;
        }
      }
      return false;
    }

    function russianForm(word) {
      if (contains(words.ru, word)) return true;
      if (!morph) return false;
      if (morphCache.has(word)) return morphCache.get(word);
      const known = matchAffix(word, morph.suffixes, false) || matchAffix(word, morph.prefixes, true);
      if (morphCache.size >= 2048) morphCache.clear();
      morphCache.set(word, known);
      return known;
    }

    function languageOf(word) {
      const lower = word.toLowerCase();
      if (technical.en.has(lower)) return 'en';
      if (technical.ru.has(lower)) return 'ru';
      if (englishWord.test(lower) && (englishTechnicalWords.has(lower) || contains(words.en, lower))) return 'en';
      if (russianWord.test(lower) && (russianTechnicalWords.has(lower) || russianForm(lower)
          || (lower.includes('ё') && russianForm(lower.replaceAll('ё', 'е'))))) return 'ru';
      return '';
    }

    function convert(word) {
      const russian = translate(word, toRussian);
      const english = russian ? '' : translate(word, toEnglish);
      const text = russian || english;
      if (!text) return null;
      const lower = text.toLowerCase();
      const language = russian ? 'ru' : 'en';
      const shortWords = russian ? shortRussian : shortEnglish;
      if (technical[language].has(lower)) return {language, text, needsContext: false};
      if (text !== lower && text !== text.toUpperCase()
          && text !== lower[0].toUpperCase() + lower.slice(1)) return null;
      if (text.length < 3 ? !shortWords.has(lower) : languageOf(text) !== language) return null;
      return {language, text, needsContext: text.length === 1};
    }

    return function inspect(token, activeLayout = '') {
      if (!token || token.length > maxLength || !eligible.test(token)) return null;
      const trimmed = token.startsWith('(') || token.startsWith('«') ? token.slice(1) : token;
      const head = token.slice(0, token.length - trimmed.length);
      const core = trimmed.replace(/[.,;:!?)»]+$/u, '') || trimmed;
      const language = languageOf(trimmed) || languageOf(core);
      const lower = core.toLowerCase();
      const neutral = Boolean(language && technical[language].has(lower));
      const commonSource = Boolean(language && common[language].has(lower));
      const known = {language, neutral, common: commonSource};
      // Dictionaries store isolated alphabet letters. Only reinterpret one after a
      // confirmed correction in the opposite layout, and preserve real short words.
      const sourceShortWords = language === 'en' ? shortEnglish : shortRussian;
      const weakShortWord = !neutral && core.length <= 2 && activeLayout !== language
        && !sourceShortWords.has(core.toLowerCase());
      const contextual = language === 'ru'
        ? contextualEnglish.has(translate(core, toEnglish).toLowerCase())
        : language === 'en' && core === core.toLowerCase()
          && contextualRussian.has(translate(core, toRussian));
      const preferred = language && !neutral && !commonSource && core.length >= 3
        && (language === 'ru'
          ? common.en.has(translate(core, toEnglish).toLowerCase())
          : common.ru.has(translate(core, toRussian).toLowerCase()));
      const upperAcronym = !neutral && core.length >= 3 && core === core.toUpperCase();
      if (language && !weakShortWord && !contextual && !preferred && !upperAcronym) return known;
      let word = trimmed;
      // A punctuation key can produce a letter in the other layout. Try the whole word first.
      for (let count = 0; count <= 3; count++) {
        const converted = convert(word);
        const preferredCandidate = preferred && converted && common[converted.language].has(converted.text.toLowerCase());
        if (converted && (!language || weakShortWord || contextual || preferredCandidate
            || (upperAcronym && technical[converted.language].has(converted.text.toLowerCase())))) {
          const needsEvidence = Boolean(language && (weakShortWord || contextual || preferredCandidate));
          return {...converted, needsContext: converted.needsContext || needsEvidence,
            requiresConversion: needsEvidence,
            sourceLanguage: language,
            preferWithNativeContext: Boolean(preferredCandidate),
            text: head + converted.text + trimmed.slice(word.length)};
        }
        if (!terminal.test(word) && !word.endsWith('»')) break;
        word = word.slice(0, -1);
      }
      return language ? known : null;
    };
  }

  const engine = {createCorrector, maxLength};
  if (typeof module === 'object' && module.exports) module.exports = engine;
  else root.R7LayoutEngine = engine;
})(globalThis);
