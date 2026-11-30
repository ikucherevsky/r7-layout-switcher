import {cp, mkdir, readFile, writeFile} from 'node:fs/promises';
import {join, resolve} from 'node:path';

const plugin = join(import.meta.dirname, 'plugin');
const r7 = resolve(process.argv[2] || join(process.env.ProgramFiles, 'R7-Office', 'Editors'));
const target = join(process.env.LOCALAPPDATA, 'R7-Office', 'Editors', 'data', 'sdkjs-plugins',
  '{66210DF1-B3B3-4CE8-83E1-90E41965983E}');
const bootstrap = join(r7, 'editors', 'sdkjs-plugins', 'v1', 'plugins.js');

async function englishAffixes(path) {
  const aliases = [null];
  const rules = new Map();
  for (const line of (await readFile(path, 'latin1')).split(/\r?\n/u)) {
    const [type, flag, strip, addition, condition] = line.split(/\s+/u);
    if (type === 'AF' && strip === '#') aliases.push(flag.split(','));
    if ((type !== 'SFX' && type !== 'PFX') || !condition) continue;
    const suffix = type === 'SFX';
    const removed = strip === '0' ? '' : strip;
    const added = addition.split('/')[0];
    const test = new RegExp(suffix ? condition + '$' : '^' + condition, 'u');
    const group = rules.get(flag) ?? [];
    group.push({suffix, removed, added: added === '0' ? '' : added, test});
    rules.set(flag, group);
  }
  return {aliases, rules};
}

async function russianMorphology(path) {
  const flags = Object.create(null);
  const prefixes = Object.create(null);
  const suffixes = Object.create(null);
  const [dictionary, affixes] = await Promise.all([
    readFile(path, 'utf8'), readFile(path.replace(/\.dic$/u, '.aff'), 'utf8'),
  ]);
  for (const line of dictionary.split(/\r?\n/u)) {
    const [lemma, ids] = line.split(/[\s/]/u, 2);
    if (ids && /^[а-яё]+$/iu.test(lemma) && /^\d+(?:,\d+)*$/u.test(ids)) {
      const word = lemma.toLowerCase();
      flags[word] = (flags[word] ?? ',') + ids + ',';
    }
  }
  const seen = new Set();
  for (const line of affixes.split(/\r?\n/u)) {
    const [kind, id, strip, addition, pattern] = line.trim().split(/\s+/u);
    if ((kind !== 'SFX' && kind !== 'PFX') || !addition || strip === 'Y' || strip === 'N') continue;
    const appended = (pattern ? addition : '0').split('/')[0].replace(/^0$/u, '');
    const removed = strip.replace(/^0$/u, '');
    const condition = pattern || addition;
    if (!/^[а-яё]*$/u.test(appended + removed)) continue;
    const key = [kind, id, appended, removed, condition].join('/');
    if (seen.has(key)) continue;
    seen.add(key);
    const group = kind === 'PFX' ? prefixes : suffixes;
    (group[appended] ??= []).push(removed, ',' + id + ',', condition === '.' ? '' : condition);
  }
  return {flags, prefixes, suffixes};
}

async function dictionary(locale, alphabet) {
  const path = join(r7, 'dictionaries', locale, locale + '.dic');
  const english = locale === 'en_US';
  const data = await readFile(path, english ? 'latin1' : 'utf8');
  const affixes = english ? await englishAffixes(path.replace(/\.dic$/u, '.aff')) : null;
  const words = new Set();
  for (const entry of data.split(/\r?\n/u)) {
    const [base, alias] = entry.split(/[\s/]/u, 2);
    const lemma = base.toLowerCase();
    if (!alphabet.test(lemma)) continue;
    words.add(lemma);
    if (!affixes || base !== lemma) continue;
    for (const flag of affixes.aliases[Number(alias)] ?? []) {
      for (const rule of affixes.rules.get(flag) ?? []) {
        if (!rule.test.test(lemma)) continue;
        const {suffix, removed, added} = rule;
        const form = suffix
          ? lemma.endsWith(removed) && lemma.slice(0, lemma.length - removed.length) + added
          : lemma.startsWith(removed) && added + lemma.slice(removed.length);
        if (form && alphabet.test(form)) words.add(form);
      }
    }
  }
  if (words.size < 1000) throw new Error('Не удалось прочитать словарь ' + path);
  return words;
}

const [en, ru, sdk, ruMorph] = await Promise.all([
  dictionary('en_US', /^(?=.{1,32}$)[a-z]+(?:'[a-z]+)*$/u),
  dictionary('ru_RU', /^[а-яё]{1,32}$/u),
  readFile(bootstrap),
  russianMorphology(join(r7, 'dictionaries', 'ru_RU', 'ru_RU.dic')),
]);

// Common independent words and contractions can be absent from the spelling lists.
for (const word of "a i so hello world thanks please welcome morning evening working works files documents spreadsheets slides presentations settings myself yourself himself herself itself ourselves yourselves themselves i'm you're he's she's it's we're they're i've you've we've they've i'll you'll we'll they'll don't doesn't didn't can't couldn't won't wouldn't shouldn't isn't aren't wasn't weren't that's what's who's let's".split(' ')) en.add(word);
for (const word of 'а в и к о с у я привет здравствуйте спасибо пожалуйста хорошо сегодня раскладка редакторы документы таблицы презентации работает проверка'.split(' ')) ru.add(word);
const words = {en: Array.from(en).sort(), ru: Array.from(ru).sort(), ruMorph};

await mkdir(target, {recursive: true});
await writeFile(join(target, 'plugins.js'), sdk);
await writeFile(join(target, 'dictionary.js'), 'window.R7LayoutDictionary = ' + JSON.stringify(words) + ';\n');
await cp(plugin, target, {recursive: true});
console.log('Автораскладка установлена в ' + target);
console.log('Словарные формы: EN ' + en.size + ', RU ' + ru.size);
