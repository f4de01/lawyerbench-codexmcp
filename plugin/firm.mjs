// 律所信息在一个案件里怎样用：人沿用哪几位要先问；本案补出来的，问以后的案件用不用。
import { carried, changed, docsOf, has, lawyerSaid, norm } from './evidence.mjs';
import { courtSays } from './intake.mjs';
import { firmInfo, labelsOf, nfc, rowsOf, setFirmInfo, today, writtenOf } from './store.mjs';

// 各项给律师看的名称，和在文书的依据里叫什么。
const ITEMS = {
  name: ['律所名称', '管理人机构', '清算组机构'],
  address: ['律所地址', '律所地址'],
  phone: ['律所电话', '律所电话'],
  postcode: ['律所邮编', '律所邮编'],
  lead: ['负责人', '管理人负责人', '清算组负责人'],
  members: ['团队成员', '管理人团队'],
  contacts: ['联系人', '债权申报联系人'],
};
const PEOPLE = ['lead', 'members', 'contacts'];
const list = (x) => [x ?? []].flat();
export const peopleText = (x) => list(x).map((p) => [p.name, p.phone].filter(Boolean).join(' ')).join('、');

const factsOf = (key) => ITEMS[key].slice(1);

// 本案勾选的那几位现在还算不算：之后单独定过（decide）、在 Word 里改过的，以那次为准。
const standing = (c, key) => c.people?.[key] && !factsOf(key).some((name) => c.decided.some((d) => d.name === name) || carried(c, name)?.source.endsWith('（律师改过）'));
// 写进文书的依据，连同电话。names 是这份文书要用到的名称。
export function peopleIn(c, names) {
  const said = { source: `律师 ${c.people?.on}`, settled: true };
  const all = PEOPLE.filter((key) => standing(c, key)).flatMap((key) => factsOf(key).filter((name) => names.includes(name)).flatMap((name) => list(c.people[key]).flatMap((p) =>
    [{ name, value: p.name, ...said }, ...(p.phone ? [{ name: `${p.name}电话`, value: p.phone, ...said }] : [])])));
  return [...new Map(all.map((e) => [`${e.name}|${e.value}`, e])).values()]; // 一个人可能占两项
}
export const peopleLines = (c) => PEOPLE.filter((key) => standing(c, key)).map((key) => `- ${ITEMS[key][0]}：${peopleText(c.people[key]) || '不沿用'}`);
// 重新定了人，这份文书里写的还是以前定的。
export function peopleDue(c, n, text) {
  return PEOPLE.filter((key) => standing(c, key)).flatMap((key) => factsOf(key).flatMap((name) => {
    const now = list(c.people[key]).map((p) => p.name);
    const old = n.used.filter((e) => e.name === name && e.source.startsWith('律师 ') && !now.includes(e.value) && has(text, e.value)).map((e) => e.value);
    return old.length && now.length ? [`${name}由「${old.join('、')}」改成「${now.join('、')}」`] : [];
  }));
}
// 「本案沿用这几位吗」要问哪几项。定过的不再问；本案已有写法的那一项不问。
export function peopleToAsk(c) {
  const firm = firmInfo();
  return PEOPLE.map((key) => ({ key, item: ITEMS[key][0], names: factsOf(key), people: list(firm[key]) }))
    .filter(({ key, names, people }) => people.length && !c.people?.[key] && !names.some((name) => carried(c, name) ?? courtSays(c, name)));
}
// 律师定了本案用哪几位。没写电话的，照律所信息里同名的那位补。
export function setPeople(c, given) {
  const firm = firmInfo();
  const known = PEOPLE.flatMap((key) => list(firm[key]));
  const keys = PEOPLE.filter((key) => given[key]);
  c.people = { ...c.people, on: today(), ...Object.fromEntries(keys.map((key) => [key, list(given[key]).map((p) => {
    const name = nfc(p?.name);
    if (!name) throw new Error('people 每一位都要有姓名');
    const phone = nfc(p.phone) || known.find((x) => x.name === name && x.phone)?.phone;
    return { name, ...(phone && { phone }) };
  })])) };
  c.decided = c.decided.filter((d) => !keys.some((key) => ITEMS[key].includes(d.name)));
}

// ---- 以后的案件都用这个吗 ----

const OTHERS = /债务人|债权人|申报人|申请人|买受|被调查|法院|保证人|法定代表人|财务负责人|竞买/;
const PHONE = /\+?\d[\d -]{5,}\d/;
// 某一行写的是哪一项。只认写明是谁的：人要写着「负责人」「联系人」，地址电话要挨着管理人或律所，见 ours。
const after = (row, label, value) => new RegExp(`${label}(?:\\s*·\\s*姓名)?\\s*[:：]\\s*(${value})`, 'u').exec(row)?.[1].trim();
const person = (row, label) => {
  const name = after(row, label, '[\\p{Script=Han}·]{2,4}(?![\\p{Script=Han}·])');
  return name && [name, after(row, '电话', PHONE.source)].filter(Boolean).join(' ');
};
const READ = {
  name: (row) => /([\p{Script=Han}()（）]{2,30}律师事务所)/u.exec(row)?.[1].replace(/^.*(?:指定|委托|接受|由|为|是)/, ''),
  address: (row, ours) => ours && after(row, '地址', '[^\\s，。；,;]{4,60}'),
  phone: (row, ours) => ours && !/联系人|负责人/.test(row) && after(row, '电话', PHONE.source),
  postcode: (row, ours) => ours && after(row, '(?:邮编|邮政编码)', '\\d{6}(?!\\d)'),
  lead: (row) => person(row, '负责人'),
  members: (row) => after(row, '(?:团队成员|管理人成员)', '[\\p{Script=Han}·]{2,4}(?:[、，][\\p{Script=Han}·]{2,4})*'),
  contacts: (row) => person(row, '联系人'),
};
// 这一行是不是在说管理人自己：本行写着，或上面连着的几行「某某：……」是从管理人、律所起头的。
function ours(rows, i) {
  for (let at = i; at >= 0 && (at === i || /^[^：:，。]{1,10}[：:]/.test(rows[at])); at--) {
    if (/管理人|清算组|律师事务所|律所|本所/.test(rows[at])) return true;
  }
  return false;
}
function typed(c, key) {
  return docsOf(c).filter(({ n }) => n.used).flatMap(({ n }) => {
    const wrote = norm((writtenOf(c.folder, n.file) ?? []).join('\n'));
    const rows = rowsOf(c.folder, n.file).map((row) => row.replace(/⟪[^⟫]*⟫/g, ''));
    const labels = labelsOf(c.folder, n.file);
    return [...changed(c, n)].map((i) => [`${labels[i] ? `${labels[i]}：` : ''}${rows[i]}`, i])
      .filter(([row]) => !OTHERS.test(row)).map(([row, i]) => READ[key](row, !labels[i] && ours(rows, i))).filter((v) => v && !has(wrote, v));
  });
}
// 「钱构（组长）、李造，电话021-5550003」拆成一位一位的。
const split = (text) => text.split(/[、，,；;]/).reduce((all, x) => {
  const phone = PHONE.exec(x)?.[0].trim();
  const name = x.replace(PHONE, '').replace(/[（(][^）)]*[）)]/g, '').replace(/(?:联系)?电话|手机|[:：]/g, '').trim();
  if (name) all.push({ name, ...(phone && { phone }) });
  else if (phone && all.length) all.at(-1).phone = phone;
  return all;
}, []);

// 律所信息里还空着、律师在本案定过或在 Word 里补过的。补得不一样的不问。
export function offers(c) {
  const firm = firmInfo();
  return Object.entries(ITEMS).filter(([key, [item]]) => !firm[key] && !c.ownOnly?.includes(item)).flatMap(([key, [item, ...names]]) => {
    if (standing(c, key)) return list(c.people[key]).length ? [{ key, item, value: peopleText(c.people[key]), people: c.people[key] }] : [];
    const said = names.map((name) => carried(c, name)).find((e) => e && !e.others && (lawyerSaid(e) || /（律师(改过|去黄认可)）$/.test(e.source)));
    const values = said ? [said.value] : [...new Set(typed(c, key))];
    return values.length === 1 ? [{ key, item, value: values[0], ...(PEOPLE.includes(key) && { people: split(values[0]) }) }] : [];
  });
}
// 律师答了。use 是以后都用；不用的记在案件里，不再问。
export function answerOffers(c, answers) {
  const all = offers(c);
  const found = answers.map(({ item, use }) => {
    const offer = all.find((x) => x.item === item);
    if (!offer) throw new Error(`「${item}」现在不用问。要改律所信息，用 firm_info`);
    return { ...offer, use };
  });
  c.ownOnly = [...(c.ownOnly ?? []), ...found.filter((x) => !x.use).map((x) => x.item)];
  const keep = found.filter((x) => x.use).map(({ key, value, people }) => [key, key === 'lead' ? people[0] : people ?? value]);
  if (keep.length) setFirmInfo(Object.fromEntries(keep));
}
