// 律师同意不标黄的固定内容。只有这三种自带文书，按文书键认，改了名也算，自己新建的同类文书不算；写完另外提醒律师确认。
// 没有依据的日期、案号、金额、人员和说本案某件事办过了的话，在这几份里也照旧标黄。
import { norm } from './evidence.mjs';

const KINDS = [
  { doc: '管理人承诺书及团队人员', promise: true,
    rule: '承诺人对自己的固定承诺（已自查、不存在不得担任的情形、已建立规章制度、勤勉尽责、保密等）照模板写，不 highlight',
    confirm: '请确认已自查，不存在不得担任管理人的情形，承诺里说的规章制度已经建立。' },
  { doc: '管理人工作计划', practice: true,
    rule: '打算怎么做的通行做法（时间安排、应对措施等，fill 也算），basis 写「通行做法」，不会标黄。团队的人名逐个写进 values。涉及本案的人员、日期、金额、单位，和已经办过的事，另写一段并写明依据，不要混在里面',
    confirm: '计划里的做法有一部分是按通行做法写的，没有标黄，请通读一遍，看是否符合本案。' },
  { doc: '内部管理制度备案报告', names: true,
    rule: '制度名称不用 basis，不会标黄；制度的具体条文是自己拟的，照旧标黄',
    confirm: '请确认制度是否齐全、是否已随文附上。' },
];
const SYSTEMS = ['管理人工作规程', '工作规程', '会议议事规程', '管理人会议议事规程', '会议议事规则', '财务收支管理制度', '证照和印章管理制度', '印章管理制度', '突发事件应急处理预案', '突发事件应急预案', '档案管理制度', '保密制度', '工作保密制度', '内部管理制度'];

export const fixedOf = (node) => KINDS.find((k) => k.doc === node.doc);
export const isPractice = (kind, basis) => !!kind?.practice && norm(basis) === '通行做法';
// 空格子里打算怎么做的话：写明是通行做法的，或「时间安排」一栏的
export const isRoutine = (kind, basis, label) => isPractice(kind, basis) || (!!kind?.practice && /时间安排/.test(label));
// 名单里的人配上的分工。text 已去掉有依据的值，去掉的地方是换行
export const isRoster = (kind, text) => !!kind?.practice && text.includes('\n') && !/[\p{L}\p{N}]/u.test(text.replace(/负责人|联系人|承办人|组长|组员|成员|律师|助理/g, ''));
export const isSystem = (kind, words) => !!kind?.names && SYSTEMS.includes(words.replace(/^[(（]?[一二三四五六七八九十\d]+[)）.]?/, '').replace(/[《》.]/g, ''));

// 说本案的事已经办过
const HAPPENED = /已经|业已|均已|现已|截至|经(核实|调查|查明|了解)(?!后)|已(于|与|向|由|将|完成|接管|查明|收到|取得|通知|送达|开立|刻制|约定|移交|公告|报送|提交|申请|聘请|委托|停产|停业|歇业)|下落不明|(清单|材料|账册|流水)(列有|列明|载明|显示)|被(法院)?(冻结|查封|扣押)(?!的)/;
export const isPromise = (kind, text) => !!kind?.promise && /自查|承诺|规章制度|勤勉|保密|不得(或不适宜)?担任/.test(text) && !HAPPENED.test(text);
// 夹在通行做法里的案件事实。text 已去掉有依据的值。
export function factual(text) {
  if (HAPPENED.test(text) || /\d+(名|人|户|家|处|套|辆|台|张|笔|件|份)/.test(text)) return true;
  if ([...text.matchAll(/(\p{Script=Han}{2,})(公司|事务所)/gu)].some(([, x]) => !/(债务人|本|该|各|目标|关联|拍卖|评估|审计|物业|保险|搬运|律师|会计师|第三方)$/.test(x))) return true;
  return [...text.matchAll(/由(\p{Script=Han}{2,4}?)(负责|初审|复核|保管|担任|统筹|联系)/gu)].some(([, x]) => !/人$|专人|法院|团队|小组|会议|律师|成员|双方|会计|人员|机构|组$/.test(x));
}
