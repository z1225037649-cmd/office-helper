import type { SheetBatchPlan, SheetCellValue } from '../sheet-batch/types';
import { blank, fieldIndex, result, valueKey, withResults } from './tables';

export interface RosterSettings {
  previous: string;
  currentKey: string;
  previousKey: string;
  department: string;
}

interface Person {
  current: number;
  previous: number;
  department: SheetCellValue;
  conflictingDepartment: boolean;
}

/** Select the previous roster explicitly. Every other source belongs to the current period. */
export function compareRosters(plan: SheetBatchPlan, settings: RosterSettings) {
  const { previous, currentKey, previousKey, department } = settings;
  const baseline = plan.sources.find((source) => source.sourceLabel === previous);
  if (!baseline || plan.sources.length < 2)
    throw new TypeError('请指定一份上期名单和至少一份本期名单。');
  if (!baseline.rowCount || baseline.rowCount === plan.rows.length)
    throw new TypeError('本期和上期都需要有数据，请检查所选范围。');
  if (currentKey === department) throw new TypeError('人员标识和部门请选择不同的字段。');
  const currentIndex = fieldIndex(plan.columns, currentKey);
  const previousIndex = fieldIndex(plan.columns, previousKey);
  const groupIndex = fieldIndex(plan.columns, department);
  for (const source of plan.sources) {
    const fields = source === baseline ? [previousKey] : [currentKey, department];
    const absent = fields.filter((field) => source.missingColumns.includes(field));
    if (absent.length)
      throw new TypeError(`“${source.sourceLabel}”缺少${absent.join('、')}，请核对列映射。`);
  }

  const people = new Map<string, Person>();
  const records = plan.rows.map(({ sourceLabel, values }) => {
    const old = sourceLabel === previous;
    const id = values[old ? previousIndex : currentIndex];
    const group = values[groupIndex];
    if (blank(id)) return { old, group, person: undefined };
    const key = valueKey(id);
    let person = people.get(key);
    if (!person) {
      person = { current: 0, previous: 0, department: undefined, conflictingDepartment: false };
      people.set(key, person);
    }
    if (old) person.previous++;
    else {
      if (person.current && valueKey(group) !== valueKey(person.department))
        person.conflictingDepartment = true;
      person.current++;
      person.department = group;
    }
    return { old, group, person };
  });

  const groups = new Map<string, { name: SheetCellValue; count: number }>();
  let counted = 0;
  let duplicates = 0;
  for (const person of people.values()) {
    if (person.current > 1) duplicates++;
    if (!person.current || person.conflictingDepartment || blank(person.department)) continue;
    const key = valueKey(person.department);
    const group = groups.get(key) ?? { name: person.department, count: 0 };
    group.count++;
    groups.set(key, group);
    counted++;
  }

  const added: number[] = [];
  const removed: number[] = [];
  const review: number[] = [];
  const current: number[] = [];
  const details = withResults(plan, '两期名单', ['期别', '核对情况'], (_, index) => {
    const { old, group, person } = records[index]!;
    if (!old) current.push(index);
    const issues: string[] = [];
    if (!person) issues.push('人员标识为空');
    else {
      if (person.current > 1) issues.push('本期标识重复');
      if (person.previous > 1) issues.push('上期标识重复');
      if (person.conflictingDepartment) issues.push('本期部门冲突');
    }
    let change = '两期均有';
    if (issues.length) change = '待核对';
    else if (!person?.current) {
      removed.push(index);
      change = '减少';
    } else if (!person.previous) {
      added.push(index);
      change = '新增';
    }
    if (!old && blank(group)) issues.push('未填部门');
    if (issues.length) review.push(index);
    return [old ? '上期' : '本期', [change, ...issues].join('，')];
  });
  const subset = (name: string, indices: number[]) => ({
    name,
    columns: details.columns,
    rows: indices.map((i) => details.rows[i]!),
  });
  return result(
    `上期“${previous}”共 ${baseline.rowCount} 行，本期合并 ${plan.sources.length - 1} 个来源共 ${current.length} 行。本期重复标识 ${duplicates} 个，新增 ${added.length} 人，减少 ${removed.length} 人，待核对 ${review.length} 行。${groups.size} 个部门共计 ${counted} 人。`,
    [
      {
        name: '部门人数',
        columns: ['部门', '本期去重人数'],
        rows: Array.from(groups.values(), (group) => [group.name, group.count]),
      },
      subset('新增人员', added),
      subset('减少人员', removed),
      subset('重复及待核对', review),
      subset('本期合并名单', current),
    ],
  );
}
