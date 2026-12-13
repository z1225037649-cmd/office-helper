import type { SheetBatchPlan } from '../sheet-batch/types';
import { display, fieldIndex, result, withResults, type ToolTable } from './tables';

// A recognized region provides a boundary even when a person's name is not separated by spaces.
const region =
  /^(?:北京|天津|上海|重庆|河北|山西|辽宁|吉林|黑龙江|江苏|浙江|安徽|福建|江西|山东|河南|湖北|湖南|广东|海南|四川|贵州|云南|陕西|甘肃|青海|台湾|内蒙古|广西|西藏|宁夏|新疆|香港|澳门)/u;
const city =
  /^(?:石家庄|太原|沈阳|长春|哈尔滨|南京|杭州|合肥|福州|南昌|济南|郑州|武汉|长沙|广州|海口|成都|贵阳|昆明|西安|兰州|西宁|台北|呼和浩特|南宁|拉萨|银川|乌鲁木齐|深圳|苏州|青岛|大连|厦门|宁波|东莞|佛山|无锡|珠海|温州|泉州|南通)/u;
const addressPart =
  /[省市区县旗镇乡村路街巷弄号楼室栋幢园苑屯里湾]|大道|胡同|小区|社区|大厦|单元|自治区|特别行政区/u;
const label = /^(?:收件人(?:姓名)?|收货人(?:姓名)?|联系人|姓名)\s*[:：]?\s*/u;
const addressLabel = /(?:收件|收货|联系|居住|详细|家庭|通讯)?地址\s*[:：]?\s*/u;
const personName = /^(?:\p{Script=Han}{2,6}|[\p{L}]+(?:[·•. -][\p{L}]+){1,5})$/u;

function parseContact(raw: string) {
  const text = raw.trim().replace(label, '');
  if (!text) return;
  // An explicit label takes precedence over punctuation inside either field.
  const boundary = text.match(addressLabel);
  if (boundary) {
    if (boundary.index === 0) {
      const reversed =
        /^([\s\S]+?)[\s,，;；|、]+(?:姓名|收件人|收货人|联系人)\s*[:：]?\s*(.+)$/u.exec(
          text.slice(boundary[0].length),
        );
      if (reversed && personName.test(reversed[2]!) && !addressLabel.test(reversed[1]!))
        return { name: reversed[2]!, address: reversed[1]!.trim() };
      return;
    }
    const name = text.slice(0, boundary.index).replace(/[\s,，;；|、]+$/u, '');
    const address = text.slice(boundary.index! + boundary[0].length).trim();
    if (name && address && !addressLabel.test(address) && personName.test(name))
      return { name, address };
    return;
  }
  const separated = /^(.{1,32}?)[\s,，;；|、]+([\s\S]+)$/u.exec(text);
  if (
    separated &&
    personName.test(separated[1]!) &&
    (addressPart.test(separated[2]!) || region.test(separated[2]!) || city.test(separated[2]!))
  ) {
    const name = separated[1]!;
    if (!region.test(name) && !city.test(name) && !/[省市区县]$/u.test(name))
      return { name, address: separated[2]! };
  }
  // Do not interpret the province in a standalone address as a person's name.
  if (region.test(text) || city.test(text)) return;
  const start = Array.from(text.slice(0, 12));
  for (let length = 2; length <= 6; length++) {
    const name = start.slice(0, length).join('');
    const address = text.slice(name.length);
    if (!personName.test(name) || /[省市区县]$/u.test(name)) continue;
    if ((region.test(address) || city.test(address)) && addressPart.test(address.slice(2)))
      return { name, address };
  }
}

function contactResult(sheet: ToolTable) {
  const pending = sheet.rows.filter((row) => row[2] === '待核对').length;
  return result(`共 ${sheet.rows.length} 行，${pending} 行待核对。原文和来源已保留。`, [sheet]);
}

export function splitContacts(plan: SheetBatchPlan, field: string) {
  const column = fieldIndex(plan.columns, field);
  return contactResult(
    withResults(plan, '姓名和地址', ['姓名', '地址', '核对状态'], (row) => {
      const parsed = parseContact(display(row[column]));
      return parsed ? [parsed.name, parsed.address, '自动拆分'] : ['', '', '待核对'];
    }),
  );
}

export function correctContact(sheet: ToolTable, index: number, name: string, address: string) {
  const current = sheet.rows[index];
  if (!current || !name.trim() || !address.trim()) throw new TypeError('请补全姓名和地址。');
  const rows = [...sheet.rows];
  rows[index] = [name.trim(), address.trim(), '已核对', ...current.slice(3)];
  return contactResult({ ...sheet, rows });
}
