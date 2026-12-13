export function sheetWorkflowKind(request: string) {
  if (request.length > 500) return;
  if (parseSheetWorkflow(request)) return 'workflow';
  const text = request.normalize('NFKC').replace(/[\s,。;、！!]/gu, '');
  const merge =
    /^(?:请)?(?:帮我)?(?:先)?(?:把|将)?(?:这?(?:\d+|[一二三四五六七八九十两]+|各|多)个?部门(?:交来|提交|报送)?的?)?(?:表格|名单|表)?(?:汇总|合并)(?:起来|表格|名单)?/u.exec(
      text,
    );
  if (!merge) return;
  const compare =
    /^(?:找出重复(?:的)?人员|检查重复人员|查重)(?:然后|再)?(?:跟|和|与)(?:上个月|上月|上期)的?名单(?:进行)?(?:比对|对比|核对)/u.exec(
      text.slice(merge[0].length),
    );
  if (!compare) return;
  const ending = text.slice(merge[0].length + compare[0].length);
  if (
    /^(?:把|将)?(?:列出|找出)?新增(?:和|与|及)减少的?人员(?:单独)?(?:列出来|列出)?(?:最后|再)?按部门统计人数(?:并导出)?$/u.test(
      ending,
    )
  )
    return 'roster';
}

/** Recognize one complete, ordered request. Column hints still require an explicit preview. */
export function parseSheetWorkflow(request: string) {
  const text = request.replace(/\s+|->|→|[，,。；;、（）：:()]/gu, '');
  if (
    request.length > 500 ||
    /不要|禁止|取消|删除|去重|覆盖|写回|跳过|不必|不需要|(?:^|再|并|后|请|清洗|汇总)别|不做/u.test(
      text,
    )
  )
    return undefined;
  const merge =
    /^(?:请)?(?:帮我)?(?:先)?(?:把|将)?(?:这些|多张|多个)?(?:工作表|表格|表|文件)?合并(?:这些|多张|多个)?(?:工作表|表格|表|文件)?/u.exec(
      text,
    );
  if (!merge) return undefined;
  const check =
    /^(?:后|然后|再)?(?:检查|核对|查重)(?:查重|重复)?(?:和|与|及)?(?:查漏|漏填)?(?:再|然后|接着)?清洗/u.exec(
      text.slice(merge[0].length),
    );
  if (!check) return undefined;
  const body = text.slice(merge[0].length + check[0].length);
  const summary =
    /^([\p{L}\d_%-]{0,64}?)(?:后|然后|再|接着)?(?:按([\p{L}\d_%-]{1,64}?))?(?:分类)?汇总/u.exec(
      body,
    );
  if (!summary) return undefined;
  const ending =
    /^([\p{L}\d_%-]{0,64}?)(?:并|再|后|最后|然后|并且)?导出(?:为)?(?:独立)?(?:xlsx|表格|结果|文件)?$/iu.exec(
      body.slice(summary[0].length),
    );
  if (!ending) return undefined;
  const [, clean = '', group = ''] = summary;
  const measure = ending[1] ?? '';
  if (
    [clean, group, measure].some((name) =>
      /清洗|合并|检查|导出|查重|汇总|漏填|然后|再按/u.test(name),
    )
  )
    return undefined;
  return { clean, group, measure };
}
