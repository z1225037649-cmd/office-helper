function normalizeRequest(request: string) {
  if (request.length > 500) return;
  const text = request
    .normalize('NFKC')
    .replace(/\s+|[():]/gu, '')
    .replace(/(?:->|→|[,。;、])+/gu, ',')
    .replace(/(?:谢谢|就好|即可|吧|[!,?.])+$/gu, '')
    .replace(/^(?:请|帮我|麻烦|帮忙|你|先|把|将){1,8}/u, '');
  if (
    /不要|不用|不必|不想|不得|不做|不需要|不允许|不能|无需|无须|禁止|取消|撤销|跳过|勿|(?<!性|类|分)别|删除|去重|覆盖|写回|或者|还是|要么/u.test(
      text,
    )
  )
    return;
  return text;
}

function nextStep(text: string, matched: RegExpExecArray) {
  return text
    .slice(matched[0].length)
    .replace(/^后?,?(?:然后|再|接着|接下来|之后|最后|并且|并)?,?/u, '');
}

const exportResult =
  /^(?:导出|输出)(?:(?:为|成)?(?:独立)?(?:(?:xlsx|excel)(?:表格|文件)?|表格|结果|文件))?$/iu;

export function sheetWorkflowKind(request: string) {
  const text = normalizeRequest(request);
  if (!text) return;
  if (orderedWorkflow(text)) return 'workflow';
  const merge =
    /^(?:这?(?:\d+|[一二三四五六七八九十两]+|各|多|几)个?部门(?:交上来|交来|提交|报送|上报)?的?)?(?:表格|名单|表)?(?:汇总|合并|合到一起|合在一起)(?:起来|到一起|在一起|表格|名单)?/u.exec(
      text,
    );
  if (!merge) return;
  const checkText = nextStep(text, merge);
  const check = /^(?:查重|(?:找出|查找|检查|看看)(?:一下)?重复的?(?:人员|人|员工|记录|名单))/u.exec(
    checkText,
  );
  if (!check) return;
  const compareText = nextStep(checkText, check);
  const compare =
    /^(?:跟|和|与)(?:上个月|上月|上期)的?(?:人员)?名单(?:进行)?(?:比对|对比|核对|比较)(?:一下)?/u.exec(
      compareText,
    );
  if (!compare) return;
  const changesText = nextStep(compareText, compare);
  const changes =
    /^(?:把|将)?(?:分别|单独)?(?:列出|找出)?新增(?:和|与|及|,)减少的?(?:人员|员工|人|名单)(?:分别|单独)?(?:列出来|列出)?/u.exec(
      changesText,
    );
  if (!changes) return;
  const summaryText = nextStep(changesText, changes);
  const summary =
    /^(?:按(?:照)?部门(?:统计|汇总)(?:一下)?人数|统计(?:一下)?各(?:个)?部门的?人数)/u.exec(
      summaryText,
    );
  if (!summary) return;
  const ending = nextStep(summaryText, summary);
  if (summary[0] === summaryText || exportResult.test(ending)) return 'roster';
}

/** Recognize one complete, ordered request. Column hints still require an explicit preview. */
export function parseSheetWorkflow(request: string) {
  const text = normalizeRequest(request);
  return text ? orderedWorkflow(text) : undefined;
}

function fieldHint(value = '') {
  return value.replace(/(?:这一|这)?列$/u, '');
}

function orderedWorkflow(text: string) {
  const merge =
    /^(?:(?:这些|这?几[张个]|多[张个])?(?:工作表|表格|表|文件|名单))?(?:合并|合到一起|合在一起)(?:起来|到一起|在一起)?(?:(?:这些|这?几[张个]|多[张个])?(?:工作表|表格|表|文件|名单))?/u.exec(
      text,
    );
  if (!merge) return;
  const checkText = nextStep(text, merge);
  const check =
    /^(?:检查|核对|查重|查一查|查一下)(?:一下)?(?:查重|重复(?:项|记录|数据)?)?(?:(?:和|与|及|,)?(?:查漏|漏填项?|空白项))?/u.exec(
      checkText,
    );
  if (!check) return;
  const body = nextStep(checkText, check);
  const summary =
    /^清洗(?:一下)?([\p{L}\d_%-]{0,64}?)后?,?(?:然后|再|接着|接下来|之后|并且|并)?,?(?:(?:按照?|根据)([\p{L}\d_%-]{1,64}?))?(?:分类|分组)?(?:汇总|统计)/u.exec(
      body,
    );
  if (!summary) return;
  const rest = body.slice(summary[0].length);
  const ending =
    /^([\p{L}\d_%-]{0,64}?)(?=后?,?(?:并且|并|再|最后|然后|接着|接下来|之后)?,?(?:导出|输出))/u.exec(
      rest,
    );
  if (!ending || !exportResult.test(nextStep(rest, ending))) return;
  // A second action or an explicit row/worksheet scope cannot be a column hint.
  if (
    [summary[1], summary[2], ending[1]].some((name = '') =>
      /清洗|合并|检查|导出|输出|查重|统计|汇总|漏填|排序|筛选|过滤|上传|下载|发送|发邮件|打印|保存|另存|清空|修改|替换|复制|粘贴|隐藏|转换|标记|加粗|居中|全表|全部|所有|可见|工作表|选区|第[\d一二三四五六七八九十]+[行列张]|接着|接下来|然后|最后|之后|再|并|且|和|及|与|或|不|按|根据/u.test(
        name,
      ),
    )
  )
    return;
  const clean = fieldHint(summary[1]);
  const group = fieldHint(summary[2]);
  const measure = fieldHint(ending[1]);
  return { clean: clean === '数据' ? '' : clean, group, measure };
}
