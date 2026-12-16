import { useEffect, useState } from 'react';
import type { HostAdapter } from '../core/contracts';
import {
  wordTemplatePreflightLocationKey,
  type WordTemplatePreflightController,
  type WordTemplatePreflightView,
} from '../dev/word-template-preflight-controller';
import type { NativeTemplatePropertyObservation } from '../features/document-styles/template-native-contract';
import type {
  TemplatePreflightBlockerCode,
  TemplatePreflightLocation,
} from '../features/document-styles/template-preflight';
import type { TemplatePropertyValue } from '../features/document-styles/template-spec';

const pageSize = 20;
const groupLabels = {
  structure: '修订状态或文档结构',
  bodyXml: '正文 XML',
  paragraphXml: '段落 XML',
  paragraphText: '段落文本',
  paragraphFormat: '字体或段落格式',
  pageSetup: '节页面设置',
};
const roleLabels: Readonly<Record<string, string>> = {
  preserve: '保留原样',
  title: '标题',
  'level1-heading': '一级标题',
  'level2-heading': '二级标题',
  body: '正文',
  'document-section': '采用模板节设置',
};
const propertyLabels: Readonly<Record<string, string>> = {
  fontLatin: '西文字体',
  fontEastAsia: '中文字体',
  fontComplexScript: '复杂文字字体',
  fontSize: '字号',
  lineSpacing: '行距',
  alignment: '对齐',
  marginTop: '上边距',
  marginRight: '右边距',
  marginBottom: '下边距',
  marginLeft: '左边距',
  headerDistance: '页眉距离',
  footerDistance: '页脚距离',
};
const blockerLabels: Readonly<Record<TemplatePreflightBlockerCode, string>> = {
  CONTENT_CHANGED: '两次读取的内容或观察属性发生变化',
  OWNER_CHANGED: '会话、owner或lifetime标签发生变化',
  FRESH_READ_NOT_NEWER: '复核读取序号没有增加',
  SOURCE_UNVERIFIED: '读取来源不是Word原生观察类型',
  REQUIREMENTS_UNAVAILABLE: '原生接口要求尚未满足或证明',
  DOCUMENT_IDENTITY_UNPROVEN: '原生文档身份未证明',
  REVISIONS_UNPROVEN: '修订关闭状态未证明',
  TABLES_UNPROVEN: '表格信息未证明',
  TABLES_UNSUPPORTED: '当前预检不支持含表格的文档',
  SECTIONS_UNPROVEN: '节信息未证明',
  SECTIONS_UNSUPPORTED: '当前预检只支持单节范围',
  LOCATION_TOPOLOGY_UNPROVEN: '采集位置拓扑未证明',
  SPECIFICATION_UNRESOLVED: '项目规格仍有未解决项',
  PURE_TRANSFORM_UNSUPPORTED: '该位置的纯转换支持尚未证明',
  PROPERTY_UNAVAILABLE: '该属性缺少可比较的原生值',
  DIRECT_ORIGIN_UNPROVEN: '该属性的直接格式来源未证明',
  UNSUPPORTED_PROPERTY: '该属性不在当前技术支持范围',
  UNSUPPORTED_LINE_MODE: '行距模式不在当前技术支持范围',
  PROPERTY_PRECISION_UNSUPPORTED: '属性精度超出当前技术支持范围',
  SECTION_ORIGINALS_UNPROVEN: '完整节属性及其原始表示未证明',
  CARRIER_UNPROVEN: '段落写入载体未证明',
  NATIVE_OWNER_UNVERIFIED: '真实原生owner资格未证明',
  NATIVE_CONTEXT_UNVERIFIED: '真实原生读取上下文未证明',
  PURE_XML_PROOF_UNVERIFIED: '未取得对应的纯XML证明',
  NATIVE_WRITE_UNIMPLEMENTED: '此预检没有原生写入实现',
  NATIVE_READBACK_UNVERIFIED: '原生写后读回尚未证明',
  NATIVE_RESTORE_UNIMPLEMENTED: '此预检没有逐属性原生恢复实现',
};

/** Explicit local download; controller enforces DEV, matching host and current report. */
export function downloadWordTemplatePreflightEvidence(
  host: HostAdapter,
  controller: WordTemplatePreflightController,
): void {
  const json = controller.exportEvidence(host);
  if (json === undefined) return;
  const url = URL.createObjectURL(new Blob([json], { type: 'application/json;charset=utf-8' }));
  const anchor = document.createElement('a');
  try {
    anchor.href = url;
    anchor.download = 'word-template-read-only-preflight.json';
    document.body.appendChild(anchor);
    anchor.click();
  } finally {
    anchor.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
}

function position(location: TemplatePreflightLocation): string {
  return `${location.kind === 'paragraph' ? '段落' : '节'} ${location.index + 1}`;
}

function formatValue(value: Readonly<TemplatePropertyValue>): string {
  if (typeof value === 'string') return JSON.stringify(value);
  const number = Object.is(value.value, -0) ? '-0' : String(value.value);
  if ('mode' in value) {
    if (value.mode === 'multiple') return `${number} 倍`;
    return `${value.mode === 'exact' ? '固定' : '至少'} ${number} pt`;
  }
  return `${number} pt`;
}

function formatBefore(value: NativeTemplatePropertyObservation | null): string {
  if (!value) return '未返回该属性';
  if (value.status === 'mixed') return '混合值';
  if (value.status === 'unavailable') return `不可用（${value.reason}）`;
  return `${formatValue(value.value)}；直接来源：${value.directOrigin}`;
}

function Pages({
  label,
  page,
  total,
  setPage,
}: {
  label: string;
  page: number;
  total: number;
  setPage: (page: number) => void;
}) {
  if (total <= pageSize) return null;
  return (
    <p>
      <button className="secondary-button" disabled={page === 0} onClick={() => setPage(page - 1)}>
        上一组{label}
      </button>
      第{page + 1}／{Math.ceil(total / pageSize)}组
      <button
        className="secondary-button"
        disabled={(page + 1) * pageSize >= total}
        onClick={() => setPage(page + 1)}
      >
        下一组{label}
      </button>
    </p>
  );
}

/** Display ordinary read-model comparisons only; no apply/restore controls exist. */
export function WordTemplatePreflightPreview({
  view,
  disabled,
  onChoose,
  onPreview,
  onDownload,
}: {
  view: WordTemplatePreflightView;
  disabled: boolean;
  onChoose: (location: TemplatePreflightLocation, role: string) => void;
  onPreview: () => void;
  onDownload: () => void;
}) {
  const [locationPage, setLocationPage] = useState(0);
  const [itemPage, setItemPage] = useState(0);
  const [blockerPage, setBlockerPage] = useState(0);
  useEffect(() => setLocationPage(0), [view.baseline]);
  useEffect(() => {
    setItemPage(0);
    setBlockerPage(0);
  }, [view.report]);
  if (!import.meta.env.DEV || !view.baseline?.result.ok) return null;
  const read = view.baseline.result.read;
  const selected = Object.keys(view.choices).length;
  const blocked = disabled || view.busy;
  const report = view.report;
  return (
    <section aria-label="DEV模板显式角色与只读预检">
      <h3>DEV模板逐属性只读预览</h3>
      <p>
        使用公开附件来源的通用中文报告／请示项目基线v1，非用户提供或单位批准模板。
        字体安装、实际替代、分页及Word／WPS原生循环仍未验。当前预览只比较两次返回的数据，
        不证明原生身份、原子快照、写入载体或逐属性恢复资格。
      </p>
      <p>
        基线读取序号 {read.readSequence}；已明确选择 {selected}／{read.locations.length} 项。
        每个位置均初始未选。序号来自主正文采集，不是页码；此观察未导出段落原文，不自动推断角色。
        重新采集基线会清除全部选择和报告。
      </p>
      <ol start={locationPage * pageSize + 1}>
        {read.locations
          .slice(locationPage * pageSize, (locationPage + 1) * pageSize)
          .map((location) => {
            const key = wordTemplatePreflightLocationKey(location);
            const choice = view.choices[key];
            return (
              <li key={key}>
                <label>
                  {position(location)}的明确角色
                  <select
                    disabled={blocked}
                    value={choice?.disposition === 'preserve' ? 'preserve' : (choice?.role ?? '')}
                    onChange={(event) => onChoose(location, event.currentTarget.value)}
                  >
                    <option value="" disabled>
                      请选择角色或保留原样
                    </option>
                    {['preserve', ...view.roles[location.kind]].map((role) => (
                      <option key={role} value={role}>
                        {roleLabels[role] ?? role}
                      </option>
                    ))}
                  </select>
                </label>
                <p style={{ overflowWrap: 'anywhere' }}>观察位置ID：{location.id}</p>
              </li>
            );
          })}
      </ol>
      <Pages
        label="位置"
        page={locationPage}
        total={read.locations.length}
        setPage={setLocationPage}
      />
      <button
        className="secondary-button"
        disabled={blocked || selected !== read.locations.length}
        onClick={onPreview}
      >
        {view.operation === 'fresh' ? '正在复核只读数据…' : '再次读取并预览属性差异（只读）'}
      </button>
      {report && (
        <section aria-label="模板逐属性比较结果">
          <h3>只读比较结果</h3>
          {!!view.fresh?.changedGroups?.length && (
            <p>
              与基线相比，{view.fresh.changedGroups.map((key) => groupLabels[key]).join('、')}
              的读取结果有变化。XML 差异不一定代表文字改动。
            </p>
          )}
          <p>
            {report.templateId} v{report.templateVersion}；基线序号 {read.readSequence}，复核序号{' '}
            {view.fresh?.result.ok ? view.fresh.result.read.readSequence : '不可用'}；
            {report.items.length}项属性比较，{report.preserved.length}个位置明确保留，
            {report.blockers.length}项阻断。
            {report.status === 'blocked' ? '预检阻断。' : '仅为全部保留的只读无操作结果。'}
          </p>
          <p>
            nativeVerified=false；writePermission=false；restorePermission=false。属性相同也不授予写入或恢复权限。
          </p>
          <button className="secondary-button" disabled={blocked} onClick={onDownload}>
            下载本次基线／复核／角色与只读预检 JSON
          </button>
          {!!report.unresolvedFields.length && (
            <ul>
              {report.unresolvedFields.map((field, index) => (
                <li key={index}>{field}</li>
              ))}
            </ul>
          )}
          {!!report.items.length && (
            <div className="sheet-batch-table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>位置／角色</th>
                    <th>属性</th>
                    <th>复核返回值</th>
                    <th>项目目标</th>
                    <th>比较</th>
                  </tr>
                </thead>
                <tbody>
                  {report.items
                    .slice(itemPage * pageSize, (itemPage + 1) * pageSize)
                    .map((item, index) => (
                      <tr
                        key={`${item.ruleId}:${wordTemplatePreflightLocationKey(item.location)}:${item.property}:${index}`}
                      >
                        <td>
                          {position(item.location)}／{roleLabels[item.role] ?? item.role}
                        </td>
                        <td>{propertyLabels[item.property] ?? item.property}</td>
                        <td>
                          {formatBefore(item.before)}
                          {item.eastAsiaOrigins && (
                            <p>
                              段落标记为「{item.eastAsiaOrigins.mark}」，
                              {item.eastAsiaOrigins.runCount} 处文字均为「
                              {item.eastAsiaOrigins.text}」。
                            </p>
                          )}
                        </td>
                        <td>{formatValue(item.target)}</td>
                        <td>
                          {
                            { unchanged: '值相同', different: '值不同', unavailable: '不可比较' }[
                              item.comparison
                            ]
                          }
                          {item.eastAsiaOrigins && (
                            <p>
                              {item.eastAsiaOrigins.text === item.target
                                ? '文字已符合，仅段落标记不同。'
                                : item.eastAsiaOrigins.mark === item.target
                                  ? '段落标记已符合，文字不同。'
                                  : '段落标记和文字均与目标不同。'}
                            </p>
                          )}
                        </td>
                      </tr>
                    ))}
                </tbody>
              </table>
            </div>
          )}
          <Pages label="属性" page={itemPage} total={report.items.length} setPage={setItemPage} />
          {!!report.blockers.length && (
            <>
              <h4>仍然阻断的条件</h4>
              <ol start={blockerPage * pageSize + 1}>
                {report.blockers
                  .slice(blockerPage * pageSize, (blockerPage + 1) * pageSize)
                  .map((blocker, index) => (
                    <li key={index}>
                      {blocker.location ? `${position(blocker.location)}：` : ''}
                      {blocker.property
                        ? `${propertyLabels[blocker.property] ?? blocker.property}，`
                        : ''}
                      {blockerLabels[blocker.code]}（{blocker.code}）
                    </li>
                  ))}
              </ol>
              <Pages
                label="阻断"
                page={blockerPage}
                total={report.blockers.length}
                setPage={setBlockerPage}
              />
            </>
          )}
        </section>
      )}
    </section>
  );
}
