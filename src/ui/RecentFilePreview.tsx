import { useEffect, useMemo, useState } from 'react';
import { decodeCell } from '../features/file-tools/layout';
import { readLocalFile, type ReadPage } from '../features/file-tools/reader';
import type { RecentFile } from '../services/local-files';

const pageSize = 20;

function TablePreview({ page }: { page: ReadPage }) {
  const [start, setStart] = useState(0);
  const [column, setColumn] = useState(0);
  const rows = useMemo(() => page.text.split('\n'), [page]);
  const shown = rows.slice(start, start + pageSize).map((row) => row.split('\t'));
  const width = Math.max(...shown.map((row) => row.length));
  return (
    <>
      <div className="preview-buttons">
        <span>
          第 {start + 1}–{start + shown.length} 行，共 {rows.length} 行
        </span>
        {rows.length > pageSize && (
          <>
            <button
              className="secondary-button"
              disabled={!start}
              onClick={() => {
                setStart(start - pageSize);
                setColumn(0);
              }}
            >
              上一页
            </button>
            <button
              className="secondary-button"
              disabled={start + shown.length === rows.length}
              onClick={() => {
                setStart(start + pageSize);
                setColumn(0);
              }}
            >
              下一页
            </button>
          </>
        )}
      </div>
      {width > pageSize && (
        <label>
          显示列
          <select value={column} onChange={(event) => setColumn(Number(event.target.value))}>
            {Array.from({ length: Math.ceil(width / pageSize) }, (_, i) => (
              <option value={i * pageSize} key={i}>
                第 {i * pageSize + 1}–{Math.min(width, (i + 1) * pageSize)} 列
              </option>
            ))}
          </select>
        </label>
      )}
      <div
        className="recent-content"
        role="region"
        aria-label={`${page.label}可见数据`}
        tabIndex={0}
        key={`${start}-${column}`}
      >
        <table>
          <tbody>
            {shown.map((row, i) => (
              <tr key={i}>
                {row.slice(column, column + pageSize).map((cell, j) => (
                  <td key={j}>{decodeCell(cell)}</td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </>
  );
}

export default function RecentFilePreview({ file }: { file: RecentFile }) {
  const [pages, setPages] = useState<ReadPage[]>([]);
  const [index, setIndex] = useState(0);
  const [error, setError] = useState('');
  useEffect(() => {
    let active = true;
    void readLocalFile(new File([file.blob], file.name), '', 'off')
      .then((content) => {
        if (!active) return;
        if (content.length) setPages(content);
        else setError('文件中没有可预览的内容。');
      })
      .catch((reason) => {
        if (active) setError(reason instanceof Error ? reason.message : '无法预览，请下载后打开。');
      });
    return () => {
      active = false;
    };
  }, [file]);
  const page = pages[index];
  if (error) return <p role="alert">{error}</p>;
  if (!page) return <p role="status">正在读取本机文件…</p>;
  return (
    <div className="tool-stack">
      {pages.length > 1 && (
        <label>
          查看工作表
          <select value={index} onChange={(event) => setIndex(Number(event.target.value))}>
            {pages.map(({ label }, i) => (
              <option value={i} key={i}>
                {label}
              </option>
            ))}
          </select>
        </label>
      )}
      {page.table ? (
        <TablePreview page={page} key={index} />
      ) : (
        <div className="recent-content" role="region" aria-label="文档正文" tabIndex={0}>
          {page.text}
        </div>
      )}
    </div>
  );
}
