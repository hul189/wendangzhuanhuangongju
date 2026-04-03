import React, { useState, useRef, useEffect } from 'react';
import {
  FileUp, FileText, Download, CheckCircle2,
  Loader2, FileCode, AlertCircle, Trash2, ArrowRight,
  History, Clock, Trash
} from 'lucide-react';
import mammoth from 'mammoth';
import { marked } from 'marked';
import * as pdfjsLib from 'pdfjs-dist';
import TurndownService from 'turndown';
import { Document, Packer, Paragraph, TextRun } from 'docx';
import jsPDF from 'jspdf';
import html2canvas from 'html2canvas';

// Configure PDF.js worker
pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
  'pdfjs-dist/build/pdf.worker.min.mjs',
  import.meta.url
).href;

// ── 格式配置 ──────────────────────────────────────────────
const FORMAT_CONFIG = {
  docx: { label: 'Word (.docx)', accept: '.docx' },
  md:   { label: 'Markdown (.md)', accept: '.md' },
  pdf:  { label: 'PDF (.pdf)', accept: '.pdf' },
  txt:  { label: '纯文本 (.txt)', accept: '.txt' },
};

// 每种输入格式支持的输出格式
const OUTPUT_OPTIONS = {
  docx: ['html', 'md', 'txt', 'pdf'],
  md:   ['html', 'txt', 'pdf', 'docx'],
  pdf:  ['html', 'txt', 'md', 'docx'],
  txt:  ['html', 'md', 'pdf', 'docx'],
};

const OUTPUT_LABELS = {
  html: 'HTML (.html)',
  md:   'Markdown (.md)',
  txt:  '纯文本 (.txt)',
  pdf:  'PDF (.pdf)',
  docx: 'Word (.docx)',
};

// ── 转换核心函数 ──────────────────────────────────────────
async function toHtml(buffer, ext) {
  if (ext === 'docx') {
    const result = await mammoth.convertToHtml({ arrayBuffer: buffer });
    return result.value;
  }
  if (ext === 'md') {
    return marked(new TextDecoder().decode(buffer));
  }
  if (ext === 'pdf') {
    const pdf = await pdfjsLib.getDocument({ data: buffer }).promise;
    let html = '';
    for (let i = 1; i <= pdf.numPages; i++) {
        try {
            const page = await pdf.getPage(i);
            const content = await page.getTextContent();
            const text = content.items.map(item => item.str).join(' ');
            html += `<h2>第 ${i} 页</h2><p>${text}</p>`;
        } catch (e) {
            console.error(`Error processing page ${i}:`, e);
        }
    }
    return html || '<p>无法读取PDF文本内容，请确认该PDF非扫描图片版</p>';
  }
  if (ext === 'txt') {
    const text = new TextDecoder().decode(buffer);
    return text.split('\n').map(l => l.trim() ? `<p>${l}</p>` : '<br/>').join('');
  }
}

async function toMarkdown(buffer, ext) {
  const html = await toHtml(buffer, ext);
  const td = new TurndownService({ headingStyle: 'atx', codeBlockStyle: 'fenced' });
  return td.turndown(html);
}

async function toTxt(buffer, ext) {
  if (ext === 'txt') return new TextDecoder().decode(buffer);
  if (ext === 'docx') {
    const result = await mammoth.extractRawText({ arrayBuffer: buffer }).catch(() => null);
    if (result) return result.value;
  }
  // fallback：先转 html 再剥标签
  const html = await toHtml(buffer, ext);
  return html.replace(/<[^>]+>/g, ' ').replace(/\n{2,}/g, '\n').trim();
}

async function toPdf(buffer, ext, filename) {
  const html = await toHtml(buffer, ext);
  // 创建隐藏容器渲染 HTML
  const container = document.createElement('div');
  container.style.cssText =
    'position:fixed;left:-9999px;top:0;width:794px;padding:40px;' +
    'background:#fff;color:#111;font-family:sans-serif;font-size:14px;line-height:1.7;';
  container.innerHTML = html;
  document.body.appendChild(container);
  try {
    const canvas = await html2canvas(container, { scale: 1.5, useCORS: true });
    const imgData = canvas.toDataURL('image/jpeg', 0.92);
    const pdf = new jsPDF({ unit: 'px', format: 'a4' });
    const pageW = pdf.internal.pageSize.getWidth();
    const pageH = pdf.internal.pageSize.getHeight();
    const ratio = pageW / canvas.width;
    const imgH = canvas.height * ratio;
    let y = 0;
    while (y < imgH) {
      if (y > 0) pdf.addPage();
      pdf.addImage(imgData, 'JPEG', 0, -y, pageW, imgH);
      y += pageH;
    }
    pdf.save(`${filename}.pdf`);
  } finally {
    document.body.removeChild(container);
  }
}

async function toDocx(buffer, ext, filename) {
  const text = await toTxt(buffer, ext);
  const paragraphs = text.split('\n').filter(line => line.trim() !== '').map(
    line => new Paragraph({ children: [new TextRun(line)] })
  );
  const doc = new Document({ sections: [{ properties: {}, children: paragraphs }] });
  const blob = await Packer.toBlob(doc);
  triggerDownload(blob, `${filename}.docx`);
}

// ── 下载工具 ──────────────────────────────────────────────
function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function wrapHtml(content, title) {
  return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>${title}</title>
  <style>
    :root { --bg:#fff; --text:#1a1a1a; --accent:#2563eb; }
    @media (prefers-color-scheme: dark) {
      :root { --bg:#121212; --text:#e5e7eb; --accent:#60a5fa; }
    }
    body {
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      line-height:1.6; color:var(--text); background:var(--bg);
      max-width:800px; margin:0 auto; padding:2rem;
    }
    img { max-width:100%; border-radius:8px; }
    pre { background:#f4f4f4; padding:1rem; border-radius:8px; overflow-x:auto; }
    h1,h2,h3 { color:var(--accent); }
    blockquote { border-left:4px solid var(--accent); padding-left:1rem; font-style:italic; }
  </style>
</head>
<body><article>${content}</article></body>
</html>`;
}

// ── 主组件 ────────────────────────────────────────────────
const App = () => {
  const [file, setFile] = useState(null);
  const [inputExt, setInputExt] = useState('');
  const [outputFmt, setOutputFmt] = useState('');
  const [previewHtml, setPreviewHtml] = useState('');
  const [isConverting, setIsConverting] = useState(false);
  const [isConverted, setIsConverted] = useState(false);
  const [error, setError] = useState('');
  const fileInputRef = useRef(null);

  // 历史记录状态
  const [history, setHistory] = useState([]);

  // 页面加载时从 localStorage 读取历史记录
  useEffect(() => {
    const saved = localStorage.getItem('doc-conv-history');
    if (saved) {
      try {
        setHistory(JSON.parse(saved));
      } catch (e) {
        console.error('Failed to parse history', e);
      }
    }
  }, []);

  // 增加历史记录
  const addHistoryRecord = (fileName, oriFormat, targetFormat) => {
    setHistory(prev => {
      const newRecord = {
        id: Date.now().toString(),
        fileName,
        oriFormat,
        targetFormat,
        time: new Date().toLocaleString()
      };
      // 保留最近 20 条
      const newHistory = [newRecord, ...prev].slice(0, 20);
      localStorage.setItem('doc-conv-history', JSON.stringify(newHistory));
      return newHistory;
    });
  };

  // 删除单条记录
  const deleteHistoryRecord = (id) => {
    setHistory(prev => {
      const newHistory = prev.filter(item => item.id !== id);
      localStorage.setItem('doc-conv-history', JSON.stringify(newHistory));
      return newHistory;
    });
  };

  // 清空全部记录
  const clearHistory = () => {
    setHistory([]);
    localStorage.removeItem('doc-conv-history');
  };

  const handleFileChange = (e) => {
    const f = e.target.files[0];
    if (!f) return;
    const ext = f.name.split('.').pop().toLowerCase();
    if (!FORMAT_CONFIG[ext]) {
      setError('不支持该文件格式，请上传 docx / md / pdf / txt');
      return;
    }
    setFile(f);
    setInputExt(ext);
    setOutputFmt(OUTPUT_OPTIONS[ext][0]);
    setPreviewHtml('');
    setIsConverted(false);
    setError('');
  };

  const handleContainerClick = (e) => {
    if (fileInputRef.current) {
      fileInputRef.current.click();
    }
  };

  const handleConvert = async () => {
    if (!file || !outputFmt) return;
    setIsConverting(true);
    setError('');
    try {
      const buffer = await file.arrayBuffer();
      const baseName = file.name.replace(/\.[^.]+$/, '');

      if (outputFmt === 'html') {
        const html = await toHtml(buffer, inputExt);
        setPreviewHtml(html);
        triggerDownload(
          new Blob([wrapHtml(html, baseName)], { type: 'text/html' }),
          `${baseName}.html`
        );
      } else if (outputFmt === 'md') {
        const md = await toMarkdown(buffer, inputExt);
        setPreviewHtml(`<pre style="white-space:pre-wrap">${md}</pre>`);
        triggerDownload(
          new Blob([md], { type: 'text/markdown' }),
          `${baseName}.md`
        );
      } else if (outputFmt === 'txt') {
        const txt = await toTxt(buffer, inputExt);
        setPreviewHtml(`<pre style="white-space:pre-wrap">${txt}</pre>`);
        triggerDownload(
          new Blob([txt], { type: 'text/plain' }),
          `${baseName}.txt`
        );
      } else if (outputFmt === 'pdf') {
        const html = await toHtml(buffer, inputExt);
        setPreviewHtml(html);
        await toPdf(buffer, inputExt, baseName);
      } else if (outputFmt === 'docx') {
        const html = await toHtml(buffer, inputExt);
        setPreviewHtml(html);
        await toDocx(buffer, inputExt, baseName);
      }

      setIsConverted(true);
      // 记录转换历史
      addHistoryRecord(file.name, inputExt.toUpperCase(), outputFmt.toUpperCase());
    } catch (err) {
      console.error(err);
      setError('转换失败：' + (err.message || '未知错误'));
    } finally {
      setIsConverting(false);
    }
  };

  const reset = () => {
    setFile(null);
    setInputExt('');
    setOutputFmt('');
    setPreviewHtml('');
    setIsConverted(false);
    setError('');
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const availableOutputs = inputExt ? OUTPUT_OPTIONS[inputExt] : [];

  return (
    <div className="min-h-screen bg-slate-900 text-slate-100 flex flex-col items-center justify-center p-6 bg-gradient-to-br from-indigo-950 via-slate-900 to-emerald-950 py-12">
      <div className="w-full max-w-2xl bg-white/5 backdrop-blur-xl border border-white/10 rounded-3xl p-8 shadow-2xl relative overflow-hidden group">
        
        {/* 背景光效 */}
        <div className="absolute -top-24 -right-24 w-48 h-48 bg-indigo-500/20 blur-3xl rounded-full group-hover:bg-indigo-500/30 transition-all duration-700" />
        <div className="absolute -bottom-24 -left-24 w-48 h-48 bg-emerald-500/20 blur-3xl rounded-full group-hover:bg-emerald-500/30 transition-all duration-700" />

        <div className="relative z-10">
          <header className="mb-10 text-center">
            <h1 className="text-4xl font-bold bg-clip-text text-transparent bg-gradient-to-r from-indigo-400 to-emerald-400 mb-2">
              文档格式转换
            </h1>
            <p className="text-slate-400">纯本地运行 · 隐私安全 · 多格式互转</p>
          </header>

          <main className="space-y-6">
            {/* 上传区域 */}
            {!file ? (
              <div
                onClick={handleContainerClick}
                className="cursor-pointer border-2 border-dashed border-white/20 rounded-2xl p-12 text-center hover:border-indigo-400/50 hover:bg-white/5 transition-all group/box"
              >
                <input
                  type="file"
                  id="file-input"
                  ref={fileInputRef}
                  onChange={handleFileChange}
                  onClick={(e) => e.stopPropagation()}
                  accept=".docx,.md,.pdf,.txt"
                  className="hidden"
                />
                <div className="inline-flex p-4 bg-indigo-500/10 rounded-full mb-4 group-hover/box:scale-110 transition-transform">
                  <FileUp className="w-8 h-8 text-indigo-400" />
                </div>
                <h3 className="text-xl font-medium mb-2">选择文档</h3>
                <p className="text-sm text-slate-500">支持 Word · Markdown · PDF · TXT</p>
              </div>
            ) : (
              <div className="bg-white/5 border border-white/10 rounded-2xl p-6 flex items-center justify-between">
                <div className="flex items-center space-x-4">
                  <div className="p-3 bg-indigo-500/20 rounded-xl">
                    <FileText className="w-6 h-6 text-indigo-400" />
                  </div>
                  <div className="overflow-hidden">
                    <p className="font-medium truncate max-w-[200px] sm:max-w-xs">{file.name}</p>
                    <p className="text-xs text-slate-500">{(file.size / 1024).toFixed(1)} KB</p>
                  </div>
                </div>
                <button onClick={reset} className="p-2 hover:bg-red-500/20 text-slate-500 hover:text-red-400 rounded-lg transition-colors">
                  <Trash2 className="w-5 h-5" />
                </button>
              </div>
            )}

            {/* 格式选择器 */}
            {file && (
              <div className="flex items-center gap-3 animate-in fade-in slide-in-from-bottom duration-500">
                <div className="flex-1 bg-white/5 border border-white/10 rounded-xl px-4 py-3 text-sm text-slate-300">
                  {FORMAT_CONFIG[inputExt]?.label}
                </div>
                <div className="p-2 bg-white/5 rounded-full">
                    <ArrowRight className="w-4 h-4 text-indigo-400" />
                </div>
                <select
                  value={outputFmt}
                  onChange={e => setOutputFmt(e.target.value)}
                  className="flex-1 bg-slate-800 border border-white/10 rounded-xl px-4 py-3 text-sm text-slate-200 focus:outline-none focus:border-indigo-400/50 cursor-pointer hover:bg-slate-700 transition-colors"
                >
                  {availableOutputs.map(fmt => (
                    <option key={fmt} value={fmt}>{OUTPUT_LABELS[fmt]}</option>
                  ))}
                </select>
              </div>
            )}

            {/* 错误提示 */}
            {error && (
              <div className="flex items-center space-x-2 text-red-400 bg-red-400/10 p-4 rounded-xl border border-red-400/20">
                <AlertCircle className="w-5 h-5 shrink-0" />
                <p className="text-sm">{error}</p>
              </div>
            )}

            {/* 操作按钮 */}
            <div className="flex flex-col space-y-4">
              {!isConverted ? (
                <button
                  disabled={!file || isConverting}
                  onClick={handleConvert}
                  className="w-full h-14 bg-gradient-to-r from-indigo-600 to-indigo-500 hover:from-indigo-500 hover:to-indigo-400 disabled:opacity-50 disabled:cursor-not-allowed rounded-xl font-semibold text-white flex items-center justify-center space-x-2 shadow-lg shadow-indigo-500/20 transition-all active:scale-95"
                >
                  {isConverting ? (
                    <><Loader2 className="w-5 h-5 animate-spin" /><span>正在转换中...</span></>
                  ) : (
                    <><FileCode className="w-5 h-5" /><span>开始转换</span></>
                  )}
                </button>
              ) : (
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                  <button
                    onClick={handleConvert}
                    className="h-14 bg-gradient-to-r from-emerald-600 to-emerald-500 hover:from-emerald-500 hover:to-emerald-400 rounded-xl font-semibold text-white flex items-center justify-center space-x-2 shadow-lg shadow-emerald-500/20 transition-all active:scale-95"
                  >
                    <Download className="w-5 h-5" />
                    <span>重新下载</span>
                  </button>
                  <button
                    onClick={reset}
                    className="h-14 bg-white/5 hover:bg-white/10 border border-white/10 rounded-xl font-semibold text-slate-300 flex items-center justify-center space-x-2 transition-all active:scale-95"
                  >
                    <CheckCircle2 className="w-5 h-5 text-emerald-400" />
                    <span>继续转换</span>
                  </button>
                </div>
              )}
            </div>
          </main>

          {/* 预览区域 */}
          {previewHtml && (
            <div className="mt-10 animate-in fade-in zoom-in duration-700">
              <div className="flex items-center justify-between mb-4">
                <h4 className="text-sm font-semibold text-slate-400 uppercase tracking-wider">预览内容</h4>
                <div className="h-px flex-1 bg-white/10 mx-4" />
              </div>
              <div className="max-h-64 overflow-y-auto bg-slate-950/50 rounded-2xl p-6 border border-white/5 scrollbar-thin scrollbar-thumb-white/10">
                <div
                  className="prose prose-invert prose-sm max-w-none text-slate-300"
                  dangerouslySetInnerHTML={{ __html: previewHtml }}
                />
              </div>
            </div>
          )}

          {/* 历史记录区域 */}
          {history.length > 0 && (
            <div className="mt-10 animate-in fade-in duration-700">
             <div className="flex items-center justify-between mb-4">
                <div className="flex items-center space-x-2">
                  <History className="w-5 h-5 text-indigo-400" />
                  <h4 className="text-sm font-semibold text-slate-300">转换历史记录</h4>
                </div>
                <button
                  onClick={clearHistory}
                  className="text-xs text-red-500 hover:text-red-400 transition-colors flex items-center space-x-1"
                >
                  <Trash className="w-3 h-3" />
                  <span>清空全部</span>
                </button>
              </div>
              <div className="bg-slate-950/40 rounded-2xl border border-white/5 overflow-hidden">
                <div className="max-h-64 overflow-y-auto scrollbar-thin scrollbar-thumb-white/10 divide-y divide-white/5">
                  {history.map((item) => (
                    <div key={item.id} className="p-4 hover:bg-white/5 transition-colors flex items-center justify-between group">
                      <div className="flex items-center space-x-4 overflow-hidden">
                        <div className="p-2 bg-indigo-500/10 rounded-lg shrink-0">
                          <FileCode className="w-4 h-4 text-indigo-400" />
                        </div>
                        <div className="overflow-hidden">
                          <p className="text-sm font-medium text-slate-200 truncate pr-4">{item.fileName}</p>
                          <div className="flex items-center text-xs text-slate-500 mt-1 space-x-3">
                            <span className="flex items-center">
                              <span className="text-indigo-400 font-medium">{item.oriFormat}</span>
                              <ArrowRight className="w-3 h-3 mx-1 opacity-50" />
                              <span className="text-emerald-400 font-medium">{item.targetFormat}</span>
                            </span>
                            <span className="flex items-center space-x-1 opacity-70 border-l border-white/10 pl-3">
                              <Clock className="w-3 h-3" />
                              <span>{item.time}</span>
                            </span>
                          </div>
                        </div>
                      </div>
                      <button
                        onClick={() => deleteHistoryRecord(item.id)}
                        className="p-2 text-slate-500 hover:text-red-400 hover:bg-red-400/10 rounded-lg opacity-0 group-hover:opacity-100 transition-all shrink-0"
                        title="删除记录"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            </div>
          )}

        </div>
      </div>
    </div>
  );
};

export default App;
