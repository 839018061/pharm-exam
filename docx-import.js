/* 试题导入模板（.docx）浏览器端解析：不依赖第三方库
   模板格式（见 ./templates/question-import-template.docx）：
   【单选】题干 / A. 选项 / B. 选项 ... / 答案：A
   【多选】题干 / A 选项 / B 选项 ... / 答案：ABC
   【判断】题干 / 答案：正确|错误
   可选：分值：10 */
(function () {
  'use strict';
  const TYPE_MAP = { '单选': 'single', '多选': 'multiple', '判断': 'judge' };
  const TYPE_LABEL = { single: '单选题', multiple: '多选题', judge: '判断题' };
  const DEFAULT_SCORE = { single: 10, multiple: 15, judge: 10 };

  function unzip(u8) {
    const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    let eocd = -1;
    for (let i = u8.length - 22, min = Math.max(0, u8.length - 65557); i >= min; i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('不是有效的 .docx 文件');
    const count = dv.getUint16(eocd + 10, true);
    let p = dv.getUint32(eocd + 16, true);
    const dec = new TextDecoder('utf-8');
    const entries = new Map();
    for (let n = 0; n < count; n++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      const method = dv.getUint16(p + 10, true);
      const compSize = dv.getUint32(p + 20, true);
      const nameLen = dv.getUint16(p + 28, true);
      const extraLen = dv.getUint16(p + 30, true);
      const commentLen = dv.getUint16(p + 32, true);
      const off = dv.getUint32(p + 42, true);
      const name = dec.decode(u8.subarray(p + 46, p + 46 + nameLen));
      p += 46 + nameLen + extraLen + commentLen;
      const lNameLen = dv.getUint16(off + 26, true);
      const lExtraLen = dv.getUint16(off + 28, true);
      const start = off + 30 + lNameLen + lExtraLen;
      entries.set(name, { method, bytes: u8.subarray(start, start + compSize) });
    }
    return entries;
  }

  async function readEntryText(entries, name) {
    const e = entries.get(name);
    if (!e) return null;
    if (e.method === 0) return new TextDecoder('utf-8').decode(e.bytes);
    if (e.method !== 8) throw new Error('该 .docx 使用了不支持的压缩方式');
    if (typeof DecompressionStream === 'undefined') throw new Error('当前浏览器版本过低，请使用新版 Chrome / Edge 打开后再导入');
    try {
      const stream = new Blob([e.bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      const buf = await new Response(stream).arrayBuffer();
      return new TextDecoder('utf-8').decode(buf);
    } catch (err) {
      throw new Error('文档解压失败，请确认是用 Word / WPS 保存的 .docx 文件');
    }
  }

  function paraText(p) {
    let s = '';
    (function walk(node) {
      for (const ch of Array.from(node.childNodes)) {
        if (ch.nodeType !== 1) continue;
        const ln = ch.localName;
        if (ln === 't') s += ch.textContent || '';
        else if (ln === 'tab') s += ' ';
        else if (ln === 'br' || ln === 'cr') s += ' ';
        else walk(ch);
      }
    })(p);
    return s;
  }

  function collectParagraphs(xml) {
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('文档内容解析失败（document.xml 异常）');
    const body = doc.getElementsByTagNameNS('*', 'body')[0] || doc.documentElement;
    const out = [];
    (function visit(el) {
      for (const ch of Array.from(el.children)) {
        const ln = ch.localName;
        if (ln === 'p') out.push(paraText(ch));
        else if (ln === 'tbl') {
          for (const tr of Array.from(ch.children)) {
            if (tr.localName !== 'tr') continue;
            for (const tc of Array.from(tr.children)) {
              if (tc.localName !== 'tc') continue;
              for (const p of Array.from(tc.children)) if (p.localName === 'p') out.push(paraText(p));
            }
          }
        } else visit(ch);   // sdt 等容器
      }
    })(body);
    return out;
  }

  function parseParagraphs(paras) {
    const items = [], errors = [];
    const QSTART = /^【\s*(单选|多选|判断)\s*】\s*(.*)$/;
    const RE_ANS = /^答案\s*[:：]\s*(.*)$/;
    const RE_SCORE = /^(?:分值|分数)\s*[:：]\s*(\d+(?:\.\d+)?)\s*分?$/;
    const RE_OPT = /^([A-Ha-h])\s*(?:[\.、．:：\)]|\s+)\s*(.+)$/;
    const RE_SEP = /^[─━—\-_=·\s]{4,}$/;
    let cur = null, qNo = 0;

    function flush() {
      if (!cur) return;
      qNo += 1;
      const label = '第 ' + qNo + ' 题（' + TYPE_LABEL[cur.type] + '）';
      const errs = [];
      const content = cur.content.replace(/\s+/g, ' ').trim();
      if (!content) errs.push(label + '：缺少题目内容');
      let options = [], answer = '';
      if (cur.type === 'judge') {
        options = ['A. 正确', 'B. 错误'];
        const a = String(cur.answer || '').replace(/[\s。.．]/g, '');
        if (!a) errs.push(label + '：缺少「答案：正确 / 错误」');
        else if (/^(正确|对|是|√|✓|T|TRUE|A)$/i.test(a)) answer = 'A';
        else if (/^(错误|错|否|×|✗|X|F|FALSE|B)$/i.test(a)) answer = 'B';
        else errs.push(label + '：判断题答案「' + cur.answer + '」无效，应填「正确」或「错误」');
      } else {
        const opts = cur.options;
        const letters = opts.map(o => o.letter);
        if (opts.length < 2) errs.push(label + '：选项不足 2 个（每个选项单独一行，如「A. 内容」）');
        else if (new Set(letters).size !== letters.length) errs.push(label + '：选项字母有重复');
        else if (letters.join('') !== letters.map((_, i) => String.fromCharCode(65 + i)).join('')) errs.push(label + '：选项须从 A 开始按顺序编号（当前为 ' + letters.join('') + '）');
        else options = opts.map(o => o.letter + '. ' + o.text.replace(/\s+/g, ' ').trim());
        const rawAns = String(cur.answer || '').toUpperCase();
        const a = rawAns.replace(/[^A-H]/g, '');
        if (!a) errs.push(label + '：缺少「答案：X」');
        else if (cur.type === 'single' && a.length !== 1) errs.push(label + '：单选题答案应为 1 个字母，当前为「' + cur.answer + '」');
        else if (options.length && a.split('').some(x => letters.indexOf(x) < 0)) errs.push(label + '：答案「' + a + '」不在选项范围内');
        else answer = a.split('').sort().join('');
      }
      if (errs.length) { errors.push(...errs); return; }
      items.push({ question_type: cur.type, content, options, answer, score: Number(cur.score) || DEFAULT_SCORE[cur.type] });
    }

    for (const raw of paras) {
      const line = String(raw || '').replace(/\u00a0/g, ' ').trim();
      if (!line) continue;
      if (RE_SEP.test(line) || /^[↑↓]/.test(line)) continue;   // 分隔线 / 删除提示行
      const qm = line.match(QSTART);
      if (qm) { flush(); cur = { type: TYPE_MAP[qm[1]], content: qm[2].trim(), options: [], answer: '', score: 0 }; continue; }
      if (!cur) continue;                                       // 首个题目之前的填写说明，忽略
      const am = line.match(RE_ANS);
      if (am) { cur.answer = am[1].trim(); continue; }
      const sm = line.match(RE_SCORE);
      if (sm) { cur.score = Number(sm[1]); continue; }
      if (cur.type !== 'judge') {
        const om = line.match(RE_OPT);
        if (om) { cur.options.push({ letter: om[1].toUpperCase(), text: om[2].trim() }); continue; }
      }
      // 其余内容：充当题干或上一选项的续行
      if (cur.options.length) cur.options[cur.options.length - 1].text += ' ' + line;
      else cur.content = cur.content ? cur.content + ' ' + line : line;
    }
    flush();
    const stats = { single: 0, multiple: 0, judge: 0 };
    items.forEach(it => { stats[it.question_type] += 1; });
    return { items, errors, stats };
  }

  window.parseQuestionDocx = async function (u8) {
    const entries = unzip(u8);
    const xml = await readEntryText(entries, 'word/document.xml');
    if (!xml) throw new Error('未在文件中找到 word/document.xml，请确认是 Word 文档');
    return parseParagraphs(collectParagraphs(xml));
  };
})();
