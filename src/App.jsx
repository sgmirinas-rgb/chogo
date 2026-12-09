import { createContext, useContext, useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { useEditor, EditorContent, ReactNodeViewRenderer, NodeViewWrapper } from '@tiptap/react';
import { Node as TNode } from '@tiptap/core';
import StarterKit from '@tiptap/starter-kit';
import { supabase } from './supabase';

const APP = 'PSG Writing';
const FONTS = [
  ['Noto Serif KR', '본명조 (기본)', 'serif'], ['Nanum Myeongjo', '나눔명조', 'serif'],
  ['Gowun Batang', '고운바탕', 'serif'], ['Hahmlet', '함렛', 'serif'], ['Song Myung', '송명', 'serif'],
  ['Noto Sans KR', '본고딕', 'sans'], ['Nanum Gothic', '나눔고딕', 'sans'],
  ['Gowun Dodum', '고운돋움', 'sans'], ['IBM Plex Sans KR', 'IBM 플렉스', 'sans'],
  ['Nanum Gothic Coding', '나눔고딕코딩', 'sans'],
  ['Gaegu', '개구 (손글씨)', 'sans'], ['Nanum Pen Script', '나눔손글씨 펜', 'sans'],
];
const SIZES = [12, 13, 14, 15, 16, 17, 18, 19, 20, 22, 24, 26, 28, 32];
const LINES = [130, 150, 160, 170, 180, 190, 200, 220, 250];
const KIND = { folder: '폴더', doc: '글', ref: '자료', table: '표' };
const MARK = { folder: '▸', doc: '¶', ref: '◇', table: '▦' };
const STATUS = { saved: '저장됨', saving: '저장 중…', dirty: '저장 중…', error: '저장 실패 · 네트워크를 확인하세요' };
const DEF = { font: 'Noto Serif KR', size: 17, line: 190, para: 30 };
const DRAFTS = {};
const countOf = (t) => [t.replace(/\n/g, '').length, t.replace(/\s/g, '').length];
const loadPrefs = () => { try { return { ...DEF, ...JSON.parse(localStorage.getItem('psg-prefs')) }; } catch { return DEF; } };

export default function App() {
  const [session, setSession] = useState(undefined);
  useEffect(() => {
    supabase.auth.getSession().then(({ data }) => setSession(data.session));
    const { data } = supabase.auth.onAuthStateChange((_e, s) => setSession(s));
    return () => data.subscription.unsubscribe();
  }, []);
  if (session === undefined) return <div className="center">불러오는 중…</div>;
  return session ? <Workspace user={session.user} /> : <Login />;
}

function Login() {
  const [email, setEmail] = useState('');
  const [pw, setPw] = useState('');
  const [mode, setMode] = useState('in');
  const [msg, setMsg] = useState('');
  async function submit(e) {
    e.preventDefault();
    setMsg('');
    const { data, error } = mode === 'in'
      ? await supabase.auth.signInWithPassword({ email, password: pw })
      : await supabase.auth.signUp({ email, password: pw });
    if (error) setMsg(error.message);
    else if (mode === 'up' && !data.session) setMsg('확인 메일을 보냈어요. 메일의 링크를 누른 뒤 로그인하세요.');
  }
  return (
    <div className="center">
      <form className="login" onSubmit={submit}>
        <h1>{APP}</h1>
        <input type="email" placeholder="이메일" value={email} onChange={(e) => setEmail(e.target.value)} required />
        <input type="password" placeholder="비밀번호 (6자 이상)" value={pw} onChange={(e) => setPw(e.target.value)} required minLength={6} />
        <button className="primary">{mode === 'in' ? '로그인' : '가입하기'}</button>
        {msg && <p className="note">{msg}</p>}
        <button type="button" className="link" onClick={() => setMode(mode === 'in' ? 'up' : 'in')}>
          {mode === 'in' ? '처음이면 가입하기' : '이미 계정이 있어요'}
        </button>
      </form>
    </div>
  );
}

function download(name, data, type) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(data instanceof Blob ? data : new Blob([data], { type }));
  a.download = name;
  a.click();
  URL.revokeObjectURL(a.href);
}

async function buildDocx(items, font, line, para) {
  const { Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell, WidthType } = await import('docx');
  const H = [HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4];
  const runs = (c = []) => c.map((t) => {
    if (t.type === 'hardBreak') return new TextRun({ break: 1 });
    const m = (t.marks || []).map((x) => x.type);
    return new TextRun({ text: t.text || '', bold: m.includes('bold'), italics: m.includes('italic') });
  });
  const blocks = (list = [], quote = false) => list.flatMap((b) => {
    if (b.type === 'paragraph') return [new Paragraph({ children: runs(b.content), indent: quote ? { left: 480 } : { firstLine: 220 } })];
    if (b.type === 'heading') return [new Paragraph({ heading: H[b.attrs.level + 1], children: runs(b.content) })];
    if (b.type === 'bulletList') return b.content.flatMap((li) => (li.content || []).map((p) => new Paragraph({ children: runs(p.content), bullet: { level: 0 } })));
    if (b.type === 'blockquote') return blocks(b.content, true);
    if (b.type === 'dataTable') return b.attrs?.data?.cols?.length ? [tableOf(b.attrs.data)] : [];
    if (b.type === 'horizontalRule') return [new Paragraph({ text: '* * *', alignment: 'center' })];
    return [];
  });
  const cellText = (c, v) => (c.type === 'check' ? (v === true ? '✓' : '') : String(v ?? ''));
  const tableOf = (d) => new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: d.cols.map((c) => new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: c.name, bold: true })] })] })) }),
      ...d.rows.map((r) => new TableRow({ children: d.cols.map((c) => new TableCell({ children: [new Paragraph({ text: cellText(c, r.cells[c.id]) })] })) })),
    ],
  });
  const children = items.flatMap((n) => [
    new Paragraph({ heading: n.kind === 'folder' ? H[0] : H[1], text: n.title }),
    ...(n.kind === 'doc' ? blocks(n.content?.content) : n.kind === 'table' && n.content?.cols?.length ? [tableOf(n.content)] : []),
  ]);
  const doc = new Document({
    styles: { default: { document: { run: { font, size: 22 }, paragraph: { spacing: { line, after: para } } } } },
    sections: [{ children }],
  });
  return Packer.toBlob(doc);
}

function Workspace({ user }) {
  const [nodes, setNodes] = useState([]);
  const [selId, setSelId] = useState(null);
  const [pinId, setPinId] = useState(null);
  const [open, setOpen] = useState(new Set());
  const [q, setQ] = useState('');
  const [epoch, setEpoch] = useState(0);
  const [drawer, setDrawer] = useState(false);
  const [err, setErr] = useState('');
  const [prefs, setPrefs] = useState(loadPrefs);
  const versions = useRef({});
  const dragId = useRef(null);
  const menu = useRef(null);
  const [scope, setScope] = useState(null);
  const [over, setOver] = useState(null);
  const [menuId, setMenuId] = useState(null);
  const [collapsed, setCollapsed] = useState(false);
  const ready = useRef(false);
  const first = useRef(true);
  const nodesRef = useRef([]);
  nodesRef.current = nodes;
  const chain = useRef({});

  const setPref = (k, v) => setPrefs((p) => {
    const n = { ...p, [k]: v };
    try { localStorage.setItem('psg-prefs', JSON.stringify(n)); } catch {}
    return n;
  });

  function reveal(id, list = nodesRef.current) {
    const add = [];
    for (let n = list.find((x) => x.id === id); n && n.parent_id; n = list.find((x) => x.id === n.parent_id)) add.push(n.parent_id);
    if (add.length) setOpen((o) => new Set([...o, ...add]));
  }
  async function load(initial) {
    const { data, error } = await supabase.from('nodes').select('*').order('created_at');
    if (error) return setErr(error.message);
    data.forEach((n) => (versions.current[n.id] = n.version));
    Object.keys(DRAFTS).forEach((k) => delete DRAFTS[k]);
    setNodes(data);
    setEpoch((e) => e + 1);
    if (initial === true) {
      const h = decodeURIComponent(location.hash.slice(1));
      let last = null;
      try { last = localStorage.getItem('psg-last'); } catch {}
      const id = [h, last].find((x) => x && data.some((n) => n.id === x));
      ready.current = true;
      if (id) { reveal(id, data); setSelId(id); } else first.current = false;
    }
  }
  useEffect(() => { load(true); }, []);
  useEffect(() => {
    const onPop = () => {
      const id = decodeURIComponent(location.hash.slice(1));
      setSelId(id || null);
      if (id) reveal(id);
    };
    window.addEventListener('popstate', onPop);
    return () => window.removeEventListener('popstate', onPop);
  }, []);
  useEffect(() => {
    if (!ready.current) return;
    const cur = decodeURIComponent(location.hash.slice(1));
    if ((selId || '') !== cur) {
      const url = selId ? '#' + selId : location.pathname + location.search;
      if (first.current) history.replaceState(null, '', url); else history.pushState(null, '', url);
    }
    first.current = false;
    try { selId ? localStorage.setItem('psg-last', selId) : localStorage.removeItem('psg-last'); } catch {}
  }, [selId]);
  useEffect(() => {
    if (!menuId) return;
    const close = () => setMenuId(null);
    document.addEventListener('click', close);
    return () => document.removeEventListener('click', close);
  }, [menuId]);

  const kids = useMemo(() => {
    const m = {};
    nodes.forEach((n) => (m[n.parent_id ?? 'root'] ||= []).push(n));
    Object.values(m).forEach((a) => a.sort((x, y) => x.position - y.position));
    return m;
  }, [nodes]);

  const sel = nodes.find((n) => n.id === selId);
  const pinned = nodes.find((n) => n.id === pinId);
  const descendants = (id) => {
    const s = new Set();
    const w = (i) => { s.add(i); (kids[i] || []).forEach((c) => w(c.id)); };
    w(id);
    return s;
  };
  const fail = (error) => error && setErr(error.message);

  async function addNode(kind) {
    const parent = sel ? (sel.kind === 'folder' ? sel.id : sel.parent_id) : null;
    const position = nodes.filter((n) => n.parent_id === parent).length;
    const { data, error } = await supabase.from('nodes')
      .insert({ kind, parent_id: parent, position, title: '새 ' + KIND[kind], content: kind === 'table' ? newTable() : null }).select().single();
    if (error) return fail(error);
    versions.current[data.id] = data.version;
    setNodes((ns) => [...ns, data]);
    if (parent) setOpen((o) => new Set(o).add(parent));
    setSelId(data.id);
    setDrawer(false);
  }

  async function addIn(parent, kind = 'doc', extra = {}) {
    const position = nodes.filter((n) => n.parent_id === parent).length;
    const { data, error } = await supabase.from('nodes')
      .insert({ kind, parent_id: parent, position, title: extra.title || '새 ' + KIND[kind], content: extra.content ?? null }).select().single();
    if (error) return fail(error);
    versions.current[data.id] = data.version;
    setNodes((ns) => [...ns, data]);
    if (parent) setOpen((o) => new Set(o).add(parent));
    return data;
  }
  async function patch(id, fields) {
    setNodes((ns) => ns.map((n) => (n.id === id ? { ...n, ...fields } : n)));
    fail((await supabase.from('nodes').update(fields).eq('id', id)).error);
  }

  async function remove(node) {
    const ids = descendants(node.id);
    const msg = ids.size > 1 ? `"${node.title}" 폴더와 안의 항목 ${ids.size - 1}개를 모두 지울까요?` : `"${node.title}"을(를) 지울까요?`;
    if (!window.confirm(msg)) return;
    const paths = nodes.filter((n) => ids.has(n.id)).flatMap((n) => (n.files || []).map((f) => f.path));
    if (paths.length) supabase.storage.from('refs').remove(paths);
    const { error } = await supabase.from('nodes').delete().eq('id', node.id);
    if (error) return fail(error);
    setNodes((ns) => ns.filter((n) => !ids.has(n.id)));
    if (ids.has(pinId)) setPinId(null);
    setSelId((cur) => (ids.has(cur) ? null : cur));
  }

  async function moveTo(node, parent, beforeId) {
    const pid = parent || null;
    const sibs = (kids[pid ?? 'root'] || []).filter((n) => n.id !== node.id);
    const at = beforeId ? sibs.findIndex((n) => n.id === beforeId) : sibs.length;
    sibs.splice(at < 0 ? sibs.length : at, 0, { ...node, parent_id: pid });
    setNodes((ns) => ns.map((n) => (n.id === node.id ? { ...n, parent_id: pid } : n)));
    if (pid) setOpen((o) => new Set(o).add(pid));
    fail((await supabase.from('nodes').update({ parent_id: pid }).eq('id', node.id)).error);
    setOrder(sibs);
  }
  function dropTree(target) {
    const id = dragId.current;
    dragId.current = null;
    setOver(null);
    const node = nodes.find((n) => n.id === id);
    if (!node || (target && descendants(id).has(target.id))) return;
    if (!target) return moveTo(node, null);
    if (target.kind === 'folder') return moveTo(node, target.id);
    moveTo(node, target.parent_id, target.id);
  }

  async function setOrder(list) {
    const pos = new Map(list.map((n, i) => [n.id, i]));
    const changed = list.filter((n, i) => n.position !== i);
    setNodes((ns) => ns.map((n) => (pos.has(n.id) ? { ...n, position: pos.get(n.id) } : n)));
    const res = await Promise.all(changed.map((n) => supabase.from('nodes').update({ position: pos.get(n.id) }).eq('id', n.id)));
    fail(res.find((r) => r.error)?.error);
  }
  const shift = (list, id, d) => {
    const i = list.findIndex((n) => n.id === id), j = i + d;
    if (j < 0 || j >= list.length) return;
    const a = [...list];
    [a[i], a[j]] = [a[j], a[i]];
    setOrder(a);
  };
  const dropOn = (list, target) => {
    const from = dragId.current;
    if (!from || from === target) return;
    const fi = list.findIndex((n) => n.id === from), ti = list.findIndex((n) => n.id === target);
    const a = list.filter((n) => n.id !== from);
    a.splice(fi < ti ? a.findIndex((n) => n.id === target) + 1 : a.findIndex((n) => n.id === target), 0, list[fi]);
    setOrder(a);
  };

  function saveDoc(id, content, body_text) {
    const run = async () => {
      try {
        const v = versions.current[id];
        const { data, error } = await supabase.from('nodes')
          .update({ content, body_text, version: v + 1, updated_at: new Date().toISOString() })
          .eq('id', id).eq('version', v).select('version');
        if (error) return 'error';
        if (!data.length) return 'conflict';
        versions.current[id] = data[0].version;
        setNodes((ns) => ns.map((n) => (n.id === id ? { ...n, content, body_text, version: data[0].version } : n)));
        return 'saved';
      } catch { return 'error'; }
    };
    const p = (chain.current[id] || Promise.resolve()).then(run);
    chain.current[id] = p.catch(() => {});
    return p;
  }

  const folderOf = sel ? (sel.kind === 'folder' ? sel : nodes.find((n) => n.id === sel.parent_id)) : null;
  const avail = { doc: sel?.kind === 'doc' || sel?.kind === 'table', folder: !!folderOf, all: true };
  const eff = scope && avail[scope] ? scope : avail.doc ? 'doc' : avail.folder ? 'folder' : 'all';
  const scopeNode = eff === 'doc' ? sel : eff === 'folder' ? folderOf : null;
  const scopeName = scopeNode ? scopeNode.title : '전체 원고';
  const stamp = new Date().toISOString().slice(0, 10);
  const flatten = () => {
    const out = [];
    const walk = (n) => { if (n.kind === 'ref' || (n.kind === 'table' && n !== scopeNode)) return; out.push(n); (kids[n.id] || []).forEach(walk); };
    if (scopeNode) walk(scopeNode); else (kids.root || []).forEach(walk);
    return out;
  };
  const crumbs = [];
  for (let n = sel; n; n = nodes.find((x) => x.id === n.parent_id)) crumbs.unshift(n);
  const exportAs = async (type) => {
    menu.current?.removeAttribute('open');
    const base = `${APP}-${scopeName}-${stamp}`;
    if (type === 'json') return download(`${APP}-백업-${stamp}.json`, JSON.stringify(nodes, null, 2), 'application/json');
    if (type === 'print') return window.print();
    const items = flatten();
    if (type === 'txt')
      return download(base + '.txt', items.map((n) => (n.kind === 'folder' ? `# ${n.title}\n\n` : `${n.title}\n\n${n.body_text}\n\n* * *\n\n`)).join(''), 'text/plain');
    try {
      const sans = FONTS.find((f) => f[0] === prefs.font)?.[2] === 'sans';
      download(base + '.docx', await buildDocx(items, sans ? '맑은 고딕' : '바탕', prefs.line * 2, Math.round(prefs.para * 2.2)));
    } catch (e) { setErr('Word 파일을 만들지 못했어요: ' + e.message); }
  };

  const setView = (v) => patch(sel.id, { content: { ...(sel.content?.cols ? sel.content : defaultDb()), view: v } });
  const toggleSide = () => (window.matchMedia('(max-width: 760px)').matches ? setDrawer((d) => !d) : setCollapsed((c) => !c));
  const pick = (n) => {
    setSelId(n.id);
    if (n.kind === 'folder') setOpen((o) => { const s = new Set(o); s.has(n.id) ? s.delete(n.id) : s.add(n.id); return s; });
    else setDrawer(false);
  };
  const openCard = (n) => {
    setSelId(n.id);
    if (n.kind === 'folder') setOpen((o) => new Set(o).add(n.id));
  };

  const renderTree = (pid, depth) => (kids[pid] || []).map((n) => (
    <div key={n.id}>
      <div data-node={n.id} className={'row-wrap' + (n.id === selId ? ' on' : '') + (n.id === over ? ' over' : '')}
        draggable onDragStart={() => (dragId.current = n.id)} onDragEnd={() => setOver(null)}
        onDragOver={(e) => e.preventDefault()} onDragEnter={() => setOver(n.id)}
        onDrop={(e) => { e.stopPropagation(); dropTree(n); }}>
        <button className="row" style={{ paddingLeft: 14 + depth * 16 }} onClick={() => pick(n)}>
          <span className="mark">{n.kind === 'folder' && open.has(n.id) ? '▾' : MARK[n.kind]}</span>{n.title}
        </button>
        <button className="dots" aria-label="메뉴" onClick={(e) => { e.stopPropagation(); setMenuId(menuId === n.id ? null : n.id); }}>⋯</button>
        {menuId === n.id && (
          <div className="ctx" onClick={(e) => e.stopPropagation()}>
            <button onClick={() => { setMenuId(null); const t = window.prompt('새 이름', n.title); if (t && t.trim()) patch(n.id, { title: t.trim() }); }}>이름 바꾸기</button>
            <select value="" onChange={(e) => { setMenuId(null); moveTo(n, e.target.value === '__root' ? null : e.target.value); }}>
              <option value="" disabled>폴더로 이동…</option>
              <option value="__root">최상위</option>
              {nodes.filter((f) => f.kind === 'folder' && !descendants(n.id).has(f.id)).map((f) => <option key={f.id} value={f.id}>{f.title}</option>)}
            </select>
            {n.kind !== 'folder' && <button onClick={() => { setMenuId(null); setPinId(n.id); }}>옆에 고정</button>}
            <button onClick={() => { setMenuId(null); remove(n); }}>삭제</button>
          </div>
        )}
      </div>
      {n.kind === 'folder' && open.has(n.id) && <div className="kids">{renderTree(n.id, depth + 1)}</div>}
    </div>
  ));

  const term = q.trim().toLowerCase();
  const hits = term ? nodes.filter((n) => n.kind !== 'folder' && (n.title.toLowerCase().includes(term) || n.body_text.toLowerCase().includes(term))) : [];
  const fam = FONTS.find((f) => f[0] === prefs.font) || FONTS[0];
  const style = { '--write': `'${fam[0]}', ${fam[2] === 'sans' ? 'sans-serif' : 'serif'}`, '--size': prefs.size + 'px', '--lh': prefs.line / 100, '--pg': prefs.para / 100 + 'em' };
  const showType = (sel && sel.kind !== 'folder' && sel.kind !== 'table') || (pinned && pinned.id !== selId);
  const boardList = !sel ? kids.root || [] : sel.kind === 'folder' ? kids[sel.id] || [] : null;

  return (
    <DbCtx.Provider value={{ nodes, kids, patch, addIn, go: setSelId, setOrder, remove }}>
    <div className={'app' + (collapsed ? ' collapsed' : '')} style={style}>
      <aside className={'side' + (drawer ? ' show' : '')}>
        <div className="side-head">
          <div className="brand-row">
            <h1><button className="brand" onClick={() => { setSelId(null); setDrawer(false); }}>{APP}</button></h1>
            <button className="close" onClick={toggleSide}>닫기 ✕</button>
          </div>
          <div className="btns">
            <button onClick={() => addNode('doc')}>+ 글</button>
            <button onClick={() => addNode('folder')}>+ 폴더</button>
            <button onClick={() => addNode('ref')}>+ 자료</button>
          </div>
          <input className="search" placeholder="제목·본문 검색" value={q} onChange={(e) => setQ(e.target.value)} />
        </div>
        <nav className="tree" onDragOver={(e) => e.preventDefault()} onDrop={() => dropTree(null)}>
          {term
            ? hits.length
              ? hits.map((n) => <button key={n.id} className={'row' + (n.id === selId ? ' on' : '')} onClick={() => pick(n)}><span className="mark">{MARK[n.kind]}</span>{n.title}</button>)
              : <p className="empty">검색 결과가 없어요.</p>
            : nodes.length ? renderTree('root', 0) : <p className="empty">"+ 글"을 눌러 첫 글을 시작하세요.</p>}
        </nav>
        <div className="side-foot">
          <span className="who">{user.email}</span>
          <button onClick={() => supabase.auth.signOut()}>로그아웃</button>
        </div>
      </aside>
      <div className={'scrim' + (drawer ? ' show' : '')} onClick={() => setDrawer(false)} />

      <main className="main">
        <div className="topbar">
          <button className="menu" onClick={toggleSide} aria-label="목록 열기·닫기">☰<span className="mt"> 목록</span></button>
          <div className="topbar-in">
          {showType && <>
          <select value={prefs.font} onChange={(e) => setPref('font', e.target.value)} aria-label="글꼴">
            {FONTS.map((f) => <option key={f[0]} value={f[0]}>{f[1]}</option>)}
          </select>
          <select value={prefs.size} onChange={(e) => setPref('size', +e.target.value)} aria-label="글자 크기">
            {SIZES.map((s) => <option key={s} value={s}>{s}px</option>)}
          </select>
          <span className="sqs">
            <Pick label="줄 간격" icon={ICON_LINE} value={prefs.line} options={LINES} fmt={(v) => v + '%'} onPick={(v) => setPref('line', v)} />
            <Pick label="문단 간격" icon={ICON_PARA} value={prefs.para} options={PARAS} fmt={(v) => (v ? v + '%' : '없음')} onPick={(v) => setPref('para', v)} />
          </span>
          <div id="tb-slot" className="tb-slot" />
          </>}
          <details className="pop" ref={menu}>
            <summary>내보내기</summary>
            <div className="pop-body">
              <fieldset className="scope">
                <label><input type="radio" name="scope" disabled={!avail.doc} checked={eff === 'doc'} onChange={() => setScope('doc')} /> 이 글만{avail.doc ? ` (${sel.title})` : ''}</label>
                <label><input type="radio" name="scope" disabled={!avail.folder} checked={eff === 'folder'} onChange={() => setScope('folder')} /> 이 폴더 전체{folderOf ? ` (${folderOf.title})` : ''}</label>
                <label><input type="radio" name="scope" checked={eff === 'all'} onChange={() => setScope('all')} /> 모든 폴더 (전체 원고)</label>
              </fieldset>
              <button onClick={() => exportAs('docx')}>Word (.docx)</button>
              <button onClick={() => exportAs('txt')}>텍스트 (.txt)</button>
              <button onClick={() => exportAs('print')}>인쇄 · PDF 저장 (보고 있는 화면)</button>
              <button onClick={() => exportAs('json')}>전체 백업 (.json, 선택)</button>
            </div>
          </details>
          {showType && <span className="brk" />}
          </div>
        </div>
        {err && <div className="banner">{err} <button onClick={() => setErr('')}>닫기</button></div>}

        <div className="work">
          <section className="pane">
            <div className={'fade' + (boardList || sel?.kind === 'table' ? ' wide' : '')} key={selId ?? 'root'}>
            {sel && (
              <div className="crumbs">
                <span className="trail"><button onClick={() => setSelId(null)}>전체</button>
                {crumbs.slice(0, -1).map((n) => <span key={n.id}> › <button onClick={() => setSelId(n.id)}>{n.title}</button></span>)}</span>
                <span className="acts">
                <select value={sel.parent_id || ''} onChange={(e) => moveTo(sel, e.target.value)} aria-label="폴더로 이동">
                  <option value="">최상위</option>
                  {nodes.filter((n) => n.kind === 'folder' && !descendants(sel.id).has(n.id)).map((n) => <option key={n.id} value={n.id}>{n.title}</option>)}
                </select>
                {sel.kind !== 'folder' && <button onClick={() => setPinId(sel.id)}>옆에 고정</button>}
                <button className="danger" onClick={() => remove(sel)}>삭제</button>
                </span>
              </div>
            )}
            {sel && (
              <div className="title-row">
                <input className="title" key={sel.id + '-' + epoch} defaultValue={sel.title}
                  onBlur={(e) => { const t = e.target.value.trim() || '제목 없음'; if (t !== sel.title) patch(sel.id, { title: t }); }} />
                <span id="stat-slot" className="stat-slot" />
              </div>
            )}
            {boardList ? (
              <>
                <div className="board-bar">
                  {sel ? (
                    <span className="btns">
                      <button className={sel.content?.view === 'table' ? '' : 'on'} onClick={() => setView('board')}>카드</button>
                      <button className={sel.content?.view === 'table' ? 'on' : ''} onClick={() => setView('table')}>표</button>
                    </span>
                  ) : <span />}
                  <span className="btns">
                    <button onClick={() => addNode('doc')}>+ 글</button>
                    <button onClick={() => addNode('folder')}>+ 폴더</button>
                    <button onClick={() => addNode('ref')}>+ 자료</button>
                  </span>
                </div>
                {sel?.kind === 'folder' && sel.content?.view === 'table' ? <DbTable folderId={sel.id} /> : boardList.length ? (
                  <Board list={boardList} kids={kids} epoch={epoch} patch={patch} shift={shift} setOrder={setOrder} onOpen={openCard} onOverTree={setOver}
                    onDropTree={(id, tid) => { dragId.current = id; dropTree(nodes.find((x) => x.id === tid)); }} />
                ) : null}
              </>
            ) : sel.kind === 'table' ? <TableView key={sel.id + '-' + epoch} node={sel} onSave={saveDoc} onReload={load} main /> : <Editor key={sel.id + '-' + epoch} node={sel} onSave={saveDoc} onReload={load} main
              extra={sel.kind === 'ref' && <Files node={sel} user={user} patch={patch} setErr={setErr} />} />}
            </div>
          </section>
          {pinned && pinned.id !== selId && (
            <section className="pane pin">
              <div className="pin-head"><b>{MARK[pinned.kind]} {pinned.title}</b><button onClick={() => setPinId(null)}>닫기</button></div>
              {pinned.kind === 'table' ? <TableView key={'pin-' + pinned.id + '-' + epoch} node={pinned} onSave={saveDoc} onReload={load} /> : (
                <Editor key={'pin-' + pinned.id + '-' + epoch} node={pinned} onSave={saveDoc} onReload={load}
                extra={pinned.kind === 'ref' && <Files node={pinned} user={user} patch={patch} setErr={setErr} />} />
              )}
            </section>
          )}
        </div>
      </main>
    </div>
    </DbCtx.Provider>
  );
}

function Editor({ node, onSave, onReload, extra, main }) {
  const [status, setStatus] = useState('saved');
  const [cnt, setCnt] = useState(countOf(DRAFTS[node.id]?.text ?? node.body_text));
  const timer = useRef(null);
  const pending = useRef(null);
  const busy = useRef(false);

  const flush = async () => {
    if (busy.current || !pending.current) return;
    busy.current = true;
    const p = pending.current;
    pending.current = null;
    setStatus('saving');
    const r = await onSave(node.id, p.json, p.text);
    busy.current = false;
    if (pending.current && r === 'saved') flush();
    else setStatus(r);
  };

  const editor = useEditor({
    extensions: [StarterKit, DataTable, DbView],
    content: DRAFTS[node.id]?.json || node.content || '',
    onUpdate: ({ editor }) => {
      const text = editor.getText({ blockSeparator: '\n\n' });
      setCnt(countOf(text));
      pending.current = { json: editor.getJSON(), text };
      DRAFTS[node.id] = pending.current;
      setStatus('dirty');
      clearTimeout(timer.current);
      timer.current = setTimeout(flush, 800);
    },
  });
  useEffect(() => () => { clearTimeout(timer.current); flush(); }, []);

  const ctx = useContext(DbCtx);
  const [slot, setSlot] = useState(null);
  const [stat, setStat] = useState(null);
  useEffect(() => { if (main) { setSlot(document.getElementById('tb-slot')); setStat(document.getElementById('stat-slot')); } }, []);
  if (!editor) return null;
  const c = () => editor.chain().focus();
  const makeDb = async () => {
    const me = ctx.nodes.find((n) => n.id === node.id);
    const f = await ctx.addIn(me?.parent_id ?? null, 'folder', { title: '새 표', content: defaultDb() });
    if (f) c().insertContent([{ type: 'dbView', attrs: { folderId: f.id } }, { type: 'paragraph' }]).run();
  };
  const T = ({ label, cmd, active }) => (
    <button className={active ? 'on' : ''} title={label} aria-label={label} onMouseDown={(e) => e.preventDefault()} onClick={cmd}>
      <span className="g" /><span className="lb">{label}</span>
    </button>
  );
  const fmt = (
    <div className="fmt">
        <T label="굵게" cmd={() => c().toggleBold().run()} active={editor.isActive('bold')} />
        <T label="기울임" cmd={() => c().toggleItalic().run()} active={editor.isActive('italic')} />
        <T label="제목1" cmd={() => c().toggleHeading({ level: 1 }).run()} active={editor.isActive('heading', { level: 1 })} />
        <T label="제목2" cmd={() => c().toggleHeading({ level: 2 }).run()} active={editor.isActive('heading', { level: 2 })} />
        <T label="목록" cmd={() => c().toggleBulletList().run()} active={editor.isActive('bulletList')} />
        <T label="인용" cmd={() => c().toggleBlockquote().run()} active={editor.isActive('blockquote')} />
        <T label="구분선" cmd={() => c().setHorizontalRule().run()} />
        <T label="표" cmd={makeDb} />
        <T label="되돌리기" cmd={() => c().undo().run()} />
    </div>
  );
  const st = <span className="stat">공백 포함 {cnt[0].toLocaleString()}자 · 제외 {cnt[1].toLocaleString()}자 · {STATUS[status] || ''}</span>;
  return (
    <>
      {main && slot && createPortal(fmt, slot)}
      {main ? stat && createPortal(st, stat) : <div className="statline">{fmt}{st}</div>}
      {status === 'conflict' && (
        <div className="banner">
          다른 기기에서 먼저 수정했어요. 지금 화면의 글을 복사해 둔 뒤 최신 내용을 불러오세요.
          <button onClick={onReload}>최신 내용 불러오기</button>
        </div>
      )}
      {extra}
      <EditorContent editor={editor} className="page" />
    </>
  );
}

function Files({ node, user, patch, setErr }) {
  const [urls, setUrls] = useState({});
  const [busy, setBusy] = useState(false);
  const files = node.files || [];
  useEffect(() => {
    const need = files.map((f) => f.path).filter((p) => !urls[p]);
    if (!need.length) return;
    supabase.storage.from('refs').createSignedUrls(need, 3600).then(({ data }) => {
      if (data) setUrls((u) => ({ ...u, ...Object.fromEntries(data.map((d) => [d.path, d.signedUrl])) }));
    });
  }, [files.length]);

  async function add(e) {
    const list = [...e.target.files];
    e.target.value = '';
    setBusy(true);
    const added = [];
    for (const f of list) {
      if (f.size > 20 * 1024 * 1024) { setErr(`${f.name}: 20MB 이하 파일만 올릴 수 있어요.`); continue; }
      const path = `${user.id}/${node.id}/${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
      const { error } = await supabase.storage.from('refs').upload(path, f, { contentType: f.type || 'application/octet-stream' });
      if (error) { setErr(error.message); continue; }
      added.push({ path, name: f.name, type: f.type || '', size: f.size });
    }
    setBusy(false);
    if (added.length) patch(node.id, { files: [...files, ...added] });
  }
  async function del(f) {
    if (!window.confirm(`"${f.name}" 파일을 지울까요?`)) return;
    await supabase.storage.from('refs').remove([f.path]);
    patch(node.id, { files: files.filter((x) => x.path !== f.path) });
  }
  return (
    <div className="files">
      <label className="upload">
        <input type="file" multiple hidden onChange={add} />
        {busy ? '올리는 중…' : '+ 이미지·파일 추가'}
      </label>
      {files.map((f) => (
        <div key={f.path} className="file">
          {f.type.startsWith('image/') && urls[f.path]
            ? <a href={urls[f.path]} target="_blank" rel="noreferrer"><img src={urls[f.path]} alt={f.name} /></a>
            : <a className="doc" href={urls[f.path]} target="_blank" rel="noreferrer">첨부 · {f.name}</a>}
          <button onClick={() => del(f)} aria-label="파일 삭제">✕</button>
        </div>
      ))}
    </div>
  );
}

function Board({ list, kids, epoch, patch, shift, setOrder, onOpen, onDropTree, onOverTree }) {
  const [drag, setDrag] = useState(null);
  const [mark, setMark] = useState(null);
  const wrap = useRef(null);
  const suppress = useRef(false);

  function start(e, n) {
    if (e.button > 0) return;
    const r = e.currentTarget.closest('.card').getBoundingClientRect();
    const dx = e.clientX - r.left, dy = e.clientY - r.top, sx = e.clientX, sy = e.clientY;
    let moved = false, last = { y: sy }, m = null;
    const pane = wrap.current.closest('.pane');
    const timer = setInterval(() => {
      if (!moved) return;
      const pr = pane.getBoundingClientRect();
      if (last.y < pr.top + 50) pane.scrollTop -= 14;
      else if (last.y > pr.bottom - 50) pane.scrollTop += 14;
    }, 16);
    const move = (ev) => {
      last = { y: ev.clientY };
      if (!moved && Math.hypot(ev.clientX - sx, ev.clientY - sy) < 6) return;
      moved = true;
      setDrag({ x: ev.clientX - dx, y: ev.clientY - dy, w: r.width, label: n.title, id: n.id });
      const row = document.elementFromPoint(ev.clientX, ev.clientY)?.closest('[data-node]');
      onOverTree(row ? row.dataset.node : null);
      m = null;
      const br = wrap.current.getBoundingClientRect();
      if (!row && ev.clientX >= br.left && ev.clientX <= br.right && ev.clientY >= br.top - 20 && ev.clientY <= br.bottom + 20) {
        let best = null, bd = Infinity;
        wrap.current.querySelectorAll('.card').forEach((c) => {
          if (c.dataset.id === n.id) return;
          const b = c.getBoundingClientRect();
          const cx = b.left + b.width / 2, cy = b.top + b.height / 2;
          const d = Math.hypot(ev.clientX - cx, ev.clientY - cy);
          if (d < bd) { bd = d; best = { id: c.dataset.id, rx: (ev.clientX - cx) / (b.width / 2), ry: (ev.clientY - cy) / (b.height / 2) }; }
        });
        if (best) {
          const h = Math.abs(best.rx) > Math.abs(best.ry);
          m = { id: best.id, after: h ? best.rx > 0 : best.ry > 0, side: h ? (best.rx > 0 ? 'r' : 'l') : (best.ry > 0 ? 'b' : 't') };
        }
      }
      setMark(m);
    };
    const end = (ev) => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', end);
      window.removeEventListener('pointercancel', end);
      clearInterval(timer);
      setDrag(null); setMark(null); onOverTree(null);
      if (!moved) return;
      suppress.current = true;
      setTimeout(() => (suppress.current = false), 60);
      if (ev.type !== 'pointerup') return;
      const el = document.elementFromPoint(ev.clientX, ev.clientY);
      const row = el?.closest('[data-node]');
      if (row) return onDropTree(n.id, row.dataset.node);
      if (el?.closest('.tree')) return onDropTree(n.id, null);
      if (m) {
        const a = list.filter((x) => x.id !== n.id);
        const ti = a.findIndex((x) => x.id === m.id);
        a.splice(m.after ? ti + 1 : ti, 0, list.find((x) => x.id === n.id));
        setOrder(a);
      }
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', end);
    window.addEventListener('pointercancel', end);
  }

  return (
    <div className="board" ref={wrap}>
      {list.map((n) => (
        <div key={n.id} data-id={n.id} className={'card ' + n.kind + (drag?.id === n.id ? ' dragging' : '') + (mark?.id === n.id ? ' mk-' + mark.side : '')}>
          <div className="card-head" onPointerDown={(e) => start(e, n)}>
            <button className="card-title" onClick={() => !suppress.current && onOpen(n)}>{MARK[n.kind]} {n.title}</button>
          </div>
          <textarea key={n.id + '-' + epoch} defaultValue={n.synopsis}
            onBlur={(e) => e.target.value !== n.synopsis && patch(n.id, { synopsis: e.target.value })} />
          <div className="card-foot">
            <span>{n.kind === 'folder' ? `폴더 · ${(kids[n.id] || []).length}개` : `${KIND[n.kind]} · ${countOf(n.body_text)[0].toLocaleString()}자 (공백 제외 ${countOf(n.body_text)[1].toLocaleString()})${(n.files || []).length ? ` · 파일 ${n.files.length}` : ''}`}</span>
            <span><button onClick={() => shift(list, n.id, -1)} aria-label="앞으로">←</button><button onClick={() => shift(list, n.id, 1)} aria-label="뒤로">→</button></span>
          </div>
        </div>
      ))}
      {drag && createPortal(<div className="ghost" style={{ left: drag.x, top: drag.y, width: drag.w }}>{drag.label}</div>, document.body)}
    </div>
  );
}

const PARAS = [0, 10, 20, 30, 40, 55, 80, 100];
const SVG = { width: 16, height: 16, viewBox: '0 0 16 16', fill: 'none', stroke: 'currentColor', strokeWidth: 1.4, strokeLinecap: 'round', strokeLinejoin: 'round' };
const ICON_LINE = (
  <svg {...SVG}><path d="M3 2v12M1.3 4L3 2l1.7 2M1.3 12L3 14l1.7-2" /><path d="M8 3.5h7M8 8h7M8 12.5h7" /></svg>
);
const ICON_PARA = (
  <svg {...SVG}><path d="M2 2.5h12M2 5h8M2 11h12M2 13.5h8" /><path d="M13 6.5v3M11.8 7.7L13 6.5l1.2 1.2M11.8 8.3L13 9.5l1.2-1.2" /></svg>
);

function Pick({ icon, label, value, options, fmt, onPick }) {
  const [open, setOpen] = useState(false);
  useEffect(() => {
    if (!open) return;
    const close = () => setOpen(false);
    document.addEventListener('click', close);
    return () => document.removeEventListener('click', close);
  }, [open]);
  return (
    <span className="pick">
      <button className="sq" aria-label={label} title={`${label} ${fmt(value)}`} onClick={(e) => { e.stopPropagation(); setOpen(!open); }}>{icon}</button>
      {open && (
        <div className="pick-body" onClick={(e) => e.stopPropagation()}>
          <p>{label}</p>
          {options.map((o) => (
            <button key={o} className={o === value ? 'on' : ''} onClick={() => { onPick(o); setOpen(false); }}>{fmt(o)}</button>
          ))}
        </div>
      )}
    </span>
  );
}

const uid = () => Math.random().toString(36).slice(2, 9);
const TYPES = [['text', '글자'], ['number', '숫자'], ['check', '체크박스'], ['select', '선택'], ['date', '날짜']];
const newTable = () => ({
  cols: [{ id: uid(), name: '이름', type: 'text' }, { id: uid(), name: '내용', type: 'text' }],
  rows: [{ id: uid(), cells: {} }, { id: uid(), cells: {} }, { id: uid(), cells: {} }],
});
const place = (list, id, target, after) => {
  const item = list.find((x) => x.id === id);
  const rest = list.filter((x) => x.id !== id);
  const t = rest.findIndex((x) => x.id === target);
  rest.splice(after ? t + 1 : t, 0, item);
  return rest;
};
const coerce = (v, type) => {
  if (type === 'check') return v === true;
  if (type === 'number') return typeof v === 'string' && v !== '' && !isNaN(v) ? v : '';
  if (type === 'date') return /^\d{4}-\d{2}-\d{2}$/.test(v) ? v : '';
  return typeof v === 'boolean' || v == null ? '' : String(v);
};
const tableText = (d) =>
  (d.cols || []).map((c) => c.name).join('\t') + '\n' +
  (d.rows || []).map((r) => d.cols.map((c) => (r.cells[c.id] === true ? '✓' : r.cells[c.id] ?? '')).join('\t')).join('\n');

function TableGrid({ data, change, del }) {
  const { cols = [], rows = [] } = data;
  const [menu, setMenu] = useState(null);
  const [drag, setDrag] = useState(null);
  const [mark, setMark] = useState(null);
  const wrap = useRef(null);
  useEffect(() => {
    if (!menu) return;
    const close = () => setMenu(null);
    document.addEventListener('click', close);
    return () => document.removeEventListener('click', close);
  }, [menu]);

  const setCol = (id, patch) => change((d) => ({ ...d, cols: d.cols.map((c) => (c.id === id ? { ...c, ...patch } : c)) }));
  const setType = (id, type) => change((d) => ({
    ...d,
    cols: d.cols.map((c) => (c.id === id ? { ...c, type } : c)),
    rows: d.rows.map((r) => ({ ...r, cells: { ...r.cells, [id]: coerce(r.cells[id], type) } })),
  }));
  const setCell = (rid, cid, v) => change((d) => ({ ...d, rows: d.rows.map((r) => (r.id === rid ? { ...r, cells: { ...r.cells, [cid]: v } } : r)) }));
  const insCol = (afterId) => change((d) => {
    const a = [...d.cols];
    a.splice(afterId == null ? 0 : a.findIndex((c) => c.id === afterId) + 1, 0, { id: uid(), name: '열 ' + (a.length + 1), type: 'text' });
    return { ...d, cols: a };
  });
  const insRow = (afterId) => change((d) => {
    const a = [...d.rows];
    a.splice(afterId == null ? 0 : a.findIndex((r) => r.id === afterId) + 1, 0, { id: uid(), cells: {} });
    return { ...d, rows: a };
  });
  const delCol = (id) => { if (window.confirm('이 열을 지울까요? 열의 내용도 함께 지워져요.')) change((d) => ({ ...d, cols: d.cols.filter((c) => c.id !== id) })); };
  const delRow = (r) => {
    const empty = Object.values(r.cells).every((v) => v === '' || v === false || v == null);
    if (empty || window.confirm('이 줄을 지울까요?')) change((d) => ({ ...d, rows: d.rows.filter((x) => x.id !== r.id) }));
  };
  const toggle = (key) => (e) => { e.stopPropagation(); setMenu(menu === key ? null : key); };

  function startDrag(e, kind, id) {
    if (e.button > 0) return;
    e.preventDefault();
    const sx = e.clientX, sy = e.clientY;
    let moved = false, m = null;
    const move = (ev) => {
      if (!moved && Math.hypot(ev.clientX - sx, ev.clientY - sy) < 5) return;
      moved = true;
      setDrag({ kind, id });
      const p = kind === 'col' ? ev.clientX : ev.clientY;
      let best = null, bd = Infinity;
      wrap.current.querySelectorAll(kind === 'col' ? 'th[data-col]' : 'tr[data-row]').forEach((el) => {
        if (el.dataset[kind] === id) return;
        const b = el.getBoundingClientRect();
        const mid = kind === 'col' ? b.left + b.width / 2 : b.top + b.height / 2;
        if (Math.abs(p - mid) < bd) { bd = Math.abs(p - mid); best = { id: el.dataset[kind], after: p > mid }; }
      });
      m = best && { kind, ...best };
      setMark(m);
    };
    const end = () => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', end);
      window.removeEventListener('pointercancel', end);
      setDrag(null); setMark(null);
      if (moved && m) change((d) => (kind === 'col' ? { ...d, cols: place(d.cols, id, m.id, m.after) } : { ...d, rows: place(d.rows, id, m.id, m.after) }));
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', end);
    window.addEventListener('pointercancel', end);
  }

  const cc = (c) => (drag?.kind === 'col' && drag.id === c.id ? ' dim' : '') + (mark?.kind === 'col' && mark.id === c.id ? (mark.after ? ' mk-cr' : ' mk-cl') : '');
  const rc = (r) => (drag?.kind === 'row' && drag.id === r.id ? ' dim' : '') + (mark?.kind === 'row' && mark.id === r.id ? (mark.after ? ' mk-rb' : ' mk-rt') : '');

  const cell = (r, c) => {
    const v = r.cells[c.id];
    const on = (x) => setCell(r.id, c.id, x);
    if (c.type === 'check') return <label className="chkc"><input type="checkbox" checked={v === true} onChange={(e) => on(e.target.checked)} /></label>;
    if (c.type === 'select') {
      const opts = c.options || [];
      return (
        <select className="cell" value={v ?? ''} onChange={(e) => on(e.target.value)}>
          <option value="">—</option>
          {opts.map((o) => <option key={o} value={o}>{o}</option>)}
          {v && !opts.includes(v) && <option value={v}>{v}</option>}
        </select>
      );
    }
    return <input className="cell" type={c.type} inputMode={c.type === 'number' ? 'decimal' : undefined} value={v ?? ''} onChange={(e) => on(e.target.value)} />;
  };

  return (
    <div ref={wrap}>
      <table className="tbl">
        <thead>
          <tr>
            <th className="rn">
              {del && <button className="mini" aria-label="표 삭제" onClick={() => window.confirm('표 전체를 지울까요?') && del()}>✕</button>}
              <button className="ins ins-r" aria-label="맨 앞에 열 추가" onClick={() => insCol(null)}>＋</button>
              <button className="ins ins-b" aria-label="맨 위에 줄 추가" onClick={() => insRow(null)}>＋</button>
            </th>
            {cols.map((c) => (
              <th key={c.id} data-col={c.id} className={cc(c)}>
                <button className="grip h" aria-label="열 이동" onPointerDown={(e) => startDrag(e, 'col', c.id)} />
                <div className="th">
                  <input className="cn" value={c.name} aria-label="열 이름" onChange={(e) => setCol(c.id, { name: e.target.value })} />
                  <button className="mini" aria-label="열 메뉴" onClick={toggle('c' + c.id)}>⋯</button>
                </div>
                {menu === 'c' + c.id && (
                  <div className="tmenu" onClick={(e) => e.stopPropagation()}>
                    <label>종류
                      <select value={c.type} onChange={(e) => setType(c.id, e.target.value)}>
                        {TYPES.map(([k, l]) => <option key={k} value={k}>{l}</option>)}
                      </select>
                    </label>
                    {c.type === 'select' && (
                      <label>선택 항목 (쉼표로 구분)
                        <input defaultValue={(c.options || []).join(', ')} onBlur={(e) => setCol(c.id, { options: e.target.value.split(',').map((x) => x.trim()).filter(Boolean) })} />
                      </label>
                    )}
                    <button onClick={() => { setMenu(null); delCol(c.id); }}>열 삭제</button>
                  </div>
                )}
                <button className="ins ins-r" aria-label="오른쪽에 열 추가" onClick={() => insCol(c.id)}>＋</button>
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {rows.map((r) => (
            <tr key={r.id} data-row={r.id} className={rc(r)}>
              <td className="rn">
                <div className="rnin">
                  <button className="grip v" aria-label="줄 이동" onPointerDown={(e) => startDrag(e, 'row', r.id)} />
                  <button className="mini" aria-label="줄 메뉴" onClick={toggle('r' + r.id)}>⋯</button>
                </div>
                {menu === 'r' + r.id && (
                  <div className="tmenu left" onClick={(e) => e.stopPropagation()}>
                    <button onClick={() => { setMenu(null); delRow(r); }}>줄 삭제</button>
                  </div>
                )}
                <button className="ins ins-b" aria-label="아래에 줄 추가" onClick={() => insRow(r.id)}>＋</button>
              </td>
              {cols.map((c) => <td key={c.id} className={cc(c)}>{cell(r, c)}</td>)}
            </tr>
          ))}
        </tbody>
      </table>
      <button className="addrow" aria-label="줄 추가" onClick={() => insRow(rows[rows.length - 1]?.id ?? null)}>＋</button>
    </div>
  );
}

function TableNode({ node, updateAttributes, deleteNode }) {
  const [d, setD] = useState(node.attrs.data || newTable());
  const cur = useRef(d);
  const sent = useRef(node.attrs.data);
  useEffect(() => {
    if (node.attrs.data && node.attrs.data !== sent.current) { sent.current = cur.current = node.attrs.data; setD(node.attrs.data); }
  }, [node.attrs.data]);
  const change = (fn) => { const n = fn(cur.current); cur.current = sent.current = n; setD(n); updateAttributes({ data: n }); };
  return (
    <NodeViewWrapper className="tbl-node" contentEditable={false}>
      <div className="tbl-wrap"><TableGrid data={d} change={change} del={deleteNode} /></div>
    </NodeViewWrapper>
  );
}

const DataTable = TNode.create({
  name: 'dataTable',
  group: 'block',
  atom: true,
  addAttributes() { return { data: { default: null } }; },
  parseHTML() { return [{ tag: 'div[data-table]' }]; },
  renderHTML() { return ['div', { 'data-table': '' }]; },
  renderText({ node }) { return node.attrs.data ? tableText(node.attrs.data) : ''; },
  addNodeView() { return ReactNodeViewRenderer(TableNode); },
});

function TableView({ node, onSave, onReload, main }) {
  const [data, setData] = useState(() => DRAFTS[node.id]?.json || node.content || newTable());
  const [status, setStatus] = useState('saved');
  const [stat, setStat] = useState(null);
  const timer = useRef(null), pending = useRef(null), busy = useRef(false), dirty = useRef(false);
  const flush = async () => {
    if (busy.current || !pending.current) return;
    busy.current = true;
    const p = pending.current;
    pending.current = null;
    setStatus('saving');
    const r = await onSave(node.id, p.json, p.text);
    busy.current = false;
    if (pending.current && r === 'saved') flush();
    else setStatus(r);
  };
  useEffect(() => { if (main) setStat(document.getElementById('stat-slot')); }, []);
  useEffect(() => {
    if (!dirty.current) return;
    dirty.current = false;
    pending.current = { json: data, text: tableText(data) };
    DRAFTS[node.id] = pending.current;
    setStatus('dirty');
    clearTimeout(timer.current);
    timer.current = setTimeout(flush, 800);
  }, [data]);
  useEffect(() => () => { clearTimeout(timer.current); flush(); }, []);
  const change = (fn) => { dirty.current = true; setData(fn); };
  return (
    <>
      {main && stat && createPortal(<span className="stat">행 {(data.rows || []).length} · 열 {(data.cols || []).length} · {STATUS[status] || ''}</span>, stat)}
      {status === 'conflict' && (
        <div className="banner">다른 기기에서 먼저 수정했어요. 최신 내용을 불러오세요. <button onClick={onReload}>최신 내용 불러오기</button></div>
      )}
      <div className="tbl-wrap"><TableGrid data={data} change={change} /></div>
    </>
  );
}

const DbCtx = createContext(null);
const defaultDb = () => ({ view: 'table', cols: [{ id: uid(), name: '날짜', type: 'date' }, { id: uid(), name: '태그', type: 'multi', options: [] }] });
const DB_TYPES = [['text', '글자'], ['number', '숫자'], ['date', '날짜'], ['select', '선택'], ['multi', '태그(여러 개)'], ['check', '체크박스']];
const dbCoerce = (v, type) =>
  type === 'multi' ? (Array.isArray(v) ? v : v && typeof v === 'string' ? [v] : [])
    : Array.isArray(v) ? coerce(v.join(', '), type) : coerce(v, type);

function DbTable({ folderId, embedded, onRemove }) {
  const ctx = useContext(DbCtx);
  const [menu, setMenu] = useState(null);
  const [drag, setDrag] = useState(null);
  const [mark, setMark] = useState(null);
  const wrap = useRef(null);
  useEffect(() => {
    if (!menu) return;
    const close = () => setMenu(null);
    document.addEventListener('click', close);
    return () => document.removeEventListener('click', close);
  }, [menu]);
  const folder = ctx.nodes.find((n) => n.id === folderId);
  if (!folder) return <p className="empty">연결된 표가 삭제됐어요.</p>;
  const cfg = folder.content?.cols ? folder.content : { view: 'table', cols: [] };
  const cols = cfg.cols;
  const rows = ctx.kids[folderId] || [];
  const saveCols = (list) => ctx.patch(folderId, { content: { ...cfg, cols: list } });
  const upCol = (id, patch) => saveCols(cols.map((c) => (c.id === id ? { ...c, ...patch } : c)));
  const setProp = (r, cid, v) => ctx.patch(r.id, { props: { ...(r.props || {}), [cid]: v } });
  const setType = (c, type) => {
    saveCols(cols.map((x) => (x.id === c.id ? { ...x, type } : x)));
    rows.forEach((r) => setProp(r, c.id, dbCoerce((r.props || {})[c.id], type)));
  };
  const addOpt = (c, t) => upCol(c.id, { options: [...new Set([...(c.options || []), t])] });
  const insCol = (afterId) => {
    const a = [...cols];
    a.splice(afterId == null ? 0 : a.findIndex((c) => c.id === afterId) + 1, 0, { id: uid(), name: '열 ' + (a.length + 1), type: 'text' });
    saveCols(a);
  };
  const delCol = (id) => { if (window.confirm('이 열을 지울까요? 열의 내용도 함께 사라져요.')) saveCols(cols.filter((c) => c.id !== id)); };
  const addRow = async (afterId) => {
    const n = await ctx.addIn(folderId, 'doc');
    if (!n) return;
    const list = [...rows];
    list.splice(afterId == null ? 0 : list.findIndex((x) => x.id === afterId) + 1, 0, n);
    ctx.setOrder(list);
  };
  const toggle = (key) => (e) => { e.stopPropagation(); setMenu(menu === key ? null : key); };
  const stop = (e) => e.stopPropagation();

  function startDrag(e, kind, id) {
    if (e.button > 0) return;
    e.preventDefault();
    const sx = e.clientX, sy = e.clientY;
    let moved = false, m = null;
    const move = (ev) => {
      if (!moved && Math.hypot(ev.clientX - sx, ev.clientY - sy) < 5) return;
      moved = true;
      setDrag({ kind, id });
      const pt = kind === 'col' ? ev.clientX : ev.clientY;
      let best = null, bd = Infinity;
      wrap.current.querySelectorAll(kind === 'col' ? 'th[data-col]' : 'tr[data-row]').forEach((el) => {
        if (el.dataset[kind] === id) return;
        const b = el.getBoundingClientRect();
        const mid = kind === 'col' ? b.left + b.width / 2 : b.top + b.height / 2;
        if (Math.abs(pt - mid) < bd) { bd = Math.abs(pt - mid); best = { id: el.dataset[kind], after: pt > mid }; }
      });
      m = best && { kind, ...best };
      setMark(m);
    };
    const end = () => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', end);
      window.removeEventListener('pointercancel', end);
      setDrag(null); setMark(null);
      if (!moved || !m) return;
      if (kind === 'col') saveCols(place(cols, id, m.id, m.after));
      else ctx.setOrder(place(rows, id, m.id, m.after));
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', end);
    window.addEventListener('pointercancel', end);
  }
  const cc = (c) => (drag?.kind === 'col' && drag.id === c.id ? ' dim' : '') + (mark?.kind === 'col' && mark.id === c.id ? (mark.after ? ' mk-cr' : ' mk-cl') : '');
  const rc = (r) => (drag?.kind === 'row' && drag.id === r.id ? ' dim' : '') + (mark?.kind === 'row' && mark.id === r.id ? (mark.after ? ' mk-rb' : ' mk-rt') : '');
  const enter = (e) => e.key === 'Enter' && e.target.blur();

  const cell = (r, c) => {
    const v = (r.props || {})[c.id];
    const set = (x) => setProp(r, c.id, x);
    if (c.type === 'check') return <label className="chkc"><input type="checkbox" checked={v === true} onChange={(e) => set(e.target.checked)} /></label>;
    if (c.type === 'date') return <input className="cell" type="date" value={typeof v === 'string' ? v : ''} onChange={(e) => set(e.target.value)} />;
    if (c.type === 'select') {
      const opts = c.options || [];
      return (
        <select className="cell" value={typeof v === 'string' ? v : ''} onChange={(e) => set(e.target.value)}>
          <option value="">—</option>
          {opts.map((o) => <option key={o} value={o}>{o}</option>)}
          {v && typeof v === 'string' && !opts.includes(v) && <option value={v}>{v}</option>}
        </select>
      );
    }
    if (c.type === 'multi') {
      const arr = Array.isArray(v) ? v : [];
      const key = 'm' + r.id + c.id;
      return (
        <>
          <div className="multi" onClick={toggle(key)}>{arr.map((t) => <span className="chip" key={t}>{t}</span>)}</div>
          {menu === key && (
            <div className="tmenu" onClick={stop}>
              {(c.options || []).map((o) => (
                <label className="opt" key={o}>
                  <input type="checkbox" checked={arr.includes(o)} onChange={() => set(arr.includes(o) ? arr.filter((x) => x !== o) : [...arr, o])} /> {o}
                </label>
              ))}
              <input placeholder="새 태그 입력 후 Enter" onKeyDown={(e) => {
                const t = e.target.value.trim();
                if (e.key === 'Enter' && t) { addOpt(c, t); set([...new Set([...arr, t])]); e.target.value = ''; }
              }} />
            </div>
          )}
        </>
      );
    }
    const str = v == null || typeof v === 'object' ? '' : String(v);
    return (
      <input className="cell" key={r.id + c.id + str} type={c.type === 'number' ? 'number' : 'text'} inputMode={c.type === 'number' ? 'decimal' : undefined}
        defaultValue={str} onKeyDown={enter} onBlur={(e) => e.target.value !== str && set(e.target.value)} />
    );
  };

  return (
    <div ref={wrap} className="db">
      {embedded && (
        <div className="dbbar">
          <input className="dbtitle" key={folder.id + folder.title} defaultValue={folder.title}
            onKeyDown={enter} onBlur={(e) => { const t = e.target.value.trim() || '표'; if (t !== folder.title) ctx.patch(folder.id, { title: t }); }} />
          <span className="btns">
            <button onClick={() => ctx.go(folderId)}>전체 화면</button>
            {onRemove && <button onClick={onRemove}>이 자리에서 빼기</button>}
          </span>
        </div>
      )}
      <table className="tbl">
        <thead>
          <tr>
            <th className="rn">
              <button className="ins ins-b" aria-label="맨 위에 줄 추가" onClick={() => addRow(null)}>＋</button>
            </th>
            <th className="tcol"><div className="th"><span className="tname">이름</span></div>
              <button className="ins ins-r" aria-label="열 추가" onClick={() => insCol(null)}>＋</button>
            </th>
            {cols.map((c) => (
              <th key={c.id} data-col={c.id} className={cc(c)}>
                <button className="grip h" aria-label="열 이동" onPointerDown={(e) => startDrag(e, 'col', c.id)} />
                <div className="th">
                  <input className="cn" key={c.id + c.name} defaultValue={c.name} aria-label="열 이름" onKeyDown={enter}
                    onBlur={(e) => e.target.value !== c.name && upCol(c.id, { name: e.target.value })} />
                  <button className="mini" aria-label="열 메뉴" onClick={toggle('c' + c.id)}>⋯</button>
                </div>
                {menu === 'c' + c.id && (
                  <div className="tmenu" onClick={stop}>
                    <label>종류
                      <select value={c.type} onChange={(e) => setType(c, e.target.value)}>
                        {DB_TYPES.map(([k, l]) => <option key={k} value={k}>{l}</option>)}
                      </select>
                    </label>
                    {(c.type === 'select' || c.type === 'multi') && (
                      <label>항목 (쉼표로 구분)
                        <input defaultValue={(c.options || []).join(', ')} onBlur={(e) => upCol(c.id, { options: e.target.value.split(',').map((x) => x.trim()).filter(Boolean) })} />
                      </label>
                    )}
                    <button onClick={() => { setMenu(null); delCol(c.id); }}>열 삭제</button>
                  </div>
                )}
                <button className="ins ins-r" aria-label="오른쪽에 열 추가" onClick={() => insCol(c.id)}>＋</button>
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {rows.map((r) => (
            <tr key={r.id} data-row={r.id} className={rc(r)}>
              <td className="rn">
                <div className="rnin">
                  <button className="grip v" aria-label="줄 이동" onPointerDown={(e) => startDrag(e, 'row', r.id)} />
                  <button className="mini" aria-label="줄 메뉴" onClick={toggle('r' + r.id)}>⋯</button>
                </div>
                {menu === 'r' + r.id && (
                  <div className="tmenu left" onClick={stop}>
                    <button onClick={() => { setMenu(null); ctx.remove(r); }}>삭제</button>
                  </div>
                )}
                <button className="ins ins-b" aria-label="아래에 줄 추가" onClick={() => addRow(r.id)}>＋</button>
              </td>
              <td className="tcol">
                <div className="th">
                  <input className="cell tt" key={r.id + r.title} defaultValue={r.title} onKeyDown={enter}
                    onBlur={(e) => { const t = e.target.value.trim() || '제목 없음'; if (t !== r.title) ctx.patch(r.id, { title: t }); }} />
                  <button className="open" onClick={() => ctx.go(r.id)}>열기</button>
                </div>
              </td>
              {cols.map((c) => <td key={c.id} className={cc(c)}>{cell(r, c)}</td>)}
            </tr>
          ))}
        </tbody>
      </table>
      <button className="addrow" aria-label="새 글 추가" onClick={() => addRow(rows[rows.length - 1]?.id ?? null)}>＋</button>
    </div>
  );
}

function DbNode({ node, deleteNode }) {
  return (
    <NodeViewWrapper className="tbl-node" contentEditable={false}>
      <div className="tbl-wrap"><DbTable folderId={node.attrs.folderId} embedded onRemove={deleteNode} /></div>
    </NodeViewWrapper>
  );
}

const DbView = TNode.create({
  name: 'dbView',
  group: 'block',
  atom: true,
  addAttributes() { return { folderId: { default: null } }; },
  parseHTML() { return [{ tag: 'div[data-dbview]' }]; },
  renderHTML() { return ['div', { 'data-dbview': '' }]; },
  addNodeView() { return ReactNodeViewRenderer(DbNode); },
});
