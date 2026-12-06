import { useEffect, useMemo, useRef, useState } from 'react';
import { useEditor, EditorContent } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import { supabase } from './supabase';

const APP = 'PSG Writing';
const FONTS = [
  ['Noto Serif KR', '명조 (기본)', 'serif'], ['Nanum Myeongjo', '나눔명조', 'serif'],
  ['Gowun Batang', '고운바탕', 'serif'], ['Noto Sans KR', '고딕', 'sans'], ['Nanum Gothic', '나눔고딕', 'sans'],
];
const SIZES = [14, 15, 16, 17, 18, 20, 22];
const TRACKS = [[0, '자간 보통'], [-0.01, '자간 조금 좁게'], [-0.02, '자간 좁게'], [-0.03, '자간 더 좁게'], [-0.04, '자간 매우 좁게']];
const KIND = { folder: '폴더', doc: '글', ref: '자료' };
const MARK = { folder: '▸', doc: '¶', ref: '◇' };
const STATUS = { saved: '저장됨', saving: '저장 중…', dirty: '수정 중…', error: '저장 실패 · 네트워크를 확인하세요' };
const DEF = { font: 'Noto Serif KR', size: 17, track: -0.02 };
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

async function buildDocx(items, font) {
  const { Document, Packer, Paragraph, TextRun, HeadingLevel } = await import('docx');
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
    if (b.type === 'horizontalRule') return [new Paragraph({ text: '* * *', alignment: 'center' })];
    return [];
  });
  const children = items.flatMap((n) => [
    new Paragraph({ heading: n.kind === 'folder' ? H[0] : H[1], text: n.title }),
    ...(n.kind === 'doc' ? blocks(n.content?.content) : []),
  ]);
  const doc = new Document({
    styles: { default: { document: { run: { font, size: 22 }, paragraph: { spacing: { line: 360 } } } } },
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

  const setPref = (k, v) => setPrefs((p) => {
    const n = { ...p, [k]: v };
    try { localStorage.setItem('psg-prefs', JSON.stringify(n)); } catch {}
    return n;
  });

  async function load() {
    const { data, error } = await supabase.from('nodes').select('*').order('created_at');
    if (error) return setErr(error.message);
    data.forEach((n) => (versions.current[n.id] = n.version));
    setNodes(data);
    setEpoch((e) => e + 1);
  }
  useEffect(() => { load(); }, []);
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
      .insert({ kind, parent_id: parent, position, title: kind === 'folder' && !parent ? '새 작품' : '새 ' + KIND[kind] }).select().single();
    if (error) return fail(error);
    versions.current[data.id] = data.version;
    setNodes((ns) => [...ns, data]);
    if (parent) setOpen((o) => new Set(o).add(parent));
    setSelId(data.id);
    setDrawer(false);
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
    setSelId(null);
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

  async function saveDoc(id, content, body_text) {
    const v = versions.current[id];
    const { data, error } = await supabase.from('nodes')
      .update({ content, body_text, version: v + 1, updated_at: new Date().toISOString() })
      .eq('id', id).eq('version', v).select('version');
    if (error) return 'error';
    if (!data.length) return 'conflict';
    versions.current[id] = data[0].version;
    setNodes((ns) => ns.map((n) => (n.id === id ? { ...n, body_text } : n)));
    return 'saved';
  }

  const folderOf = sel ? (sel.kind === 'folder' ? sel : nodes.find((n) => n.id === sel.parent_id)) : null;
  const avail = { doc: sel?.kind === 'doc', folder: !!folderOf, all: true };
  const eff = scope && avail[scope] ? scope : avail.doc ? 'doc' : avail.folder ? 'folder' : 'all';
  const scopeNode = eff === 'doc' ? sel : eff === 'folder' ? folderOf : null;
  const scopeName = scopeNode ? scopeNode.title : '전체 원고';
  const stamp = new Date().toISOString().slice(0, 10);
  const flatten = () => {
    const out = [];
    const walk = (n) => { if (n.kind === 'ref') return; out.push(n); (kids[n.id] || []).forEach(walk); };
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
      download(base + '.docx', await buildDocx(items, sans ? '맑은 고딕' : '바탕'));
    } catch (e) { setErr('Word 파일을 만들지 못했어요: ' + e.message); }
  };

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
      <div className={'row-wrap' + (n.id === selId ? ' on' : '') + (n.id === over ? ' over' : '')}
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
  const style = { '--write': `'${fam[0]}', ${fam[2] === 'sans' ? 'sans-serif' : 'serif'}`, '--size': prefs.size + 'px', '--track': prefs.track + 'em' };
  const boardList = !sel ? kids.root || [] : sel.kind === 'folder' ? kids[sel.id] || [] : null;

  return (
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
          <button className="menu" onClick={toggleSide}>☰ 목록</button>
          <div className="topbar-in">
          <select value={prefs.font} onChange={(e) => setPref('font', e.target.value)} aria-label="글꼴">
            {FONTS.map((f) => <option key={f[0]} value={f[0]}>{f[1]}</option>)}
          </select>
          <select value={prefs.size} onChange={(e) => setPref('size', +e.target.value)} aria-label="글자 크기">
            {SIZES.map((s) => <option key={s} value={s}>{s}px</option>)}
          </select>
          <select value={prefs.track} onChange={(e) => setPref('track', +e.target.value)} aria-label="자간">
            {TRACKS.map((t) => <option key={t[0]} value={t[0]}>{t[1]}</option>)}
          </select>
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
          <span className="brk" />
          </div>
        </div>
        {err && <div className="banner">{err} <button onClick={() => setErr('')}>닫기</button></div>}

        <div className="work">
          <section className="pane">
            <div className="fade" key={selId ?? 'root'}>
            {sel && (
              <div className="crumbs">
                <button onClick={() => setSelId(null)}>전체</button>
                {crumbs.slice(0, -1).map((n) => <span key={n.id}> › <button onClick={() => setSelId(n.id)}>{n.title}</button></span>)}
              </div>
            )}
            {sel && (
              <div className="title-row">
                <input className="title" key={sel.id + '-' + epoch} defaultValue={sel.title}
                  onBlur={(e) => { const t = e.target.value.trim() || '제목 없음'; if (t !== sel.title) patch(sel.id, { title: t }); }} />
                <select value={sel.parent_id || ''} onChange={(e) => moveTo(sel, e.target.value)} aria-label="폴더로 이동">
                  <option value="">최상위</option>
                  {nodes.filter((n) => n.kind === 'folder' && !descendants(sel.id).has(n.id)).map((n) => <option key={n.id} value={n.id}>{n.title}</option>)}
                </select>
                {sel.kind !== 'folder' && <button onClick={() => setPinId(sel.id)}>옆에 고정</button>}
                <button className="danger" onClick={() => remove(sel)}>삭제</button>
              </div>
            )}
            {boardList ? (
              <>
                <div className="board-bar">
                  <span>{sel ? `${sel.title} 코르크보드` : '작품 목록'} · 카드를 끌거나 ← → 로 순서 변경</span>
                  <span className="btns">
                    <button onClick={() => addNode('doc')}>+ 글</button>
                    <button onClick={() => addNode('folder')}>+ {sel ? '폴더' : '작품'}</button>
                    <button onClick={() => addNode('ref')}>+ 자료</button>
                  </span>
                </div>
                {boardList.length ? (
                  <div className="board">
                    {boardList.map((n) => (
                      <div key={n.id} className={'card ' + n.kind} onDragOver={(e) => e.preventDefault()} onDrop={() => dropOn(boardList, n.id)}>
                        <div className="card-head" draggable onDragStart={() => (dragId.current = n.id)}>
                          <button className="card-title" onClick={() => openCard(n)}>{MARK[n.kind]} {n.title}</button>
                        </div>
                        <textarea key={n.id + '-' + epoch} defaultValue={n.synopsis} placeholder="줄거리를 한두 줄로"
                          onBlur={(e) => e.target.value !== n.synopsis && patch(n.id, { synopsis: e.target.value })} />
                        <div className="card-foot">
                          <span>{n.kind === 'folder' ? `${n.parent_id ? '폴더' : '작품'} · ${(kids[n.id] || []).length}개` : `${KIND[n.kind]} · ${countOf(n.body_text)[0].toLocaleString()}자 (공백 제외 ${countOf(n.body_text)[1].toLocaleString()})${(n.files || []).length ? ` · 파일 ${n.files.length}` : ''}`}</span>
                          <span><button onClick={() => shift(boardList, n.id, -1)} aria-label="앞으로">←</button><button onClick={() => shift(boardList, n.id, 1)} aria-label="뒤로">→</button></span>
                        </div>
                      </div>
                    ))}
                  </div>
                ) : <p className="empty big">비어 있어요. 왼쪽에서 + 글 / + 폴더 / + 자료로 채워 보세요.</p>}
              </>
            ) : <Editor key={sel.id + '-' + epoch} node={sel} onSave={saveDoc} onReload={load}
              extra={sel.kind === 'ref' && <Files node={sel} user={user} patch={patch} setErr={setErr} />} />}
            </div>
          </section>
          {pinned && pinned.id !== selId && (
            <section className="pane pin">
              <div className="pin-head"><b>{MARK[pinned.kind]} {pinned.title}</b><button onClick={() => setPinId(null)}>닫기</button></div>
              <Editor key={'pin-' + pinned.id + '-' + epoch} node={pinned} onSave={saveDoc} onReload={load}
                extra={pinned.kind === 'ref' && <Files node={pinned} user={user} patch={patch} setErr={setErr} />} />
            </section>
          )}
        </div>
      </main>
    </div>
  );
}

function Editor({ node, onSave, onReload, extra }) {
  const [status, setStatus] = useState('saved');
  const [cnt, setCnt] = useState(countOf(node.body_text));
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
    extensions: [StarterKit],
    content: node.content || '',
    onUpdate: ({ editor }) => {
      const text = editor.getText({ blockSeparator: '\n\n' });
      setCnt(countOf(text));
      pending.current = { json: editor.getJSON(), text };
      setStatus('dirty');
      clearTimeout(timer.current);
      timer.current = setTimeout(flush, 800);
    },
  });
  useEffect(() => () => { clearTimeout(timer.current); flush(); }, []);

  if (!editor) return null;
  const c = () => editor.chain().focus();
  const T = ({ label, cmd, active }) => (
    <button className={active ? 'on' : ''} onMouseDown={(e) => e.preventDefault()} onClick={cmd}>{label}</button>
  );
  return (
    <>
      <div className="toolbar">
        <T label="굵게" cmd={() => c().toggleBold().run()} active={editor.isActive('bold')} />
        <T label="기울임" cmd={() => c().toggleItalic().run()} active={editor.isActive('italic')} />
        <T label="제목1" cmd={() => c().toggleHeading({ level: 1 }).run()} active={editor.isActive('heading', { level: 1 })} />
        <T label="제목2" cmd={() => c().toggleHeading({ level: 2 }).run()} active={editor.isActive('heading', { level: 2 })} />
        <T label="목록" cmd={() => c().toggleBulletList().run()} active={editor.isActive('bulletList')} />
        <T label="인용" cmd={() => c().toggleBlockquote().run()} active={editor.isActive('blockquote')} />
        <T label="구분선" cmd={() => c().setHorizontalRule().run()} />
        <T label="되돌리기" cmd={() => c().undo().run()} />
        <span className="status">공백 포함 {cnt[0].toLocaleString()}자 · 제외 {cnt[1].toLocaleString()}자 · {STATUS[status] || ''}</span>
      </div>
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
