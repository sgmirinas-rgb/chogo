import { useEffect, useMemo, useRef, useState } from 'react';
import { useEditor, EditorContent } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import { supabase } from './supabase';

const STATUS = {
  saved: '저장됨',
  saving: '저장 중…',
  dirty: '수정 중…',
  error: '저장 실패 · 네트워크를 확인하세요',
};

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
    const { data, error } =
      mode === 'in'
        ? await supabase.auth.signInWithPassword({ email, password: pw })
        : await supabase.auth.signUp({ email, password: pw });
    if (error) setMsg(error.message);
    else if (mode === 'up' && !data.session)
      setMsg('확인 메일을 보냈어요. 메일의 링크를 누른 뒤 로그인하세요.');
  }

  return (
    <div className="center">
      <form className="login" onSubmit={submit}>
        <h1>초고</h1>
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

function download(name, text, type) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([text], { type }));
  a.download = name;
  a.click();
  URL.revokeObjectURL(a.href);
}

function Workspace({ user }) {
  const [nodes, setNodes] = useState([]);
  const [selId, setSelId] = useState(null);
  const [open, setOpen] = useState(new Set());
  const [q, setQ] = useState('');
  const [epoch, setEpoch] = useState(0);
  const [drawer, setDrawer] = useState(false);
  const [err, setErr] = useState('');
  const versions = useRef({});

  async function load() {
    const { data, error } = await supabase.from('nodes').select('*').order('created_at');
    if (error) return setErr(error.message);
    data.forEach((n) => (versions.current[n.id] = n.version));
    setNodes(data);
    setEpoch((e) => e + 1);
  }
  useEffect(() => { load(); }, []);

  const kids = useMemo(() => {
    const m = {};
    nodes.forEach((n) => (m[n.parent_id ?? 'root'] ||= []).push(n));
    Object.values(m).forEach((a) => a.sort((x, y) => x.position - y.position));
    return m;
  }, [nodes]);

  const sel = nodes.find((n) => n.id === selId);

  async function addNode(kind) {
    const parent = sel ? (sel.kind === 'folder' ? sel.id : sel.parent_id) : null;
    const position = nodes.filter((n) => n.parent_id === parent).length;
    const { data, error } = await supabase
      .from('nodes')
      .insert({ kind, parent_id: parent, position, title: kind === 'folder' ? '새 폴더' : '새 글' })
      .select()
      .single();
    if (error) return setErr(error.message);
    versions.current[data.id] = data.version;
    setNodes((ns) => [...ns, data]);
    if (parent) setOpen((o) => new Set(o).add(parent));
    setSelId(data.id);
    setDrawer(false);
  }

  async function rename(id, title) {
    setNodes((ns) => ns.map((n) => (n.id === id ? { ...n, title } : n)));
    const { error } = await supabase.from('nodes').update({ title }).eq('id', id);
    if (error) setErr(error.message);
  }

  async function remove(node) {
    const ids = new Set();
    const walk = (i) => { ids.add(i); (kids[i] || []).forEach((c) => walk(c.id)); };
    walk(node.id);
    const msg = ids.size > 1 ? `"${node.title}" 폴더와 안의 글 ${ids.size - 1}개를 모두 지울까요?` : `"${node.title}"을(를) 지울까요?`;
    if (!window.confirm(msg)) return;
    const { error } = await supabase.from('nodes').delete().eq('id', node.id);
    if (error) return setErr(error.message);
    setNodes((ns) => ns.filter((n) => !ids.has(n.id)));
    setSelId(null);
  }

  async function saveDoc(id, content, body_text) {
    const v = versions.current[id];
    const { data, error } = await supabase
      .from('nodes')
      .update({ content, body_text, version: v + 1, updated_at: new Date().toISOString() })
      .eq('id', id)
      .eq('version', v)
      .select('version');
    if (error) return 'error';
    if (!data.length) return 'conflict';
    versions.current[id] = data[0].version;
    setNodes((ns) => ns.map((n) => (n.id === id ? { ...n, body_text } : n)));
    return 'saved';
  }

  const stamp = new Date().toISOString().slice(0, 10);
  const exportJson = () => download(`초고-백업-${stamp}.json`, JSON.stringify(nodes, null, 2), 'application/json');
  const exportText = () => {
    let out = '';
    const walk = (pid, depth) =>
      (kids[pid] || []).forEach((n) => {
        if (n.kind === 'folder') {
          out += `${'#'.repeat(Math.min(depth + 1, 3))} ${n.title}\n\n`;
          walk(n.id, depth + 1);
        } else out += `${n.title}\n\n${n.body_text}\n\n* * *\n\n`;
      });
    walk('root', 0);
    download(`초고-원고-${stamp}.txt`, out, 'text/plain');
  };

  const pick = (n) => {
    setSelId(n.id);
    if (n.kind === 'folder') setOpen((o) => { const s = new Set(o); s.has(n.id) ? s.delete(n.id) : s.add(n.id); return s; });
    else setDrawer(false);
  };

  const renderTree = (pid, depth) =>
    (kids[pid] || []).map((n) => (
      <div key={n.id}>
        <button className={'row' + (n.id === selId ? ' on' : '')} style={{ paddingLeft: 14 + depth * 16 }} onClick={() => pick(n)}>
          <span className="mark">{n.kind === 'folder' ? (open.has(n.id) ? '▾' : '▸') : '¶'}</span>
          {n.title}
        </button>
        {n.kind === 'folder' && open.has(n.id) && renderTree(n.id, depth + 1)}
      </div>
    ));

  const term = q.trim().toLowerCase();
  const hits = term
    ? nodes.filter((n) => n.kind === 'doc' && (n.title.toLowerCase().includes(term) || n.body_text.toLowerCase().includes(term)))
    : [];

  return (
    <div className="app">
      <aside className={'side' + (drawer ? ' show' : '')}>
        <div className="side-head">
          <h1>초고</h1>
          <div className="btns">
            <button onClick={() => addNode('doc')}>+ 글</button>
            <button onClick={() => addNode('folder')}>+ 폴더</button>
          </div>
          <input className="search" placeholder="제목·본문 검색" value={q} onChange={(e) => setQ(e.target.value)} />
        </div>
        <nav className="tree">
          {term
            ? hits.length
              ? hits.map((n) => (
                  <button key={n.id} className={'row' + (n.id === selId ? ' on' : '')} onClick={() => pick(n)}>
                    <span className="mark">¶</span>{n.title}
                  </button>
                ))
              : <p className="empty">검색 결과가 없어요.</p>
            : nodes.length
              ? renderTree('root', 0)
              : <p className="empty">"+ 글"을 눌러 첫 글을 시작하세요.</p>}
        </nav>
        <div className="side-foot">
          <span className="who">{user.email}</span>
          <button onClick={exportText}>원고 .txt</button>
          <button onClick={exportJson}>백업 .json</button>
          <button onClick={() => supabase.auth.signOut()}>로그아웃</button>
        </div>
      </aside>

      <main className="main">
        <button className="menu" onClick={() => setDrawer(!drawer)}>목록</button>
        {err && <div className="banner">{err} <button onClick={() => setErr('')}>닫기</button></div>}
        {!sel ? (
          <p className="empty big">왼쪽에서 글을 고르거나 새로 만드세요.</p>
        ) : (
          <>
            <div className="title-row">
              <input
                className="title"
                key={sel.id + '-' + epoch}
                defaultValue={sel.title}
                onBlur={(e) => {
                  const t = e.target.value.trim() || '제목 없음';
                  if (t !== sel.title) rename(sel.id, t);
                }}
              />
              <button className="danger" onClick={() => remove(sel)}>삭제</button>
            </div>
            {sel.kind === 'folder' ? (
              <p className="empty big">
                폴더 안에 글 {(kids[sel.id] || []).length}개. 카드로 훑어보는 코르크보드는 다음 단계에서 여기에 생겨요.
              </p>
            ) : (
              <Editor key={sel.id + '-' + epoch} node={sel} onSave={saveDoc} onReload={load} />
            )}
          </>
        )}
      </main>
    </div>
  );
}

function Editor({ node, onSave, onReload }) {
  const [status, setStatus] = useState('saved');
  const [count, setCount] = useState(node.body_text.replace(/\s/g, '').length);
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
      setCount(text.replace(/\s/g, '').length);
      pending.current = { json: editor.getJSON(), text };
      setStatus('dirty');
      clearTimeout(timer.current);
      timer.current = setTimeout(flush, 800);
    },
  });

  useEffect(() => () => { clearTimeout(timer.current); flush(); }, []);

  if (!editor) return null;
  const T = ({ label, cmd, active }) => (
    <button className={active ? 'on' : ''} onMouseDown={(e) => e.preventDefault()} onClick={cmd}>{label}</button>
  );
  const c = () => editor.chain().focus();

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
        <span className="status">{count.toLocaleString()}자 · {STATUS[status] || ''}</span>
      </div>
      {status === 'conflict' && (
        <div className="banner">
          다른 기기에서 먼저 수정했어요. 지금 화면의 글을 복사해 둔 뒤 최신 내용을 불러오세요.
          <button onClick={onReload}>최신 내용 불러오기</button>
        </div>
      )}
      <EditorContent editor={editor} className="page" />
    </>
  );
}
