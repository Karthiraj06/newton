import * as React from 'react';
import { useCallback, useMemo, useRef, useState } from 'react';
import styles from './FormBuilder.module.scss';
import {
  BNode, IBField, IBOption, SchemaMode, PALETTE, OPTION_TYPES,
  loadDoc, serializeDoc, validateNodes, countFields, createField, createGroup,
  collectKeys, collectRefs, cloneNode, findLoc, mapNodes, removeNode, insertAt,
  moveNode, renameRefs
} from './builderModel';

export interface IFormBuilderProps {
  /** The parsed schema file. Remount (key=...) the builder to load a different one. */
  schema: unknown;
  /** Your parseDefinition: used to check the saved schema can still be read by the form. */
  parse: (raw: unknown) => { fields: unknown[] };
  /** Writes the JSON text back to the schema file. */
  onSave: (json: string) => Promise<void>;
  onClose: () => void;
}

type Drag = { kind: 'palette'; type: string } | { kind: 'node'; id: string } | undefined;
type Patch = { [k: string]: unknown };

interface IHandlers {
  select: (id: string) => void;
  remove: (id: string) => void;
  duplicate: (id: string) => void;
  move: (id: string, delta: number) => void;
  dragNode: (id: string) => void;
  dragEnd: () => void;
  drop: (parentId: string | undefined, index: number) => void;
  isDragging: () => boolean;
}

const cx = (...c: Array<string | false | undefined>): string => c.filter(Boolean).join(' ');

// ------------------------------------------------------------------
// Canvas pieces. All are memoised: because the tree is updated
// immutably, only the node that actually changed re-renders.
// ------------------------------------------------------------------

const DropZone = React.memo(function DropZone(props: {
  parentId?: string; index: number; h: IHandlers; empty?: boolean;
}): JSX.Element {
  const [over, setOver] = useState(false);
  return (
    <div
      className={cx(styles.zone, props.empty && styles.zoneEmpty, over && styles.zoneOver)}
      onDragOver={(e) => {
        if (!props.h.isDragging()) return;
        e.preventDefault();
        e.dataTransfer.dropEffect = 'move';
        if (!over) setOver(true);
      }}
      onDragLeave={() => setOver(false)}
      onDrop={(e) => {
        e.preventDefault();
        e.stopPropagation();
        setOver(false);
        props.h.drop(props.parentId, props.index);
      }}
    >
      {props.empty ? 'Drop fields here' : null}
    </div>
  );
});

const NodeList = React.memo(function NodeList(props: {
  nodes: BNode[]; parentId?: string; selectedId?: string; h: IHandlers;
}): JSX.Element {
  const { nodes, parentId, selectedId, h } = props;
  if (nodes.length === 0) return <DropZone parentId={parentId} index={0} h={h} empty />;
  return (
    <>
      {nodes.map((n, i) => (
        <React.Fragment key={n.id}>
          <DropZone parentId={parentId} index={i} h={h} />
          {/* NodeList and NodeCard render each other, so one must come first. */}
          {/* eslint-disable-next-line @typescript-eslint/no-use-before-define */}
          <NodeCard node={n} selectedId={selectedId} h={h} />
        </React.Fragment>
      ))}
      <DropZone parentId={parentId} index={nodes.length} h={h} />
    </>
  );
});

const typeLabel = (type: string): string => {
  const p = PALETTE.filter((x) => x.type === type)[0];
  return p ? p.label : type;
};

const NodeCard = React.memo(function NodeCard(props: {
  node: BNode; selectedId?: string; h: IHandlers;
}): JSX.Element {
  const { node, selectedId, h } = props;
  const selected = selectedId === node.id;
  const isGroup = node.kind === 'group';
  const name = node.kind === 'group' ? node.title : node.label;
  const stop = (fn: () => void): ((e: React.MouseEvent) => void) =>
    (e: React.MouseEvent): void => { e.stopPropagation(); fn(); };

  return (
    <div
      className={cx(styles.card, isGroup && styles.group, selected && styles.selected)}
      draggable
      tabIndex={0}
      onDragStart={(e) => {
        e.stopPropagation();
        e.dataTransfer.effectAllowed = 'move';
        e.dataTransfer.setData('text/plain', node.id);
        h.dragNode(node.id);
      }}
      onDragEnd={h.dragEnd}
      onClick={(e) => { e.stopPropagation(); h.select(node.id); }}
      onKeyDown={(e) => { if (e.target === e.currentTarget && e.key === 'Enter') h.select(node.id); }}
    >
      <div className={styles.cardHead}>
        <span className={styles.grip} aria-hidden="true">⠿</span>
        <span className={styles.cardName}>
          {name}
          {node.kind === 'field' && node.required ? <span className={styles.req} title="Required"> *</span> : null}
        </span>
        <span className={styles.cardType}>{node.kind === 'group' ? 'Section' : typeLabel(node.type)}</span>
        <span className={styles.cardKey}>{node.key}</span>
        <span className={styles.cardTools}>
          <button type="button" aria-label={`Move ${name} up`} onClick={stop(() => h.move(node.id, -1))}>↑</button>
          <button type="button" aria-label={`Move ${name} down`} onClick={stop(() => h.move(node.id, 1))}>↓</button>
          <button type="button" aria-label={`Duplicate ${name}`} onClick={stop(() => h.duplicate(node.id))}>Copy</button>
          <button type="button" aria-label={`Delete ${name}`} onClick={stop(() => h.remove(node.id))}>Delete</button>
        </span>
      </div>
      {node.kind === 'group' ? (
        <div className={styles.children}>
          <NodeList nodes={node.children} parentId={node.id} selectedId={selectedId} h={h} />
        </div>
      ) : null}
    </div>
  );
}, (a, b) =>
  a.node === b.node && a.h === b.h &&
  (a.node.kind === 'group'
    ? a.selectedId === b.selectedId
    : (a.selectedId === a.node.id) === (b.selectedId === b.node.id))
);

// ------------------------------------------------------------------
// Properties panel
// ------------------------------------------------------------------

const toOptionText = (o: IBOption[]): string =>
  o.map((x) => (x.label === x.value ? x.label : `${x.label}|${x.value}`)).join('\n');

const parseOptionText = (t: string): IBOption[] =>
  t.split('\n').map((l) => l.trim()).filter((l) => l !== '').map((l) => {
    const i = l.indexOf('|');
    return i > 0 ? { label: l.substring(0, i).trim(), value: l.substring(i + 1).trim() } : { label: l, value: l };
  });

const OptionsEditor: React.FC<{ options: IBOption[]; onCommit: (o: IBOption[]) => void }> = (p) => {
  const [text, setText] = useState(toOptionText(p.options));
  return (
    <textarea
      rows={5}
      value={text}
      onChange={(e) => setText(e.target.value)}
      onBlur={() => p.onCommit(parseOptionText(text))}
    />
  );
};

interface IPanelProps {
  node?: BNode;
  mode: SchemaMode;
  keys: string[];
  refs: Array<{ key: string; label: string }>;
  onChange: (id: string, patch: Patch, coalesce?: string) => void;
  onRename: (id: string, oldKey: string, newKey: string) => void;
}

const PropertiesPanel = React.memo(function PropertiesPanel(p: IPanelProps): JSX.Element {
  const node = p.node;
  if (!node) {
    return <div className={styles.empty}>Select a field to edit it, or drag one from the left onto the form.</div>;
  }

  const set = (patch: Patch, k: string): void => p.onChange(node.id, patch, `${node.id}:${k}`);

  const idInput = (
    <label className={styles.prop}>
      <span>Field ID (saved in the schema)</span>
      <input
        key={`${node.id}:${node.key}`}
        defaultValue={node.key}
        onBlur={(e) => {
          const v = e.target.value.replace(/[^A-Za-z0-9_]/g, '_');
          if (!v || (v !== node.key && p.keys.indexOf(v) >= 0)) { e.target.value = node.key; return; }
          if (v !== node.key) p.onRename(node.id, node.key, v);
        }}
      />
    </label>
  );

  const vw = node.visibleWhen;
  const visibility = p.mode === 'custom' ? (
    <fieldset className={styles.propSet}>
      <legend>Show only when</legend>
      <select
        value={vw ? vw.field : ''}
        onChange={(e) => set({
          visibleWhen: e.target.value
            ? { field: e.target.value, operator: vw ? vw.operator : 'equals', value: vw ? vw.value : '' }
            : undefined
        }, 'vw')}
      >
        <option value="">Always show</option>
        {p.refs.filter((r) => r.key !== node.key).map((r) => (
          <option key={r.key} value={r.key}>{r.label} ({r.key})</option>
        ))}
      </select>
      {vw ? (
        <div className={styles.row}>
          <select
            value={vw.operator}
            onChange={(e) => set({ visibleWhen: { ...vw, operator: e.target.value } }, 'vwo')}
          >
            <option value="equals">equals</option>
            <option value="notEquals">does not equal</option>
            <option value="contains">contains</option>
            <option value="in">is one of (a, b)</option>
          </select>
          <input
            value={vw.value}
            placeholder="value"
            onChange={(e) => set({ visibleWhen: { ...vw, value: e.target.value } }, 'vwv')}
          />
        </div>
      ) : null}
    </fieldset>
  ) : null;

  if (node.kind === 'group') {
    return (
      <div className={styles.props}>
        <h3>Section</h3>
        <label className={styles.prop}>
          <span>Title</span>
          <input value={node.title} onChange={(e) => set({ title: e.target.value }, 'title')} />
        </label>
        <label className={styles.prop}>
          <span>Description</span>
          <textarea rows={2} value={node.description} onChange={(e) => set({ description: e.target.value }, 'desc')} />
        </label>
        {idInput}
        {visibility}
      </div>
    );
  }

  const f: IBField = node;

  if (f.type === 'raw') {
    return (
      <div className={styles.props}>
        <h3>{f.label}</h3>
        <p className={styles.note}>
          This property uses $ref or allOf, so the builder keeps it exactly as it is.
          Change it in the JSON file.
        </p>
        <label className={styles.check}>
          <input type="checkbox" checked={f.required} onChange={(e) => set({ required: e.target.checked }, 'req')} />
          Required
        </label>
      </div>
    );
  }

  const setVal = (k: string, val: unknown): void => set({ validation: { ...f.validation, [k]: val } }, `v:${k}`);
  const num = (s: string): number | undefined => {
    if (s.trim() === '') return undefined;
    const n = Number(s);
    return isFinite(n) ? n : undefined;
  };
  const numInput = (k: string, label: string): JSX.Element => {
    const cur = f.validation[k];
    return (
      <label className={styles.prop}>
        <span>{label}</span>
        <input
          key={`${f.id}:${k}:${String(cur)}`}
          defaultValue={typeof cur === 'number' ? String(cur) : ''}
          onBlur={(e) => setVal(k, num(e.target.value))}
        />
      </label>
    );
  };

  const types = PALETTE.filter((x) => x.type !== 'group' && (p.mode === 'custom' || !x.customOnly));
  const isText = f.type === 'text' || f.type === 'textarea';

  return (
    <div className={styles.props}>
      <h3>{typeLabel(f.type)}</h3>

      <label className={styles.prop}>
        <span>Label</span>
        <input value={f.label} onChange={(e) => set({ label: e.target.value }, 'label')} />
      </label>

      <label className={styles.prop}>
        <span>Type</span>
        <select
          value={f.type}
          onChange={(e) => {
            const t = e.target.value;
            const patch: Patch = { type: t };
            if (OPTION_TYPES.indexOf(t) >= 0 && f.options.length === 0) {
              patch.options = [{ label: 'Option 1', value: 'Option 1' }, { label: 'Option 2', value: 'Option 2' }];
            }
            set(patch, 'type');
          }}
        >
          {types.map((t) => <option key={t.type} value={t.type}>{t.label}</option>)}
          {types.every((t) => t.type !== f.type) ? <option value={f.type}>{f.type}</option> : null}
        </select>
      </label>

      <label className={styles.check}>
        <input type="checkbox" checked={f.required} onChange={(e) => set({ required: e.target.checked }, 'req')} />
        Required
      </label>

      {isText ? (
        <label className={styles.prop}>
          <span>Placeholder</span>
          <input value={f.placeholder} onChange={(e) => set({ placeholder: e.target.value }, 'ph')} />
        </label>
      ) : null}

      <label className={styles.prop}>
        <span>Help text</span>
        <input value={f.helpText} onChange={(e) => set({ helpText: e.target.value }, 'help')} />
      </label>

      {OPTION_TYPES.indexOf(f.type) >= 0 ? (
        <label className={styles.prop}>
          <span>Options (one per line, or label|value)</span>
          <OptionsEditor
            key={`${f.id}:${toOptionText(f.options)}`}
            options={f.options}
            onCommit={(o) => set({ options: o }, 'opts')}
          />
        </label>
      ) : null}

      {f.type === 'number' ? (
        <div className={styles.row}>{numInput('min', 'Minimum')}{numInput('max', 'Maximum')}</div>
      ) : null}

      {isText ? (
        <>
          <div className={styles.row}>{numInput('minLength', 'Min length')}{numInput('maxLength', 'Max length')}</div>
          <label className={styles.prop}>
            <span>Pattern (regular expression)</span>
            <input
              value={typeof f.validation.pattern === 'string' ? f.validation.pattern : ''}
              onChange={(e) => setVal('pattern', e.target.value)}
            />
          </label>
        </>
      ) : null}

      {f.type === 'peoplePicker' ? (
        <label className={styles.check}>
          <input
            type="checkbox"
            checked={f.allowMultiple}
            onChange={(e) => set({ allowMultiple: e.target.checked }, 'multi')}
          />
          Allow several people
        </label>
      ) : null}

      {idInput}
      {visibility}
    </div>
  );
});

// ------------------------------------------------------------------
// Builder
// ------------------------------------------------------------------

export const FormBuilder: React.FC<IFormBuilderProps> = (props) => {
  const { onSave, parse } = props;

  const doc = useMemo(() => loadDoc(props.schema), [props.schema]);
  const [nodes, setNodes] = useState<BNode[]>(doc.nodes);
  const [selectedId, setSelectedId] = useState<string | undefined>();
  const [tab, setTab] = useState<'design' | 'json'>('design');
  const [dirty, setDirty] = useState(false);
  const [busy, setBusy] = useState(false);
  const savingRef = useRef(false);
  const [undoCount, setUndoCount] = useState(0);
  const [status, setStatus] = useState<{ kind: 'error' | 'ok'; text: string } | undefined>();

  const nodesRef = useRef(nodes);
  const selectedRef = useRef(selectedId);
  selectedRef.current = selectedId;
  const history = useRef<BNode[][]>([]);
  const lastEdit = useRef<{ key: string; time: number }>({ key: '', time: 0 });
  const dragRef = useRef<Drag>();
  const rootRef = useRef<HTMLDivElement>(null);

  const setDragging = (on: boolean): void => {
    const el = rootRef.current;
    if (!el) return;
    if (on) el.classList.add(styles.dragging); else el.classList.remove(styles.dragging);
  };

  /** Every change goes through here. Typing in one box is merged into one undo step. */
  const apply = useCallback((fn: (n: BNode[]) => BNode[], coalesce?: string) => {
    const prev = nodesRef.current;
    const next = fn(prev);
    if (next === prev) return;

    const now = Date.now();
    const merge = !!coalesce && lastEdit.current.key === coalesce && now - lastEdit.current.time < 1000;
    lastEdit.current = { key: coalesce || '', time: now };
    if (!merge) {
      history.current.push(prev);
      if (history.current.length > 50) history.current.shift();
      setUndoCount(history.current.length);
    }

    nodesRef.current = next;
    setNodes(next);
    setDirty(true);
    setStatus(undefined);
  }, []);

  const undo = useCallback(() => {
    const prev = history.current.pop();
    if (!prev) return;
    nodesRef.current = prev;
    lastEdit.current = { key: '', time: 0 };
    setNodes(prev);
    setUndoCount(history.current.length);
    setDirty(true);
  }, []);

  const addItem = useCallback((type: string) => {
    const cur = nodesRef.current;
    const keys = collectKeys(cur);
    const node: BNode = type === 'group' ? createGroup(keys) : createField(type, keys);

    // add after the selected field, or at the end of the selected section
    const loc = selectedRef.current ? findLoc(cur, selectedRef.current) : undefined;
    let parentId: string | undefined;
    let index = cur.length;
    if (loc) {
      if (loc.node.kind === 'group') { parentId = loc.node.id; index = loc.node.children.length; }
      else { parentId = loc.parentId; index = loc.index + 1; }
    }
    apply((n) => insertAt(n, parentId, index, node));
    setSelectedId(node.id);
  }, [apply]);

  const h: IHandlers = useMemo(() => ({
    select: (id) => setSelectedId(id),
    remove: (id) => apply((n) => removeNode(n, id)),
    duplicate: (id) => {
      const loc = findLoc(nodesRef.current, id);
      if (!loc) return;
      const copy = cloneNode(loc.node, collectKeys(nodesRef.current));
      apply((n) => insertAt(n, loc.parentId, loc.index + 1, copy));
      setSelectedId(copy.id);
    },
    move: (id, delta) => {
      const cur = nodesRef.current;
      const loc = findLoc(cur, id);
      if (!loc) return;
      const parent = loc.parentId ? findLoc(cur, loc.parentId) : undefined;
      const siblings = parent && parent.node.kind === 'group' ? parent.node.children : cur;
      const target = loc.index + delta;
      if (target < 0 || target >= siblings.length) return;
      apply((n) => moveNode(n, id, loc.parentId, delta > 0 ? loc.index + 2 : loc.index - 1));
    },
    dragNode: (id) => { dragRef.current = { kind: 'node', id }; setDragging(true); },
    dragEnd: () => { dragRef.current = undefined; setDragging(false); },
    isDragging: () => !!dragRef.current,
    drop: (parentId, index) => {
      const d = dragRef.current;
      dragRef.current = undefined;
      setDragging(false);
      if (!d) return;

      if (d.kind === 'palette') {
        const keys = collectKeys(nodesRef.current);
        const node: BNode = d.type === 'group' ? createGroup(keys) : createField(d.type, keys);
        apply((n) => insertAt(n, parentId, index, node));
        setSelectedId(node.id);
      } else {
        apply((n) => moveNode(n, d.id, parentId, index));
      }
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }), [apply]);

  const update = useCallback((id: string, patch: Patch, coalesce?: string) => {
    apply((n) => mapNodes(n, id, (x) => ({ ...x, ...patch } as unknown as BNode)), coalesce);
  }, [apply]);

  const rename = useCallback((id: string, oldKey: string, newKey: string) => {
    apply((n) => renameRefs(mapNodes(n, id, (x) => ({ ...x, key: newKey } as BNode)), oldKey, newKey));
  }, [apply]);

  const selectedNode = useMemo(
    () => (selectedId ? (findLoc(nodes, selectedId) || { node: undefined }).node : undefined),
    [nodes, selectedId]
  );
  const keys = useMemo(() => collectKeys(nodes), [nodes]);
  const refs = useMemo(() => collectRefs(nodes), [nodes]);
  const json = useMemo(() => (tab === 'json' ? serializeDoc(doc, nodes) : ''), [tab, doc, nodes]);

  const save = useCallback(async () => {
    // Prevent multiple writes if the user clicks Save repeatedly.
    if (savingRef.current) return;

    const current = nodesRef.current;
    const errors = validateNodes(doc.mode, current);

    if (errors.length > 0) {
      setStatus({ kind: 'error', text: errors.join(' ') });
      return;
    }

    const text = serializeDoc(doc, current);

    try {
      const def = parse(JSON.parse(text));

      if (countFields(current) > 0 && def.fields.length === 0) {
        throw new Error(
          'The form could not read the schema you built, so nothing was saved.'
        );
      }
    } catch (e) {
      setStatus({
        kind: 'error',
        text: e instanceof Error ? e.message : String(e)
      });
      return;
    }

    savingRef.current = true;
    setBusy(true);
    setStatus(undefined);

    try {
      await onSave(text);
      setDirty(false);
      setStatus({
        kind: 'ok',
        text: 'Schema saved. The form will use the new fields.'
      });
    } catch (e) {
      setStatus({
        kind: 'error',
        text: `Could not save: ${e instanceof Error ? e.message : String(e)}`
      });
    } finally {
      const savingRef = useRef(false);

const releaseSavingLock = (): void => {
  savingRef.current = false;
};
  releaseSavingLock();
  setBusy(false);
}
  }, [doc, parse, onSave]);

  const palette = PALETTE.filter((x) => doc.mode === 'custom' || !x.customOnly);

  return (
    <div ref={rootRef} className={styles.builder}>
      <div className={styles.toolbar}>
        <div className={styles.tabs} role="tablist">
          <button type="button" role="tab" aria-selected={tab === 'design'}
            className={cx(tab === 'design' && styles.tabOn)} onClick={() => setTab('design')}>Design</button>
          <button type="button" role="tab" aria-selected={tab === 'json'}
            className={cx(tab === 'json' && styles.tabOn)} onClick={() => setTab('json')}>Schema JSON</button>
        </div>
        <div className={styles.actions}>
          <span role="status" className={cx(styles.status, status && status.kind === 'error' && styles.statusError)}>
            {status ? status.text : (dirty ? 'Unsaved changes' : '')}
          </span>
          <button type="button" onClick={undo} disabled={undoCount === 0}>Undo</button>
          <button type="button" className={styles.primary} onClick={save} disabled={!dirty || busy || !!doc.blocked}>
            {busy ? 'Saving…' : 'Save schema'}
          </button>
          <button type="button" onClick={props.onClose}>Close</button>
        </div>
      </div>

      {doc.blocked ? <div className={styles.blocked}>{doc.blocked}</div> : null}

      {tab === 'json' ? (
        <pre className={styles.json}>{json}</pre>
      ) : (
        <div className={styles.grid}>
          <aside className={styles.palette} aria-label="Field types">
            <h3>Add a field</h3>
            <p className={styles.note}>Drag onto the form, or click to add.</p>
            {palette.map((item) => (
              <div
                key={item.type}
                className={cx(styles.paletteItem, item.type === 'group' && styles.paletteGroup)}
                role="button"
                tabIndex={0}
                draggable
                onDragStart={(e) => {
                  e.dataTransfer.effectAllowed = 'copy';
                  e.dataTransfer.setData('text/plain', item.type);
                  dragRef.current = { kind: 'palette', type: item.type };
                  setDragging(true);
                }}
                onDragEnd={() => { dragRef.current = undefined; setDragging(false); }}
                onClick={() => addItem(item.type)}
                onKeyDown={(e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); addItem(item.type); } }}
              >
                {item.label}
              </div>
            ))}
          </aside>

          <main className={styles.canvas} onClick={() => setSelectedId(undefined)}>
            <NodeList nodes={nodes} selectedId={selectedId} h={h} />
          </main>

          <aside className={styles.panel} aria-label="Properties">
            <PropertiesPanel
              node={selectedNode}
              mode={doc.mode}
              keys={keys}
              refs={refs}
              onChange={update}
              onRename={rename}
            />
          </aside>
        </div>
      )}
    </div>
  );
};

export default FormBuilder;