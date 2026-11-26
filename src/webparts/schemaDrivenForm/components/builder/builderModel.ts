/* eslint-disable @typescript-eslint/no-explicit-any */

/**
 * Builder model: converts your schema file <-> an editable tree, and
 * writes the tree back in the SAME format the file already uses:
 *   - "custom"      -> { sections / fields / children ... } (your custom format)
 *   - "jsonschema"  -> { properties, required, ... }       (standard JSON Schema)
 * Keys the builder does not edit (styles, defaults, $defs ...) are kept as-is.
 */

export type SchemaMode = 'custom' | 'jsonschema';

export interface IBOption { label: string; value: string; }
export interface IBVisible { field: string; operator: string; value: string; }
export interface IBValidation {
  min?: number; max?: number; minLength?: number; maxLength?: number; pattern?: string;
  [k: string]: unknown;
}

export interface IBField {
  kind: 'field';
  id: string;          // internal id (React key, never saved)
  key: string;         // saved as fieldId / property name
  label: string;
  type: string;
  required: boolean;
  placeholder: string;
  helpText: string;
  options: IBOption[];
  validation: IBValidation;
  allowMultiple: boolean;
  picker: { [k: string]: unknown };
  visibleWhen?: IBVisible;
  format?: string;
  numberKind?: string;
  rawSchema?: any;     // untouched schema for $ref / allOf properties
  extra: { [k: string]: unknown };
}

export interface IBGroup {
  kind: 'group';
  id: string;
  key: string;
  title: string;
  description: string;
  asArray: boolean;    // JSON Schema: array of objects
  visibleWhen?: IBVisible;
  extra: { [k: string]: unknown };
  children: BNode[];
}

export type BNode = IBField | IBGroup;

export interface IBDoc {
  mode: SchemaMode;
  original: any;
  containerKey: string;
  nodes: BNode[];
  blocked?: string;
}

export interface IPaletteItem { type: string; label: string; customOnly?: boolean; }

export const PALETTE: IPaletteItem[] = [
  { type: 'text', label: 'Text box' },
  { type: 'textarea', label: 'Text area' },
  { type: 'number', label: 'Number' },
  { type: 'date', label: 'Date' },
  { type: 'dropdown', label: 'Dropdown' },
  { type: 'checklist', label: 'Checklist' },
  { type: 'checkbox', label: 'Checkbox' },
  { type: 'peoplePicker', label: 'People picker' },
  { type: 'list', label: 'List of values' },
  { type: 'multi_select', label: 'Multi select', customOnly: true },
  { type: 'date_range', label: 'Date range', customOnly: true },
  { type: 'rating', label: 'Rating', customOnly: true },
  { type: 'file', label: 'File upload', customOnly: true },
  { type: 'group', label: 'Section' }
];

export const OPTION_TYPES = ['dropdown', 'checklist', 'multi_select'];

const CONTAINER_KEYS = ['fields', 'questions', 'children', 'sections', 'subSections', 'groups'];
const GROUP_TYPES = ['group', 'section', 'object', 'fieldset', 'panel'];

const ALIASES: { [k: string]: string } = {
  string: 'text', input: 'text', email: 'text', phone: 'text', url: 'text',
  multiline: 'textarea', longtext: 'textarea', long_text: 'textarea',
  select: 'dropdown', combobox: 'dropdown',
  multiselect: 'multi_select', 'multi-select': 'multi_select',
  checkboxes: 'checklist', checkboxgroup: 'checklist',
  daterange: 'date_range', 'date-range': 'date_range',
  boolean: 'checkbox', toggle: 'checkbox',
  integer: 'number', decimal: 'number', float: 'number',
  upload: 'file', attachment: 'file', stars: 'rating'
};

const PICKER = [
  'peoplepicker', 'people', 'person', 'user', 'users', 'sharepointuser', 'spuser',
  'sharepointperson', 'sharepointpeoplepicker', 'personorgroup', 'principal', 'userinfo'
];

// ------------------------------------------------------------------
// small helpers
// ------------------------------------------------------------------

let counter = 0;
export function uid(): string {
  counter++;
  return `n${counter}_${Math.random().toString(36).substring(2, 6)}`;
}

function isObj(v: any): boolean { return !!v && typeof v === 'object' && !Array.isArray(v); }
function str(v: any): string { return typeof v === 'string' ? v : ''; }
function cleanName(v: any): string {
  return String(v === undefined || v === null ? '' : v).toLowerCase().replace(/[^a-z]/g, '');
}
function isPickerName(v: any): boolean { return PICKER.indexOf(cleanName(v)) >= 0; }
function typeList(raw: any): string[] {
  const t = isObj(raw) ? raw.type : undefined;
  return (Array.isArray(t) ? t : [t]).filter((x: any) => typeof x === 'string');
}
function normType(t: any): string {
  const s = String(t || 'text').toLowerCase();
  return ALIASES[s] || s;
}

function isPickerNode(raw: any, items?: any): boolean {
  if (!isObj(raw)) return false;
  const c = String(raw['x-control'] || raw.control || '').toLowerCase();
  if (c === 'peoplepicker' || c === 'people-picker' || c === 'people_picker') return true;
  if (typeList(raw).some(isPickerName)) return true;
  if (items && typeList(items).some(isPickerName)) return true;
  return isPickerName(raw.format) || (!!items && isPickerName(items.format));
}

function isPlural(raw: any, items?: any): boolean {
  return typeList(raw).concat(items ? typeList(items) : [])
    .some((n) => ['people', 'users'].indexOf(cleanName(n)) >= 0);
}

function toOptions(raw: any): IBOption[] {
  if (!Array.isArray(raw)) return [];
  return raw.map((o: any) => {
    if (isObj(o)) {
      const value = o.value !== undefined ? o.value : o.label;
      const label = o.label !== undefined ? o.label : (o.text !== undefined ? o.text : o.value);
      return { label: String(label), value: String(value) };
    }
    return { label: String(o), value: String(o) };
  });
}

function visibleIn(v: any): IBVisible | undefined {
  if (!isObj(v)) return undefined;
  const value = Array.isArray(v.value) ? v.value.join(',') : (v.value === undefined ? '' : String(v.value));
  return { field: String(v.field || ''), operator: String(v.operator || 'equals'), value };
}

function visibleOut(v?: IBVisible): any {
  if (!v || !v.field) return undefined;
  const value = v.operator === 'in'
    ? v.value.split(',').map((x) => x.trim()).filter((x) => x !== '')
    : v.value;
  return { field: v.field, operator: v.operator, value };
}

function cleanValidation(v: IBValidation): { [k: string]: unknown } {
  const out: { [k: string]: unknown } = {};
  Object.keys(v).forEach((k) => {
    const x = v[k];
    if (x === undefined || x === null || x === '' || (typeof x === 'number' && !isFinite(x))) return;
    out[k] = x;
  });
  return out;
}

function pickExtra(raw: any, known: string[]): { [k: string]: unknown } {
  const extra: { [k: string]: unknown } = {};
  Object.keys(raw).forEach((k) => { if (known.indexOf(k) < 0) extra[k] = raw[k]; });
  return extra;
}

function newField(o: Partial<IBField> & { key: string; label: string; type: string }): IBField {
  return {
    kind: 'field', id: uid(), required: false, placeholder: '', helpText: '',
    options: [], validation: {}, allowMultiple: false, picker: {}, extra: {},
    ...o
  };
}

// ------------------------------------------------------------------
// create / clone
// ------------------------------------------------------------------

export function uniqueKey(base: string, keys: string[]): string {
  let k = base;
  let n = 2;
  while (keys.indexOf(k) >= 0) { k = `${base}_${n}`; n++; }
  return k;
}

export function createField(type: string, keys: string[]): IBField {
  const item = PALETTE.filter((p) => p.type === type)[0];
  return newField({
    key: uniqueKey(type === 'peoplePicker' ? 'person' : type, keys),
    label: item ? item.label : type,
    type,
    options: OPTION_TYPES.indexOf(type) >= 0
      ? [{ label: 'Option 1', value: 'Option 1' }, { label: 'Option 2', value: 'Option 2' }]
      : []
  });
}

export function createGroup(keys: string[]): IBGroup {
  return {
    kind: 'group', id: uid(), key: uniqueKey('section', keys), title: 'New section',
    description: '', asArray: false, extra: {}, children: []
  };
}

export function collectKeys(nodes: BNode[]): string[] {
  let out: string[] = [];
  nodes.forEach((n) => {
    out.push(n.key);
    if (n.kind === 'group') out = out.concat(collectKeys(n.children));
  });
  return out;
}

export function collectRefs(nodes: BNode[]): Array<{ key: string; label: string }> {
  let out: Array<{ key: string; label: string }> = [];
  nodes.forEach((n) => {
    if (n.kind === 'field') out.push({ key: n.key, label: n.label });
    else out = out.concat(collectRefs(n.children));
  });
  return out;
}

export function countFields(nodes: BNode[]): number {
  return nodes.reduce((sum, n) => sum + (n.kind === 'field' ? 1 : countFields(n.children)), 0);
}

export function cloneNode(n: BNode, keys: string[]): BNode {
  const key = uniqueKey(`${n.key}_copy`, keys);
  keys.push(key);
  if (n.kind === 'group') {
    return { ...n, id: uid(), key, children: n.children.map((c) => cloneNode(c, keys)) };
  }
  return { ...n, id: uid(), key };
}

// ------------------------------------------------------------------
// immutable tree helpers (unchanged branches keep their identity,
// which is what lets React.memo skip them)
// ------------------------------------------------------------------

export interface ILoc { node: BNode; parentId?: string; index: number; }

export function findLoc(nodes: BNode[], id: string, parentId?: string): ILoc | undefined {
  for (let i = 0; i < nodes.length; i++) {
    const n = nodes[i];
    if (n.id === id) return { node: n, parentId, index: i };
    if (n.kind === 'group') {
      const f = findLoc(n.children, id, n.id);
      if (f) return f;
    }
  }
  return undefined;
}

export function mapNodes(nodes: BNode[], id: string, fn: (n: BNode) => BNode): BNode[] {
  let changed = false;
  const out = nodes.map((n) => {
    if (n.id === id) {
      const r = fn(n);
      if (r !== n) changed = true;
      return r;
    }
    if (n.kind === 'group') {
      const c = mapNodes(n.children, id, fn);
      if (c !== n.children) { changed = true; return { ...n, children: c } as BNode; }
    }
    return n;
  });
  return changed ? out : nodes;
}

export function removeNode(nodes: BNode[], id: string): BNode[] {
  let changed = false;
  const out: BNode[] = [];
  nodes.forEach((n) => {
    if (n.id === id) { changed = true; return; }
    if (n.kind === 'group') {
      const c = removeNode(n.children, id);
      if (c !== n.children) { changed = true; out.push({ ...n, children: c }); return; }
    }
    out.push(n);
  });
  return changed ? out : nodes;
}

export function insertAt(nodes: BNode[], parentId: string | undefined, index: number, node: BNode): BNode[] {
  if (!parentId) {
    const c = nodes.slice();
    c.splice(index, 0, node);
    return c;
  }
  return mapNodes(nodes, parentId, (g) => {
    if (g.kind !== 'group') return g;
    const c = g.children.slice();
    c.splice(index, 0, node);
    return { ...g, children: c };
  });
}

function isInside(node: BNode, id: string): boolean {
  return node.id === id || (node.kind === 'group' && node.children.some((c) => isInside(c, id)));
}

export function moveNode(nodes: BNode[], id: string, parentId: string | undefined, index: number): BNode[] {
  const loc = findLoc(nodes, id);
  if (!loc) return nodes;
  if (parentId && isInside(loc.node, parentId)) return nodes; // cannot drop a section into itself

  let idx = index;
  if (loc.parentId === parentId && loc.index < idx) idx--;
  if (loc.parentId === parentId && idx === loc.index) return nodes;

  return insertAt(removeNode(nodes, id), parentId, idx, loc.node);
}

export function renameRefs(nodes: BNode[], oldKey: string, newKey: string): BNode[] {
  let changed = false;
  const out = nodes.map((n) => {
    let m: BNode = n;
    if (n.visibleWhen && n.visibleWhen.field === oldKey) {
      m = { ...n, visibleWhen: { ...n.visibleWhen, field: newKey } } as BNode;
      changed = true;
    }
    if (m.kind === 'group') {
      const c = renameRefs(m.children, oldKey, newKey);
      if (c !== m.children) { m = { ...m, children: c }; changed = true; }
    }
    return m;
  });
  return changed ? out : nodes;
}

// ------------------------------------------------------------------
// LOAD: file -> tree
// ------------------------------------------------------------------

const KNOWN_CUSTOM = [
  'fieldId', 'sectionId', 'groupId', 'id', 'key', 'name', 'label', 'sectionTitle', 'groupTitle',
  'title', 'type', 'description', 'helpText', 'placeholder', 'required', 'options', 'choices',
  'values', 'validation', 'visibleWhen', 'peoplePicker', 'x-peoplePicker', 'control', 'x-control',
  'min', 'max'
].concat(CONTAINER_KEYS);

const KNOWN_SCHEMA = [
  'type', 'title', 'description', 'properties', 'required', 'items', 'enum', 'minimum', 'maximum',
  'minLength', 'maxLength', 'pattern', 'format', 'examples', 'x-control', 'x-peoplePicker', 'peoplePicker'
];

function pickerConfig(raw: any): { [k: string]: unknown } {
  const c = raw['x-peoplePicker'] || raw.peoplePicker;
  return isObj(c) ? { ...c } : {};
}

function customToNodes(arr: any[]): BNode[] {
  const out: BNode[] = [];
  arr.forEach((item, i) => {
    const n = customNode(item, i);
    if (n) out.push(n);
  });
  return out;
}

function customNode(raw: any, pos: number): BNode | undefined {
  if (!isObj(raw)) return undefined;

  const key = String(raw.fieldId || raw.sectionId || raw.groupId || raw.id || raw.key || raw.name || `item_${pos}`);
  const title = String(raw.label || raw.sectionTitle || raw.groupTitle || raw.title || raw.name || key);
  const extra = pickExtra(raw, KNOWN_CUSTOM);
  const visibleWhen = visibleIn(raw.visibleWhen);
  const picker = isPickerNode(raw);
  const hasKids = CONTAINER_KEYS.some((k) => Array.isArray(raw[k]));

  if (!picker && (hasKids || GROUP_TYPES.indexOf(String(raw.type || '').toLowerCase()) >= 0)) {
    const children: BNode[] = [];
    CONTAINER_KEYS.forEach((k) => {
      if (Array.isArray(raw[k])) customToNodes(raw[k]).forEach((c) => children.push(c));
    });
    return {
      kind: 'group', id: uid(), key, title, description: str(raw.description),
      asArray: false, visibleWhen, extra, children
    };
  }

  const cfg = pickerConfig(raw);
  const validation: IBValidation = isObj(raw.validation) ? { ...raw.validation } : {};
  if (validation.min === undefined && typeof raw.min === 'number') validation.min = raw.min;
  if (validation.max === undefined && typeof raw.max === 'number') validation.max = raw.max;

  return newField({
    key,
    label: title,
    type: picker ? 'peoplePicker' : normType(raw.type),
    required: raw.required === true,
    placeholder: str(raw.placeholder) || str(cfg.placeholder),
    helpText: str(raw.helpText) || str(raw.description),
    options: toOptions(raw.options || raw.choices || raw.values),
    validation,
    allowMultiple: picker && (cfg.allowMultiple === true || isPlural(raw)),
    picker: cfg,
    visibleWhen,
    extra
  });
}

function schemaToNodes(schema: any): BNode[] {
  const props = isObj(schema.properties) ? schema.properties : {};
  const req: string[] = Array.isArray(schema.required) ? schema.required : [];
  const out: BNode[] = [];
  Object.keys(props).forEach((key) => {
    const n = schemaNode(key, props[key], req.indexOf(key) >= 0);
    if (n) out.push(n);
  });
  return out;
}

function schemaNode(key: string, p: any, required: boolean): BNode | undefined {
  if (!isObj(p)) return undefined;
  const title = String(p.title || key);
  const items = isObj(p.items) ? p.items : undefined;

  // $ref / allOf ... are kept untouched (edit them in the JSON file)
  if (p.$ref || p.allOf || p.anyOf || p.oneOf || (items && (items.$ref || items.allOf))) {
    return newField({ key, label: title, type: 'raw', required, rawSchema: p });
  }

  const tl = (Array.isArray(p.type) ? p.type : [p.type]).filter((t: any) => typeof t === 'string' && t !== 'null');
  const type: string = tl[0] || (isObj(p.properties) ? 'object' : (p.items ? 'array' : 'string'));
  const extra = pickExtra(p, KNOWN_SCHEMA);

  if (isPickerNode(p, items)) {
    const cfg = pickerConfig(p);
    return newField({
      key, label: title, type: 'peoplePicker', required, helpText: str(p.description),
      placeholder: str(cfg.placeholder),
      allowMultiple: type === 'array' || cfg.allowMultiple === true || isPlural(p, items),
      picker: cfg, extra
    });
  }

  const isObject = type === 'object' || isObj(p.properties);
  const isObjectArray = type === 'array' && !!items && (items.type === 'object' || isObj(items.properties));

  if (isObject || isObjectArray) {
    return {
      kind: 'group', id: uid(), key, title, description: str(p.description),
      asArray: !isObject, extra, children: schemaToNodes(isObject ? p : items)
    };
  }

  let ft = 'text';
  let options: IBOption[] = [];
  if (Array.isArray(p.enum)) { ft = 'dropdown'; options = toOptions(p.enum); }
  else if (type === 'array') {
    if (items && Array.isArray(items.enum)) { ft = 'checklist'; options = toOptions(items.enum); }
    else ft = 'list';
  }
  else if (type === 'boolean') ft = 'checkbox';
  else if (type === 'integer' || type === 'number') ft = 'number';
  else if (p.format === 'date' || p.format === 'date-time') ft = 'date';
  else if (p.format === 'textarea' || (typeof p.maxLength === 'number' && p.maxLength > 200)) ft = 'textarea';

  return newField({
    key, label: title, type: ft, required, helpText: str(p.description),
    placeholder: Array.isArray(p.examples) && typeof p.examples[0] === 'string' ? p.examples[0] : '',
    options,
    validation: {
      min: typeof p.minimum === 'number' ? p.minimum : undefined,
      max: typeof p.maximum === 'number' ? p.maximum : undefined,
      minLength: typeof p.minLength === 'number' ? p.minLength : undefined,
      maxLength: typeof p.maxLength === 'number' ? p.maxLength : undefined,
      pattern: typeof p.pattern === 'string' ? p.pattern : undefined
    },
    format: typeof p.format === 'string' && p.format !== 'textarea' ? p.format : undefined,
    numberKind: type,
    extra
  });
}

export function loadDoc(raw: unknown): IBDoc {
  const original: any = isObj(raw) ? raw : {};

  if (isObj(original.properties)) {
    return { mode: 'jsonschema', original, containerKey: '', nodes: schemaToNodes(original) };
  }

  const nodes: BNode[] = [];
  let containerKey = '';
  CONTAINER_KEYS.forEach((k) => {
    if (Array.isArray(original[k])) {
      if (!containerKey) containerKey = k;
      customToNodes(original[k]).forEach((n) => nodes.push(n));
    }
  });

  const doc: IBDoc = { mode: 'custom', original, containerKey: containerKey || 'fields', nodes };

  if (nodes.length === 0 &&
    (original.$ref || original.allOf || original.oneOf || original.definitions || original.$defs)) {
    doc.blocked = 'This schema builds its form through $ref / allOf at the top level. ' +
      'The builder cannot edit that safely, so saving is disabled. Edit the JSON file directly.';
  }
  return doc;
}

// ------------------------------------------------------------------
// SAVE: tree -> file
// ------------------------------------------------------------------

function customOut(n: BNode): any {
  if (n.kind === 'group') {
    const g: any = { ...n.extra, id: n.key, title: n.title, type: 'group' };
    if (n.description) g.description = n.description;
    const vw = visibleOut(n.visibleWhen);
    if (vw) g.visibleWhen = vw;
    g.fields = n.children.map(customOut);
    return g;
  }

  const f: any = { ...n.extra, fieldId: n.key, label: n.label, type: n.type };
  if (n.required) f.required = true;
  if (n.placeholder) f.placeholder = n.placeholder;
  if (n.helpText) f.helpText = n.helpText;
  if (OPTION_TYPES.indexOf(n.type) >= 0) f.options = n.options.map((o) => ({ label: o.label, value: o.value }));
  const val = cleanValidation(n.validation);
  if (Object.keys(val).length > 0) f.validation = val;
  const vw = visibleOut(n.visibleWhen);
  if (vw) f.visibleWhen = vw;
  if (n.type === 'peoplePicker') {
    const limit = n.picker.personSelectionLimit;
    f.peoplePicker = {
      ...n.picker,
      allowMultiple: n.allowMultiple,
      personSelectionLimit: n.allowMultiple ? (typeof limit === 'number' ? limit : 10) : 1
    };
  }
  return f;
}

function nodesToProps(nodes: BNode[]): { properties: { [k: string]: any }; required: string[] } {
  const properties: { [k: string]: any } = {};
  const required: string[] = [];
  nodes.forEach((n) => {
    properties[n.key] = nodeToSchema(n);
    if (n.kind === 'field' && n.required) required.push(n.key);
  });
  return { properties, required };
}

function nodeToSchema(n: BNode): any {
  if (n.kind === 'group') {
    const inner = nodesToProps(n.children);
    const objectSchema: any = { type: 'object', properties: inner.properties };
    if (inner.required.length > 0) objectSchema.required = inner.required;

    const g: any = { ...n.extra, title: n.title };
    if (n.description) g.description = n.description;
    if (n.asArray) { g.type = 'array'; g.items = objectSchema; }
    else { g.type = 'object'; g.properties = inner.properties; if (inner.required.length > 0) g.required = inner.required; }
    return g;
  }

  if (n.type === 'raw') return n.rawSchema;

  const v = n.validation;
  const p: any = { ...n.extra, title: n.label };
  if (n.helpText) p.description = n.helpText;
  if (n.placeholder) p.examples = [n.placeholder];

  const stringRules = (): void => {
    if (typeof v.minLength === 'number') p.minLength = v.minLength;
    if (typeof v.maxLength === 'number') p.maxLength = v.maxLength;
    if (typeof v.pattern === 'string' && v.pattern) p.pattern = v.pattern;
  };

  switch (n.type) {
    case 'dropdown':
      p.type = 'string'; p.enum = n.options.map((o) => o.value); break;
    case 'checklist':
    case 'multi_select':
      p.type = 'array'; p.items = { type: 'string', enum: n.options.map((o) => o.value) }; p.uniqueItems = true; break;
    case 'list':
      p.type = 'array'; p.items = { type: 'string' }; break;
    case 'checkbox':
      p.type = 'boolean'; break;
    case 'number':
      p.type = n.numberKind === 'integer' ? 'integer' : 'number';
      if (typeof v.min === 'number') p.minimum = v.min;
      if (typeof v.max === 'number') p.maximum = v.max;
      break;
    case 'date':
      p.type = 'string'; p.format = n.format === 'date-time' ? 'date-time' : 'date'; break;
    case 'textarea':
      p.type = 'string'; p.format = 'textarea'; stringRules(); break;
    case 'peoplePicker': {
      const limit = n.picker.personSelectionLimit;
      p.type = n.allowMultiple ? 'array' : 'object';
      if (n.allowMultiple) p.items = { type: 'object' };
      p['x-control'] = 'peoplePicker';
      p['x-peoplePicker'] = {
        ...n.picker,
        allowMultiple: n.allowMultiple,
        personSelectionLimit: n.allowMultiple ? (typeof limit === 'number' ? limit : 10) : 1
      };
      break;
    }
    default:
      p.type = 'string'; if (n.format) p.format = n.format; stringRules();
  }
  return p;
}

export function serializeDoc(doc: IBDoc, nodes: BNode[]): string {
  let out: any;
  if (doc.mode === 'jsonschema') {
    out = { ...doc.original };
    if (!out.type) out.type = 'object';
    const inner = nodesToProps(nodes);
    out.properties = inner.properties;
    if (inner.required.length > 0) out.required = inner.required; else delete out.required;
  } else {
    out = { ...doc.original };
    CONTAINER_KEYS.forEach((k) => { delete out[k]; });
    out[doc.containerKey] = nodes.map(customOut);
  }
  return JSON.stringify(out, null, 2);
}

// ------------------------------------------------------------------
// checks before saving
// ------------------------------------------------------------------

export function validateNodes(mode: SchemaMode, nodes: BNode[]): string[] {
  const errors: string[] = [];
  const global: { [k: string]: boolean } = {};

  const walk = (list: BNode[], seen: { [k: string]: boolean }): void => {
    list.forEach((n) => {
      const name = n.kind === 'group' ? n.title : n.label;
      if (!n.key) errors.push('A field has no ID.');
      else if (seen[n.key]) errors.push(`The ID "${n.key}" is used more than once.`);
      seen[n.key] = true;
      if (!name.trim()) errors.push(`The ${n.kind === 'group' ? 'section' : 'field'} "${n.key}" has no label.`);
      if (n.kind === 'field' && OPTION_TYPES.indexOf(n.type) >= 0 && n.options.length === 0) {
        errors.push(`"${name}" needs at least one option.`);
      }
      if (n.kind === 'group') walk(n.children, mode === 'custom' ? seen : {});
    });
  };

  walk(nodes, global);
  return errors;
}