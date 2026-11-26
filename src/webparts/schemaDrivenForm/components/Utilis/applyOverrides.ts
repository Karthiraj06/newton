import {
  IFormDefinition,
  IFormField,
  IFormNode,
  IFormGroup
} from '../../models/IFormDefinition';
import { IFieldOverride } from '../../models/ISchemaDrivenFormProps';

// Property-pane type -> type understood by renderControl()
const TYPE_MAP: { [key: string]: string } = {
  text: 'text',
  textarea: 'textarea',
  number: 'number',
  date: 'date',
  choice: 'dropdown',
  boolean: 'checkbox'
};

/** 'required' | 'optional' | 'default' (also understands the legacy checkbox). */
const getRequirement = (o: IFieldOverride): string => {
  if (o.requirement === 'required' || o.requirement === 'optional') {
    return o.requirement;
  }
  return o.required === true ? 'required' : 'default';
};

/** Collects the ids of every field inside a node (a field itself, or all fields in a group). */
const collectFieldIds = (
  node: IFormNode,
  out: { [id: string]: boolean }
): void => {
  if (node.kind === 'group') {
    node.children.forEach((child) => collectFieldIds(child, out));
  } else {
    out[node.field.fieldId] = true;
  }
};

/**
 * Removes a field or group from the form.
 * - It disappears from the rendered nodes.
 * - Its fields are removed from def.fields, so they are not validated or saved.
 * - The index entry is kept so "visibleWhen" rules in other fields do not break.
 */
const hideNode = (def: IFormDefinition, id: string): void => {
  const entry = def.index[id];

  if (!entry) {
    return;
  }

  let siblings: IFormNode[] = def.nodes;

  if (entry.parentId) {
    const parent = def.index[entry.parentId];

    if (parent && parent.node.kind === 'group') {
      siblings = (parent.node as IFormGroup).children;
    }
  }

  const position = siblings.indexOf(entry.node);

  if (position >= 0) {
    siblings.splice(position, 1);
  }

  const hiddenIds: { [id: string]: boolean } = {};
  collectFieldIds(entry.node, hiddenIds);

  def.fields = def.fields.filter((f) => !hiddenIds[f.fieldId]);
};

export const applyOverrides = (
  def: IFormDefinition,
  overrides: IFieldOverride[]
): IFormDefinition => {
  const byId: { [id: string]: IFieldOverride } = {};

  overrides.forEach((o) => {
    if (o && o.name && o.name.trim()) {
      byId[o.name.trim()] = o;
    }
  });

  const ids = Object.keys(byId);

  if (ids.length === 0) {
    return def;
  }

  const toHide: string[] = [];

  // "def" was just created by parseDefinition(), so it is safe to change it directly.
  ids.forEach((id) => {
    const o = byId[id];
    const entry = def.index[id];
    const requirement = getRequirement(o);

    // ---------- existing schema field or group ----------
    if (entry) {
      if (o.hidden === true) {
        toHide.push(id);
        return;
      }

      if (entry.node.kind === 'field') {
        const f = entry.node.field;

        if (requirement === 'required') {
          f.required = true;
        } else if (requirement === 'optional') {
          f.required = false;
        }

        if (o.label && o.label.trim()) {
          f.label = o.label.trim();
        }
      }
      return;
    }

    // ---------- new field ----------
    if (o.hidden === true) {
      return; // nothing to hide, and nothing to add
    }

    const type = TYPE_MAP[o.type || 'text'] || 'text';

    const options =
      type === 'dropdown'
        ? (o.choices || '')
            .split(',')
            .map((c) => c.trim())
            .filter((c) => c !== '')
            .map((c) => ({ value: c, label: c }))
        : [];

    const field = {
      fieldId: id,
      label: o.label && o.label.trim() ? o.label.trim() : id,
      type,
      required: requirement === 'required',
      options,
      validation: {}
    } as unknown as IFormField;

    const node = { kind: 'field', id, field } as unknown as IFormNode;

    def.nodes.push(node);
    def.fields.push(field);
    def.index[id] = { node, parentId: undefined };
  });

  // Hide last, so required/optional changes are applied first.
  toHide.forEach((id) => hideNode(def, id));

  return def;
};