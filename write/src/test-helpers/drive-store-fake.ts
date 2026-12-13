import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeWriteGraph } from '@ask-marcel/office-core/test-helpers/write-graph-fake.ts';
import type { WriteGraph } from '@ask-marcel/office-core/use-cases/ports/graph.ts';

/**
 * A OneDrive whose items can change, for the tests of upload-drive-file and
 * create-drive-folder. `/me/drive` and `/drives/{any id}` are the same drive,
 * so a test reads the target in `calls`. It starts with the root, the folder
 * "Reports", the file `budget.xlsx` (cTag `c1`, one version `1.0`) and the
 * file `notes.txt`, all in the drive `b!me`, and answers:
 *
 * - `GET <drive>/root`, `<drive>/items/{id}`: the item, or 404.
 * - `GET <drive>/root:/{name}`, `<drive>/items/{id}:/{name}`: the child of that name (no case), or 404.
 * - `GET <drive>/items/{id}/versions`: the versions of the file, the newest first.
 * - `PUT <drive>/{root or items/{id}}:/{name}` (the bytes): makes the file `file-<n>`, or replaces the file of that name (a new cTag and a new version).
 * - `POST <drive>/{root or items/{id}}/children`: makes the folder `folder-<n>`, or 409 when the parent has an item of that name.
 * - `POST <drive>/items/{id}/versions/{version}/restoreVersion`: the content of that version becomes the content of the file.
 * - `DELETE <drive>/items/{id}`: moves the item to `bin`.
 * - `PATCH <drive>/items/{id}` with `name` or `parentReference.id`: renames or moves the item (its cTag stays), or 409 when the folder has an item of that name.
 * - `postAndWait <drive>/items/{id}/copy`: copies the item to `copy-<n>` and answers the monitor `{ status: 'completed', resourceId }`, or a monitor failure `nameAlreadyExists`.
 *
 * `calls` logs each request as `<METHOD> <path>`. `edit` changes an item as
 * OneDrive would. `failures` makes a request fail: the key is `<METHOD> <path>`
 * (the path without its query).
 */
export type DriveVersion = { readonly id: string; readonly content: string };

export type DriveNode = {
  readonly id: string;
  readonly name: string;
  readonly parentId?: string;
  readonly kind: 'folder' | 'file';
  readonly cTag: string;
  readonly content: string;
  readonly versions: ReadonlyArray<DriveVersion>;
};

export type DriveStoreFake = {
  readonly graph: WriteGraph;
  readonly items: Map<string, DriveNode>;
  readonly bin: string[];
  readonly calls: string[];
  readonly failures: Map<string, GraphError>;
  readonly edit: (id: string, fields: Partial<DriveNode>) => void;
};

const notFound: GraphError = { type: 'api_error', status: 404, code: 'itemNotFound', message: 'The resource could not be found.' };

const conflict: GraphError = { type: 'api_error', status: 409, code: 'nameAlreadyExists', message: 'The specified item name already exists.' };

const START: ReadonlyArray<DriveNode> = [
  { id: 'root-id', name: 'root', kind: 'folder', cTag: 'c1', content: '', versions: [] },
  { id: 'folder-reports', name: 'Reports', parentId: 'root-id', kind: 'folder', cTag: 'c1', content: '', versions: [] },
  { id: 'file-budget', name: 'budget.xlsx', parentId: 'root-id', kind: 'file', cTag: 'c1', content: 'budget v1', versions: [{ id: '1.0', content: 'budget v1' }] },
  { id: 'file-notes', name: 'notes.txt', parentId: 'root-id', kind: 'file', cTag: 'c1', content: 'notes', versions: [{ id: '1.0', content: 'notes' }] },
];

const pathOf = (path: string): string => path.split('?')[0] ?? '';

// The path after the drive: `/me/drive/root:/a.pdf` and `/drives/b!x/root:/a.pdf` give `/root:/a.pdf`.
const insideDrive = (path: string): string => pathOf(path).replace(/^\/me\/drive|^\/drives\/[^/]+/, '');

export const createDriveStoreFake = (): DriveStoreFake => {
  const items = new Map<string, DriveNode>(START.map((node) => [node.id, node]));
  const bin: string[] = [];
  const calls: string[] = [];
  const failures = new Map<string, GraphError>();
  let made = 0;
  const children = (id: string): ReadonlyArray<DriveNode> => [...items.values()].filter((node) => node.parentId === id);
  const shown = (node: DriveNode): Record<string, unknown> => ({
    id: node.id,
    name: node.name,
    cTag: node.cTag,
    size: node.content.length,
    webUrl: `https://contoso-my.sharepoint.com/personal/user/Documents/${encodeURIComponent(node.name)}`,
    parentReference: { driveId: 'b!me', ...(node.parentId === undefined ? {} : { id: node.parentId }) },
    ...(node.id === 'root-id' ? { root: {} } : {}),
    ...(node.kind === 'folder' ? { folder: { childCount: children(node.id).length } } : { file: {} }),
  });
  const logged = (method: string, path: string): GraphError | undefined => {
    calls.push(`${method} ${path}`);
    return failures.get(`${method} ${pathOf(path)}`);
  };
  // `/root` or `/items/{id}`, then the rest of the path.
  const located = (path: string): { readonly node: DriveNode | undefined; readonly rest: string } => {
    const inside = insideDrive(path);
    if (inside.startsWith('/root')) return { node: items.get('root-id'), rest: inside.slice('/root'.length) };
    if (!inside.startsWith('/items/')) return { node: undefined, rest: '' };
    const after = inside.slice('/items/'.length);
    const end = after.search(/[/:]/);
    const id = end === -1 ? after : after.slice(0, end);
    return { node: items.get(id), rest: end === -1 ? '' : after.slice(end) };
  };
  const childNamed = (parent: DriveNode, name: string): DriveNode | undefined => children(parent.id).find((node) => node.name.toLowerCase() === name.toLowerCase());
  const byName = (path: string): { readonly parent: DriveNode | undefined; readonly name: string } => {
    const { node, rest } = located(path);
    return { parent: node, name: decodeURIComponent(rest.replace(/^:\//, '')) };
  };
  const get = async (path: string): Promise<Result<unknown, GraphError>> => {
    const failed = logged('GET', path);
    if (failed !== undefined) return err(failed);
    const { node, rest } = located(path);
    if (node === undefined) return err(notFound);
    if (rest === '') return ok(shown(node));
    if (rest === '/versions') return ok({ value: node.versions.map((version) => ({ id: version.id })) });
    const child = childNamed(node, byName(path).name);
    return child === undefined ? err(notFound) : ok(shown(child));
  };
  const nextTag = (): string => {
    made += 1;
    return `c${made + 1}`;
  };
  // The file after the PUT: a new file, or the file of that name with a new version.
  const putFile = (parent: DriveNode, name: string, content: string): DriveNode => {
    const old = childNamed(parent, name) ?? { id: `file-${made + 1}`, name, versions: [] };
    const versions = [{ id: `${old.versions.length + 1}.0`, content }, ...old.versions];
    return { id: old.id, name: old.name, parentId: parent.id, kind: 'file', cTag: nextTag(), content, versions };
  };
  const put = async (path: string, body: Uint8Array): Promise<Result<unknown, GraphError>> => {
    const failed = logged('PUT', path);
    if (failed !== undefined) return err(failed);
    const { parent, name } = byName(path);
    if (parent === undefined) return err(notFound);
    const node = putFile(parent, name, new TextDecoder().decode(body));
    items.set(node.id, node);
    return ok(shown(node));
  };
  const restore = (node: DriveNode, versionId: string): Result<unknown, GraphError> => {
    const version = node.versions.find((item) => item.id === versionId);
    if (version === undefined) return err(notFound);
    const versions = [{ id: `${node.versions.length + 1}.0`, content: version.content }, ...node.versions];
    items.set(node.id, { ...node, content: version.content, cTag: nextTag(), versions });
    return ok(undefined);
  };
  const post = async (path: string, body: unknown): Promise<Result<unknown, GraphError>> => {
    const failed = logged('POST', path);
    if (failed !== undefined) return err(failed);
    const { node, rest } = located(path);
    if (node === undefined) return err(notFound);
    const restored = /^\/versions\/([^/]+)\/restoreVersion$/.exec(rest);
    if (restored !== null) return restore(node, restored[1] ?? '');
    const name = String((body as { name?: unknown }).name);
    if (childNamed(node, name) !== undefined) return err(conflict);
    const folder: DriveNode = { id: `folder-${made + 1}`, name, parentId: node.id, kind: 'folder', cTag: nextTag(), content: '', versions: [] };
    items.set(folder.id, folder);
    return ok(shown(folder));
  };
  const moved = (node: DriveNode, fields: { readonly name?: unknown; readonly parentReference?: { readonly id?: unknown } }): Result<DriveNode, GraphError> => {
    const name = typeof fields.name === 'string' ? fields.name : node.name;
    const parent = items.get(typeof fields.parentReference?.id === 'string' ? fields.parentReference.id : (node.parentId ?? ''));
    if (parent === undefined) return err(notFound);
    const other = childNamed(parent, name);
    return other !== undefined && other.id !== node.id ? err(conflict) : ok({ ...node, name, parentId: parent.id });
  };
  const patch = async (path: string, body: unknown): Promise<Result<unknown, GraphError>> => {
    const failed = logged('PATCH', path);
    if (failed !== undefined) return err(failed);
    const { node } = located(path);
    if (node === undefined) return err(notFound);
    const next = moved(node, body as Parameters<typeof moved>[1]);
    if (!next.ok) return next;
    items.set(node.id, next.value);
    return ok(shown(next.value));
  };
  const copy = async (path: string, body: unknown): Promise<Result<unknown, GraphError>> => {
    const failed = logged('POST', path);
    if (failed !== undefined) return err(failed);
    const { node } = located(path);
    if (node === undefined) return err(notFound);
    const fields = body as { readonly name?: unknown; readonly parentReference?: { readonly id?: unknown } };
    const target = moved({ ...node, id: `copy-${made + 1}` }, fields);
    if (!target.ok) return err({ type: 'api_error', status: 500, code: 'nameAlreadyExists', message: 'Name already exists' });
    const copied = { ...target.value, cTag: nextTag() };
    items.set(copied.id, copied);
    return ok({ status: 'completed', resourceId: copied.id });
  };
  const remove = async (path: string): Promise<Result<unknown, GraphError>> => {
    const failed = logged('DELETE', path);
    if (failed !== undefined) return err(failed);
    const { node } = located(path);
    if (node === undefined) return err(notFound);
    items.delete(node.id);
    bin.push(node.id);
    return ok(undefined);
  };
  return {
    graph: fakeWriteGraph({ get, put, post, patch, postAndWait: copy, delete: remove }),
    items,
    bin,
    calls,
    failures,
    edit: (id, fields) => {
      const node = items.get(id);
      if (node !== undefined) items.set(id, { ...node, ...fields });
    },
  };
};
