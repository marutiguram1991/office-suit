// Protects the file a document was opened from (on the phone or in the cloud).
// - A file with parts OfficeMate cannot keep is not replaced until the user says so.
// - Before the first overwrite the untouched original is kept inside the app, so it can be restored.
import { toast, dialog, confirm, esc, loading, withLoading } from './ui.js';
import { writeToPath, pathExists, freePath, extOf, baseName, isNative } from './io.js';
import { putBlob, getBlob, getSettings, getMeta, upsertRecent, backupId, keepVersion } from './store.js';
import * as Cloud from './cloud.js';
import * as Phone from './devicefiles.js';
import { lostParts } from './fidelity.js';
import { savePrivate } from './lock.js';

const hash = async (blob) => [...new Uint8Array(await crypto.subtle.digest('SHA-256', await blob.arrayBuffer()))].map(b => b.toString(16).padStart(2, '0')).join('');

/** Members mixed into the editor context (see openEditor). `get` returns that context. */
export function originalGuard(get, opts) {
  const meta = opts.meta || null; // set when reopened from Recents
  let queue = Promise.resolve(), backedUp = false, versioned = false, told = false, declined = false;
  const phoneOn = (c) => !!(c.devicePath && isNative() && getSettings().saveOriginal !== false);
  const checked = Promise.resolve(meta?.lost ?? lostParts(opts.file)).then(l => { get().lost = l; });

  const guard = {
    lost: [], choice: null,
    pending: !!meta?.pending, // Recents holds edits the original does not have
    unsent: false, // …made since the file was opened
    ownPhone: !!meta?.ownPhone, ownCloud: !!meta?.ownCloud, // files OfficeMate made itself

    /** True while saving would replace a file and lose parts of it, and the user has not decided. */
    needsChoice() {
      const c = get(); if (c.patched) return false; // the last build kept every part of the file
      return !!c.lost.length && !c.choice && ((phoneOn(c) && !c.ownPhone) || (!!c.cloud && !c.ownCloud));
    },
    /** Asks where to save, only when needed. `leaving`: do not repeat a question already declined. */
    async askTarget(leaving = false) {
      const c = get(); await checked;
      if (!c.needsChoice() || (leaving && declined)) return false;
      loading(false); const r = await dialog({
        title: 'Keep the original file?',
        body: `<p>"${esc(c.name)}" has parts OfficeMate cannot save yet:</p><p><b>${esc(c.lost.join(', '))}</b></p><p>Replacing the original would remove them.</p>`,
        buttons: [{ label: 'Only in OfficeMate', value: null }, { label: 'Replace', value: 'overwrite' }, { label: 'Save a copy', value: 'copy', kind: 'primary' }],
      });
      if (!r) { declined = true; return false; }
      c.choice = r; return true;
    },
    tellKept() {
      if (told) return; told = true;
      toast('Original not changed. Tap Save to choose where your edits go.', 5000);
    },

    /** Put the file just opened into Recents, exactly as it is. Nothing is written back. */
    async keep() {
      const c = get(); await checked;
      await putBlob(c.id, opts.file); remember(c, opts.file.size);
    },

    /** Save edits: always inside the app, then to the original's place when that is allowed. */
    persist(blob, ext) {
      const run = queue.then(() => write(get(), blob, ext));
      queue = run.catch(() => {});
      return run;
    },

    canRestore: () => !!getMeta(get().id)?.backup,
    async restoreOriginal() {
      const c = get(), b = getMeta(c.id)?.backup, blob = b && await getBlob(backupId(c.id));
      if (!blob) { toast('The original is no longer available'); return; }
      if (!(await confirm('Restore original file?', 'Your edits in this file will be replaced by the original.', 'Restore', true))) return;
      await withLoading('Restoring…', async () => {
        await queue;
        if (b.path) await writeToPath(blob, b.path);
        if (b.cloud) await Cloud.upload(b.cloud, blob, extOf(b.name));
        await putBlob(c.id, blob);
      });
      c.discard();
      const file = new File([blob], b.name, { type: blob.type });
      upsertRecent({ id: c.id, name: b.name, size: blob.size, updated: Date.now(), devicePath: b.path, cloud: b.cloud, lost: undefined, pending: undefined, ownPhone: undefined, ownCloud: undefined });
      await c.openEditor(c.kind, { file, id: c.id, name: b.name, devicePath: b.path, cloud: b.cloud });
      toast('Original restored');
    },
  };

  function remember(c, size, extra = {}) {
    upsertRecent({ id: c.id, name: c.name, kind: c.kind, size, updated: Date.now(), devicePath: c.devicePath || undefined, cloud: c.cloud || undefined,
      lost: c.lost, pending: c.pending || undefined, ownPhone: c.ownPhone || undefined, ownCloud: c.ownCloud || undefined, ...extra });
  }

  /** Keep the bytes that are about to be replaced. Throws when that is impossible: then nothing is overwritten. */
  async function backup(c) {
    if (backedUp) return;
    const m = getMeta(c.id);
    if (c.devicePath && phoneOn(c)) {
      if (!(await pathExists(c.devicePath))) return; // moved or deleted: nothing to lose
      const cur = await Phone.readDeviceFile({ path: c.devicePath, name: c.name });
      if (!(m?.backup && m.lastHash === await hash(cur))) { // skip when the phone still has what we wrote last time
        await putBlob(backupId(c.id), new Blob([await cur.arrayBuffer()], { type: cur.type }));
        remember(c, m?.size || cur.size, { backup: { path: c.devicePath, name: c.devicePath.split('/').pop(), t: Date.now() } });
      }
    } else if (c.cloud && !m?.backup && opts.file && !meta) {
      await putBlob(backupId(c.id), opts.file);
      remember(c, opts.file.size, { backup: { cloud: c.cloud, name: opts.file.name, t: Date.now() } });
    }
    backedUp = true;
  }

  async function write(c, blob, ext) {
    await checked;
    if (extOf(c.name) !== ext) c.name = baseName(c.name) + '.' + ext;
    if (c.private) { await savePrivate(c.id, c.name, c.kind, blob); return 'private'; } // encrypted: never in Recents, never on the phone
    try { await keepVersion(c.id, !versioned); } catch (e) { console.warn("version", e); } versioned = true;
    await putBlob(c.id, blob); // the canonical copy, shown in Recents
    let where = 'app', lastHash;
    if (c.needsChoice()) { c.pending = c.unsent = true; remember(c, blob.size); return where; }
    if (phoneOn(c)) {
      const dir = c.devicePath.replace(/\/[^/]*$/, ''), stem = baseName(c.devicePath.split('/').pop());
      const converted = extOf(c.devicePath) !== ext, copy = c.choice === 'copy' && !c.ownPhone;
      try {
        if (converted || copy) { // a new file next to the original, never on top of another one
          const path = await freePath(`${dir}/${stem}${copy && !converted ? ' (OfficeMate)' : ''}.${ext}`);
          await writeToPath(blob, path);
          c.devicePath = path; c.ownPhone = true; c.name = path.split('/').pop();
        } else {
          if (!c.ownPhone) await backup(c);
          await writeToPath(blob, c.devicePath);
        }
        lastHash = await hash(blob); where = 'phone';
      } catch (e) { console.warn('write back', e); if (!c.warned) { c.warned = true; toast('Could not update the file on your phone — saved inside OfficeMate'); } }
    }
    if (c.cloud) {
      try {
        if (c.choice === 'copy' && !c.ownCloud) { c.cloud = await Cloud.createIn(c.cloud.p, blob, `${baseName(c.name).replace(/ \(OfficeMate\)$/, '')} (OfficeMate).${ext}`, c.kind); c.ownCloud = true; }
        else { if (!c.ownCloud) await backup(c); c.cloud = await Cloud.upload(c.cloud, blob, ext); }
        where = 'cloud'; c.cloudWarned = false;
      } catch (e) {
        console.warn('cloud sync', e);
        if (!c.cloudWarned) { c.cloudWarned = true; const P = Cloud.PROVIDERS[c.cloud.p].short; toast(e.message === 'NOT_SIGNED_IN' ? `Sign in to ${P} again to sync (Files tab) — saved inside OfficeMate` : `Could not sync to ${P} (${navigator.onLine ? e.message : 'offline'}) — saved inside OfficeMate`); }
      }
    }
    if (where !== 'app') { c.pending = c.unsent = false; if (c.choice === 'overwrite') c.lost = []; }
    remember(c, blob.size, lastHash ? { lastHash } : {});
    return where;
  }
  return guard;
}
