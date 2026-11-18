/* Read-only group-source diagnostics. Explicit button only; no automatic collection. */
(() => {
  'use strict';
  globalThis.WAGroupSyncDiagnostic = { collect() {
  'use strict';
  const read = (o, k) => { try { return o?.[k]; } catch { return undefined; } };
  const scalar = v => ['string', 'number', 'boolean'].includes(typeof v) ? v : null;
  const wid = v => typeof v === 'string' ? v : read(v, '_serialized') || read(v, '$1') || read(v, 'serialized') ||
    (read(v, 'user') && read(v, 'server') ? read(v, 'user') + '@' + read(v, 'server') : '');
  const models = c => {
    try { const a = c?.getModelsArray?.(); if (Array.isArray(a)) return a; } catch {}
    for (const k of ['models', '_models', 'data']) {
      const a = read(c, k); if (Array.isArray(a)) return a; if (a instanceof Map) return [...a.values()];
    }
    return null;
  };
  const module = name => { try { return window.require?.(name); } catch { return undefined; } };
  const stores = [module('WAWebCollections'), window.Store, window.WWebJS?.Store];
  const store = stores.find(s => models(read(s, 'Chat')) !== null);
  if (!store) throw Error('WhatsApp Chat store unavailable. Refresh WhatsApp Web after it finishes loading, then retry.');
  const getters = [module('WAWebGetters'), module('WAWebChatGetters')].filter(Boolean);
  const flags = ['archive','archived','isArchived','isReadOnly','isAnnounceGrpRestrict','shouldAppearInList',
    'isDeleted','deleted','isRemoved','removed','hasLeft','isLeft','left','isMember','isParticipant',
    'pendingAction','stale','deviceStale','trusted','active','t','unreadCount','terminated','suspended'];
  const snapshot = o => Object.fromEntries(flags.map(k => [k, scalar(read(o, k))]));
  const keys = o => { try { return Object.keys(o || {}); } catch { return []; } };
  const getterSources = getters.map(g => {
    const fn=read(g,'getShouldAppearInList');
    let source=null;
    try { if(typeof fn==='function')source=String(fn).slice(0,24000); } catch {}
    return {exports:keys(g),getShouldAppearInList:source};
  });
  const all = models(store.Chat);
  const records = all.filter(c => wid(read(c,'id')).endsWith('@g.us')).map(c => {
    let metadata = read(c, 'groupMetadata');
    try { metadata = store.GroupMetadata?.get?.(c.id) || store.WAWebGroupMetadataCollection?.get?.(c.id) || metadata; } catch {}
    const participants = read(metadata, 'participants');
    let member = null, memberError = null;
    try { if (typeof participants?.iAmMember === 'function') member = scalar(participants.iAmMember()); } catch(e) { memberError = String(e.message || e); }
    const visible = getters.map(g => {
      try { return typeof g.getShouldAppearInList === 'function' ? scalar(g.getShouldAppearInList(c)) : null; }
      catch(e) { return {error:String(e.message || e)}; }
    });
    return {id:wid(c.id), name:scalar(read(c,'name')), formattedTitle:scalar(read(c,'formattedTitle')),
      contactName:scalar(read(read(c,'contact'),'name')), flags:snapshot(c), attributes:snapshot(read(c,'attributes')),
      fieldNames:keys(read(c,'attributes') || c),
      metadata:{id:wid(read(metadata,'id')), subject:scalar(read(metadata,'subject')), flags:snapshot(metadata),
        attributes:snapshot(read(metadata,'attributes')), fieldNames:keys(read(metadata,'attributes') || metadata),
        participantCount:models(participants)?.length ?? null, iAmMember:member, memberError},
      listVisibility:visible};
  });
  return {version:1,capturedAt:new Date().toISOString(),totalChats:all.length,groupRecords:records.length,getterSources,records,note:'Read-only local group metadata. Null means unavailable, never proof of deletion. No messages, media or participant identities collected.'};
  }};
})();

