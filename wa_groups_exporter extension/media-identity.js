/* Protocol signals only. No message-size, time-gap or download-state heuristics.
 * Native pairedMediaType verified against rendered WhatsApp photos, November 2026.
 * Schema: tulir/whatsmeow proto/waE2E/WAWebProtobufsE2E.proto
 */
(() => {
  'use strict';
  const get = (o, k) => { try { return o?.[k]; } catch { return undefined; } };
  const key = x => typeof x === 'string' ? x :
    get(x,'_serialized') || get(x,'serialized') || get(x,'id') || '';
  function inspect(m) {
    const roots = [m, get(m,'attributes'), get(m,'_data')].filter(Boolean);
    const contexts = roots.flatMap(r => [r, get(r,'contextInfo'), get(get(r,'imageMessage'),'contextInfo')]).filter(Boolean);
    const pairs = contexts.map(c => get(c,'pairedMediaType')).filter(x => x !== undefined && x !== null);
    const associations = roots.flatMap(r => [get(r,'messageAssociation'),get(get(r,'messageContextInfo'),'messageAssociation')]).filter(Boolean);
    const hdPair = pairs.some(p => p === 4 || p === 'HD_IMAGE_CHILD');
    const sdPair = pairs.some(p => p === 3 || p === 'SD_IMAGE_PARENT');
    const hdAssociations = associations.filter(a => get(a,'associationType') === 10 || get(a,'associationType') === 'HD_IMAGE_DUAL_UPLOAD');
    const parentIds = hdAssociations.map(a => key(get(a,'parentMessageKey'))).filter(x=>typeof x === 'string' && x.length);
    const album = associations.some(a => get(a,'associationType') === 1 || get(a,'associationType') === 'MEDIA_ALBUM');
    const conflict = (hdPair || parentIds.length > 0) && (album || sdPair);
    return {
      kind: conflict ? 'conflicting' : hdPair || parentIds.length ? 'hd-image-child' : sdPair ? 'sd-image-parent' : album ? 'album-image' : 'unknown',
      pairedMediaTypes: pairs.filter(x => typeof x === 'string' || typeof x === 'number'),
      associations: associations.map(a=>({type:get(a,'associationType')??null,parentId:key(get(a,'parentMessageKey'))||null})),
      parentIds,
    };
  }
  globalThis.WAMediaIdentity = { inspect };
})();
