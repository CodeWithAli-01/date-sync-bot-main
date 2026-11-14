/* Exact-ID review policy shared by popup and Chrome download worker. */
(() => {
  "use strict";
  function validate(review) {
    if (
      review?.diagnosticVersion !== 2 ||
      review.validObservation !== true ||
      typeof review.groupId !== "string" ||
      !review.groupId.endsWith("@g.us") ||
      !/^\d{4}-\d{2}-\d{2}$/.test(review.selectedDate) ||
      !Array.isArray(review.records) ||
      !review.records.length ||
      review.records.length > 50000 ||
      review.cachedImages !== review.records.length
    )
      throw Error("Import a valid version 2 photo observation.");
    const all = new Set(),
      accepted = new Set();
    for (const row of review.records) {
      if (
        typeof row.id !== "string" ||
        !row.id.includes("_" + review.groupId + "_") ||
        all.has(row.id)
      )
        throw Error("Observation contains repeated IDs or another group.");
      all.add(row.id);
      if (row.observedInChat === true) accepted.add(row.id);
    }
    if (!accepted.size || accepted.size !== review.observedImages)
      throw Error("Observation has no reviewed photos or inconsistent counts.");
    return { all, accepted, groupId: review.groupId, date: review.selectedDate };
  }
  function apply(rows, review, scope) {
    const policy = validate(review);
    if (scope.groupId !== policy.groupId || scope.from !== policy.date || scope.to !== policy.date)
      throw Error(
        "Review applies only to its exact group and single date. Import the matching observation.",
      );
    const found = new Set(),
      retained = new Set();
    let excluded = 0;
    const output = rows.filter((row) => {
      if (row.type !== "image") return true;
      if (String(row.dateTime).slice(0, 10) !== policy.date || !policy.all.has(row.id))
        throw Error("Unreviewed image found; capture and review the day again.");
      if (found.has(row.id)) throw Error("Repeated image ID in download input.");
      found.add(row.id);
      if (!policy.accepted.has(row.id)) {
        excluded++;
        return false;
      }
      retained.add(row.id);
      return true;
    });
    if (found.size !== policy.all.size || retained.size !== policy.accepted.size)
      throw Error("Current images differ from the observation; review again.");
    return { rows: output, images: retained.size, excluded };
  }
  globalThis.WAReview = { validate, apply };
})();
