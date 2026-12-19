import assert from "node:assert/strict";
import test from "node:test";
import {
  constrainPhotoCrop,
  INITIAL_PHOTO_CROP,
  MAX_PHOTO_ZOOM,
  photoCropBounds,
  zoomPhotoCrop,
} from "./profile-photo-crop.ts";

test("portrait and landscape photos cover the crop and can move along their long edge", () => {
  const portrait = { width: 1000, height: 2000 };
  const landscape = { width: 2000, height: 1000 };
  assert.deepEqual(photoCropBounds(portrait, INITIAL_PHOTO_CROP), {
    width: 1,
    height: 2,
    left: 0,
    top: -0.5,
  });
  assert.deepEqual(constrainPhotoCrop(portrait, { zoom: 1, x: 2, y: -2 }), {
    zoom: 1,
    x: 0,
    y: -0.5,
  });
  assert.deepEqual(constrainPhotoCrop(landscape, { zoom: 1, x: 2, y: -2 }), {
    zoom: 1,
    x: 0.5,
    y: 0,
  });
});

test("zoom keeps the point under the pointer or between the fingers anchored", () => {
  const photo = { width: 1000, height: 1000 };
  const starting = { zoom: 2, x: 0.25, y: -0.25 };
  const origin = { x: -0.25, y: 0.125 };
  const destination = { x: -0.125, y: 0.25 };
  const cropped = zoomPhotoCrop(photo, starting, 3, origin, destination);
  assert.deepEqual(cropped, { zoom: 3, x: 0.625, y: -0.3125 });
  const before = photoCropBounds(photo, starting);
  const after = photoCropBounds(photo, cropped);
  assert.equal(
    (origin.x + 0.5 - before.left) / before.width,
    (destination.x + 0.5 - after.left) / after.width,
  );
  assert.equal(
    (origin.y + 0.5 - before.top) / before.height,
    (destination.y + 0.5 - after.top) / after.height,
  );
});

test("zoom limits and pan bounds keep every edge of the saved crop covered", () => {
  const photo = { width: 1400, height: 1000 };
  const moved = constrainPhotoCrop(photo, { x: -10, y: 10, zoom: 8 });
  assert.equal(moved.zoom, MAX_PHOTO_ZOOM);
  const bounds = photoCropBounds(photo, moved);
  assert.ok(bounds.left <= 0 && bounds.left + bounds.width >= 1);
  assert.ok(bounds.top <= 0 && bounds.top + bounds.height >= 1);
  assert.equal(zoomPhotoCrop(photo, moved, 0.5).zoom, 1);
});
