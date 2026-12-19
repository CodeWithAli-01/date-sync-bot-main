export type CropPoint = { x: number; y: number };
export type PhotoSize = { width: number; height: number };
export type PhotoCrop = CropPoint & { zoom: number };

export const INITIAL_PHOTO_CROP: PhotoCrop = { x: 0, y: 0, zoom: 1 };
export const MAX_PHOTO_ZOOM = 4;

const clamp = (value: number, min: number, max: number) => Math.min(max, Math.max(min, value));

export function photoCropBounds(photo: PhotoSize, crop: PhotoCrop) {
  const scale = crop.zoom / Math.min(photo.width, photo.height);
  const width = photo.width * scale;
  const height = photo.height * scale;
  return {
    width,
    height,
    left: (1 - width) / 2 + crop.x,
    top: (1 - height) / 2 + crop.y,
  };
}

export function constrainPhotoCrop(photo: PhotoSize, crop: PhotoCrop): PhotoCrop {
  const zoom = clamp(crop.zoom, INITIAL_PHOTO_CROP.zoom, MAX_PHOTO_ZOOM);
  const { width, height } = photoCropBounds(photo, { ...crop, zoom });
  const limitX = Math.max(0, (width - 1) / 2);
  const limitY = Math.max(0, (height - 1) / 2);
  return {
    zoom,
    x: limitX ? clamp(crop.x, -limitX, limitX) : 0,
    y: limitY ? clamp(crop.y, -limitY, limitY) : 0,
  };
}

export function zoomPhotoCrop(
  photo: PhotoSize,
  crop: PhotoCrop,
  targetZoom: number,
  origin: CropPoint = INITIAL_PHOTO_CROP,
  destination: CropPoint = origin,
): PhotoCrop {
  const zoom = clamp(targetZoom, INITIAL_PHOTO_CROP.zoom, MAX_PHOTO_ZOOM);
  const ratio = zoom / crop.zoom;
  return constrainPhotoCrop(photo, {
    zoom,
    x: destination.x + (crop.x - origin.x) * ratio,
    y: destination.y + (crop.y - origin.y) * ratio,
  });
}
