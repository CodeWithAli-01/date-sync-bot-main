import { useEffect, useRef, useState, type KeyboardEvent, type PointerEvent } from "react";
import { Minus, Plus, RotateCcw } from "lucide-react";
import { Button } from "@/components/ui/button";
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog";
import {
  constrainPhotoCrop,
  INITIAL_PHOTO_CROP,
  MAX_PHOTO_ZOOM,
  photoCropBounds,
  zoomPhotoCrop,
  type CropPoint,
  type PhotoSize,
} from "@/lib/profile-photo-crop";

type Props = {
  source: string;
  onCancel: () => void;
  onSave: (photo: string) => void;
};

const midpoint = (a: CropPoint, b: CropPoint) => ({ x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 });
const distance = (a: CropPoint, b: CropPoint) => Math.hypot(a.x - b.x, a.y - b.y);

function cropPoint(x: number, y: number, frame: HTMLElement): CropPoint {
  const rect = frame.getBoundingClientRect();
  return { x: (x - rect.left) / rect.width - 0.5, y: (y - rect.top) / rect.height - 0.5 };
}

export function ProfilePhotoCropDialog({ source, onCancel, onSave }: Props) {
  const frameRef = useRef<HTMLDivElement>(null);
  const imageRef = useRef<HTMLImageElement>(null);
  const pointers = useRef(new Map<number, CropPoint>());
  const [photo, setPhoto] = useState<PhotoSize | null>(null);
  const [crop, setCrop] = useState(INITIAL_PHOTO_CROP);
  const [dragging, setDragging] = useState(false);
  const [error, setError] = useState("");
  const bounds = photo ? photoCropBounds(photo, crop) : null;

  useEffect(() => {
    const frame = frameRef.current;
    if (!frame || !photo) return;
    const onWheel = (event: WheelEvent) => {
      event.preventDefault();
      if (pointers.current.size) return;
      const anchor = cropPoint(event.clientX, event.clientY, frame);
      const multiplier =
        event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? frame.clientHeight : 1;
      const factor = Math.exp((-event.deltaY * multiplier) / 450);
      setCrop((current) => zoomPhotoCrop(photo, current, current.zoom * factor, anchor));
    };
    frame.addEventListener("wheel", onWheel, { passive: false });
    return () => frame.removeEventListener("wheel", onWheel);
  }, [photo]);

  function startDrag(event: PointerEvent<HTMLDivElement>) {
    if (!photo || event.button !== 0 || pointers.current.size >= 2) return;
    event.currentTarget.setPointerCapture(event.pointerId);
    pointers.current.set(
      event.pointerId,
      cropPoint(event.clientX, event.clientY, event.currentTarget),
    );
    setDragging(true);
  }

  function moveDrag(event: PointerEvent<HTMLDivElement>) {
    const active = pointers.current;
    const previous = active.get(event.pointerId);
    if (!photo || !previous) return;
    const [first, second] = active.values();
    const next = cropPoint(event.clientX, event.clientY, event.currentTarget);
    active.set(event.pointerId, next);
    if (second) {
      const [newFirst, newSecond] = active.values();
      const previousDistance = distance(first, second);
      const ratio = previousDistance > 0 ? distance(newFirst, newSecond) / previousDistance : 1;
      const origin = midpoint(first, second);
      const destination = midpoint(newFirst, newSecond);
      setCrop((current) =>
        zoomPhotoCrop(photo, current, current.zoom * ratio, origin, destination),
      );
      return;
    }
    setCrop((current) =>
      constrainPhotoCrop(photo, {
        ...current,
        x: current.x + next.x - previous.x,
        y: current.y + next.y - previous.y,
      }),
    );
  }

  function finishDrag(event: PointerEvent<HTMLDivElement>) {
    pointers.current.delete(event.pointerId);
    if (!pointers.current.size) setDragging(false);
  }

  function adjustZoom(delta: number) {
    if (photo) setCrop((current) => zoomPhotoCrop(photo, current, current.zoom + delta));
  }

  function onCropKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    if (!photo) return;
    const step = event.shiftKey ? 0.08 : 0.02;
    switch (event.key) {
      case "ArrowLeft":
      case "ArrowRight":
      case "ArrowUp":
      case "ArrowDown": {
        event.preventDefault();
        const x = event.key === "ArrowLeft" ? -step : event.key === "ArrowRight" ? step : 0;
        const y = event.key === "ArrowUp" ? -step : event.key === "ArrowDown" ? step : 0;
        setCrop((current) =>
          constrainPhotoCrop(photo, { ...current, x: current.x + x, y: current.y + y }),
        );
        break;
      }
      case "+":
      case "=":
      case "-":
        event.preventDefault();
        adjustZoom(event.key === "-" ? -0.1 : 0.1);
        break;
    }
  }

  function save() {
    const image = imageRef.current;
    if (!image || !bounds) return;
    try {
      const size = 512;
      const canvas = document.createElement("canvas");
      canvas.width = size;
      canvas.height = size;
      const context = canvas.getContext("2d");
      if (!context) throw new Error("Canvas is unavailable.");
      context.fillStyle = "#fff";
      context.fillRect(0, 0, size, size);
      context.drawImage(
        image,
        bounds.left * size,
        bounds.top * size,
        bounds.width * size,
        bounds.height * size,
      );
      onSave(canvas.toDataURL("image/jpeg", 0.9));
    } catch {
      setError("Could not save the photo. Please try another image.");
    }
  }

  return (
    <Dialog
      open
      onOpenChange={(open) => {
        if (!open) onCancel();
      }}
    >
      <DialogContent
        className="max-h-[calc(100dvh_-_2rem)] w-[calc(100%_-_2rem)] max-w-md overflow-y-auto rounded-2xl border-border bg-card p-4 sm:p-6"
        onOpenAutoFocus={(event) => {
          event.preventDefault();
          frameRef.current?.focus();
        }}
      >
        <DialogHeader className="pr-5">
          <DialogTitle>Edit profile photo</DialogTitle>
          <DialogDescription>
            Drag to move. Use the wheel, pinch, or the zoom controls to adjust.
          </DialogDescription>
        </DialogHeader>

        <div
          ref={frameRef}
          role="region"
          aria-label="Photo crop preview"
          aria-describedby="profile-crop-keyboard"
          tabIndex={0}
          onPointerDown={startDrag}
          onPointerMove={moveDrag}
          onPointerUp={finishDrag}
          onPointerCancel={finishDrag}
          onLostPointerCapture={finishDrag}
          onKeyDown={onCropKeyDown}
          className={`relative mx-auto aspect-square w-full max-w-[min(20rem,49dvh)] touch-none select-none overflow-hidden rounded-xl bg-muted outline-none focus-visible:ring-2 focus-visible:ring-ring focus-visible:ring-offset-2 ${dragging ? "cursor-grabbing" : "cursor-grab"}`}
        >
          <img
            ref={imageRef}
            src={source}
            alt=""
            draggable={false}
            onLoad={(event) =>
              setPhoto({
                width: event.currentTarget.naturalWidth,
                height: event.currentTarget.naturalHeight,
              })
            }
            onError={() => setError("This photo could not be opened. Try a JPG, PNG or WebP file.")}
            className="pointer-events-none absolute max-w-none"
            style={
              bounds
                ? {
                    width: `${bounds.width * 100}%`,
                    height: `${bounds.height * 100}%`,
                    left: `${bounds.left * 100}%`,
                    top: `${bounds.top * 100}%`,
                  }
                : { visibility: "hidden" }
            }
          />
          <div className="pointer-events-none absolute inset-0 rounded-full border-2 border-white/90 shadow-[0_0_0_999px_rgba(0,0,0,0.44)]" />
        </div>
        <p id="profile-crop-keyboard" className="sr-only">
          Use the arrow keys to move the photo. Use plus and minus to zoom.
        </p>

        <div className="flex items-end gap-2">
          <Button
            type="button"
            variant="outline"
            size="icon"
            className="h-11 w-11 shrink-0"
            aria-label="Zoom out"
            disabled={!photo || crop.zoom <= 1}
            onClick={() => adjustZoom(-0.2)}
          >
            <Minus />
          </Button>
          <label className="grid min-w-0 flex-1 gap-1 pb-1 text-sm font-medium">
            <span className="flex items-center justify-between gap-2">
              Zoom{" "}
              <span className="text-xs tabular-nums text-muted-foreground">
                {Math.round(crop.zoom * 100)}%
              </span>
            </span>
            <input
              type="range"
              min={1}
              max={MAX_PHOTO_ZOOM}
              step="any"
              value={crop.zoom}
              aria-valuetext={`${Math.round(crop.zoom * 100)} percent`}
              disabled={!photo}
              onChange={(event) => {
                if (photo) setCrop(zoomPhotoCrop(photo, crop, Number(event.target.value)));
              }}
              className="h-5 w-full cursor-pointer accent-primary"
            />
          </label>
          <Button
            type="button"
            variant="outline"
            size="icon"
            className="h-11 w-11 shrink-0"
            aria-label="Zoom in"
            disabled={!photo || crop.zoom >= MAX_PHOTO_ZOOM}
            onClick={() => adjustZoom(0.2)}
          >
            <Plus />
          </Button>
        </div>
        {error && (
          <p role="alert" className="text-sm text-destructive">
            {error}
          </p>
        )}
        <div className="flex flex-wrap justify-between gap-2">
          <Button
            type="button"
            variant="ghost"
            className="min-h-11"
            disabled={!photo}
            onClick={() => setCrop(INITIAL_PHOTO_CROP)}
          >
            <RotateCcw /> Reset
          </Button>
          <div className="flex flex-wrap items-center gap-2">
            <Button type="button" variant="outline" className="min-h-11" onClick={onCancel}>
              Cancel
            </Button>
            <Button type="button" className="min-h-11" onClick={save} disabled={!photo}>
              Save photo
            </Button>
          </div>
        </div>
      </DialogContent>
    </Dialog>
  );
}
