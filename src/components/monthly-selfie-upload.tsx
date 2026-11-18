import { useRef } from "react";
import { Image, Trash2 } from "lucide-react";
import { UploadCard, EmptyHint, FilePill } from "@/components/report-upload-card";
import { Button } from "@/components/ui/button";

export function MonthlySelfieUpload({
  files,
  onChange,
}: {
  files: File[];
  onChange: (files: File[]) => void;
}) {
  const input = useRef<HTMLInputElement>(null);
  return (
    <UploadCard
      step={3}
      title="WhatsApp Selfie Exports (optional)"
      subtitle="Upload each employee's full-month .xlsx export. Include their ID in the filename, e.g. [1031 - Name]. All uploaded image messages are counted by employee ID."
      icon={<Image className="h-5 w-5" />}
      accept=".xlsx"
      multiple
      ready={files.length > 0}
      onClick={() => input.current?.click()}
    >
      <input
        ref={input}
        type="file"
        multiple
        accept=".xlsx"
        aria-label="WhatsApp selfie export files"
        className="hidden"
        onChange={(event) => {
          const selected = Array.from(event.target.files ?? []);
          if (selected.length) onChange(selected);
          event.target.value = "";
        }}
      />
      {files.length ? (
        <div className="w-full min-w-0 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <span className="text-sm text-muted-foreground">
              {files.length} selfie file(s) selected
            </span>
            <Button variant="ghost" size="sm" onClick={() => onChange([])}>
              <Trash2 className="mr-1.5 h-4 w-4" />
              Clear files
            </Button>
          </div>
          <div className="max-h-52 space-y-2 overflow-y-auto">
            {files.map((file, index) => (
              <FilePill
                key={`${file.name}-${index}`}
                name={file.name}
                color="primary"
                onRemove={() => onChange(files.filter((_, i) => i !== index))}
              />
            ))}
          </div>
        </div>
      ) : (
        <EmptyHint icon={<Image className="h-5 w-5" />} label="Choose monthly selfie export(s)" />
      )}
    </UploadCard>
  );
}
