import { FileSpreadsheet, FileText, Upload, X } from 'lucide-react';
import React, { useRef, useState } from 'react';

interface UploadSlotProps {
  title: string;
  subtitle: string;
  accept: string;
  formatLabel: string;
  multiple?: boolean;
  files: File[];
  onFilesChange: (files: File[]) => void;
  targetHint: string;
  optional?: boolean;
}

export const UploadSlot: React.FC<UploadSlotProps> = ({
  title,
  subtitle,
  accept,
  formatLabel,
  multiple = false,
  files,
  onFilesChange,
  targetHint,
  optional = false,
}) => {
  const inputRef = useRef<HTMLInputElement>(null);
  const [isDragging, setIsDragging] = useState(false);

  const handleIncoming = (incoming: FileList | null) => {
    if (!incoming || incoming.length === 0) return;
    const arr = Array.from(incoming);
    if (multiple) {
      const merged = [...files];
      for (const f of arr) {
        if (!merged.some((existing) => existing.name === f.name && existing.size === f.size)) {
          merged.push(f);
        }
      }
      onFilesChange(merged);
    } else {
      onFilesChange([arr[0]]);
    }
  };

  const removeFile = (index: number) => {
    const next = files.filter((_, i) => i !== index);
    onFilesChange(next);
  };

  const renderFileIcon = (fileName: string) => {
    const lower = fileName.toLowerCase();
    if (lower.endsWith('.pdf')) {
      return <FileText className="w-3.5 h-3.5 text-rose-600 shrink-0" aria-hidden="true" />;
    }
    if (lower.endsWith('.csv')) {
      return <FileText className="w-3.5 h-3.5 text-sky-700 shrink-0" aria-hidden="true" />;
    }
    return <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700 shrink-0" aria-hidden="true" />;
  };

  return (
    <div
      onDragOver={(e) => {
        e.preventDefault();
        setIsDragging(true);
      }}
      onDragLeave={() => setIsDragging(false)}
      onDrop={(e) => {
        e.preventDefault();
        setIsDragging(false);
        handleIncoming(e.dataTransfer.files);
      }}
      className={`flex flex-col justify-between bg-white border rounded-lg p-4 transition-colors ${
        isDragging
          ? 'border-teal-600 bg-teal-50/40'
          : files.length > 0
            ? 'border-slate-300'
            : 'border-slate-200 hover:border-slate-300'
      }`}
    >
      <div>
        <div className="flex items-start justify-between gap-3">
          <div className="min-w-0">
            <h3 className="text-sm font-semibold text-slate-900 truncate">{title}</h3>
            <p className="mt-1 text-xs text-slate-500 leading-relaxed">{subtitle}</p>
          </div>
          <button
            type="button"
            onClick={() => inputRef.current?.click()}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-slate-50 hover:bg-slate-100 border border-slate-200 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Upload className="w-3.5 h-3.5" aria-hidden="true" />
            <span>{files.length > 0 && multiple ? 'Add More' : files.length > 0 ? 'Replace' : 'Select File'}</span>
          </button>
          <input
            ref={inputRef}
            type="file"
            accept={accept}
            multiple={multiple}
            className="hidden"
            onChange={(e) => {
              handleIncoming(e.target.files);
              e.target.value = '';
            }}
          />
        </div>

        <div className="mt-3 text-xs text-slate-500 flex items-center gap-2">
          <span>{optional ? 'Optional template' : formatLabel}</span>
          <span aria-hidden="true">·</span>
          <span className="font-mono text-[11px] text-slate-600">{targetHint}</span>
        </div>
      </div>

      {files.length > 0 ? (
        <ul className="mt-3 pt-3 border-t border-slate-100 space-y-1.5">
          {files.map((file, idx) => (
            <li
              key={`${file.name}-${idx}`}
              className="flex items-center justify-between gap-2 text-xs text-slate-700 py-1 px-2 bg-slate-50 rounded"
            >
              <div className="flex items-center gap-2 min-w-0">
                {renderFileIcon(file.name)}
                <span className="truncate font-medium">{file.name}</span>
                <span className="text-slate-400 font-mono text-[11px] shrink-0">
                  {(file.size / 1024).toFixed(0)} KB
                </span>
              </div>
              <button
                type="button"
                onClick={() => removeFile(idx)}
                aria-label={`Remove ${file.name}`}
                className="p-0.5 text-slate-400 hover:text-slate-700 transition-colors cursor-pointer"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </li>
          ))}
        </ul>
      ) : (
        <div
          onClick={() => inputRef.current?.click()}
          className="mt-3 pt-3 border-t border-dashed border-slate-200 text-xs text-slate-400 cursor-pointer hover:text-slate-600 transition-colors"
        >
          Drop {formatLabel} file{multiple ? 's' : ''} here or click Select File
        </div>
      )}
    </div>
  );
};
