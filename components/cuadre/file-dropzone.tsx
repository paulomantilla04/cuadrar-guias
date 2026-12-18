"use client"

import * as React from "react"
import { RiUploadCloud2Line, RiLoader4Line } from "@remixicon/react"

import { cn } from "@/lib/utils"

export const DESGLOSE_ACCEPT = ".xls,.xlsx,.htm,.html"
export const SORTEO_ACCEPT = ".xlsx,.xlsm,.xls"

interface UseFileDropOptions {
  onFiles: (files: File[]) => void
  multiple?: boolean
  accept?: string
  disabled?: boolean
}

export function useFileDrop({
  onFiles,
  multiple = false,
  accept = DESGLOSE_ACCEPT,
  disabled = false,
}: UseFileDropOptions) {
  const [isDragging, setIsDragging] = React.useState(false)
  const depth = React.useRef(0)
  const inputRef = React.useRef<HTMLInputElement>(null)

  const hasFiles = (event: React.DragEvent) =>
    Array.from(event.dataTransfer?.types ?? []).includes("Files")

  const dropProps = {
    onDragEnter: (event: React.DragEvent) => {
      if (disabled || !hasFiles(event)) return
      event.preventDefault()
      event.stopPropagation()
      depth.current += 1
      setIsDragging(true)
    },
    onDragOver: (event: React.DragEvent) => {
      if (disabled || !hasFiles(event)) return
      event.preventDefault()
      event.stopPropagation()
      event.dataTransfer.dropEffect = "copy"
    },
    onDragLeave: (event: React.DragEvent) => {
      if (disabled || !hasFiles(event)) return
      event.stopPropagation()
      depth.current = Math.max(0, depth.current - 1)
      if (depth.current === 0) setIsDragging(false)
    },
    onDrop: (event: React.DragEvent) => {
      if (disabled) return
      event.preventDefault()
      event.stopPropagation()
      depth.current = 0
      setIsDragging(false)
      const files = Array.from(event.dataTransfer?.files ?? [])
      if (files.length === 0) return
      onFiles(multiple ? files : files.slice(0, 1))
    },
  }

  const openPicker = React.useCallback(() => {
    if (!disabled) inputRef.current?.click()
  }, [disabled])

  const input = (
    <input
      ref={inputRef}
      type="file"
      className="sr-only"
      tabIndex={-1}
      aria-hidden
      accept={accept}
      multiple={multiple}
      onChange={(event) => {
        const files = Array.from(event.target.files ?? [])
        event.target.value = ""
        if (files.length > 0) onFiles(files)
      }}
    />
  )

  return { isDragging, dropProps, openPicker, input }
}

interface FileDropzoneProps {
  onFiles: (files: File[]) => void
  multiple?: boolean
  accept?: string
  disabled?: boolean
  busy?: boolean
  variant?: "hero" | "strip" | "panel"
  title: React.ReactNode
  hint?: React.ReactNode
  className?: string
}

export function FileDropzone({
  onFiles,
  multiple,
  accept,
  disabled,
  busy,
  variant = "panel",
  title,
  hint,
  className,
}: FileDropzoneProps) {
  const { isDragging, dropProps, openPicker, input } = useFileDrop({
    onFiles,
    multiple,
    accept,
    disabled: disabled || busy,
  })

  const Icon = busy ? RiLoader4Line : RiUploadCloud2Line

  return (
    <div
      {...dropProps}
      role="button"
      tabIndex={disabled ? -1 : 0}
      aria-disabled={disabled || busy}
      onClick={openPicker}
      onKeyDown={(event) => {
        if (event.key === "Enter" || event.key === " ") {
          event.preventDefault()
          openPicker()
        }
      }}
      data-dragging={isDragging || undefined}
      className={cn(
        "group/dropzone relative flex cursor-pointer border border-dashed border-border bg-card text-card-foreground transition-colors outline-none select-none",
        "hover:border-foreground/30 hover:bg-muted/40 focus-visible:border-ring focus-visible:ring-2 focus-visible:ring-ring/30",
        "data-dragging:border-foreground data-dragging:bg-muted/60",
        "aria-disabled:pointer-events-none aria-disabled:opacity-60",
        variant === "hero" &&
          "flex-col items-center justify-center gap-4 px-8 py-16 text-center",
        variant === "panel" &&
          "flex-col items-center justify-center gap-3 px-6 py-10 text-center",
        variant === "strip" && "items-center gap-3 px-4 py-3",
        className
      )}
    >
      {input}
      <span
        className={cn(
          "flex shrink-0 items-center justify-center border border-border bg-background text-muted-foreground transition-colors group-data-dragging/dropzone:text-foreground",
          variant === "hero" ? "size-12" : variant === "panel" ? "size-10" : "size-8"
        )}
      >
        <Icon
          className={cn(
            variant === "strip" ? "size-4" : "size-5",
            busy && "animate-spin"
          )}
        />
      </span>
      <span
        className={cn(
          "flex min-w-0 flex-col gap-1",
          variant === "strip" && "flex-1"
        )}
      >
        <span
          className={cn(
            "font-medium text-foreground",
            variant === "hero" ? "text-base" : "text-sm"
          )}
        >
          {isDragging ? "Suelta para cargar" : title}
        </span>
        {hint ? (
          <span className="text-xs text-muted-foreground">{hint}</span>
        ) : null}
      </span>
    </div>
  )
}
