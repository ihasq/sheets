export type FilePickerAcceptType = {
  description?: string;
  accept: Record<string, string[]>;
};

export type FilePickerOptions = {
  types?: FilePickerAcceptType[];
  excludeAcceptAllOption?: boolean;
  multiple?: boolean;
  suggestedName?: string;
};

export type FileSystemPermissionMode = "read" | "readwrite";

export type FileSystemPermissionDescriptor = {
  mode?: FileSystemPermissionMode;
};

export interface FileSystemWritableFileStream extends WritableStream {
  write(data: BlobPart | BufferSource): Promise<void>;
  close(): Promise<void>;
}

export interface FileSystemFileHandle {
  readonly kind: "file";
  readonly name: string;
  getFile(): Promise<File>;
  createWritable(): Promise<FileSystemWritableFileStream>;
  queryPermission?(descriptor?: FileSystemPermissionDescriptor): Promise<PermissionState>;
  requestPermission?(descriptor?: FileSystemPermissionDescriptor): Promise<PermissionState>;
}

export type FontData = {
  readonly family: string;
  readonly fullName: string;
  readonly postscriptName: string;
  readonly style: string;
  blob(): Promise<Blob>;
};

declare global {
  interface Window {
    showOpenFilePicker?: (options?: FilePickerOptions) => Promise<FileSystemFileHandle[]>;
    showSaveFilePicker?: (options?: FilePickerOptions) => Promise<FileSystemFileHandle>;
    queryLocalFonts?: () => Promise<FontData[]>;
  }
}
