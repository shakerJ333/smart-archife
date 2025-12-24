export enum FileType {
  WORD = 'WORD',
  EXCEL = 'EXCEL',
  PDF = 'PDF',
  OTHER = 'OTHER'
}

export interface ArchivedFile {
  id: string;
  name: string;
  description: string;
  category: string;
  type: FileType;
  uploadDate: string; // ISO Date string
  size?: string;
  tags: string[];
  fileUrl?: string; // In a real app, this is the cloud URL. Here it's a blob URL.
  contentSnippet?: string; // نص مستخرج من الملف للمساعدة في البحث الذكي
}

export interface SearchResult {
  fileId: string;
  relevance: number;
  reasoning: string;
}