import React, { useState, useEffect, useMemo, useRef } from 'react';
import { Plus, Search, Archive, FileSpreadsheet, FileText, Settings, Loader2, Sparkles, Database, File, Download, Upload, AlertCircle, Filter, ArrowUpDown, ChevronDown, X, Quote } from 'lucide-react';
import { ArchivedFile, FileType } from './types';
import { FileCard } from './components/FileCard';
import { Modal } from './components/Modal';
import { generateSmartTags, smartSearch } from './services/geminiService';
import * as XLSX from 'xlsx';
import mammoth from 'mammoth';
import * as pdfjsLib from 'pdfjs-dist';
import Tesseract from 'tesseract.js';

// Fix for ESM import of pdfjs-dist where exports might be on default property
const pdfjs = (pdfjsLib as any).default ?? pdfjsLib;

// Configure PDF.js worker
if (pdfjs.GlobalWorkerOptions) {
  pdfjs.GlobalWorkerOptions.workerSrc = `https://esm.sh/pdfjs-dist@3.11.174/build/pdf.worker.min.js`;
}

// Mock Initial Data (Used only if storage is empty)
const INITIAL_DATA: ArchivedFile[] = [
  {
    id: '1',
    name: 'كشف رواتب يناير 2024.xlsx',
    description: 'جدول رواتب الموظفين للشهر الأول شامل الخصومات والعلاوات.',
    type: FileType.EXCEL,
    category: 'مالية',
    uploadDate: new Date('2024-01-25').toISOString(),
    size: '45 KB',
    tags: ['رواتب', 'مالية', 'يناير'],
    contentSnippet: 'الموظف: أحمد محمد - الراتب الأساسي: 5000 - الحوافز: 500 | الموظف: سارة علي - الراتب الأساسي: 6000 - الحوافز: 700'
  },
  {
    id: '2',
    name: 'محضر اجتماع مجلس الإدارة.docx',
    description: 'تفاصيل الاجتماع الربع سنوي ومناقشة الخطة الاستراتيجية.',
    type: FileType.WORD,
    category: 'إدارية',
    uploadDate: new Date('2024-02-10').toISOString(),
    size: '120 KB',
    tags: ['إدارة', 'اجتماعات', '2024'],
    contentSnippet: 'تم الاتفاق على فتح فرع جديد في الرياض. تمت مناقشة ميزانية التسويق وتقليل النفقات الإدارية بنسبة 10%.'
  },
  {
    id: '3',
    name: 'ميزانية المشروع الجديد.xlsx',
    description: 'توقعات التكاليف والإيرادات لمشروع توسعة الفرع.',
    type: FileType.EXCEL,
    category: 'مشاريع',
    uploadDate: new Date('2024-03-05').toISOString(),
    size: '2.5 MB',
    tags: ['مشاريع', 'ميزانية', 'تطوير'],
    contentSnippet: 'تكاليف الإنشاء: 1,000,000 ريال. تكاليف التجهيز: 500,000 ريال. العائد المتوقع للسنة الأولى: 15%.'
  },
  {
    id: '4',
    name: 'التقرير السنوي 2023.pdf',
    description: 'نسخة نهائية من التقرير السنوي للشركة للمراجعة والطباعة.',
    type: FileType.PDF,
    category: 'تقارير',
    uploadDate: new Date('2024-01-15').toISOString(),
    size: '5.2 MB',
    tags: ['تقارير', 'سنوي', '2023'],
    contentSnippet: 'حققنا نمواً بنسبة 20% مقارنة بالعام الماضي. أبرز الإنجازات: الاستحواذ على شركة تقنية ناشئة، إطلاق التطبيق الجديد.'
  },
];

const STORAGE_KEY = 'smart_archive_files_v1';

const CATEGORIES = ['عام', 'مالية', 'إدارية', 'تقارير', 'مشاريع', 'شخصي', 'قانوني'];

// Helper to parse size string to number for sorting (e.g. "45 KB" -> 45)
const parseSize = (sizeStr?: string): number => {
    if (!sizeStr) return 0;
    const num = parseFloat(sizeStr.split(' ')[0]);
    if (sizeStr.toLowerCase().includes('mb')) return num * 1024;
    return num;
};

// Helper to convert file to base64
const fileToBase64 = (file: File): Promise<string> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.readAsDataURL(file);
    reader.onload = () => resolve(reader.result as string);
    reader.onerror = error => reject(error);
  });
};

// Helper to extract text from file
const extractFileContent = async (file: File): Promise<string> => {
    try {
        const arrayBuffer = await file.arrayBuffer();
        const lowerName = file.name.toLowerCase();

        if (lowerName.endsWith('.docx') || lowerName.endsWith('.doc')) {
            const result = await mammoth.extractRawText({ arrayBuffer });
            return result.value.substring(0, 3000); // Limit to 3000 chars
        } else if (lowerName.endsWith('.xlsx') || lowerName.endsWith('.xls')) {
            const workbook = XLSX.read(arrayBuffer, { type: 'array' });
            let text = '';
            workbook.SheetNames.forEach(sheetName => {
                const worksheet = workbook.Sheets[sheetName];
                text += XLSX.utils.sheet_to_txt(worksheet) + '\n';
            });
            return text.substring(0, 3000);
        } else if (lowerName.endsWith('.pdf')) {
            const loadingTask = pdfjs.getDocument({ data: arrayBuffer });
            const pdf = await loadingTask.promise;
            let text = '';
            const maxPages = Math.min(pdf.numPages, 3); // Check first 3 pages
            let isScanned = true;

            for (let i = 1; i <= maxPages; i++) {
                const page = await pdf.getPage(i);
                const content = await page.getTextContent();
                
                // Enhanced PDF Text Extraction: Basic layout awareness
                // Sort items by Y (desc) then X (asc)
                const items = content.items as any[];
                items.sort((a, b) => {
                    if (Math.abs(a.transform[5] - b.transform[5]) > 5) {
                        return b.transform[5] - a.transform[5]; // Top to bottom
                    }
                    return a.transform[4] - b.transform[4]; // Left to right
                });

                let lastY = -1;
                let pageText = '';
                for (const item of items) {
                    if (lastY !== -1 && Math.abs(item.transform[5] - lastY) > 5) {
                        pageText += '\n';
                    } else if (pageText.length > 0 && !pageText.endsWith(' ') && !pageText.endsWith('\n')) {
                        pageText += ' ';
                    }
                    pageText += item.str;
                    lastY = item.transform[5];
                }

                if (pageText.trim().length > 50) {
                    isScanned = false; // Found sufficient text layer
                }
                text += pageText + '\n\n';
            }

            // OCR Fallback for Scanned PDFs
            if (isScanned && text.trim().length < 50) {
                console.log("PDF appears to be scanned. Attempting OCR...");
                try {
                     // Render first page to canvas for OCR
                     const page = await pdf.getPage(1);
                     const viewport = page.getViewport({ scale: 1.5 });
                     const canvas = document.createElement('canvas');
                     const ctx = canvas.getContext('2d');
                     if (ctx) {
                        canvas.height = viewport.height;
                        canvas.width = viewport.width;
                        await page.render({ canvasContext: ctx, viewport }).promise;
                        
                        // Perform OCR
                        const { data: { text: ocrText } } = await Tesseract.recognize(
                            canvas.toDataURL('image/png'),
                            'ara+eng', // Arabic and English
                            { logger: m => console.debug(m) }
                        );
                        text = "(OCR) " + ocrText;
                     }
                } catch (ocrErr) {
                    console.error("OCR Failed", ocrErr);
                    text = "تعذر استخراج النص من الصورة (OCR failed).";
                }
            }

            return text.substring(0, 3000);
        }
        return '';
    } catch (e) {
        console.error("Text extraction failed", e);
        return '';
    }
};

// --- PREVIEWER COMPONENT ---
const FilePreviewer: React.FC<{ file: ArchivedFile }> = ({ file }) => {
  const [content, setContent] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [showSnippet, setShowSnippet] = useState(false);

  useEffect(() => {
    const loadContent = async () => {
      if (!file.fileUrl) {
        setError("لا يوجد ملف للعرض (عنوان URL مفقود).");
        return;
      }

      // If it's PDF, we rely on iframe for visual, but we show snippet if available
      if (file.type === FileType.PDF) {
          if (file.contentSnippet) setShowSnippet(true);
          return;
      }

      setLoading(true);
      setError(null);
      setContent(null);

      try {
        const response = await fetch(file.fileUrl);
        const arrayBuffer = await response.arrayBuffer();

        if (file.type === FileType.EXCEL) {
          const workbook = XLSX.read(arrayBuffer, { type: 'array' });
          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];
          const html = XLSX.utils.sheet_to_html(worksheet);
          setContent(html);
        } else if (file.type === FileType.WORD) {
          // Use Mammoth with options for better formatting
          const result = await mammoth.convertToHtml({ arrayBuffer: arrayBuffer }, {
              includeDefaultStyleMap: true, // Attempt to map Word styles to standard HTML
          });
          setContent(result.value);
        } else {
          setError("نوع الملف غير مدعوم للمعاينة المباشرة.");
        }
      } catch (err) {
        console.error("Preview Error", err);
        setError("حدث خطأ أثناء محاولة قراءة محتوى الملف. قد يكون الملف تالفاً أو محمياً.");
      } finally {
        setLoading(false);
      }
    };

    loadContent();
  }, [file]);

  return (
    <div className="flex-1 flex flex-col h-full gap-4">
      {/* Snippet Section (Top) */}
      {file.contentSnippet && (
         <div className="bg-blue-50 border border-blue-100 rounded-lg p-4 flex-shrink-0">
             <h4 className="text-sm font-bold text-blue-800 flex items-center gap-2 mb-2">
                 <Quote size={16} />
                 مقتطف من المحتوى (نص مستخرج)
             </h4>
             <p className="text-xs text-slate-600 leading-relaxed font-mono line-clamp-4 hover:line-clamp-none transition-all whitespace-pre-line">
                 {file.contentSnippet}
             </p>
         </div>
      )}

      {/* Main Preview */}
      <div className="flex-1 bg-white rounded-lg border border-slate-200 overflow-hidden flex flex-col relative min-h-0">
        {loading && (
            <div className="absolute inset-0 flex flex-col items-center justify-center bg-white/80 z-10">
            <Loader2 className="animate-spin text-blue-600 mb-2" size={32} />
            <p className="text-sm text-slate-500">جاري معالجة الملف للعرض...</p>
            </div>
        )}

        {!loading && error && (
            <div className="flex flex-col items-center justify-center flex-1 p-8 text-center">
            <div className="bg-red-50 p-4 rounded-full mb-3 text-red-500">
                <AlertCircle size={32} />
            </div>
            <h3 className="text-lg font-bold text-slate-800 mb-1">تعذر العرض</h3>
            <p className="text-slate-500 mb-6 max-w-sm">{error}</p>
            <button 
                onClick={() => {
                    if (file.fileUrl) {
                    const link = document.createElement('a');
                    link.href = file.fileUrl;
                    link.download = file.name;
                    document.body.appendChild(link);
                    link.click();
                    document.body.removeChild(link);
                    }
                }}
                className="bg-slate-800 hover:bg-slate-900 text-white px-5 py-2.5 rounded-lg font-medium flex items-center gap-2 transition-colors"
                >
                <Download size={18} />
                تحميل الملف بدلاً من ذلك
                </button>
            </div>
        )}

        {/* PDF Iframe */}
        {!loading && !error && file.type === FileType.PDF && file.fileUrl && (
            <iframe 
                src={file.fileUrl} 
                className="w-full h-full" 
                title="PDF Preview"
            />
        )}

        {/* HTML Content (Word/Excel) */}
        {!loading && !error && content && (
            <div className="flex-1 overflow-auto p-8 bg-white">
            <div 
                className="preview-content prose max-w-none prose-slate prose-headings:font-bold prose-a:text-blue-600"
                dangerouslySetInnerHTML={{ __html: content }} 
            />
            </div>
        )}

        {!loading && !error && !content && file.type !== FileType.PDF && (
            <div className="flex flex-col items-center justify-center flex-1 text-slate-400">
                <p>المعاينة غير متاحة</p>
            </div>
        )}
      </div>
    </div>
  );
};

const App: React.FC = () => {
  // State initialization from LocalStorage
  const [files, setFiles] = useState<ArchivedFile[]>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      return saved ? JSON.parse(saved) : INITIAL_DATA;
    } catch (e) {
      console.error("Error loading files from storage", e);
      return INITIAL_DATA;
    }
  });

  // Filter States
  const [searchQuery, setSearchQuery] = useState('');
  const [activeTab, setActiveTab] = useState<'all' | 'word' | 'excel' | 'pdf'>('all');
  const [showFilters, setShowFilters] = useState(false);
  const [filterCategory, setFilterCategory] = useState('all');
  const [sortBy, setSortBy] = useState('date-desc');
  const [filteredIds, setFilteredIds] = useState<string[] | null>(null);

  // UI States
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [isSearching, setIsSearching] = useState(false);
  
  // Import State
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [isImporting, setIsImporting] = useState(false);

  // Preview State
  const [previewFile, setPreviewFile] = useState<ArchivedFile | null>(null);

  // Form State (New & Edit)
  const [editingFile, setEditingFile] = useState<ArchivedFile | null>(null);
  const [fileName, setFileName] = useState('');
  const [newFile, setNewFile] = useState<File | null>(null);
  const [fileDesc, setFileDesc] = useState('');
  const [fileCategory, setFileCategory] = useState('عام');
  const [isProcessing, setIsProcessing] = useState(false);

  // Effect to save to LocalStorage whenever files change
  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(files));
    } catch (e) {
      console.error("Storage full or error", e);
      // Optional: alert user only once per session or handle gracefully
    }
  }, [files]);
  
  // Handlers
  const handleSaveFile = async (e: React.FormEvent) => {
    e.preventDefault();

    if (editingFile) {
      // Edit Mode
      setFiles(prev => prev.map(f => f.id === editingFile.id ? {
        ...f,
        name: fileName,
        description: fileDesc,
        category: fileCategory,
      } : f));
      resetForm();
    } else {
      // Create Mode
      if (!newFile) return;
      setIsProcessing(true);

      let type = FileType.OTHER;
      const name = newFile.name.toLowerCase();
      if (name.endsWith('.xlsx') || name.endsWith('.xls') || name.endsWith('.csv')) {
        type = FileType.EXCEL;
      } else if (name.endsWith('.doc') || name.endsWith('.docx')) {
        type = FileType.WORD;
      } else if (name.endsWith('.pdf')) {
        type = FileType.PDF;
      }
      
      // Extract Text for Search & Snippet (if size < 5MB)
      let extractedText = '';
      if (newFile.size < 5 * 1024 * 1024) {
          extractedText = await extractFileContent(newFile);
      } else {
          extractedText = "الملف كبير جداً لاستخراج النص.";
      }

      // AI Auto Tagging
      let tags: string[] = [];
      if (process.env.API_KEY) {
        tags = await generateSmartTags(newFile.name, fileDesc);
      } else {
        tags = ['جديد'];
      }

      // Convert file to Base64 for persistent storage
      let fileUrl = '';
      try {
        if (newFile.size < 5 * 1024 * 1024) { // Limit to 5MB for better experience
           fileUrl = await fileToBase64(newFile);
        } else {
           alert("الملف كبير جداً ليتم تخزينه في قاعدة البيانات المحلية بالكامل. سيتم حفظ بياناته الوصفية فقط.");
        }
      } catch (err) {
        console.error("Error converting file", err);
      }

      const newArchivedFile: ArchivedFile = {
        id: Date.now().toString(),
        name: newFile.name,
        description: fileDesc,
        category: fileCategory,
        type: type,
        uploadDate: new Date().toISOString(),
        size: `${(newFile.size / 1024).toFixed(1)} KB`,
        tags: tags,
        fileUrl: fileUrl,
        contentSnippet: extractedText 
      };

      setFiles(prev => [newArchivedFile, ...prev]);
      setIsProcessing(false);
      resetForm();
    }
  };

  const handleBulkImportClick = () => {
    fileInputRef.current?.click();
  };

  const handleBulkImportChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedFiles = e.target.files;
    if (!selectedFiles || selectedFiles.length === 0) return;

    setIsImporting(true);
    const newFiles: ArchivedFile[] = [];

    try {
      for (let i = 0; i < selectedFiles.length; i++) {
        const file = selectedFiles[i];
        
        // Determine type
        let type = FileType.OTHER;
        const lowerName = file.name.toLowerCase();
        if (lowerName.endsWith('.xlsx') || lowerName.endsWith('.xls') || lowerName.endsWith('.csv')) type = FileType.EXCEL;
        else if (lowerName.endsWith('.doc') || lowerName.endsWith('.docx')) type = FileType.WORD;
        else if (lowerName.endsWith('.pdf')) type = FileType.PDF;
        
        let extractedText = '';
        let fileUrl = '';
        if (file.size < 5 * 1024 * 1024) { 
          try {
            fileUrl = await fileToBase64(file);
            extractedText = await extractFileContent(file);
          } catch (err) {
            console.error(`Failed to convert ${file.name}`);
          }
        } else {
           extractedText = "الملف كبير جداً لاستخراج النص.";
        }

        newFiles.push({
          id: Date.now().toString() + i, // Ensure unique ID
          name: file.name,
          description: 'تم استيراده تلقائياً',
          category: 'عام',
          type: type,
          uploadDate: new Date().toISOString(),
          size: `${(file.size / 1024).toFixed(1)} KB`,
          tags: ['استيراد'],
          fileUrl: fileUrl,
          contentSnippet: extractedText
        });
      }

      setFiles(prev => [...newFiles, ...prev]);
    } catch (error) {
      console.error("Bulk import error", error);
      alert("حدث خطأ أثناء استيراد الملفات");
    } finally {
      setIsImporting(false);
      if (fileInputRef.current) fileInputRef.current.value = ''; // Reset input
    }
  };

  const handleEdit = (file: ArchivedFile) => {
    setEditingFile(file);
    setFileName(file.name);
    setFileDesc(file.description);
    setFileCategory(file.category || 'عام');
    setNewFile(null);
    setIsModalOpen(true);
  };

  const handlePreview = (file: ArchivedFile) => {
    setPreviewFile(file);
  };

  const resetForm = () => {
    setIsModalOpen(false);
    setEditingFile(null);
    setFileName('');
    setFileDesc('');
    setFileCategory('عام');
    setNewFile(null);
    setIsProcessing(false);
  };

  const handleDelete = (id: string) => {
      setFiles(prev => prev.filter(f => f.id !== id));
  };

  const handleSmartSearch = async () => {
    if (!searchQuery.trim()) {
      setFilteredIds(null);
      return;
    }

    if (!process.env.API_KEY) {
      setFilteredIds(null);
      return;
    }

    setIsSearching(true);
    const ids = await smartSearch(searchQuery, files);
    setFilteredIds(ids.length > 0 ? ids : []);
    setIsSearching(false);
  };

  // Derived State for Rendering
  const displayedFiles = useMemo(() => {
    let result = files;

    // Filter by Type
    if (activeTab === 'word') result = result.filter(f => f.type === FileType.WORD);
    if (activeTab === 'excel') result = result.filter(f => f.type === FileType.EXCEL);
    if (activeTab === 'pdf') result = result.filter(f => f.type === FileType.PDF);

    // Filter by Category
    if (filterCategory !== 'all') {
      result = result.filter(f => f.category === filterCategory);
    }

    // Search Logic
    if (searchQuery) {
      if (filteredIds !== null) {
        if (filteredIds.length === 0) {
            // No smart search results, return empty
            result = [];
        } else {
             result = result.filter(f => filteredIds.includes(f.id));
        }
      } else {
        const lowerQ = searchQuery.toLowerCase();
        result = result.filter(f => 
          f.name.toLowerCase().includes(lowerQ) || 
          f.description.toLowerCase().includes(lowerQ) ||
          f.tags.some(t => t.includes(lowerQ))
        );
      }
    } else {
        if (filteredIds !== null) setFilteredIds(null);
    }

    // Sorting Logic
    result = [...result].sort((a, b) => {
        switch(sortBy) {
            case 'date-desc': 
                return new Date(b.uploadDate).getTime() - new Date(a.uploadDate).getTime();
            case 'date-asc': 
                return new Date(a.uploadDate).getTime() - new Date(b.uploadDate).getTime();
            case 'name-asc': 
                return a.name.localeCompare(b.name, 'ar');
            case 'size-desc': 
                return parseSize(b.size) - parseSize(a.size);
            default: return 0;
        }
    });

    return result;
  }, [files, activeTab, searchQuery, filteredIds, filterCategory, sortBy]);

  useEffect(() => {
    if (searchQuery === '') setFilteredIds(null);
  }, [searchQuery]);


  return (
    <div className="min-h-screen flex flex-col md:flex-row bg-slate-50 font-sans">
      
      {/* Sidebar */}
      <aside className="w-full md:w-64 bg-white border-l border-slate-200 flex-shrink-0">
        <div className="p-6 border-b border-slate-100 flex items-center gap-3">
          <div className="bg-blue-600 p-2 rounded-lg text-white">
            <Archive size={24} />
          </div>
          <h1 className="text-xl font-bold text-slate-800">أرشيفي الذكي</h1>
        </div>

        <nav className="p-4 space-y-2">
          <button 
            onClick={() => setActiveTab('all')}
            className={`w-full flex items-center gap-3 px-4 py-3 rounded-lg text-sm font-medium transition-colors ${activeTab === 'all' ? 'bg-blue-50 text-blue-700' : 'text-slate-600 hover:bg-slate-50'}`}
          >
            <Archive size={18} />
            مكتبة الملفات
          </button>
          <button 
            onClick={() => setActiveTab('word')}
            className={`w-full flex items-center gap-3 px-4 py-3 rounded-lg text-sm font-medium transition-colors ${activeTab === 'word' ? 'bg-blue-50 text-blue-700' : 'text-slate-600 hover:bg-slate-50'}`}
          >
            <FileText size={18} />
            ملفات وورد
          </button>
          <button 
            onClick={() => setActiveTab('excel')}
            className={`w-full flex items-center gap-3 px-4 py-3 rounded-lg text-sm font-medium transition-colors ${activeTab === 'excel' ? 'bg-blue-50 text-blue-700' : 'text-slate-600 hover:bg-slate-50'}`}
          >
            <FileSpreadsheet size={18} />
            ملفات إكسل
          </button>
          <button 
            onClick={() => setActiveTab('pdf')}
            className={`w-full flex items-center gap-3 px-4 py-3 rounded-lg text-sm font-medium transition-colors ${activeTab === 'pdf' ? 'bg-blue-50 text-blue-700' : 'text-slate-600 hover:bg-slate-50'}`}
          >
            <FileText size={18} className="text-red-500" />
            ملفات PDF
          </button>
        </nav>

        <div className="mt-auto p-4 border-t border-slate-100">
           <div className="bg-emerald-50 p-3 rounded-lg text-xs text-emerald-600 flex gap-2 items-start border border-emerald-100">
              <Database size={14} className="mt-0.5 flex-shrink-0" />
              <p>مكتبة الملفات المحلية: يتم حفظ الملفات بشكل دائم على هذا الجهاز.</p>
           </div>
        </div>
      </aside>

      {/* Main Content */}
      <main className="flex-1 flex flex-col min-w-0">
        
        {/* Header */}
        <header className="bg-white border-b border-slate-200 sticky top-0 z-20 shadow-sm">
            <div className="px-6 py-4 flex flex-col md:flex-row gap-4 items-center justify-between">
                <div className="relative w-full md:max-w-md flex gap-2">
                    <div className="relative flex-1">
                        <input
                        type="text"
                        placeholder="بحث في الأرشيف..."
                        value={searchQuery}
                        onChange={(e) => setSearchQuery(e.target.value)}
                        onKeyDown={(e) => e.key === 'Enter' && handleSmartSearch()}
                        className="w-full pl-4 pr-10 py-2.5 rounded-lg border border-slate-300 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 outline-none transition-all"
                        />
                        <Search className="absolute left-3 top-3 text-slate-400" size={18} />
                         {/* AI Search Trigger */}
                        {searchQuery.length > 2 && (
                        <button 
                            onClick={handleSmartSearch}
                            disabled={isSearching}
                            className="absolute left-10 top-1.5 p-1.5 text-blue-600 hover:bg-blue-50 rounded-md transition-colors text-xs font-bold flex items-center gap-1"
                        >
                            {isSearching ? <Loader2 size={14} className="animate-spin" /> : <Sparkles size={14} />}
                            بحث ذكي
                        </button>
                        )}
                    </div>
                    <button 
                        onClick={() => setShowFilters(!showFilters)}
                        className={`p-2.5 rounded-lg border transition-colors flex items-center justify-center ${showFilters ? 'bg-blue-50 border-blue-200 text-blue-600' : 'bg-white border-slate-300 text-slate-600 hover:bg-slate-50'}`}
                        title="فلترة وترتيب"
                    >
                        <Filter size={20} />
                    </button>
                </div>

                <div className="flex gap-3 w-full md:w-auto">
                    {/* Hidden File Input */}
                    <input 
                    type="file" 
                    multiple 
                    ref={fileInputRef} 
                    onChange={handleBulkImportChange} 
                    className="hidden" 
                    accept=".xlsx,.xls,.doc,.docx,.pdf"
                    />

                    <button 
                    onClick={handleBulkImportClick}
                    disabled={isImporting}
                    className="flex-1 md:flex-none bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 px-4 py-2.5 rounded-lg font-medium flex items-center justify-center gap-2 transition-colors shadow-sm disabled:opacity-50"
                    >
                    {isImporting ? <Loader2 size={20} className="animate-spin" /> : <Upload size={20} />}
                    <span>استيراد ملفات</span>
                    </button>

                    <button 
                    onClick={() => { resetForm(); setIsModalOpen(true); }}
                    className="flex-1 md:flex-none bg-blue-600 hover:bg-blue-700 text-white px-5 py-2.5 rounded-lg font-medium flex items-center justify-center gap-2 transition-colors shadow-sm"
                    >
                    <Plus size={20} />
                    <span>إضافة ملف</span>
                    </button>
                </div>
            </div>

            {/* Advanced Filters Panel */}
            {showFilters && (
                <div className="px-6 pb-4 pt-0 border-t border-slate-100 bg-slate-50/50 flex flex-wrap gap-4 animate-in slide-in-from-top-2 duration-200">
                    <div className="flex flex-col gap-1 w-full sm:w-auto min-w-[150px]">
                        <label className="text-xs font-bold text-slate-500 uppercase">تصنيف الملف</label>
                        <div className="relative">
                            <select
                                value={filterCategory}
                                onChange={(e) => setFilterCategory(e.target.value)}
                                className="w-full appearance-none bg-white pl-4 pr-10 py-2 rounded-lg border border-slate-300 focus:border-blue-500 outline-none text-sm text-slate-700"
                            >
                                <option value="all">كل التصنيفات</option>
                                {CATEGORIES.map(cat => (
                                    <option key={cat} value={cat}>{cat}</option>
                                ))}
                            </select>
                            <ChevronDown size={14} className="absolute left-3 top-3 text-slate-400 pointer-events-none" />
                        </div>
                    </div>

                    <div className="flex flex-col gap-1 w-full sm:w-auto min-w-[180px]">
                        <label className="text-xs font-bold text-slate-500 uppercase">ترتيب حسب</label>
                        <div className="relative">
                             <select
                                value={sortBy}
                                onChange={(e) => setSortBy(e.target.value)}
                                className="w-full appearance-none bg-white pl-4 pr-10 py-2 rounded-lg border border-slate-300 focus:border-blue-500 outline-none text-sm text-slate-700"
                            >
                                <option value="date-desc">الأحدث أولاً</option>
                                <option value="date-asc">الأقدم أولاً</option>
                                <option value="name-asc">الأبجدية (أ-ي)</option>
                                <option value="size-desc">الحجم (الأكبر أولاً)</option>
                            </select>
                            <ArrowUpDown size={14} className="absolute left-3 top-3 text-slate-400 pointer-events-none" />
                        </div>
                    </div>
                    
                    {(filterCategory !== 'all' || sortBy !== 'date-desc') && (
                        <div className="flex items-end pb-1">
                             <button 
                                onClick={() => { setFilterCategory('all'); setSortBy('date-desc'); }}
                                className="text-sm text-red-500 hover:bg-red-50 px-3 py-1.5 rounded-md transition-colors flex items-center gap-1"
                             >
                                <X size={14} />
                                إعادة تعيين
                             </button>
                        </div>
                    )}
                </div>
            )}
        </header>

        {/* File Grid */}
        <div className="p-6 flex-1 overflow-y-auto bg-slate-50/50">
          <div className="max-w-7xl mx-auto">
            
            <div className="flex items-center justify-between mb-6">
               <h2 className="text-xl font-bold text-slate-800 flex items-center gap-2">
                 {activeTab === 'all' && 'مكتبة المستندات'}
                 {activeTab === 'word' && 'مستندات وورد'}
                 {activeTab === 'excel' && 'جداول إكسل'}
                 {activeTab === 'pdf' && 'ملفات PDF'}
                 <span className="text-sm font-normal text-slate-500 bg-white px-2 py-0.5 rounded-full border border-slate-200">{displayedFiles.length}</span>
               </h2>
               
               {filteredIds !== null && (
                 <button onClick={() => { setFilteredIds(null); setSearchQuery(''); }} className="text-sm text-red-500 hover:underline">
                    إلغاء البحث الذكي
                 </button>
               )}
            </div>

            {isSearching ? (
              <div className="flex flex-col items-center justify-center py-20 animate-in fade-in duration-300">
                <div className="relative mb-6">
                  <div className="w-20 h-20 border-4 border-blue-100 border-t-blue-600 rounded-full animate-spin"></div>
                  <div className="absolute inset-0 flex items-center justify-center">
                    <Sparkles className="text-blue-600 animate-pulse" size={24} />
                  </div>
                </div>
                <h3 className="text-xl font-bold text-slate-800 mb-2">جاري البحث الذكي...</h3>
                <p className="text-slate-500 text-center max-w-md">
                   يقوم الذكاء الاصطناعي الآن بتحليل محتوى ملفاتك، النصوص، والوسوم للعثور على أدق النتائج.
                </p>
              </div>
            ) : displayedFiles.length > 0 ? (
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-6">
                {displayedFiles.map(file => (
                  <FileCard 
                    key={file.id} 
                    file={file} 
                    onDelete={handleDelete}
                    onEdit={handleEdit}
                    onPreview={handlePreview}
                  />
                ))}
              </div>
            ) : (
              <div className="flex flex-col items-center justify-center py-20 text-slate-400">
                <div className="bg-slate-100 p-6 rounded-full mb-4">
                  <Search size={48} className="text-slate-300" />
                </div>
                <h3 className="text-lg font-medium text-slate-600 mb-2">
                   {searchQuery ? "لم يتم العثور على نتائج" : "المكتبة فارغة"}
                </h3>
                <p>
                  {searchQuery ? "حاول استخدام كلمات مفتاحية مختلفة، تعديل الفلاتر، أو البحث الذكي." : "قم بإضافة ملفات جديدة ليتم حفظها في مكتبة البرنامج."}
                </p>
              </div>
            )}
          </div>
        </div>
      </main>

      {/* Upload/Edit Modal */}
      <Modal 
        isOpen={isModalOpen} 
        onClose={resetForm}
        title={editingFile ? "تعديل بيانات الملف" : "أرشفة ملف جديد"}
      >
        <form onSubmit={handleSaveFile} className="space-y-4">
          
          {/* File Input - Only show if NEW */}
          {!editingFile && (
            <div>
              <label className="block text-sm font-medium text-slate-700 mb-1">ملف المستند</label>
              <div className="border-2 border-dashed border-slate-300 rounded-lg p-6 text-center hover:border-blue-500 transition-colors bg-slate-50">
                <input 
                  type="file" 
                  accept=".xlsx,.xls,.doc,.docx,.pdf"
                  onChange={(e) => setNewFile(e.target.files?.[0] || null)}
                  className="hidden" 
                  id="file-upload"
                />
                <label htmlFor="file-upload" className="cursor-pointer flex flex-col items-center">
                  {newFile ? (
                     <div className="flex items-center gap-2 text-blue-600 font-medium">
                       {newFile.name.endsWith('x') || newFile.name.endsWith('s') ? <FileSpreadsheet /> : <FileText />}
                       {newFile.name}
                     </div>
                  ) : (
                    <>
                      <div className="p-3 bg-blue-100 text-blue-600 rounded-full mb-3">
                        <Plus size={24} />
                      </div>
                      <span className="text-slate-600">اضغط لاختيار ملف (Word, Excel, PDF)</span>
                      <span className="text-xs text-slate-400 mt-1">يتم الحفظ محلياً (الحد الأقصى 2 ميجابايت)</span>
                    </>
                  )}
                </label>
              </div>
            </div>
          )}

          {/* Name Input - Only for Edit Mode */}
          {editingFile && (
            <div>
              <label className="block text-sm font-medium text-slate-700 mb-1">اسم الملف</label>
              <input 
                type="text"
                required
                value={fileName}
                onChange={(e) => setFileName(e.target.value)}
                className="w-full px-3 py-2 rounded-lg border border-slate-300 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 outline-none text-left"
                dir="ltr"
              />
            </div>
          )}
          
          {/* Category Select */}
          <div>
            <label className="block text-sm font-medium text-slate-700 mb-1">التصنيف</label>
            <select
              value={fileCategory}
              onChange={(e) => setFileCategory(e.target.value)}
              className="w-full px-3 py-2 rounded-lg border border-slate-300 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 outline-none bg-white"
            >
              {CATEGORIES.map(cat => (
                <option key={cat} value={cat}>{cat}</option>
              ))}
            </select>
          </div>

          {/* Description Input */}
          <div>
            <label className="block text-sm font-medium text-slate-700 mb-1">وصف الملف</label>
            <textarea 
              required
              rows={3}
              value={fileDesc}
              onChange={(e) => setFileDesc(e.target.value)}
              placeholder="اكتب وصفاً مختصراً لمحتوى الملف..."
              className="w-full px-3 py-2 rounded-lg border border-slate-300 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 outline-none"
            />
          </div>

          <div className="pt-2">
            <button 
              type="submit" 
              disabled={(!newFile && !editingFile) || isProcessing}
              className="w-full bg-blue-600 hover:bg-blue-700 disabled:bg-blue-400 text-white py-2.5 rounded-lg font-bold flex items-center justify-center gap-2 transition-colors"
            >
              {isProcessing ? (
                <>
                  <Loader2 size={18} className="animate-spin" />
                  جاري الحفظ في المكتبة...
                </>
              ) : (
                editingFile ? 'حفظ التعديلات' : 'حفظ في المكتبة'
              )}
            </button>
          </div>
        </form>
      </Modal>

      {/* Preview Modal */}
      <Modal 
        isOpen={!!previewFile} 
        onClose={() => setPreviewFile(null)} 
        title={previewFile?.name || 'معاينة'}
        maxWidth="max-w-4xl" // Wider modal for previews
      >
        <div className="flex flex-col h-[70vh]">
          {previewFile && <FilePreviewer file={previewFile} />}
        </div>
      </Modal>
    </div>
  );
};

export default App;