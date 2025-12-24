import React from 'react';
import { ArchivedFile, FileType } from '../types';
import { FileSpreadsheet, FileText, File, Download, Trash2, Edit, Calendar, Tag, Eye, Database } from 'lucide-react';

interface FileCardProps {
  file: ArchivedFile;
  onDelete: (id: string) => void;
  onEdit: (file: ArchivedFile) => void;
  onPreview: (file: ArchivedFile) => void;
}

export const FileCard: React.FC<FileCardProps> = ({ file, onDelete, onEdit, onPreview }) => {
  const isExcel = file.type === FileType.EXCEL;
  const isPdf = file.type === FileType.PDF;
  const isWord = !isExcel && !isPdf; // Treat others as Word/Doc

  // Define styles based on file type
  const getStyles = () => {
    if (isExcel) return {
      borderColor: 'bg-emerald-500',
      iconGradient: 'bg-gradient-to-br from-emerald-500 to-emerald-600',
      shadow: 'shadow-emerald-200',
      badgeColor: 'bg-emerald-700',
      badgeText: 'XLS',
      btnClass: 'hover:bg-emerald-50 text-emerald-700 border-emerald-100',
      letter: 'X',
      textColor: 'text-emerald-700',
      bgColor: 'bg-emerald-50',
    };
    if (isPdf) return {
      borderColor: 'bg-rose-500',
      iconGradient: 'bg-gradient-to-br from-rose-500 to-rose-600',
      shadow: 'shadow-rose-200',
      badgeColor: 'bg-rose-700',
      badgeText: 'PDF',
      btnClass: 'hover:bg-rose-50 text-rose-700 border-rose-100',
      letter: 'P',
      textColor: 'text-rose-700',
      bgColor: 'bg-rose-50',
    };
    // Default (Word)
    return {
      borderColor: 'bg-blue-500',
      iconGradient: 'bg-gradient-to-br from-blue-500 to-blue-600',
      shadow: 'shadow-blue-200',
      badgeColor: 'bg-blue-700',
      badgeText: 'DOC',
      btnClass: 'hover:bg-blue-50 text-blue-700 border-blue-100',
      letter: 'W',
      textColor: 'text-blue-700',
      bgColor: 'bg-blue-50',
    };
  };

  const styles = getStyles();

  const handleDownload = (e: React.MouseEvent) => {
    e.stopPropagation();
    if (file.fileUrl) {
      const link = document.createElement('a');
      link.href = file.fileUrl;
      link.download = file.name;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
    } else {
      alert("هذا ملف تجريبي لا يحتوي على بيانات حقيقية للتحميل.");
    }
  };

  const handleDeleteClick = (e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (window.confirm('هل أنت متأكد من أنك تريد حذف هذا الملف نهائياً؟')) {
      onDelete(file.id);
    }
  };

  const handlePreviewClick = (e: React.MouseEvent) => {
    e.stopPropagation();
    onPreview(file);
  };

  const handleEditClick = (e: React.MouseEvent) => {
    e.stopPropagation();
    onEdit(file);
  };

  // Tag logic
  const displayTags = file.tags.slice(0, 3);
  const remainingTagsCount = file.tags.length - 3;

  return (
    <div className="bg-white rounded-xl shadow-sm border border-slate-200 hover:shadow-md hover:z-10 transition-all duration-200 flex flex-col h-full relative group">
      
      {/* Decorative Top Border */}
      <div className={`h-1.5 w-full rounded-t-xl ${styles.borderColor}`} />

      <div className="p-5 flex-1 flex flex-col">
        <div className="flex justify-between items-start mb-4">
          
          {/* Unique Visual File Icon */}
          <div className={`relative w-16 h-16 flex-shrink-0 flex items-center justify-center rounded-2xl ${styles.iconGradient} shadow-lg ${styles.shadow}`}>
             {/* Background Letter Watermark */}
             <span className="absolute inset-0 flex items-center justify-center text-4xl font-black text-white/20 select-none font-serif pt-1">
               {styles.letter}
             </span>
             
             {/* Category Label - Top of Icon */}
             {file.category && (
               <div className={`absolute -top-3 left-1/2 -translate-x-1/2 px-2 py-0.5 rounded-md text-[9px] font-bold shadow-sm border border-white/50 tracking-wide z-20 whitespace-nowrap ${styles.bgColor} ${styles.textColor}`}>
                 {file.category}
               </div>
             )}

             {/* Main Icon */}
             <div className="relative z-10 transform transition-transform group-hover:scale-110 duration-300">
                {isExcel && <FileSpreadsheet className="text-white drop-shadow-md" size={32} strokeWidth={1.5} />}
                {isWord && <FileText className="text-white drop-shadow-md" size={32} strokeWidth={1.5} />}
                {isPdf && <File className="text-white drop-shadow-md" size={32} strokeWidth={1.5} />}
             </div>

             {/* Extension Badge */}
             <div className={`absolute -bottom-2.5 left-1/2 -translate-x-1/2 px-2.5 py-0.5 rounded-full text-[10px] font-bold text-white shadow-sm tracking-wider border border-white/20 ${styles.badgeColor}`}>
                {styles.badgeText}
             </div>
          </div>

          <div className="flex gap-2 opacity-0 group-hover:opacity-100 transition-opacity">
             <button 
              type="button"
              onClick={handlePreviewClick}
              className="p-1.5 text-slate-400 hover:text-blue-600 hover:bg-blue-50 rounded-full transition-colors"
              title="معاينة"
            >
              <Eye size={16} />
            </button>
            <button 
              type="button"
              onClick={handleEditClick}
              className="p-1.5 text-slate-400 hover:text-amber-600 hover:bg-amber-50 rounded-full transition-colors"
              title="تعديل"
            >
              <Edit size={16} />
            </button>
          </div>
        </div>

        {/* Name with Tooltip */}
        <div className="relative group/name mb-1">
          <h3 className="font-bold text-lg text-slate-800 line-clamp-1 cursor-help">
            {file.name}
          </h3>
          {/* Tooltip */}
          <div className="absolute bottom-full left-1/2 -translate-x-1/2 mb-2 w-max max-w-[250px] hidden group-hover/name:block z-50 pointer-events-none opacity-0 group-hover/name:opacity-100 transition-opacity duration-200">
             <div className="bg-slate-800 text-white text-xs rounded-md py-2 px-3 shadow-xl text-center break-words whitespace-normal leading-relaxed border border-slate-700">
                {file.name}
             </div>
             <div className="w-0 h-0 border-l-[6px] border-l-transparent border-r-[6px] border-r-transparent border-t-[6px] border-t-slate-800 mx-auto -mt-[1px]"></div>
          </div>
        </div>
        
        {/* Description with Tooltip */}
        <div className="relative group/desc mb-4">
          <p className="text-sm text-slate-500 line-clamp-2 h-10 leading-relaxed cursor-help">
            {file.description || "لا يوجد وصف"}
          </p>
          {file.description && (
            <div className="absolute bottom-full left-1/2 -translate-x-1/2 mb-2 w-max max-w-[260px] hidden group-hover/desc:block z-50 pointer-events-none opacity-0 group-hover/desc:opacity-100 transition-opacity duration-200">
               <div className="bg-slate-800 text-white text-xs rounded-md py-2 px-3 shadow-xl text-center break-words whitespace-normal leading-relaxed border border-slate-700">
                  {file.description}
               </div>
               <div className="w-0 h-0 border-l-[6px] border-l-transparent border-r-[6px] border-r-transparent border-t-[6px] border-t-slate-800 mx-auto -mt-[1px]"></div>
            </div>
          )}
        </div>

        <div className="flex flex-wrap gap-1.5 mb-4">
          {displayTags.map((tag, idx) => (
            <span key={idx} className="inline-flex items-center px-2 py-1 rounded-md text-[10px] font-medium bg-slate-100 text-slate-600 border border-slate-200">
              <Tag size={10} className="ml-1 text-slate-400" />
              {tag}
            </span>
          ))}
          {remainingTagsCount > 0 && (
            <span 
              className="inline-flex items-center px-2 py-1 rounded-md text-[10px] font-medium bg-slate-50 text-slate-500 border border-slate-200 cursor-help"
              title={file.tags.slice(3).join(', ')}
            >
              +{remainingTagsCount}
            </span>
          )}
        </div>

        <div className="mt-auto pt-4 border-t border-slate-100 flex items-center justify-between text-xs text-slate-400">
          <div className="flex items-center" title="تاريخ الإضافة">
            <Calendar size={12} className="ml-1" />
            {new Date(file.uploadDate).toLocaleDateString('ar-EG')}
          </div>
          <div className="flex items-center font-medium text-slate-500 bg-slate-100 px-2 py-0.5 rounded-full" title="حجم الملف">
            <Database size={10} className="ml-1" />
            <span>{file.size}</span>
          </div>
        </div>
      </div>

      {/* Action Buttons Grid */}
      <div className="grid grid-cols-2 border-t border-slate-100 divide-x divide-x-reverse divide-slate-100 rounded-b-xl overflow-hidden">
        <button 
          type="button"
          onClick={handleDownload}
          className={`py-3 flex items-center justify-center gap-2 font-medium text-sm transition-colors ${styles.btnClass}`}
        >
          <Download size={16} />
          <span>تحميل</span>
        </button>
        <button 
          type="button"
          onClick={handleDeleteClick}
          className="py-3 flex items-center justify-center gap-2 font-medium text-sm transition-colors text-slate-500 hover:text-red-600 hover:bg-red-50"
        >
          <Trash2 size={16} />
          <span>حذف</span>
        </button>
      </div>
    </div>
  );
};