import React, { useState, useCallback } from 'react';
import { motion, AnimatePresence } from 'framer-motion';
import { 
  FileText, 
  Image, 
  FileType, 
  ArrowRight, 
  Upload, 
  Download, 
  X, 
  CheckCircle2, 
  Loader2,
  Layers,
  FileImage
} from 'lucide-react';
import { Button } from '@/components/ui/button';
import { jsPDF } from 'jspdf';
import { Document, Packer, Paragraph, TextRun } from 'docx';
import { saveAs } from 'file-saver';
import { PDFDocument } from 'pdf-lib';

type ConversionType = 'pdf-to-word' | 'word-to-pdf' | 'image-to-pdf' | 'merge-pdf' | null;

interface ConversionOption {
  id: ConversionType;
  title: string;
  description: string;
  icon: React.ReactNode;
  fromFormat: string;
  toFormat: string;
  accept: string;
  multiple?: boolean;
}

const conversionOptions: ConversionOption[] = [
  {
    id: 'pdf-to-word',
    title: 'PDF to Word',
    description: 'Convert PDF documents to editable Word files',
    icon: <FileText className="w-8 h-8" />,
    fromFormat: 'PDF',
    toFormat: 'DOCX',
    accept: '.pdf',
  },
  {
    id: 'word-to-pdf',
    title: 'Word to PDF',
    description: 'Convert Word documents to PDF format',
    icon: <FileType className="w-8 h-8" />,
    fromFormat: 'DOCX',
    toFormat: 'PDF',
    accept: '.doc,.docx',
  },
  {
    id: 'image-to-pdf',
    title: 'Image to PDF',
    description: 'Convert images to PDF documents',
    icon: <FileImage className="w-8 h-8" />,
    fromFormat: 'JPG/PNG',
    toFormat: 'PDF',
    accept: 'image/*',
    multiple: true,
  },
  {
    id: 'merge-pdf',
    title: 'Merge PDFs',
    description: 'Combine multiple PDFs into one file',
    icon: <Layers className="w-8 h-8" />,
    fromFormat: 'PDFs',
    toFormat: 'PDF',
    accept: '.pdf',
    multiple: true,
  },
];

const FileConverter = () => {
  const [selectedConversion, setSelectedConversion] = useState<ConversionType>(null);
  const [files, setFiles] = useState<File[]>([]);
  const [isDragging, setIsDragging] = useState(false);
  const [isConverting, setIsConverting] = useState(false);
  const [conversionComplete, setConversionComplete] = useState(false);
  const [convertedBlob, setConvertedBlob] = useState<Blob | null>(null);
  const [convertedFileName, setConvertedFileName] = useState('');

  const currentOption = conversionOptions.find(opt => opt.id === selectedConversion);

  const handleDragOver = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(true);
  }, []);

  const handleDragLeave = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
  }, []);

  const handleDrop = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const droppedFiles = Array.from(e.dataTransfer.files);
    if (currentOption?.multiple) {
      setFiles(prev => [...prev, ...droppedFiles]);
    } else {
      setFiles(droppedFiles.slice(0, 1));
    }
  }, [currentOption?.multiple]);

  const handleFileInput = useCallback((e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files) {
      const selectedFiles = Array.from(e.target.files);
      if (currentOption?.multiple) {
        setFiles(prev => [...prev, ...selectedFiles]);
      } else {
        setFiles(selectedFiles.slice(0, 1));
      }
    }
  }, [currentOption?.multiple]);

  const removeFile = useCallback((index: number) => {
    setFiles(prev => prev.filter((_, i) => i !== index));
  }, []);

  const resetState = useCallback(() => {
    setSelectedConversion(null);
    setFiles([]);
    setIsConverting(false);
    setConversionComplete(false);
    setConvertedBlob(null);
    setConvertedFileName('');
  }, []);

  const readFileAsArrayBuffer = (file: File): Promise<ArrayBuffer> => {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result as ArrayBuffer);
      reader.onerror = reject;
      reader.readAsArrayBuffer(file);
    });
  };

  const readFileAsDataURL = (file: File): Promise<string> => {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result as string);
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
  };

  const readFileAsText = (file: File): Promise<string> => {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result as string);
      reader.onerror = reject;
      reader.readAsText(file);
    });
  };

  const convertPdfToWord = async (file: File) => {
    // Note: True PDF text extraction requires pdf.js or server-side processing
    // This creates a Word doc with a note about the PDF
    const doc = new Document({
      sections: [{
        properties: {},
        children: [
          new Paragraph({
            children: [
              new TextRun({
                text: `Converted from: ${file.name}`,
                bold: true,
                size: 28,
              }),
            ],
          }),
          new Paragraph({
            children: [
              new TextRun({
                text: '\n\nNote: Full PDF text extraction requires server-side processing. This is a demonstration of the conversion flow.',
                size: 24,
              }),
            ],
          }),
          new Paragraph({
            children: [
              new TextRun({
                text: `\n\nOriginal file size: ${(file.size / 1024).toFixed(2)} KB`,
                size: 24,
              }),
            ],
          }),
        ],
      }],
    });

    const blob = await Packer.toBlob(doc);
    return blob;
  };

  const convertWordToPdf = async (file: File) => {
    const text = await readFileAsText(file);
    const pdf = new jsPDF();
    
    pdf.setFont('helvetica');
    pdf.setFontSize(12);
    
    const lines = pdf.splitTextToSize(text || `Converted from: ${file.name}`, 180);
    let y = 20;
    
    lines.forEach((line: string) => {
      if (y > 280) {
        pdf.addPage();
        y = 20;
      }
      pdf.text(line, 15, y);
      y += 7;
    });

    return pdf.output('blob');
  };

  const convertImagesToPdf = async (imageFiles: File[]) => {
    const pdf = new jsPDF();
    
    for (let i = 0; i < imageFiles.length; i++) {
      const dataUrl = await readFileAsDataURL(imageFiles[i]);
      
      if (i > 0) {
        pdf.addPage();
      }
      
      const img = new window.Image();
      img.src = dataUrl;
      
      await new Promise((resolve) => {
        img.onload = () => {
          const pageWidth = pdf.internal.pageSize.getWidth();
          const pageHeight = pdf.internal.pageSize.getHeight();
          
          let imgWidth = img.width;
          let imgHeight = img.height;
          
          const ratio = Math.min((pageWidth - 20) / imgWidth, (pageHeight - 20) / imgHeight);
          imgWidth *= ratio;
          imgHeight *= ratio;
          
          const x = (pageWidth - imgWidth) / 2;
          const y = (pageHeight - imgHeight) / 2;
          
          pdf.addImage(dataUrl, 'JPEG', x, y, imgWidth, imgHeight);
          resolve(null);
        };
      });
    }

    return pdf.output('blob');
  };

  const mergePdfs = async (pdfFiles: File[]) => {
    const mergedPdf = await PDFDocument.create();
    
    for (const file of pdfFiles) {
      const arrayBuffer = await readFileAsArrayBuffer(file);
      const pdf = await PDFDocument.load(arrayBuffer);
      const pages = await mergedPdf.copyPages(pdf, pdf.getPageIndices());
      pages.forEach(page => mergedPdf.addPage(page));
    }
    
    const mergedPdfBytes = await mergedPdf.save();
    return new Blob([new Uint8Array(mergedPdfBytes)], { type: 'application/pdf' });
  };

  const handleConvert = async () => {
    if (files.length === 0) return;

    setIsConverting(true);
    setConversionComplete(false);

    try {
      let blob: Blob;
      let fileName: string;

      switch (selectedConversion) {
        case 'pdf-to-word':
          blob = await convertPdfToWord(files[0]);
          fileName = files[0].name.replace('.pdf', '.docx');
          break;
        case 'word-to-pdf':
          blob = await convertWordToPdf(files[0]);
          fileName = files[0].name.replace(/\.(doc|docx)$/, '.pdf');
          break;
        case 'image-to-pdf':
          blob = await convertImagesToPdf(files);
          fileName = 'images-converted.pdf';
          break;
        case 'merge-pdf':
          blob = await mergePdfs(files);
          fileName = 'merged-document.pdf';
          break;
        default:
          throw new Error('Unknown conversion type');
      }

      setConvertedBlob(blob);
      setConvertedFileName(fileName);
      setConversionComplete(true);
    } catch (error) {
      console.error('Conversion error:', error);
    } finally {
      setIsConverting(false);
    }
  };

  const handleDownload = () => {
    if (convertedBlob && convertedFileName) {
      saveAs(convertedBlob, convertedFileName);
    }
  };

  return (
    <div className="min-h-screen bg-background">
      {/* Header */}
      <header className="border-b border-border/50 bg-card/50 backdrop-blur-sm sticky top-0 z-50">
        <div className="container mx-auto px-4 py-4 flex items-center justify-between">
          <motion.div 
            className="flex items-center gap-3"
            initial={{ opacity: 0, x: -20 }}
            animate={{ opacity: 1, x: 0 }}
          >
            <div className="w-10 h-10 rounded-xl gradient-bg flex items-center justify-center">
              <FileText className="w-5 h-5 text-primary-foreground" />
            </div>
            <span className="text-xl font-bold">FileFlow</span>
          </motion.div>
          
          {selectedConversion && (
            <Button variant="ghost" onClick={resetState}>
              <X className="w-4 h-4 mr-2" />
              Start Over
            </Button>
          )}
        </div>
      </header>

      <main className="container mx-auto px-4 py-12">
        <AnimatePresence mode="wait">
          {!selectedConversion ? (
            /* Conversion Options Grid */
            <motion.div
              key="options"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -20 }}
              transition={{ duration: 0.3 }}
            >
              {/* Hero Section */}
              <div className="text-center mb-16">
                <motion.h1 
                  className="text-4xl md:text-5xl lg:text-6xl font-extrabold mb-6"
                  initial={{ opacity: 0, y: 20 }}
                  animate={{ opacity: 1, y: 0 }}
                  transition={{ delay: 0.1 }}
                >
                  Convert Files{' '}
                  <span className="gradient-text">Instantly</span>
                </motion.h1>
                <motion.p 
                  className="text-lg md:text-xl text-muted-foreground max-w-2xl mx-auto"
                  initial={{ opacity: 0, y: 20 }}
                  animate={{ opacity: 1, y: 0 }}
                  transition={{ delay: 0.2 }}
                >
                  Transform your documents with ease. PDF, Word, Images — all in one place.
                </motion.p>
              </div>

              {/* Options Grid */}
              <div className="grid md:grid-cols-2 lg:grid-cols-4 gap-6 max-w-6xl mx-auto">
                {conversionOptions.map((option, index) => (
                  <motion.div
                    key={option.id}
                    className="conversion-card group"
                    initial={{ opacity: 0, y: 30 }}
                    animate={{ opacity: 1, y: 0 }}
                    transition={{ delay: 0.1 * index + 0.3 }}
                    onClick={() => setSelectedConversion(option.id)}
                  >
                    <div className="w-16 h-16 rounded-2xl gradient-bg flex items-center justify-center mb-4 group-hover:scale-110 transition-transform duration-300">
                      <div className="text-primary-foreground">
                        {option.icon}
                      </div>
                    </div>
                    <h3 className="text-lg font-bold mb-2">{option.title}</h3>
                    <p className="text-muted-foreground text-sm mb-4">{option.description}</p>
                    <div className="flex items-center gap-2 text-sm font-medium text-primary">
                      <span className="px-2 py-1 rounded-md bg-primary/10">{option.fromFormat}</span>
                      <ArrowRight className="w-4 h-4" />
                      <span className="px-2 py-1 rounded-md bg-accent/20 text-accent">{option.toFormat}</span>
                    </div>
                  </motion.div>
                ))}
              </div>
            </motion.div>
          ) : (
            /* Conversion Interface */
            <motion.div
              key="converter"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -20 }}
              transition={{ duration: 0.3 }}
              className="max-w-2xl mx-auto"
            >
              {/* Title */}
              <div className="text-center mb-8">
                <div className="w-20 h-20 rounded-2xl gradient-bg flex items-center justify-center mx-auto mb-6">
                  <div className="text-primary-foreground">
                    {currentOption?.icon}
                  </div>
                </div>
                <h2 className="text-3xl font-bold mb-2">{currentOption?.title}</h2>
                <p className="text-muted-foreground">{currentOption?.description}</p>
              </div>

              {!conversionComplete ? (
                <>
                  {/* Upload Zone */}
                  <div
                    className={`upload-zone mb-6 ${isDragging ? 'active' : ''}`}
                    onDragOver={handleDragOver}
                    onDragLeave={handleDragLeave}
                    onDrop={handleDrop}
                  >
                    <input
                      type="file"
                      accept={currentOption?.accept}
                      multiple={currentOption?.multiple}
                      onChange={handleFileInput}
                      className="hidden"
                      id="file-input"
                    />
                    <label htmlFor="file-input" className="cursor-pointer">
                      <motion.div
                        className="w-16 h-16 rounded-full bg-primary/10 flex items-center justify-center mx-auto mb-4"
                        animate={{ scale: isDragging ? 1.1 : 1 }}
                      >
                        <Upload className="w-7 h-7 text-primary" />
                      </motion.div>
                      <p className="text-lg font-medium mb-2">
                        Drop your {currentOption?.fromFormat} file{currentOption?.multiple ? 's' : ''} here
                      </p>
                      <p className="text-muted-foreground text-sm">
                        or click to browse
                      </p>
                    </label>
                  </div>

                  {/* File List */}
                  {files.length > 0 && (
                    <motion.div
                      initial={{ opacity: 0, height: 0 }}
                      animate={{ opacity: 1, height: 'auto' }}
                      className="space-y-3 mb-6"
                    >
                      {files.map((file, index) => (
                        <motion.div
                          key={index}
                          initial={{ opacity: 0, x: -20 }}
                          animate={{ opacity: 1, x: 0 }}
                          className="flex items-center justify-between p-4 bg-card rounded-xl border border-border"
                        >
                          <div className="flex items-center gap-3">
                            <div className="w-10 h-10 rounded-lg bg-primary/10 flex items-center justify-center">
                              <FileText className="w-5 h-5 text-primary" />
                            </div>
                            <div>
                              <p className="font-medium text-sm truncate max-w-[200px]">{file.name}</p>
                              <p className="text-xs text-muted-foreground">
                                {(file.size / 1024).toFixed(1)} KB
                              </p>
                            </div>
                          </div>
                          <Button
                            variant="ghost"
                            size="icon"
                            onClick={() => removeFile(index)}
                          >
                            <X className="w-4 h-4" />
                          </Button>
                        </motion.div>
                      ))}
                    </motion.div>
                  )}

                  {/* Convert Button */}
                  <Button
                    variant="gradient"
                    size="xl"
                    className="w-full"
                    disabled={files.length === 0 || isConverting}
                    onClick={handleConvert}
                  >
                    {isConverting ? (
                      <>
                        <Loader2 className="w-5 h-5 animate-spin" />
                        Converting...
                      </>
                    ) : (
                      <>
                        Convert to {currentOption?.toFormat}
                        <ArrowRight className="w-5 h-5" />
                      </>
                    )}
                  </Button>
                </>
              ) : (
                /* Conversion Complete */
                <motion.div
                  initial={{ opacity: 0, scale: 0.9 }}
                  animate={{ opacity: 1, scale: 1 }}
                  className="text-center"
                >
                  <motion.div
                    initial={{ scale: 0 }}
                    animate={{ scale: 1 }}
                    transition={{ type: 'spring', stiffness: 200 }}
                    className="w-20 h-20 rounded-full bg-green-100 flex items-center justify-center mx-auto mb-6"
                  >
                    <CheckCircle2 className="w-10 h-10 text-green-600" />
                  </motion.div>
                  <h3 className="text-2xl font-bold mb-2">Conversion Complete!</h3>
                  <p className="text-muted-foreground mb-6">
                    Your file is ready to download
                  </p>
                  
                  <div className="p-4 bg-card rounded-xl border border-border mb-6">
                    <div className="flex items-center justify-center gap-3">
                      <FileText className="w-6 h-6 text-primary" />
                      <span className="font-medium">{convertedFileName}</span>
                    </div>
                  </div>

                  <div className="flex gap-4">
                    <Button
                      variant="outline"
                      size="lg"
                      className="flex-1"
                      onClick={() => {
                        setFiles([]);
                        setConversionComplete(false);
                        setConvertedBlob(null);
                      }}
                    >
                      Convert Another
                    </Button>
                    <Button
                      variant="gradient"
                      size="lg"
                      className="flex-1"
                      onClick={handleDownload}
                    >
                      <Download className="w-5 h-5" />
                      Download
                    </Button>
                  </div>
                </motion.div>
              )}
            </motion.div>
          )}
        </AnimatePresence>
      </main>

      {/* Footer */}
      <footer className="border-t border-border/50 py-8 mt-auto">
        <div className="container mx-auto px-4 text-center text-muted-foreground text-sm">
          <p>Fast, secure, and free file conversion — all processing happens in your browser.</p>
        </div>
      </footer>
    </div>
  );
};

export default FileConverter;
