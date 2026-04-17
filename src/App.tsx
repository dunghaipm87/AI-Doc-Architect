/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useRef } from 'react';
import JSZip from 'jszip';
import { Document as DocxDocument, Packer, Paragraph, TextRun } from 'docx';
import { jsPDF } from 'jspdf';
import { 
  auth, 
  db, 
  googleProvider, 
  signInWithPopup, 
  signOut, 
  onAuthStateChanged,
  collection,
  doc,
  setDoc,
  getDoc,
  query,
  where,
  orderBy,
  onSnapshot,
  addDoc,
  updateDoc,
  serverTimestamp,
  OperationType,
  handleFirestoreError
} from './firebase';
import { convertToMachineActionable } from './services/geminiService';
import { 
  FileText, 
  Upload, 
  History, 
  Layout, 
  ChevronRight, 
  Search, 
  LogOut, 
  User, 
  Plus, 
  CheckCircle2, 
  AlertCircle,
  Loader2,
  Copy,
  Download,
  FolderTree,
  ChevronDown,
  Menu,
  X,
  RefreshCcw,
  ExternalLink,
  Send,
  MessageSquare,
  BookOpen
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import ReactMarkdown from 'react-markdown';
import remarkGfm from 'remark-gfm';
import { searchAI } from './services/geminiService';

import * as pdfjsLib from 'pdfjs-dist';
import mammoth from 'mammoth';
import { createWorker } from 'tesseract.js';

// Set worker for pdfjs to CDN to ensure compatibility and correct version loading
pdfjsLib.GlobalWorkerOptions.workerSrc = `https://unpkg.com/pdfjs-dist@${pdfjsLib.version}/build/pdf.worker.min.mjs`;

interface Document {
  id: string;
  title: string;
  industry?: string;
  module: string;
  subModule: string;
  feature: string;
  version: string;
  content: string;
  originalContent: string;
  createdBy: string;
  createdAt: any;
  voiceDirective?: {
    personality: string;
    readingRules: string;
  };
  uiMap?: {
    element: string;
    location: string;
    visualCue: string;
  }[];
  changeLog?: string;
}

interface UserProfile {
  uid: string;
  email: string;
  displayName: string;
  photoURL: string;
  role: string;
}

export default function App() {
  const [user, setUser] = useState<any>(null);
  const [userProfile, setUserProfile] = useState<UserProfile | null>(null);
  const [loading, setLoading] = useState(true);
  const [isAuthReady, setIsAuthReady] = useState(false);
  
  const [activeTab, setActiveTab] = useState<'convert' | 'history' | 'explorer' | 'search'>('convert');
  const [inputText, setInputText] = useState('');
  const [isConverting, setIsConverting] = useState(false);
  const [convertedDoc, setConvertedDoc] = useState<any>(null);
  const [history, setHistory] = useState<Document[]>([]);
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedDoc, setSelectedDoc] = useState<Document | null>(null);
  const [isSidebarOpen, setIsSidebarOpen] = useState(true);
  const [selectedExportIds, setSelectedExportIds] = useState<Set<string>>(new Set());
  const [isExporting, setIsExporting] = useState(false);
  const [isUploading, setIsUploading] = useState(false);
  const [ocrProgress, setOcrProgress] = useState<number | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  // Batch Standardization states
  const [isBatchStandardizing, setIsBatchStandardizing] = useState(false);
  const [standardizeProgress, setStandardizeProgress] = useState<{current: number, total: number} | null>(null);
  const cancelBatchRef = useRef(false);

  // AI Search states
  const [aiSearchQuery, setAiSearchQuery] = useState('');
  const [aiSearchResult, setAiSearchResult] = useState<{ answer: string; sources: any[] } | null>(null);
  const [isAiSearching, setIsAiSearching] = useState(false);

  // Batch states
  const [discoveredLinks, setDiscoveredLinks] = useState<{title: string, url: string}[]>([]);
  const [selectedLinks, setSelectedLinks] = useState<string[]>([]);
  const [isDiscovering, setIsDiscovering] = useState(false);
  const [batchProgress, setBatchProgress] = useState<{current: number, total: number, status: string} | null>(null);
  const [duplicateLinks, setDuplicateLinks] = useState<{title: string, url: string, id: string}[]>([]);
  const [showUpdateWarning, setShowUpdateWarning] = useState(false);

  const handleAiSearch = async () => {
    if (!aiSearchQuery.trim() || history.length === 0) return;
    setIsAiSearching(true);
    setAiSearchResult(null);
    try {
      const result = await searchAI(aiSearchQuery, history);
      setAiSearchResult(result);
    } catch (err: any) {
      console.error("AI Search failed:", err);
      setError("Failed to perform AI search. Please try again.");
    } finally {
      setIsAiSearching(false);
    }
  };

  const handleStandardizeAll = async () => {
    if (history.length === 0 || isBatchStandardizing) return;
    
    const confirm = window.confirm(`Bạn có chắc chắn muốn chuẩn hóa lại toàn bộ ${history.length} tài liệu để tối ưu cho AI Voice không? Quá trình này có thể mất vài phút.`);
    if (!confirm) return;

    setIsBatchStandardizing(true);
    setStandardizeProgress({ current: 0, total: history.length });
    cancelBatchRef.current = false;

    try {
      for (let i = 0; i < history.length; i++) {
        if (cancelBatchRef.current) {
          alert("Đã dừng quá trình chuẩn hóa.");
          break;
        }
        const docItem = history[i];
        setStandardizeProgress({ current: i + 1, total: history.length });

        try {
          const result = await convertToMachineActionable(docItem.originalContent);
          
          const docRef = doc(db, 'documents', docItem.id);
          const updatedData = {
            title: result.metadata.feature_name,
            industry: result.metadata.industry,
            module: result.metadata.module,
            subModule: result.metadata.sub_module,
            feature: result.metadata.feature_name,
            version: result.metadata.version,
            content: result.markdown_content,
            voiceDirective: {
              personality: result.voice_directive.personality,
              readingRules: result.voice_directive.reading_rules
            },
            uiMap: result.ui_map,
            changeLog: result.metadata.change_log,
            updatedAt: serverTimestamp()
          };

          await updateDoc(docRef, updatedData);
        } catch (err) {
          console.error(`Failed to standardize doc ${docItem.id}:`, err);
          // Continue with next doc even if one fails
        }
      }
      alert("Đã hoàn thành chuẩn hóa toàn bộ tài liệu!");
    } catch (err: any) {
      console.error("Batch standardization failed:", err);
      setError("Quá trình chuẩn hóa gặp lỗi. Vui lòng thử lại.");
    } finally {
      setIsBatchStandardizing(false);
      setStandardizeProgress(null);
    }
  };

  // Auth Listener
  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, async (user) => {
      setUser(user);
      if (user) {
        // Check/Create User Profile
        const userRef = doc(db, 'users', user.uid);
        try {
          const userSnap = await getDoc(userRef);
          if (userSnap.exists()) {
            setUserProfile(userSnap.data() as UserProfile);
          } else {
            const newProfile = {
              uid: user.uid,
              email: user.email || '',
              displayName: user.displayName || '',
              photoURL: user.photoURL || '',
              role: 'user'
            };
            await setDoc(userRef, newProfile);
            setUserProfile(newProfile);
          }
        } catch (error) {
          console.error("Error fetching user profile:", error);
        }
      } else {
        setUserProfile(null);
      }
      setLoading(false);
      setIsAuthReady(true);
    });
    return () => unsubscribe();
  }, []);

  // History Listener
  useEffect(() => {
    if (!user || !isAuthReady) return;

    const q = query(
      collection(db, 'documents'),
      where('createdBy', '==', user.uid),
      orderBy('createdAt', 'desc')
    );

    const unsubscribe = onSnapshot(q, (snapshot) => {
      const docs = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() } as Document));
      setHistory(docs);
    }, (error) => {
      handleFirestoreError(error, OperationType.LIST, 'documents');
    });

    return () => unsubscribe();
  }, [user, isAuthReady]);

  const handleLogin = async () => {
    try {
      await signInWithPopup(auth, googleProvider);
    } catch (error) {
      console.error("Login failed:", error);
    }
  };

  const handleLogout = async () => {
    try {
      await signOut(auth);
    } catch (error) {
      console.error("Logout failed:", error);
    }
  };

  const [error, setError] = useState<string | null>(null);

  const handleFileUpload = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file || !user) return;

    setIsUploading(true);
    setError(null);

    try {
      let extractedText = "";
      const fileType = file.name.split('.').pop()?.toLowerCase();

      if (fileType === 'pdf') {
        const arrayBuffer = await file.arrayBuffer();
        const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
        let fullText = "";
        let hasTextLayer = false;

        for (let i = 1; i <= pdf.numPages; i++) {
          const page = await pdf.getPage(i);
          const textContent = await page.getTextContent();
          const pageText = textContent.items.map((item: any) => item.str).join(" ");
          if (pageText.trim()) hasTextLayer = true;
          fullText += pageText + "\n\n";
        }

        if (!hasTextLayer || fullText.trim().length < 200) {
          // Try OCR as fallback if no text layer or very little text (might be just page numbers)
          setOcrProgress(0);
          let ocrText = "";
          const worker = await createWorker(['vie', 'eng']);
          
          for (let i = 1; i <= pdf.numPages; i++) {
            setOcrProgress(Math.round((i / pdf.numPages) * 100));
            const page = await pdf.getPage(i);
            const viewport = page.getViewport({ scale: 3.0 });
            const canvas = document.createElement('canvas');
            const context = canvas.getContext('2d');
            canvas.height = viewport.height;
            canvas.width = viewport.width;

            if (context) {
              await page.render({ canvasContext: context, viewport }).promise;
              const { data: { text } } = await worker.recognize(canvas);
              ocrText += text + "\n\n";
            }
          }
          await worker.terminate();
          extractedText = ocrText;
          setOcrProgress(null);
        } else {
          extractedText = fullText;
        }
      } else if (fileType === 'docx') {
        const arrayBuffer = await file.arrayBuffer();
        const result = await mammoth.extractRawText({ arrayBuffer });
        extractedText = result.value;
      } else if (fileType === 'txt') {
        extractedText = await file.text();
      } else {
        throw new Error("Unsupported file type. Please upload PDF, DOCX, or TXT.");
      }

      if (!extractedText.trim()) {
        throw new Error("Could not extract text from the file. The file might be empty or scanned (OCR not supported yet).");
      }

      setInputText(extractedText);
      // Optionally trigger conversion immediately or let user review
      // For better UX, let user review the extracted text first
      setActiveTab('convert');
    } catch (err: any) {
      console.error("File upload failed:", err);
      setError(err.message || "Failed to process the file.");
    } finally {
      setIsUploading(false);
      setOcrProgress(null);
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  };

  const handleConvert = async () => {
    if (!inputText.trim() || !user) return;
    setIsConverting(true);
    setError(null);
    try {
      let contentToConvert = inputText;
      
      // Check if input is a URL
      const urlPattern = /^(https?:\/\/[^\s]+)$/;
      if (urlPattern.test(inputText.trim())) {
        // If it's a URL, first ask if they want to discover links or just convert this one
        // For simplicity, we'll provide a "Discover Links" button in the UI
        const response = await fetch('/api/fetch-url', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ url: inputText.trim() })
        });
        
        if (!response.ok) {
          const contentType = response.headers.get("content-type");
          if (contentType && contentType.includes("application/json")) {
            const errData = await response.json();
            throw new Error(errData.error || 'Failed to fetch URL content');
          } else {
            const textError = await response.text();
            console.error("Server returned non-JSON error:", textError);
            throw new Error(`Server error (${response.status}): Failed to fetch URL content. The site might be blocking the request.`);
          }
        }
        const data = await response.json();
        contentToConvert = data.text;
      }

      const result = await convertToMachineActionable(contentToConvert);
      const docData = {
        title: result.metadata.feature_name,
        industry: result.metadata.industry || 'Retail', // Default to Retail
        module: result.metadata.module,
        subModule: result.metadata.sub_module,
        feature: result.metadata.feature_name,
        content: result.markdown_content,
        voiceDirective: {
          personality: result.voice_directive.personality,
          readingRules: result.voice_directive.reading_rules
        },
        uiMap: result.ui_map,
        changeLog: result.metadata.change_log,
        originalContent: inputText,
        createdBy: user.uid,
        createdAt: serverTimestamp(),
        version: result.metadata.version
      };
      
      const docRef = await addDoc(collection(db, 'documents'), docData);
      setConvertedDoc({ id: docRef.id, ...docData });
      setActiveTab('convert');
      setInputText('');
    } catch (err: any) {
      console.error("Conversion failed:", err);
      setError(err.message || "An unexpected error occurred during conversion.");
    } finally {
      setIsConverting(false);
    }
  };

  const handleResync = async (docToResync: any) => {
    if (!user || !docToResync) return;
    
    setIsConverting(true);
    setError(null);
    
    try {
      let contentToConvert = docToResync.originalContent;
      
      // If it's a URL, re-fetch it
      if (docToResync.originalContent.startsWith('http')) {
        const fetchRes = await fetch('/api/fetch-url', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ url: docToResync.originalContent })
        });
        if (!fetchRes.ok) throw new Error('Failed to re-fetch URL content');
        const fetchData = await fetchRes.json();
        contentToConvert = fetchData.text;
      }

      const result = await convertToMachineActionable(contentToConvert);
      
      const docData: any = {
        title: result.metadata.feature_name,
        industry: result.metadata.industry || 'Retail', // Default to Retail for better accuracy
        module: result.metadata.module,
        subModule: result.metadata.sub_module,
        feature: result.metadata.feature_name,
        content: result.markdown_content,
        voiceDirective: {
          personality: result.voice_directive.personality,
          readingRules: result.voice_directive.reading_rules
        },
        uiMap: result.ui_map,
        changeLog: result.metadata.change_log,
        updatedAt: serverTimestamp(),
        version: result.metadata.version
      };

      await updateDoc(doc(db, 'documents', docToResync.id), docData);
      
      // Update local state
      const updatedDoc = { ...docToResync, ...docData };
      if (selectedDoc?.id === docToResync.id) setSelectedDoc(updatedDoc);
      if (convertedDoc?.id === docToResync.id) setConvertedDoc(updatedDoc);
      
    } catch (err: any) {
      console.error("Resync failed:", err);
      setError(err.message || "Failed to re-sync document.");
    } finally {
      setIsConverting(false);
    }
  };

  const handleBatchStandardize = async () => {
    if (selectedExportIds.size === 0 || !user) return;
    
    setIsConverting(true);
    setError(null);
    const docsToProcess = history.filter(d => selectedExportIds.has(d.id));
    setBatchProgress({ current: 0, total: docsToProcess.length, status: 'Starting standardization...' });

    try {
      for (let i = 0; i < docsToProcess.length; i++) {
        const docToProcess = docsToProcess[i];
        setBatchProgress({ current: i + 1, total: docsToProcess.length, status: `Standardizing: ${docToProcess.title}` });

        // Use the same conversion logic which now has the EXPAND ABBREVIATIONS instruction
        const result = await convertToMachineActionable(docToProcess.originalContent);
        
        const docData: any = {
          title: result.metadata.feature_name,
          industry: result.metadata.industry || docToProcess.industry || 'Retail',
          module: result.metadata.module,
          subModule: result.metadata.sub_module,
          feature: result.metadata.feature_name,
          content: result.markdown_content,
          voiceDirective: {
            personality: result.voice_directive.personality,
            readingRules: result.voice_directive.reading_rules
          },
          uiMap: result.ui_map,
          changeLog: result.metadata.change_log,
          updatedAt: serverTimestamp(),
          version: result.metadata.version
        };

        await updateDoc(doc(db, 'documents', docToProcess.id), docData);
        
        // Rate limiting/delay to avoid quota issues
        if (i < docsToProcess.length - 1) {
          await new Promise(resolve => setTimeout(resolve, 1000));
        }
      }
      
      setSelectedExportIds(new Set());
      setBatchProgress(null);
      setError("Standardization complete for selected documents.");
    } catch (err: any) {
      console.error("Batch standardization failed:", err);
      setError(err.message || "Failed to standardize some documents.");
    } finally {
      setIsConverting(false);
      setBatchProgress(null);
    }
  };

  const handleUpdateIndustry = async (docId: string, newIndustry: string) => {
    try {
      await updateDoc(doc(db, 'documents', docId), { industry: newIndustry });
      // Local state will be updated by the onSnapshot listener
    } catch (err: any) {
      console.error("Failed to update industry:", err);
      setError("Failed to update industry classification.");
    }
  };

  const sanitizeFileName = (title: string) => {
    return title
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[đĐ]/g, m => m === 'đ' ? 'd' : 'D')
      .replace(/[^a-zA-Z0-9]/g, '_')
      .replace(/_+/g, '_')
      .replace(/^_|_$/g, '');
  };

  const handleBatchExport = async (format: 'txt' | 'docx' | 'pdf') => {
    if (selectedExportIds.size === 0) return;
    setIsExporting(true);
    const zip = new JSZip();
    const docsToExport = history.filter(d => selectedExportIds.has(d.id));

    try {
      for (const docData of docsToExport) {
        const industryPrefix = docData.industry ? `${docData.industry}_` : '';
        const fileName = industryPrefix + sanitizeFileName(docData.title);
        
        if (format === 'txt') {
          const content = `Title: ${docData.title}\nModule: ${docData.module}\nSub-Module: ${docData.subModule}\n\n${docData.content}`;
          zip.file(`${fileName}.txt`, content);
        } else if (format === 'docx') {
          const docx = new DocxDocument({
            sections: [{
              properties: {},
              children: [
                new Paragraph({
                  children: [new TextRun({ text: docData.title, bold: true, size: 32 })],
                }),
                new Paragraph({
                  children: [new TextRun({ text: `Module: ${docData.module} | Sub-Module: ${docData.subModule}`, color: "666666" })],
                }),
                new Paragraph({ text: "" }),
                ...docData.content.split('\n').map(line => new Paragraph({ text: line }))
              ],
            }],
          });
          const blob = await Packer.toBlob(docx);
          zip.file(`${fileName}.docx`, blob);
        } else if (format === 'pdf') {
          const pdf = new jsPDF();
          pdf.setFontSize(20);
          pdf.text(docData.title, 10, 20);
          pdf.setFontSize(12);
          pdf.setTextColor(100);
          pdf.text(`Module: ${docData.module} | Sub-Module: ${docData.subModule}`, 10, 30);
          pdf.setTextColor(0);
          
          const splitText = pdf.splitTextToSize(docData.content, 180);
          pdf.text(splitText, 10, 45);
          
          const pdfBlob = pdf.output('blob');
          zip.file(`${fileName}.pdf`, pdfBlob);
        }
      }

      const content = await zip.generateAsync({ type: "blob" });
      const url = window.URL.createObjectURL(content);
      const link = document.createElement('a');
      link.href = url;
      link.download = `exported_docs_${format}_${new Date().getTime()}.zip`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      window.URL.revokeObjectURL(url);
      
      setSelectedExportIds(new Set());
    } catch (err: any) {
      console.error("Export failed:", err);
      setError("Failed to export documents. Please try again.");
    } finally {
      setIsExporting(false);
    }
  };

  const handleToggleSelectAll = () => {
    if (selectedExportIds.size === history.length) {
      setSelectedExportIds(new Set());
    } else {
      setSelectedExportIds(new Set(history.map(d => d.id)));
    }
  };

  const handleToggleSelectDoc = (id: string) => {
    const newSet = new Set(selectedExportIds);
    if (newSet.has(id)) {
      newSet.delete(id);
    } else {
      newSet.add(id);
    }
    setSelectedExportIds(newSet);
  };

  const handleToggleSelectModule = (moduleDocs: any[]) => {
    const docIds = moduleDocs.map(d => d.id);
    const allSelected = docIds.every(id => selectedExportIds.has(id));
    
    const newSet = new Set(selectedExportIds);
    if (allSelected) {
      docIds.forEach(id => newSet.delete(id));
    } else {
      docIds.forEach(id => newSet.add(id));
    }
    setSelectedExportIds(newSet);
  };

  const handleDiscoverLinks = async () => {
    if (!inputText.trim() || !user) return;
    setIsDiscovering(true);
    setError(null);
    setDiscoveredLinks([]);
    setSelectedLinks([]);
    try {
      const response = await fetch('/api/discover-links', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ url: inputText.trim() })
      });
      if (!response.ok) throw new Error('Failed to discover links');
      const data = await response.json();
      setDiscoveredLinks(data.links);
    } catch (err: any) {
      setError(err.message);
    } finally {
      setIsDiscovering(false);
    }
  };

  const handleBatchConvert = async (mode: 'all' | 'new' | 'cancel' = 'all', isInitialCall = true) => {
    if (selectedLinks.length === 0 || !user) return;
    
    // Check for duplicates if this is the first call
    if (isInitialCall) {
      const duplicates: {title: string, url: string, id: string}[] = [];
      for (const url of selectedLinks) {
        const existing = history.find(d => d.originalContent === url);
        if (existing) {
          duplicates.push({ title: existing.title, url: existing.originalContent, id: existing.id });
        }
      }

      if (duplicates.length > 0) {
        setDuplicateLinks(duplicates);
        setShowUpdateWarning(true);
        return;
      }
    }

    if (mode === 'cancel') {
      setShowUpdateWarning(false);
      return;
    }

    setShowUpdateWarning(false);
    setIsConverting(true);
    setError(null);
    
    // Filter links if mode is 'new'
    const linksToProcess = mode === 'new' 
      ? selectedLinks.filter(url => !history.some(d => d.originalContent === url))
      : selectedLinks;

    if (linksToProcess.length === 0) {
      setIsConverting(false);
      return;
    }

    setBatchProgress({ current: 0, total: linksToProcess.length, status: 'Starting batch...' });

    for (let i = 0; i < linksToProcess.length; i++) {
      const url = linksToProcess[i];
      const linkInfo = discoveredLinks.find(l => l.url === url);
      const existingDoc = history.find(d => d.originalContent === url);
      
      setBatchProgress({ current: i + 1, total: linksToProcess.length, status: `Converting: ${linkInfo?.title || url}` });

      try {
        if (i > 0) await new Promise(resolve => setTimeout(resolve, 1000));

        const fetchRes = await fetch('/api/fetch-url', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ url })
        });
        if (!fetchRes.ok) throw new Error(`Failed to fetch ${url}`);
        const fetchData = await fetchRes.json();

        const result = await convertToMachineActionable(fetchData.text);
        
        const docData: any = {
          title: result.metadata.feature_name,
          industry: result.metadata.industry || 'Retail', // Default to Retail
          module: result.metadata.module,
          subModule: result.metadata.sub_module,
          feature: result.metadata.feature_name,
          content: result.markdown_content,
          voiceDirective: {
            personality: result.voice_directive.personality,
            readingRules: result.voice_directive.reading_rules
          },
          uiMap: result.ui_map,
          changeLog: result.metadata.change_log,
          originalContent: url,
          createdBy: user.uid,
          createdAt: existingDoc ? existingDoc.createdAt : serverTimestamp(),
          updatedAt: serverTimestamp(),
          version: result.metadata.version
        };

        if (existingDoc) {
          await updateDoc(doc(db, 'documents', existingDoc.id), docData);
        } else {
          await addDoc(collection(db, 'documents'), docData);
        }
      } catch (err: any) {
        console.error(`Batch item ${url} failed:`, err);
        if (err.message?.includes("Quota") || err.message?.includes("hạn mức")) {
          setError(err.message);
          setIsConverting(false);
          setBatchProgress(null);
          return; // Stop batch if quota is hit
        }
      }
    }

    setIsConverting(false);
    setBatchProgress(null);
    setDiscoveredLinks([]);
    setSelectedLinks([]);
    setInputText('');
    setActiveTab('history');
  };

  const toggleLinkSelection = (url: string) => {
    setSelectedLinks(prev => 
      prev.includes(url) ? prev.filter(u => u !== url) : [...prev, url]
    );
  };

  const selectAllLinks = () => {
    setSelectedLinks(discoveredLinks.map(l => l.url));
  };

  const deselectAllLinks = () => {
    setSelectedLinks([]);
  };

  const copyToClipboard = (text: string) => {
    navigator.clipboard.writeText(text);
    // Could add a toast here
  };

  const filteredHistory = history.filter(doc => 
    doc.title.toLowerCase().includes(searchQuery.toLowerCase()) ||
    doc.module.toLowerCase().includes(searchQuery.toLowerCase())
  );

  if (loading) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-zinc-950">
        <Loader2 className="w-8 h-8 text-zinc-500 animate-spin" />
      </div>
    );
  }

  if (!user) {
    return (
      <div className="min-h-screen flex flex-col items-center justify-center bg-zinc-950 p-4">
        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          className="max-w-md w-full text-center space-y-8"
        >
          <div className="flex justify-center">
            <div className="w-16 h-16 bg-zinc-900 rounded-2xl flex items-center justify-center border border-zinc-800 shadow-xl">
              <FileText className="w-8 h-8 text-zinc-100" />
            </div>
          </div>
          <div className="space-y-2">
            <h1 className="text-4xl font-display font-bold text-zinc-100">AI Doc Architect</h1>
            <p className="text-zinc-500">Transform user manuals into machine-actionable documentation for AI & RAG systems.</p>
          </div>
          <button 
            onClick={handleLogin}
            className="w-full py-3 px-4 bg-zinc-100 text-zinc-950 rounded-xl font-medium hover:bg-zinc-200 transition-colors flex items-center justify-center gap-2"
          >
            <User className="w-5 h-5" />
            Sign in with Google
          </button>
        </motion.div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-zinc-950 flex overflow-hidden">
      {/* Sidebar */}
      <AnimatePresence>
        {isSidebarOpen && (
          <motion.aside 
            initial={{ x: -300 }}
            animate={{ x: 0 }}
            exit={{ x: -300 }}
            className="w-72 border-r border-zinc-900 bg-zinc-950 flex flex-col z-50 fixed inset-y-0 lg:relative"
          >
            <div className="p-6 flex items-center justify-between">
              <div className="flex items-center gap-3">
                <div className="w-8 h-8 bg-zinc-900 rounded-lg flex items-center justify-center border border-zinc-800">
                  <FileText className="w-4 h-4 text-zinc-100" />
                </div>
                <span className="font-display font-bold text-zinc-100">Architect</span>
              </div>
              <button onClick={() => setIsSidebarOpen(false)} className="lg:hidden text-zinc-500">
                <X className="w-5 h-5" />
              </button>
            </div>

            <nav className="flex-1 px-4 space-y-2">
              <button 
                onClick={() => { setActiveTab('convert'); setSelectedDoc(null); }}
                className={`w-full flex items-center gap-3 px-4 py-2.5 rounded-lg transition-colors ${activeTab === 'convert' ? 'bg-zinc-900 text-zinc-100' : 'text-zinc-500 hover:text-zinc-300 hover:bg-zinc-900/50'}`}
              >
                <Plus className="w-4 h-4" />
                New Conversion
              </button>
              <button 
                onClick={() => setActiveTab('history')}
                className={`w-full flex items-center gap-3 px-4 py-2.5 rounded-lg transition-colors ${activeTab === 'history' ? 'bg-zinc-900 text-zinc-100' : 'text-zinc-500 hover:text-zinc-300 hover:bg-zinc-900/50'}`}
              >
                <History className="w-4 h-4" />
                History
              </button>
              <button 
                onClick={() => setActiveTab('explorer')}
                className={`w-full flex items-center gap-3 px-4 py-2.5 rounded-lg transition-colors ${activeTab === 'explorer' ? 'bg-zinc-900 text-zinc-100' : 'text-zinc-500 hover:text-zinc-300 hover:bg-zinc-900/50'}`}
              >
                <FolderTree className="w-4 h-4" />
                Hierarchy
              </button>
              <button 
                onClick={() => setActiveTab('search')}
                className={`w-full flex items-center gap-3 px-4 py-2.5 rounded-lg transition-colors ${activeTab === 'search' ? 'bg-zinc-900 text-zinc-100' : 'text-zinc-500 hover:text-zinc-300 hover:bg-zinc-900/50'}`}
              >
                <Search className="w-4 h-4" />
                AI Search
              </button>
            </nav>

            <div className="p-4 border-t border-zinc-900">
              <div className="flex items-center gap-3 px-2 py-2">
                <img src={user.photoURL} alt="" className="w-8 h-8 rounded-full border border-zinc-800" referrerPolicy="no-referrer" />
                <div className="flex-1 min-w-0">
                  <p className="text-sm font-medium text-zinc-100 truncate">{user.displayName}</p>
                  <p className="text-xs text-zinc-500 truncate">{user.email}</p>
                </div>
                <button onClick={handleLogout} className="text-zinc-500 hover:text-zinc-300">
                  <LogOut className="w-4 h-4" />
                </button>
              </div>
            </div>
          </motion.aside>
        )}
      </AnimatePresence>

      {/* Main Content */}
      <main className="flex-1 flex flex-col relative overflow-hidden">
        {/* Header */}
        <header className="h-16 border-b border-zinc-900 flex items-center justify-between px-6 bg-zinc-950/50 backdrop-blur-xl sticky top-0 z-40">
          <div className="flex items-center gap-4">
            {!isSidebarOpen && (
              <button onClick={() => setIsSidebarOpen(true)} className="text-zinc-500 hover:text-zinc-300">
                <Menu className="w-5 h-5" />
              </button>
            )}
            <h2 className="text-sm font-medium text-zinc-400 capitalize">
              {activeTab === 'convert' ? 'Convert Document' : activeTab}
            </h2>
          </div>
          <div className="flex items-center gap-4">
            <div className="relative hidden md:block">
              <Search className="w-4 h-4 absolute left-3 top-1/2 -translate-y-1/2 text-zinc-600" />
              <input 
                type="text" 
                placeholder="Search documents..." 
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                className="bg-zinc-900 border border-zinc-800 rounded-full py-1.5 pl-10 pr-4 text-sm text-zinc-300 focus:outline-none focus:ring-1 focus:ring-zinc-700 w-64"
              />
            </div>
          </div>
        </header>

        {/* Content Area */}
        <div className="flex-1 overflow-y-auto p-6">
          <AnimatePresence mode="wait">
            {activeTab === 'search' && (
              <motion.div 
                key="search"
                initial={{ opacity: 0, y: 10 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -10 }}
                className="max-w-4xl mx-auto space-y-8"
              >
                <div className="bg-zinc-900/50 border border-zinc-800 rounded-2xl p-8 space-y-6">
                  <div className="space-y-2">
                    <h2 className="text-2xl font-bold text-zinc-100">AI Knowledge Search</h2>
                    <p className="text-zinc-400">Đặt câu hỏi dựa trên kho tài liệu đã convert để kiểm chứng chất lượng và độ chính xác.</p>
                  </div>

                  <div className="flex gap-4">
                    <div className="relative flex-1">
                      <Search className="absolute left-4 top-1/2 -translate-y-1/2 w-5 h-5 text-zinc-500" />
                      <input
                        type="text"
                        value={aiSearchQuery}
                        onChange={(e) => setAiSearchQuery(e.target.value)}
                        onKeyDown={(e) => e.key === 'Enter' && handleAiSearch()}
                        placeholder="Ví dụ: Làm thế nào để thiết lập khuyến mãi cho cửa hàng thời trang?"
                        className="w-full bg-zinc-950 border border-zinc-800 rounded-xl py-4 pl-12 pr-4 text-zinc-100 focus:outline-none focus:ring-2 focus:ring-amber-500/50 transition-all"
                      />
                    </div>
                    <button
                      onClick={handleAiSearch}
                      disabled={isAiSearching || !aiSearchQuery.trim()}
                      className="px-8 py-4 bg-amber-500 text-black font-bold rounded-xl hover:bg-amber-400 transition-all disabled:opacity-50 flex items-center gap-2"
                    >
                      {isAiSearching ? <Loader2 className="w-5 h-5 animate-spin" /> : <Send className="w-5 h-5" />}
                      Hỏi AI
                    </button>
                  </div>
                </div>

                {isAiSearching && (
                  <div className="flex flex-col items-center justify-center py-12 space-y-4">
                    <Loader2 className="w-12 h-12 text-amber-500 animate-spin" />
                    <p className="text-zinc-400 animate-pulse">Đang truy xuất kho tri thức của bạn...</p>
                  </div>
                )}

                {aiSearchResult && (
                  <div className="space-y-6">
                    <div className="bg-zinc-900 border border-zinc-800 rounded-2xl p-8 space-y-6">
                      <div className="flex items-center gap-2 text-amber-500 font-medium">
                        <MessageSquare className="w-5 h-5" />
                        AI Response
                      </div>
                      <div className="prose prose-invert max-w-none">
                        <ReactMarkdown remarkPlugins={[remarkGfm]}>{aiSearchResult.answer}</ReactMarkdown>
                      </div>
                    </div>

                    <div className="space-y-4">
                      <div className="flex items-center gap-2 text-zinc-400 font-medium px-2">
                        <BookOpen className="w-4 h-4" />
                        Nguồn & Minh chứng (Sources)
                      </div>
                      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                        {aiSearchResult.sources.map((source, idx) => (
                          <div 
                            key={idx}
                            onClick={() => {
                              setSelectedDoc(source);
                              setActiveTab('history');
                            }}
                            className="bg-zinc-900/30 border border-zinc-800/50 p-4 rounded-xl hover:bg-zinc-800/50 transition-all cursor-pointer group"
                          >
                            <div className="text-amber-500 text-sm font-medium mb-1">{source.industry}</div>
                            <div className="text-zinc-100 font-medium group-hover:text-amber-400 transition-colors">{source.title}</div>
                            <div className="text-zinc-500 text-xs mt-2 flex items-center gap-1">
                              <FileText className="w-3 h-3" />
                              {source.module} › {source.subModule}
                            </div>
                          </div>
                        ))}
                      </div>
                    </div>
                  </div>
                )}

                {!aiSearchResult && !isAiSearching && history.length === 0 && (
                  <div className="text-center py-20 bg-zinc-900/20 border border-dashed border-zinc-800 rounded-2xl">
                    <BookOpen className="w-12 h-12 text-zinc-700 mx-auto mb-4" />
                    <p className="text-zinc-500">Chưa có tài liệu nào. Hãy convert tài liệu trước để xây dựng kho tri thức.</p>
                  </div>
                )}
              </motion.div>
            )}

            {activeTab === 'convert' && !selectedDoc && (
              <motion.div 
                key="convert"
                initial={{ opacity: 0, y: 10 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -10 }}
                className="max-w-4xl mx-auto space-y-8"
              >
                {!convertedDoc ? (
                  <div className="space-y-6">
                    <div className="space-y-2">
                      <h3 className="text-2xl font-display font-bold text-zinc-100">New Conversion</h3>
                      <p className="text-zinc-500 text-sm">Paste your user manual content or a URL below to convert it into machine-actionable documentation.</p>
                    </div>
                    {error && (
                      <div className="bg-red-900/20 border border-red-900/50 p-4 rounded-xl flex items-center justify-between gap-3 text-red-400 text-sm">
                        <div className="flex items-center gap-3">
                          <AlertCircle className="w-5 h-5 flex-shrink-0" />
                          {error}
                        </div>
                        <button onClick={() => setError(null)} className="text-red-400/50 hover:text-red-400 transition-colors">
                          <X className="w-4 h-4" />
                        </button>
                      </div>
                    )}
                    <div className="relative group">
                      {ocrProgress !== null && (
                        <div className="absolute inset-0 bg-zinc-950/80 backdrop-blur-sm rounded-2xl flex flex-col items-center justify-center z-10 p-8">
                          <div className="w-full max-w-xs space-y-4">
                            <div className="flex items-center justify-between text-sm font-medium">
                              <span className="text-zinc-100">Đang nhận diện chữ viết (OCR)...</span>
                              <span className="text-amber-500">{ocrProgress}%</span>
                            </div>
                            <div className="w-full h-2 bg-zinc-800 rounded-full overflow-hidden">
                              <motion.div 
                                className="h-full bg-amber-500"
                                initial={{ width: 0 }}
                                animate={{ width: `${ocrProgress}%` }}
                              />
                            </div>
                            <p className="text-xs text-zinc-500 text-center">
                              Vui lòng đợi, chúng tôi đang xử lý file PDF dạng ảnh quét của bạn.
                            </p>
                          </div>
                        </div>
                      )}
                      <textarea 
                        value={inputText}
                        onChange={(e) => setInputText(e.target.value)}
                        placeholder="Paste user manual content or a URL here..."
                        className="w-full h-96 bg-zinc-900/50 border border-zinc-800 rounded-2xl p-6 text-zinc-300 focus:outline-none focus:ring-1 focus:ring-zinc-700 resize-none transition-all"
                      />
                      
                      <div className="absolute top-4 right-4">
                        <input 
                          type="file" 
                          ref={fileInputRef}
                          onChange={handleFileUpload}
                          accept=".pdf,.docx,.txt"
                          className="hidden"
                        />
                        <button 
                          onClick={() => fileInputRef.current?.click()}
                          disabled={isUploading || isConverting}
                          className="p-2 bg-zinc-800 text-zinc-400 hover:text-zinc-100 rounded-lg border border-zinc-700 transition-all flex items-center gap-2 text-xs font-medium"
                          title="Upload PDF, DOCX or TXT"
                        >
                          {isUploading ? (
                            <Loader2 className="w-4 h-4 animate-spin" />
                          ) : (
                            <FileText className="w-4 h-4" />
                          )}
                          {isUploading ? 'Processing...' : 'Upload File'}
                        </button>
                      </div>

                      <div className="absolute bottom-4 right-4 flex items-center gap-3">
                        {inputText.startsWith('http') && (
                          <button 
                            onClick={handleDiscoverLinks}
                            disabled={isDiscovering || isConverting}
                            className="px-6 py-2 bg-zinc-800 text-zinc-300 border border-zinc-700 rounded-xl font-medium hover:bg-zinc-700 disabled:opacity-50 transition-all flex items-center gap-2"
                          >
                            {isDiscovering ? (
                              <Loader2 className="w-4 h-4 animate-spin" />
                            ) : (
                              <Search className="w-4 h-4" />
                            )}
                            Discover Links
                          </button>
                        )}
                        <button 
                          onClick={handleConvert}
                          disabled={isConverting || isDiscovering || !inputText.trim()}
                          className="px-6 py-2 bg-zinc-100 text-zinc-950 rounded-xl font-medium hover:bg-zinc-200 disabled:opacity-50 disabled:cursor-not-allowed transition-all flex items-center gap-2"
                        >
                          {isConverting ? (
                            <>
                              <Loader2 className="w-4 h-4 animate-spin" />
                              Architecting...
                            </>
                          ) : (
                            <>
                              <Upload className="w-4 h-4" />
                              Convert Now
                            </>
                          )}
                        </button>
                      </div>
                    </div>

                    {/* Update Warning Modal */}
                    {showUpdateWarning && (
                      <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/80 backdrop-blur-sm">
                        <motion.div 
                          initial={{ scale: 0.9, opacity: 0 }}
                          animate={{ scale: 1, opacity: 1 }}
                          className="bg-zinc-900 border border-zinc-800 rounded-3xl p-8 max-w-lg w-full space-y-6 shadow-2xl"
                        >
                          <div className="flex items-center gap-4 text-amber-400">
                            <div className="p-3 bg-amber-400/10 rounded-2xl">
                              <AlertCircle className="w-8 h-8" />
                            </div>
                            <div>
                              <h3 className="text-xl font-bold text-zinc-100">Duplicate Links Detected</h3>
                              <p className="text-zinc-500 text-sm">Some of the selected links have already been converted.</p>
                            </div>
                          </div>
                          
                          <div className="bg-zinc-950 rounded-2xl border border-zinc-800 max-h-48 overflow-y-auto p-4 space-y-2">
                            {duplicateLinks.map((link, idx) => (
                              <div key={idx} className="flex items-center gap-3 text-xs text-zinc-400">
                                <CheckCircle2 className="w-3 h-3 text-amber-500" />
                                <span className="truncate">{link.title}</span>
                              </div>
                            ))}
                          </div>

                          <p className="text-zinc-400 text-sm">How would you like to handle these existing documents?</p>

                          <div className="flex flex-col gap-3">
                            <button 
                              onClick={() => handleBatchConvert('all', false)}
                              className="w-full px-6 py-3 bg-zinc-100 text-zinc-950 rounded-xl font-medium hover:bg-zinc-200 transition-all flex items-center justify-center gap-2"
                            >
                              <Plus className="w-4 h-4" />
                              Update All (Overwrite Existing)
                            </button>
                            <button 
                              onClick={() => handleBatchConvert('new', false)}
                              className="w-full px-6 py-3 bg-zinc-800 text-zinc-100 border border-zinc-700 rounded-xl font-medium hover:bg-zinc-700 transition-all flex items-center justify-center gap-2"
                            >
                              <CheckCircle2 className="w-4 h-4" />
                              Skip Duplicates (Only Add New)
                            </button>
                            <button 
                              onClick={() => setShowUpdateWarning(false)}
                              className="w-full px-6 py-3 bg-transparent text-zinc-500 rounded-xl font-medium hover:text-zinc-300 transition-all"
                            >
                              Cancel & Go Back
                            </button>
                          </div>
                        </motion.div>
                      </div>
                    )}

                    {/* Discovered Links List */}
                    {discoveredLinks.length > 0 && (
                      <motion.div 
                        initial={{ opacity: 0, height: 0 }}
                        animate={{ opacity: 1, height: 'auto' }}
                        className="bg-zinc-900/50 border border-zinc-800 rounded-2xl overflow-hidden"
                      >
                        <div className="p-4 bg-zinc-900/80 border-b border-zinc-800 flex items-center justify-between">
                          <h4 className="text-sm font-bold text-zinc-300 uppercase tracking-wider">Discovered Documents ({discoveredLinks.length})</h4>
                          <div className="flex items-center gap-3">
                            <button onClick={selectAllLinks} className="text-xs text-zinc-500 hover:text-zinc-300">Select All</button>
                            <button onClick={deselectAllLinks} className="text-xs text-zinc-500 hover:text-zinc-300">Deselect All</button>
                          </div>
                        </div>
                        <div className="max-h-96 overflow-y-auto p-2 space-y-1">
                          {discoveredLinks.map((link, idx) => (
                            <div 
                              key={idx} 
                              onClick={() => toggleLinkSelection(link.url)}
                              className={`flex items-center gap-3 p-3 rounded-lg cursor-pointer transition-colors ${selectedLinks.includes(link.url) ? 'bg-zinc-800 text-zinc-100' : 'hover:bg-zinc-900/50 text-zinc-500'}`}
                            >
                              <div className={`w-4 h-4 rounded border flex items-center justify-center ${selectedLinks.includes(link.url) ? 'bg-zinc-100 border-zinc-100' : 'border-zinc-700'}`}>
                                {selectedLinks.includes(link.url) && <CheckCircle2 className="w-3 h-3 text-zinc-950" />}
                              </div>
                              <div className="flex-1 min-w-0">
                                <p className="text-sm font-medium truncate">{link.title}</p>
                                <p className="text-[10px] opacity-50 truncate">{link.url}</p>
                              </div>
                            </div>
                          ))}
                        </div>
                        <div className="p-4 bg-zinc-900/80 border-t border-zinc-800 flex items-center justify-between">
                          <p className="text-xs text-zinc-500">{selectedLinks.length} items selected</p>
                          <button 
                            onClick={() => handleBatchConvert('all', true)}
                            disabled={selectedLinks.length === 0 || isConverting}
                            className="px-6 py-2 bg-zinc-100 text-zinc-950 rounded-xl font-medium hover:bg-zinc-200 disabled:opacity-50 transition-all flex items-center gap-2"
                          >
                            {isConverting ? <Loader2 className="w-4 h-4 animate-spin" /> : <Plus className="w-4 h-4" />}
                            Batch Convert Selected
                          </button>
                        </div>
                      </motion.div>
                    )}

                    {/* Batch Progress */}
                    {batchProgress && (
                      <div className="bg-zinc-900 border border-zinc-800 p-6 rounded-2xl space-y-4">
                        <div className="flex items-center justify-between text-sm">
                          <span className="text-zinc-400 font-medium">{batchProgress.status}</span>
                          <span className="text-zinc-500">{batchProgress.current} / {batchProgress.total}</span>
                        </div>
                        <div className="h-2 bg-zinc-950 rounded-full overflow-hidden border border-zinc-800">
                          <motion.div 
                            initial={{ width: 0 }}
                            animate={{ width: `${(batchProgress.current / batchProgress.total) * 100}%` }}
                            className="h-full bg-zinc-100"
                          />
                        </div>
                      </div>
                    )}
                  </div>
                ) : (
                  <div className="space-y-6">
                    <div className="flex items-center justify-between">
                      <div className="space-y-1">
                        <div className="flex items-center gap-2 text-xs font-mono text-zinc-500 uppercase tracking-wider">
                          <span>{convertedDoc.module}</span>
                          <ChevronRight className="w-3 h-3" />
                          <span>{convertedDoc.subModule}</span>
                        </div>
                        <h3 className="text-2xl font-display font-bold text-zinc-100">{convertedDoc.title}</h3>
                        <div className="flex items-center gap-2 mt-2">
                          <span className="text-[10px] text-zinc-600 uppercase font-bold">Industry:</span>
                          <select 
                            value={convertedDoc.industry || 'Retail'}
                            onChange={(e) => handleUpdateIndustry(convertedDoc.id, e.target.value)}
                            className="bg-zinc-900 border border-zinc-800 rounded px-2 py-0.5 text-[10px] text-zinc-400 focus:outline-none focus:ring-1 focus:ring-zinc-700"
                          >
                            <option value="Retail">Retail</option>
                            <option value="FnB">FnB</option>
                            <option value="Spa">Spa</option>
                            <option value="Hotel">Hotel</option>
                            <option value="Others">Others</option>
                          </select>
                        </div>
                        {convertedDoc.originalContent?.startsWith('http') && (
                          <a 
                            href={convertedDoc.originalContent} 
                            target="_blank" 
                            rel="noopener noreferrer"
                            className="inline-flex items-center gap-1.5 text-xs text-zinc-500 hover:text-zinc-300 transition-colors mt-1 group"
                          >
                            <ExternalLink className="w-3 h-3" />
                            View Original Source
                          </a>
                        )}
                      </div>
                      <div className="flex items-center gap-2">
                        <button 
                          onClick={() => handleResync(convertedDoc)}
                          disabled={isConverting}
                          className="p-2 text-zinc-500 hover:text-zinc-300 hover:bg-zinc-900 rounded-lg flex items-center gap-2"
                          title="Update Glossary & Standards"
                        >
                          {isConverting ? <Loader2 className="w-5 h-5 animate-spin" /> : <RefreshCcw className="w-5 h-5" />}
                        </button>
                        <button 
                          onClick={() => setConvertedDoc(null)}
                          className="p-2 text-zinc-500 hover:text-zinc-300 hover:bg-zinc-900 rounded-lg"
                        >
                          <Plus className="w-5 h-5" />
                        </button>
                        <button 
                          onClick={() => copyToClipboard(convertedDoc.convertedMarkdown)}
                          className="p-2 text-zinc-500 hover:text-zinc-300 hover:bg-zinc-900 rounded-lg"
                        >
                          <Copy className="w-5 h-5" />
                        </button>
                      </div>
                    </div>
                    <div className="bg-zinc-900/50 border border-zinc-800 rounded-2xl p-8 space-y-8">
                      <div className="markdown-body">
                        <ReactMarkdown remarkPlugins={[remarkGfm]}>{convertedDoc.content}</ReactMarkdown>
                      </div>

                      {/* Advanced Metadata Display */}
                      <div className="grid grid-cols-1 md:grid-cols-2 gap-6 pt-8 border-t border-zinc-800">
                        <div className="space-y-4">
                          <h4 className="flex items-center gap-2 text-sm font-bold text-zinc-300 uppercase tracking-wider">
                            <User className="w-4 h-4 text-zinc-500" />
                            Voice Directive (ElevenLabs)
                          </h4>
                          <div className="bg-zinc-950 p-4 rounded-xl border border-zinc-800 space-y-2">
                            <p className="text-xs text-zinc-400"><span className="text-zinc-500">Personality:</span> {convertedDoc.voiceDirective?.personality}</p>
                            <p className="text-xs text-zinc-400"><span className="text-zinc-500">Rules:</span> {convertedDoc.voiceDirective?.readingRules}</p>
                          </div>
                        </div>
                        <div className="space-y-4">
                          <h4 className="flex items-center gap-2 text-sm font-bold text-zinc-300 uppercase tracking-wider">
                            <Layout className="w-4 h-4 text-zinc-500" />
                            UI Map
                          </h4>
                          <div className="bg-zinc-950 p-4 rounded-xl border border-zinc-800">
                            <ul className="space-y-2">
                              {convertedDoc.uiMap?.map((item: any, idx: number) => (
                                <li key={idx} className="text-xs text-zinc-400 flex items-center gap-2">
                                  <span className="w-1.5 h-1.5 rounded-full bg-zinc-700" />
                                  <span className="text-zinc-200 font-medium">{item.element}</span>
                                  <span className="text-zinc-600">@</span>
                                  <span>{item.location}</span>
                                  <span className="px-1.5 py-0.5 bg-zinc-900 rounded text-[10px] text-zinc-500">{item.visual_cue}</span>
                                </li>
                              ))}
                            </ul>
                          </div>
                        </div>
                      </div>
                    </div>
                  </div>
                )}
              </motion.div>
            )}

            {(activeTab === 'history' || (activeTab === 'convert' && selectedDoc)) && (
              <motion.div 
                key="history"
                initial={{ opacity: 0, y: 10 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -10 }}
                className="max-w-6xl mx-auto"
              >
                {selectedDoc ? (
                  <div className="space-y-6">
                    <button 
                      onClick={() => setSelectedDoc(null)}
                      className="flex items-center gap-2 text-zinc-500 hover:text-zinc-300 mb-4"
                    >
                      <ChevronRight className="w-4 h-4 rotate-180" />
                      Back to History
                    </button>
                    <div className="flex items-center justify-between">
                      <div className="space-y-1">
                        <div className="flex items-center gap-2 text-xs font-mono text-zinc-500 uppercase tracking-wider">
                          <span>{selectedDoc.module}</span>
                          <ChevronRight className="w-3 h-3" />
                          <span>{selectedDoc.subModule}</span>
                        </div>
                        <h3 className="text-2xl font-display font-bold text-zinc-100">{selectedDoc.title}</h3>
                        <div className="flex items-center gap-2 mt-2">
                          <span className="text-[10px] text-zinc-600 uppercase font-bold">Industry:</span>
                          <select 
                            value={selectedDoc.industry || 'Retail'}
                            onChange={(e) => handleUpdateIndustry(selectedDoc.id, e.target.value)}
                            className="bg-zinc-900 border border-zinc-800 rounded px-2 py-0.5 text-[10px] text-zinc-400 focus:outline-none focus:ring-1 focus:ring-zinc-700"
                          >
                            <option value="Retail">Retail</option>
                            <option value="FnB">FnB</option>
                            <option value="Spa">Spa</option>
                            <option value="Hotel">Hotel</option>
                            <option value="Others">Others</option>
                          </select>
                        </div>
                        {selectedDoc.originalContent?.startsWith('http') && (
                          <a 
                            href={selectedDoc.originalContent} 
                            target="_blank" 
                            rel="noopener noreferrer"
                            className="inline-flex items-center gap-1.5 text-xs text-zinc-500 hover:text-zinc-300 transition-colors mt-1 group"
                          >
                            <ExternalLink className="w-3 h-3" />
                            View Original Source
                          </a>
                        )}
                        <p className="text-xs text-zinc-600">Converted on {new Date(selectedDoc.createdAt?.toDate()).toLocaleString()}</p>
                      </div>
                      <div className="flex items-center gap-2">
                        <button 
                          onClick={() => handleResync(selectedDoc)}
                          disabled={isConverting}
                          className="flex items-center gap-2 px-4 py-2 bg-zinc-900 text-zinc-300 rounded-lg border border-zinc-800 hover:bg-zinc-800 transition-colors disabled:opacity-50"
                        >
                          {isConverting ? <Loader2 className="w-4 h-4 animate-spin" /> : <RefreshCcw className="w-4 h-4" />}
                          Update Glossary
                        </button>
                        <button 
                          onClick={() => {
                            setInputText(selectedDoc.originalContent);
                            setActiveTab('convert');
                            setSelectedDoc(null);
                          }}
                          disabled={isConverting}
                          className="flex items-center gap-2 px-4 py-2 bg-amber-500/10 text-amber-500 rounded-lg border border-amber-500/20 hover:bg-amber-500/20 transition-colors disabled:opacity-50"
                          title="Optimize for AI Voice & Chat"
                        >
                          <RefreshCcw className="w-4 h-4" />
                          Optimize for Voice
                        </button>
                        <button 
                          onClick={() => copyToClipboard(selectedDoc.content)}
                          className="flex items-center gap-2 px-4 py-2 bg-zinc-900 text-zinc-300 rounded-lg border border-zinc-800 hover:bg-zinc-800 transition-colors"
                        >
                          <Copy className="w-4 h-4" />
                          Copy Markdown
                        </button>
                      </div>
                    </div>
                    <div className="bg-zinc-900/50 border border-zinc-800 rounded-2xl p-8">
                      <div className="markdown-body">
                        <ReactMarkdown remarkPlugins={[remarkGfm]}>{selectedDoc.content}</ReactMarkdown>
                      </div>
                    </div>
                  </div>
                ) : (
                  <div className="space-y-6">
                    <div className="flex items-center justify-between mb-6">
                      <div className="space-y-1">
                        <h3 className="text-xl font-bold text-zinc-100">Lịch sử tài liệu</h3>
                        <p className="text-sm text-zinc-500">Quản lý và tối ưu hóa các tài liệu đã convert.</p>
                      </div>
                      {history.length > 0 && (
                        <button
                          onClick={handleStandardizeAll}
                          disabled={isBatchStandardizing}
                          className="flex items-center gap-2 px-4 py-2 bg-amber-500 text-black rounded-lg font-bold hover:bg-amber-400 transition-all disabled:opacity-50 shadow-lg shadow-amber-500/20"
                        >
                          {isBatchStandardizing ? (
                            <Loader2 className="w-4 h-4 animate-spin" />
                          ) : (
                            <RefreshCcw className="w-4 h-4" />
                          )}
                          Chuẩn hóa toàn bộ cho AI Voice
                        </button>
                      )}
                    </div>

                    {isBatchStandardizing && standardizeProgress && (
                      <div className="bg-zinc-900 border border-amber-500/30 rounded-2xl p-6 mb-8">
                        <div className="flex items-center justify-between mb-4">
                          <div className="flex items-center gap-3">
                            <div className="p-2 bg-amber-500/10 rounded-lg">
                              <Loader2 className="w-5 h-5 text-amber-500 animate-spin" />
                            </div>
                            <div>
                              <p className="text-sm font-bold text-zinc-100">Đang chuẩn hóa hàng loạt...</p>
                              <p className="text-xs text-zinc-500">Vui lòng không đóng trình duyệt.</p>
                            </div>
                          </div>
                          <div className="flex items-center gap-4">
                            <div className="text-right">
                              <p className="text-sm font-mono text-amber-500">{Math.round((standardizeProgress.current / standardizeProgress.total) * 100)}%</p>
                              <p className="text-xs text-zinc-600">{standardizeProgress.current} / {standardizeProgress.total}</p>
                            </div>
                            <button 
                              onClick={() => cancelBatchRef.current = true}
                              className="px-3 py-1 bg-zinc-800 text-zinc-400 hover:text-red-400 hover:bg-red-400/10 rounded-lg text-xs transition-all"
                            >
                              Dừng lại
                            </button>
                          </div>
                        </div>
                        <div className="w-full h-2 bg-zinc-800 rounded-full overflow-hidden">
                          <motion.div 
                            className="h-full bg-amber-500"
                            initial={{ width: 0 }}
                            animate={{ width: `${(standardizeProgress.current / standardizeProgress.total) * 100}%` }}
                          />
                        </div>
                      </div>
                    )}

                    <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
                      {filteredHistory.map((doc) => (
                        <motion.div 
                          key={doc.id}
                          layoutId={doc.id}
                          onClick={() => setSelectedDoc(doc)}
                          className="bg-zinc-900/50 border border-zinc-800 p-5 rounded-xl hover:border-zinc-700 cursor-pointer transition-all group"
                        >
                          <div className="flex items-start justify-between mb-3">
                            <div className="w-10 h-10 bg-zinc-800 rounded-lg flex items-center justify-center border border-zinc-700 group-hover:bg-zinc-700 transition-colors">
                              <FileText className="w-5 h-5 text-zinc-400" />
                            </div>
                            <span className="text-[10px] font-mono text-zinc-600 uppercase tracking-widest">{doc.feature}</span>
                          </div>
                          <h4 className="font-display font-bold text-zinc-100 mb-1 truncate">{doc.title}</h4>
                          <p className="text-xs text-zinc-500 mb-4 line-clamp-2">{doc.module} • {doc.subModule}</p>
                          <div className="flex items-center justify-between pt-4 border-t border-zinc-800/50">
                            <span className="text-[10px] text-zinc-600">{new Date(doc.createdAt?.toDate()).toLocaleDateString()}</span>
                            <ChevronRight className="w-4 h-4 text-zinc-700 group-hover:text-zinc-400 transition-colors" />
                          </div>
                        </motion.div>
                      ))}
                      {filteredHistory.length === 0 && (
                        <div className="col-span-full py-20 text-center space-y-4">
                          <div className="flex justify-center">
                            <History className="w-12 h-12 text-zinc-800" />
                          </div>
                          <p className="text-zinc-500">No documents found in your history.</p>
                        </div>
                      )}
                    </div>
                  </div>
                )}
              </motion.div>
            )}

            {activeTab === 'explorer' && (
              <motion.div 
                key="explorer"
                initial={{ opacity: 0, y: 10 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -10 }}
                className="max-w-4xl mx-auto"
              >
                <div className="space-y-6">
                  <div className="flex flex-col md:flex-row md:items-end justify-between gap-4">
                    <div className="space-y-2">
                      <h3 className="text-2xl font-display font-bold text-zinc-100">Hierarchy Explorer</h3>
                      <p className="text-zinc-500 text-sm">Browse your documentation organized by Module and Sub-module.</p>
                    </div>
                    
                    {history.length > 0 && (
                      <div className="flex items-center gap-3">
                        <button 
                          onClick={handleToggleSelectAll}
                          className="text-xs font-medium text-zinc-500 hover:text-zinc-300 transition-colors"
                        >
                          {selectedExportIds.size === history.length ? 'Deselect All' : 'Select All'}
                        </button>
                        <div className="h-4 w-px bg-zinc-800" />
                        <div className="flex items-center gap-2">
                          <span className="text-xs text-zinc-600">{selectedExportIds.size} selected</span>
                          <div className="flex items-center bg-zinc-900 border border-zinc-800 rounded-lg overflow-hidden">
                            <button 
                              onClick={() => handleBatchExport('txt')}
                              disabled={selectedExportIds.size === 0 || isExporting}
                              className="px-3 py-1.5 text-xs font-medium text-zinc-400 hover:text-zinc-100 hover:bg-zinc-800 border-r border-zinc-800 disabled:opacity-50 transition-all"
                            >
                              TXT
                            </button>
                            <button 
                              onClick={() => handleBatchExport('docx')}
                              disabled={selectedExportIds.size === 0 || isExporting}
                              className="px-3 py-1.5 text-xs font-medium text-zinc-400 hover:text-zinc-100 hover:bg-zinc-800 border-r border-zinc-800 disabled:opacity-50 transition-all"
                            >
                              DOCX
                            </button>
                            <button 
                              onClick={() => handleBatchExport('pdf')}
                              disabled={selectedExportIds.size === 0 || isExporting}
                              className="px-3 py-1.5 text-xs font-medium text-zinc-400 hover:text-zinc-100 hover:bg-zinc-800 disabled:opacity-50 transition-all flex items-center gap-2"
                            >
                              {isExporting ? <Loader2 className="w-3 h-3 animate-spin" /> : <Download className="w-3 h-3" />}
                              PDF
                            </button>
                          </div>
                          <button 
                            onClick={handleBatchStandardize}
                            disabled={selectedExportIds.size === 0 || isConverting}
                            className="px-3 py-1.5 text-xs font-medium bg-amber-500/10 text-amber-500 hover:bg-amber-500/20 border border-amber-500/20 rounded-lg disabled:opacity-50 transition-all flex items-center gap-2"
                          >
                            {isConverting ? <Loader2 className="w-3 h-3 animate-spin" /> : <RefreshCcw className="w-3 h-3" />}
                            Standardize & Add Glossary
                          </button>
                        </div>
                      </div>
                    )}
                  </div>
                  <div className="space-y-8">
                    {/* Industry-based grouped view */}
                    {Object.entries(
                      history.reduce((acc, doc) => {
                        let industry = doc.industry;
                        
                        // Heuristic for legacy docs or misclassified ones
                        if (!industry || industry === 'Others') {
                          const title = doc.title.toLowerCase();
                          const content = doc.content.toLowerCase();
                          if (title.includes('knote') || content.includes('knote')) {
                            industry = 'Others';
                          } else {
                            // Default legacy to Retail as per user request
                            industry = 'Retail';
                          }
                        }
                        
                        if (!acc[industry]) acc[industry] = {};
                        if (!acc[industry][doc.module]) acc[industry][doc.module] = {};
                        if (!acc[industry][doc.module][doc.subModule]) acc[industry][doc.module][doc.subModule] = [];
                        acc[industry][doc.module][doc.subModule].push(doc);
                        return acc;
                      }, {} as any)
                    ).map(([industry, modules]: [string, any]) => {
                      const getIndustryIcon = (name: string) => {
                        const n = name.toLowerCase();
                        if (n.includes('retail')) return <Search className="w-5 h-5 text-blue-400" />;
                        if (n.includes('fnb')) return <RefreshCcw className="w-5 h-5 text-orange-400" />;
                        if (n.includes('booking')) return <History className="w-5 h-5 text-purple-400" />;
                        return <FolderTree className="w-5 h-5 text-zinc-500" />;
                      };

                      return (
                        <div key={industry} className="space-y-4">
                          <div className="flex items-center gap-3 px-2">
                            <div className="p-2 bg-zinc-900 rounded-lg border border-zinc-800">
                              {getIndustryIcon(industry)}
                            </div>
                            <h3 className="text-xl font-display font-bold text-zinc-100 uppercase tracking-wider">{industry}</h3>
                          </div>
                          
                          <div className="space-y-4 pl-6 border-l border-zinc-900 ml-4">
                            {Object.entries(modules).map(([module, subModules]: [string, any]) => {
                              const allModuleDocs = Object.values(subModules).flat() as any[];
                              const isModuleAllSelected = allModuleDocs.every(d => selectedExportIds.has(d.id));
                              
                              return (
                                <div key={module} className="bg-zinc-900/30 border border-zinc-900 rounded-xl overflow-hidden">
                                  <div className="px-5 py-3 bg-zinc-900/50 border-b border-zinc-900 flex items-center justify-between">
                                    <div className="flex items-center gap-3">
                                      <Layout className="w-4 h-4 text-zinc-500" />
                                      <span className="font-display font-bold text-zinc-200">{module}</span>
                                    </div>
                                    <button 
                                      onClick={() => handleToggleSelectModule(allModuleDocs)}
                                      className={`text-[10px] uppercase tracking-wider font-bold transition-colors px-2 py-1 rounded border ${isModuleAllSelected ? 'bg-zinc-100 border-zinc-100 text-zinc-950' : 'text-zinc-500 border-zinc-800 hover:text-zinc-300 hover:border-zinc-700'}`}
                                    >
                                      {isModuleAllSelected ? 'Deselect Module' : 'Select Module'}
                                    </button>
                                  </div>
                                  <div className="p-4 space-y-4">
                                    {Object.entries(subModules).map(([subModule, docs]: [string, any]) => (
                                      <div key={subModule} className="space-y-2">
                                        <div className="flex items-center gap-2 text-xs font-medium text-zinc-500 px-2">
                                          <ChevronDown className="w-3 h-3" />
                                          {subModule}
                                        </div>
                                        <div className="grid grid-cols-1 sm:grid-cols-2 gap-2 pl-4">
                                          {docs.map((doc: any) => (
                                            <div 
                                              key={doc.id}
                                              className="flex items-center gap-2 group"
                                            >
                                              <button 
                                                onClick={() => handleToggleSelectDoc(doc.id)}
                                                className={`w-5 h-5 rounded border flex-shrink-0 flex items-center justify-center transition-all ${selectedExportIds.has(doc.id) ? 'bg-zinc-100 border-zinc-100 text-zinc-950' : 'border-zinc-800 hover:border-zinc-700'}`}
                                              >
                                                {selectedExportIds.has(doc.id) && <CheckCircle2 className="w-3.5 h-3.5" />}
                                              </button>
                                              <button 
                                                onClick={() => { setSelectedDoc(doc); setActiveTab('convert'); }}
                                                className="flex-1 text-left px-3 py-2 rounded-lg bg-zinc-900/50 border border-zinc-800/50 hover:border-zinc-700 text-sm text-zinc-400 hover:text-zinc-200 transition-all flex items-center justify-between"
                                              >
                                                <div className="flex items-center gap-2 truncate">
                                                  <span className="truncate">{doc.title}</span>
                                                  {doc.content.includes('## 22. QUALITY SCORE') ? (
                                                    <span className="flex-shrink-0 px-1.5 py-0.5 rounded-full bg-emerald-500/10 text-emerald-500 text-[8px] font-bold uppercase tracking-wider border border-emerald-500/20">
                                                      New
                                                    </span>
                                                  ) : (
                                                    <span className="flex-shrink-0 px-1.5 py-0.5 rounded-full bg-amber-500/10 text-amber-500 text-[8px] font-bold uppercase tracking-wider border border-amber-500/20">
                                                      Old
                                                    </span>
                                                  )}
                                                </div>
                                                <ChevronRight className="w-3 h-3 opacity-0 group-hover:opacity-100 transition-opacity" />
                                              </button>
                                            </div>
                                          ))}
                                        </div>
                                      </div>
                                    ))}
                                  </div>
                                </div>
                              );
                            })}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              </motion.div>
            )}
          </AnimatePresence>
        </div>
      </main>
    </div>
  );
}
