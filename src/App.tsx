/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useMemo } from 'react';
import { 
  auth, 
  db, 
  googleProvider, 
  googleSheetsProvider,
  GoogleAuthProvider,
  signInWithPopup, 
  signOut, 
  onAuthStateChanged, 
  collection, 
  doc, 
  setDoc, 
  getDoc, 
  getDocs, 
  query, 
  where, 
  onSnapshot, 
  addDoc, 
  updateDoc, 
  deleteDoc,
  getDocFromServer,
  handleFirestoreError,
  OperationType,
  writeBatch
} from './firebase';
import * as XLSX from 'xlsx';
import { 
  Library, 
  BookOpen, 
  Search, 
  Plus, 
  RefreshCw, 
  User, 
  LogOut, 
  CheckCircle2, 
  AlertCircle, 
  History,
  BookMarked,
  ChevronRight,
  Trash2,
  Loader2,
  Upload,
  FileSpreadsheet,
  FileText,
  X,
  Send,
  ShieldAlert
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { format, parseISO, isAfter, isBefore, startOfDay } from 'date-fns';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';

import { SEOUL_LIBRARIES } from './constants';

const FIRESTORE_RULES_TEXT = `rules_version = '2';
service cloud.firestore {
  match /databases/{database}/documents {
    
    function isAuthenticated() {
      return request.auth != null;
    }

    match /users/{uid} {
      allow read: if isAuthenticated();
      allow create, update: if isAuthenticated() && request.auth.uid == uid;
      allow delete: if false;
    }

    match /library_accounts/{accountId} {
      allow read: if isAuthenticated() && (resource == null || resource.data.uid == request.auth.uid);
      allow create: if isAuthenticated() && request.resource.data.uid == request.auth.uid;
      allow update: if isAuthenticated() && resource.data.uid == request.auth.uid && request.resource.data.uid == request.auth.uid;
      allow delete: if isAuthenticated() && resource.data.uid == request.auth.uid;
    }

    match /loans/{loanId} {
      allow read, write: if isAuthenticated();
    }

    match /test/{documentId} {
      allow read: if true;
    }
  }
}`;

// Error Boundary Component
class ErrorBoundary extends React.Component<{ children: React.ReactNode }, { hasError: boolean, error: any }> {
  constructor(props: any) {
    super(props);
    this.state = { hasError: false, error: null };
  }

  static getDerivedStateFromError(error: any) {
    return { hasError: true, error };
  }

  componentDidCatch(error: any, errorInfo: any) {
    console.error("ErrorBoundary caught an error", error, errorInfo);
  }

  render() {
    if (this.state.hasError) {
      let errorMessage = "문제가 발생했습니다. 잠시 후 다시 시도해주세요.";
      try {
        const parsed = JSON.parse(this.state.error.message);
        if (parsed.error && parsed.error.includes("insufficient permissions")) {
          errorMessage = "권한이 부족합니다. 로그인을 다시 하거나 관리자에게 문의하세요.";
        }
      } catch (e) {
        // Not a JSON error
      }

      return (
        <div className="min-h-screen bg-brand-soft flex items-center justify-center p-6">
          <div className="bg-white rounded-[48px] p-10 shadow-2xl max-w-md w-full text-center border-4 border-brand-warm/20">
            <div className="w-20 h-20 bg-brand-warm/10 rounded-full flex items-center justify-center mx-auto mb-6">
              <AlertCircle className="w-10 h-10 text-brand-warm" />
            </div>
            <h2 className="text-2xl font-serif font-bold mb-4 text-brand-ink">앗! 오류가 발생했어요</h2>
            <p className="text-brand-ink/60 mb-8 font-bold">{errorMessage}</p>
            <button 
              onClick={() => window.location.reload()}
              className="w-full bg-brand-primary text-white py-4 rounded-full font-black shadow-lg hover:scale-105 transition-all"
            >
              새로고침하기
            </button>
          </div>
        </div>
      );
    }

    return this.props.children;
  }
}

function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

// Robust Date Helpers to prevent Uncaught RangeError: Invalid time value
function safeFormatDate(dateStr: string | undefined | null, formatStr: string): string {
  if (!dateStr) return '';
  const trimmed = String(dateStr).trim();
  if (!trimmed) return '';

  let d = parseISO(trimmed);
  
  if (isNaN(d.getTime())) {
    // Try parsing Excel serial dates (e.g. "45123")
    if (/^\d+(\.\d+)?$/.test(trimmed)) {
      const serial = parseFloat(trimmed);
      // Excel base date is Dec 30, 1899
      const excelEpoch = new Date(1899, 11, 30);
      const msInDay = 24 * 60 * 60 * 1000;
      d = new Date(excelEpoch.getTime() + serial * msInDay);
    }
  }

  if (isNaN(d.getTime())) {
    // Try parsing standard formats by extracting numeric components (Big-Endian Year.Month.Day)
    // This is extremely robust and handles "2024.11.05", "24.11.5", "2024-11-05", "24년 11월 5일" etc.
    const matches = trimmed.match(/\d+/g);
    if (matches && matches.length >= 2) {
      let yearStr = '';
      let monthStr = '';
      let dayStr = '01';

      const g0 = matches[0];
      const g1 = matches[1];

      if (matches.length >= 3) {
        const g2 = matches[2];
        if (g0.length === 4) {
          yearStr = g0;
          monthStr = g1;
          dayStr = g2;
        } else if (g2.length === 4) {
          yearStr = g2;
          monthStr = g1;
          dayStr = g0;
        } else {
          // Assume YY.MM.DD (standard Korean 2-digit year)
          const yy = parseInt(g0, 10);
          if (!isNaN(yy)) {
            yearStr = yy < 50 ? String(2000 + yy) : String(1900 + yy);
          } else {
            yearStr = '2026';
          }
          monthStr = g1;
          dayStr = g2;
        }
      } else {
        // Just Year and Month, e.g. "2024.11" or "24.11"
        if (g0.length === 4) {
          yearStr = g0;
          monthStr = g1;
        } else {
          const yy = parseInt(g0, 10);
          if (!isNaN(yy)) {
            yearStr = yy < 50 ? String(2000 + yy) : String(1900 + yy);
          } else {
            yearStr = '2026';
          }
          monthStr = g1;
        }
      }

      d = new Date(`${yearStr}/${monthStr.padStart(2, '0')}/${dayStr.padStart(2, '0')}`);
    }
  }

  if (isNaN(d.getTime())) {
    // Try parsing other standard formats as last resort
    const sanitized = trimmed.replace(/\./g, '/').replace(/-/g, '/').trim();
    d = new Date(sanitized);
  }

  if (isNaN(d.getTime())) {
    return trimmed;
  }

  try {
    return format(d, formatStr);
  } catch (err) {
    return trimmed;
  }
}

function safeNormalizeDate(dateStr: string | undefined | null): string {
  const formatted = safeFormatDate(dateStr, 'yyyy-MM-dd');
  if (/^\d{4}-\d{2}-\d{2}$/.test(formatted)) {
    return formatted;
  }
  return '';
}

function isInvalidTitle(title: string | undefined | null): boolean {
  if (!title) return true;
  const t = title.trim();
  if (t === "") return true;

  // 1. Literal header names or generic template placeholders
  const isHeaderPlaceholder = [
    "제목", "도서명", "책제목", "서명", "도서", "자료명", "자료 명", 
    "title", "booktitle", "book_title", "subject"
  ].includes(t.toLowerCase());
  if (isHeaderPlaceholder) return true;

  // 2. Separators, dividers, or template markers (e.g. "------", "====")
  if (/^[.\-_=#+\*]{3,}$/.test(t)) return true;

  // 3. Date-like patterns that might have been mistakenly read as title (e.g. "2025.05.18", "25-05-18", "2025/5/18")
  if (/^\d{2,4}[\-./]\d{1,2}[\-./]\d{1,2}$/.test(t)) return true;

  // 4. Barcodes, serial numbers, or sequence numbers with absolutely NO letters
  // (e.g., "98", "99", "123", "45123", "8809230592" with no Korean or English characters)
  if (!/[가-힣a-zA-Z]/.test(t)) return true;

  // 5. Completely numeric values (with or without decimal places like "98.0")
  if (/^\d+(\.0+)?$/.test(t)) return true;

  return false;
}

function findHeaderRowIndex(rows: string[][]): number {
  let bestRowIdx = 0;
  let maxScore = -1;

  // Scan up to first 15 rows to find the most likely header row
  for (let i = 0; i < Math.min(rows.length, 15); i++) {
    const row = rows[i];
    if (!row || row.length === 0) continue;

    let score = 0;
    const rowStr = row.map(cell => (cell || '').toString().toLowerCase()).join(' ');

    // Library header keywords
    if (rowStr.includes('도서명') || rowStr.includes('책제목') || rowStr.includes('서명') || rowStr.includes('제목') || rowStr.includes('title')) score += 10;
    if (rowStr.includes('저자') || rowStr.includes('지은이') || rowStr.includes('작가') || rowStr.includes('author')) score += 10;
    if (rowStr.includes('대출') || rowStr.includes('대여') || rowStr.includes('loan') || rowStr.includes('borrow')) score += 10;
    if (rowStr.includes('반납') || rowStr.includes('완독') || rowStr.includes('return')) score += 10;
    if (rowStr.includes('출판사') || rowStr.includes('publisher')) score += 5;
    if (rowStr.includes('등록번호') || rowStr.includes('바코드')) score += 5;

    if (score > maxScore) {
      maxScore = score;
      bestRowIdx = i;
    }
  }

  // If we found a row with a decent score, use it as header. Otherwise fallback to row 0.
  return maxScore >= 10 ? bestRowIdx : 0;
}

function findColumnIndices(headers: string[], rows: string[][]) {
  // Use Array.from to fill holes/sparse array elements and map to clean strings safely
  const safeHeaders = Array.from(headers || []).map(h => (h || '').toString().trim());
  const lowercaseHeaders = safeHeaders.map(h => h.toLowerCase());

  // Helper to find index based on keywords
  const findIndexByKeywords = (keywords: string[]) => {
    return lowercaseHeaders.findIndex(h => 
      h && keywords.some(k => h.includes(k))
    );
  };

  // First, let's dynamically discover which columns contain actual date-like values to serve as smart fallbacks
  const dateCols: number[] = [];
  const sampleRowsForDates = rows.slice(1, 15);
  for (let col = 0; col < safeHeaders.length; col++) {
    let dateCount = 0;
    let nonSummaryCount = 0;
    for (const r of sampleRowsForDates) {
      if (r && r[col]) {
        const val = r[col].trim();
        if (val.length > 0) {
          nonSummaryCount++;
          if (/^\d{2,4}[\-./]\d{1,2}[\-./]\d{1,2}$/.test(val)) {
            dateCount++;
          } else if (/^\d{5}$/.test(val)) {
            const num = parseInt(val, 10);
            if (num > 35000 && num < 65000) {
              dateCount++;
            }
          }
        }
      }
    }
    if (nonSummaryCount > 0 && (dateCount / nonSummaryCount) >= 0.4) {
      dateCols.push(col);
    }
  }

  // 1. Title Search (Priority Matches)
  let titleIdx = lowercaseHeaders.findIndex(h => {
    if (!h) return false;
    const isExcluded = ['단일화', '자동', '여부', '구분', '상태', '분류', '번호', '순번'].some(k => h.includes(k));
    if (isExcluded) return false;
    return ['도서명', '책제목', '책이름', '서명', '제목', '서적명', '도서 명', '책 제목', '책 이름', '도서', '자료명', '자료 명'].some(k => h === k) ||
           ['title', 'booktitle', 'book_title', 'subject'].some(k => h === k);
  });

  if (titleIdx === -1) {
    titleIdx = lowercaseHeaders.findIndex(h => {
      if (!h) return false;
      const isExcluded = ['단일화', '자동', '여부', '구분', '상태', '분류', '번호', '순번'].some(k => h.includes(k));
      if (isExcluded) return false;
      return ['도서명', '책제목', '책이름', '서명', '제목', '서적명', '도서 명', '책 제목', '책 이름', '도서', '자료명', '자료 명'].some(k => h.includes(k)) ||
             ['title', 'booktitle', 'book_title', 'subject'].some(k => h.includes(k));
    });
  }

  // Broad matching for title, but explicitly exclude ID/No columns and metadata
  if (titleIdx === -1) {
    titleIdx = lowercaseHeaders.findIndex(h => {
      if (!h) return false;
      const isTitleKeyword = h.includes('도서') || h.includes('책') || h.includes('book') || h.includes('명');
      const isIdOrNum = h.includes('번호') || h.includes('순번') || h.includes('연번') || h.includes('id') || h.includes('no') || h.includes('코드') || h.includes('구분') || h.includes('상태') || h.includes('대출') || h.includes('반납') || h.includes('단일화') || h.includes('자동') || h.includes('여부') || h.includes('분류') || h.includes('유형') || h.includes('과목');
      return isTitleKeyword && !isIdOrNum;
    });
  }

  // Fallback: check which columns in rows contain real text (non-numeric, non-empty, non-date)
  if (titleIdx === -1) {
    const colScores = Array(safeHeaders.length).fill(0);
    const sampleRows = rows.slice(1, 10); // test up to first 10 data rows
    
    for (let col = 0; col < safeHeaders.length; col++) {
      const h = lowercaseHeaders[col] || '';
      // Penalize column headers that look like sequence numbers, dates, status, or actions
      if (h.includes('번호') || h.includes('순번') || h.includes('연번') || h.includes('id') || h.includes('no') || h.includes('코드') || h.includes('일자') || h.includes('날짜') || h.includes('일') || h.includes('date') || h.includes('상태') || h.includes('구분') || h.includes('대출') || h.includes('반납') || h.includes('단일화') || h.includes('자동') || h.includes('여부') || h.includes('분류')) {
        colScores[col] = -100;
        continue;
      }
      
      let score = 0;
      for (const row of sampleRows) {
        if (row && row[col]) {
          const val = row[col].trim();
          if (val.length > 0) {
            if (/^\d+$/.test(val)) {
              score -= 8; // sequence number penalty
            } else if (val.includes('-') || val.includes('/') || val.includes('.')) {
              score -= 5; // date penalty
            } else {
              score += val.length > 5 ? 12 : 6; // text bonus
            }
          }
        }
      }
      colScores[col] = score;
    }
    
    let maxScore = -1000;
    let bestCol = -1;
    for (let col = 0; col < colScores.length; col++) {
      if (colScores[col] > maxScore) {
        maxScore = colScores[col];
        bestCol = col;
      }
    }
    
    titleIdx = bestCol !== -1 ? bestCol : 0;
  }

  // 2. Loan Date Search
  let loanDateIdx = findIndexByKeywords(['대출일', '대여일', '대출', '대여', '시작일', '읽기시작', '읽기 시작', 'loan_date', 'borrow_date', 'loan', 'borrow']);
  if (loanDateIdx === titleIdx) loanDateIdx = -1;
  if (loanDateIdx === -1) {
    loanDateIdx = lowercaseHeaders.findIndex((h, idx) => {
      if (idx === titleIdx) return false;
      if (!h) return false;
      const isExcluded = ['출력', '인쇄', '조회', '작성', '검색', '발행', '출판', '등록', '생성'].some(k => h.includes(k));
      if (isExcluded) return false;
      return h.includes('일자') || h.includes('날짜') || h.includes('일') || h.includes('date');
    });
  }
  // Smart dynamic fallback: if no keyword match, use the first date-like column found (excluding print/query metadata columns)
  if (loanDateIdx === -1 && dateCols.length > 0) {
    const candidate = dateCols.find(col => {
      const h = lowercaseHeaders[col];
      if (!h) return false;
      const isExcluded = ['출력', '인쇄', '조회', '작성', '검색', '발행', '출판', '등록', '생성'].some(k => h.includes(k));
      return col !== titleIdx && !isExcluded;
    });
    if (candidate !== undefined) {
      loanDateIdx = candidate;
    }
  }

  // 3. Return Date Search
  let returnDateIdx = findIndexByKeywords(['반납일', '완독일', '반납', '완독', '종료일', '읽기종료', '읽기 종료', 'return_date', 'return', 'due_date']);
  if (returnDateIdx === titleIdx || returnDateIdx === loanDateIdx) returnDateIdx = -1;
  if (returnDateIdx === -1) {
    returnDateIdx = lowercaseHeaders.findIndex((h, idx) => {
      if (idx === titleIdx || idx === loanDateIdx) return false;
      if (!h) return false;
      const isExcluded = ['출력', '인쇄', '조회', '작성', '검색', '발행', '출판', '등록', '생성'].some(k => h.includes(k));
      if (isExcluded) return false;
      return h.includes('반납') || h.includes('완독') || h.includes('종료') || h.includes('due') || h.includes('end');
    });
  }
  // Smart dynamic fallback: if no keyword match, use valid date-like columns (excluding print/query metadata columns)
  if (returnDateIdx === -1) {
    const validDateCols = dateCols.filter(col => {
      const h = lowercaseHeaders[col];
      if (!h) return false;
      const isExcluded = ['출력', '인쇄', '조회', '작성', '검색', '발행', '출판', '등록', '생성'].some(k => h.includes(k));
      return col !== titleIdx && col !== loanDateIdx && !isExcluded;
    });

    if (validDateCols.length >= 1) {
      returnDateIdx = validDateCols[0];
    }
  }

  // 4. Library Name / Location Search
  let libraryNameIdx = findIndexByKeywords(['도서관', '기관', '대출처', '대여처', '지점', '소장처', '소장', '대출도서관', 'library', 'location', 'branch']);
  if (libraryNameIdx === titleIdx || libraryNameIdx === loanDateIdx || libraryNameIdx === returnDateIdx) libraryNameIdx = -1;
  if (libraryNameIdx === -1) {
    libraryNameIdx = lowercaseHeaders.findIndex((h, idx) => {
      if (idx === titleIdx || idx === loanDateIdx || idx === returnDateIdx) return false;
      if (!h) return false;
      return h.includes('처') || h.includes('관') || h.includes('점');
    });
  }

  // 5. Author Search
  let authorIdx = findIndexByKeywords(['저자', '지은이', '작가', '글', '글쓴이', 'author', 'writer', 'creator']);
  if (authorIdx === titleIdx || authorIdx === loanDateIdx || authorIdx === returnDateIdx || authorIdx === libraryNameIdx) authorIdx = -1;
  if (authorIdx === -1) {
    authorIdx = lowercaseHeaders.findIndex((h, idx) => {
      if (idx === titleIdx || idx === loanDateIdx || idx === returnDateIdx || idx === libraryNameIdx) return false;
      if (!h) return false;
      return h.includes('인') || h.includes('가');
    });
  }
  if (authorIdx === -1) {
    // Fallback: first column that is not title, and is not a date column or library column
    authorIdx = lowercaseHeaders.findIndex((_, idx) => {
      return idx !== titleIdx && idx !== libraryNameIdx && !dateCols.includes(idx) && idx < safeHeaders.length;
    });
  }

  // 6. Publisher Search
  let publisherIdx = findIndexByKeywords(['출판사', '출판', '발행처', 'publisher', 'pub']);
  if (publisherIdx === titleIdx || publisherIdx === authorIdx || publisherIdx === loanDateIdx || publisherIdx === returnDateIdx || publisherIdx === libraryNameIdx) publisherIdx = -1;
  if (publisherIdx === -1) {
    publisherIdx = lowercaseHeaders.findIndex((h, idx) => {
      if (idx === titleIdx || idx === authorIdx || idx === loanDateIdx || idx === returnDateIdx || idx === libraryNameIdx) return false;
      if (!h) return false;
      return h.includes('사') || h.includes('처');
    });
  }
  if (publisherIdx === -1) {
    // Fallback: first available column that is not title, author, library, or a date column
    publisherIdx = lowercaseHeaders.findIndex((_, idx) => {
      return idx !== titleIdx && idx !== authorIdx && idx !== libraryNameIdx && !dateCols.includes(idx) && idx < safeHeaders.length;
    });
  }

  // 7. Publish Date Search
  let publishDateIdx = findIndexByKeywords(['발행일', '출판일', '발행년도', '출판년도', '발행연도', '출판연도', '발행', '년도', '연도', 'publish_date', 'year']);
  if (publishDateIdx === titleIdx || publishDateIdx === authorIdx || publishDateIdx === publisherIdx || publishDateIdx === loanDateIdx || publishDateIdx === returnDateIdx || publishDateIdx === libraryNameIdx) publishDateIdx = -1;
  if (publishDateIdx === -1) {
    // If we have a third date-like column, it could be publishDateIdx
    const remainingDateCols = dateCols.filter(col => col !== loanDateIdx && col !== returnDateIdx);
    if (remainingDateCols.length > 0) {
      publishDateIdx = remainingDateCols[0];
    }
  }

  console.log("Column Detection Results:", {
    headers: safeHeaders,
    dateCols,
    detected: { titleIdx, authorIdx, publisherIdx, publishDateIdx, loanDateIdx, returnDateIdx, libraryNameIdx }
  });

  return { titleIdx, authorIdx, publisherIdx, publishDateIdx, loanDateIdx, returnDateIdx, libraryNameIdx };
}

function getPageNumbers(current: number, total: number) {
  const pages: (number | string)[] = [];
  const maxVisible = 5;

  if (total <= maxVisible + 2) {
    for (let i = 1; i <= total; i++) {
      pages.push(i);
    }
  } else {
    pages.push(1);

    const start = Math.max(2, current - 1);
    const end = Math.min(total - 1, current + 1);

    if (start > 2) {
      pages.push('...');
    }

    for (let i = start; i <= end; i++) {
      pages.push(i);
    }

    if (end < total - 1) {
      pages.push('...');
    }

    pages.push(total);
  }

  return pages;
}

// Types
interface UserProfile {
  uid: string;
  email: string;
  displayName: string;
  photoURL: string;
  familyCode?: string;
}

interface LibraryAccount {
  id: string;
  uid: string;
  libraryName: string;
  username: string;
  password?: string;
  lastSynced?: string;
}

interface Loan {
  id: string;
  uid: string;
  accountId: string;
  title: string;
  author: string;
  publisher?: string;
  publishDate?: string;
  loanDate: string;
  returnDate: string;
  status: 'borrowed' | 'returned';
  libraryName: string;
}

// Custom robust Firestore helper functions
const setDocWithRetry = async (docRef: any, data: any, options?: any, maxRetries = 3) => {
  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      await setDoc(docRef, data, options);
      return;
    } catch (error) {
      if (attempt === maxRetries) throw error;
      const errorMessage = error instanceof Error ? error.message : String(error);
      if (
        errorMessage.includes("permissions") || 
        errorMessage.includes("permission-denied") || 
        errorMessage.includes("Permission denied") ||
        errorMessage.includes("Missing or insufficient permissions")
      ) {
        console.warn(`[Firestore Retry] Permission denied on attempt ${attempt} for setDoc. Retrying in 500ms...`);
        await new Promise(resolve => setTimeout(resolve, 500));
      } else {
        throw error;
      }
    }
  }
};

const subscribeWithRetry = (
  getQueryOrDoc: () => any,
  onNext: (snapshot: any) => void,
  onError: (error: any) => void,
  label: string,
  maxRetries = 3
) => {
  let unsubscribe: (() => void) | null = null;
  let attempt = 1;
  let active = true;

  const startSubscription = () => {
    if (!active) return;
    
    try {
      unsubscribe = onSnapshot(getQueryOrDoc(), (snapshot) => {
        if (!active) return;
        attempt = 1; // Reset on success
        onNext(snapshot);
      }, (error) => {
        if (!active) return;
        const errMsg = error instanceof Error ? error.message : String(error);
        
        if (
          attempt < maxRetries && 
          (errMsg.includes("permissions") || 
           errMsg.includes("permission-denied") || 
           errMsg.includes("Permission denied") ||
           errMsg.includes("Missing or insufficient permissions"))
        ) {
          const delay = attempt * 800;
          console.warn(`[onSnapshot ${label}] Permission error on attempt ${attempt}. Retrying in ${delay}ms...`);
          attempt++;
          setTimeout(() => {
            if (active) {
              if (unsubscribe) unsubscribe();
              startSubscription();
            }
          }, delay);
        } else {
          onError(error);
        }
      });
    } catch (err) {
      if (!active) return;
      onError(err);
    }
  };

  startSubscription();

  return () => {
    active = false;
    if (unsubscribe) {
      unsubscribe();
    }
  };
};

export default function App() {
  const [user, setUser] = useState<UserProfile | null>(null);
  const [loading, setLoading] = useState(true);
  const [loans, setLoans] = useState<Loan[]>([]);
  const [activeTab, setActiveTab] = useState<'history' | 'upload'>('history');
  const [searchQuery, setSearchQuery] = useState('');
  const [viewMode] = useState<'compact'>('compact');
  const [currentPage, setCurrentPage] = useState(1);
  const ITEMS_PER_PAGE = 30;

  const [accessToken, setAccessToken] = useState<string | null>(null);
  // No spreadsheet is baked into the app: each user pastes their own Google Sheets URL/ID.
  // The last successfully synced URL is remembered per user, on this device only.
  const [spreadsheetUrlInput, setSpreadsheetUrlInput] = useState('');
  const [isSheetsSyncing, setIsSheetsSyncing] = useState(false);
  const [sheetsSyncError, setSheetsSyncError] = useState<string | null>(null);
  const [sheetsSyncSuccess, setSheetsSyncSuccess] = useState<{ added: number, dupFile: number, dupDb: number } | null>(null);

  const [isUploading, setIsUploading] = useState(false);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [uploadSuccess, setUploadSuccess] = useState<{ added: number, dupFile: number, dupDb: number } | null>(null);
  const [isOverwriteMode, setIsOverwriteMode] = useState(false);

  // Settings & Family Sharing States
  const [isSettingsOpen, setIsSettingsOpen] = useState(false);
  const [familyCodeInput, setFamilyCodeInput] = useState('');
  const [familyMembers, setFamilyMembers] = useState<UserProfile[]>([]);
  const [familyError, setFamilyError] = useState<string | null>(null);
  const [isFamilyProcessing, setIsFamilyProcessing] = useState(false);
  const [inviteEmailInput, setInviteEmailInput] = useState('');
  const [isSendingCode, setIsSendingCode] = useState(false);
  const [emailPreviewUrl, setEmailPreviewUrl] = useState<string | null>(null);
  const [loginError, setLoginError] = useState<string | null>(null);

  // Robust CSV parser supporting quotes, commas, and escaped quotes
  const parseCSV = (text: string): string[][] => {
    const lines: string[][] = [];
    let row: string[] = [];
    let inQuotes = false;
    let currentValue = "";

    for (let i = 0; i < text.length; i++) {
      const char = text[i];
      const nextChar = text[i + 1];

      if (inQuotes) {
        if (char === '"') {
          if (nextChar === '"') {
            currentValue += '"';
            i++;
          } else {
            inQuotes = false;
          }
        } else {
          currentValue += char;
        }
      } else {
        if (char === '"') {
          inQuotes = true;
        } else if (char === ',') {
          row.push(currentValue);
          currentValue = "";
        } else if (char === '\r' || char === '\n') {
          row.push(currentValue);
          currentValue = "";
          if (row.length > 0 && (row.length > 1 || row[0] !== "")) {
            lines.push(row);
          }
          row = [];
          if (char === '\r' && nextChar === '\n') {
            i++;
          }
        } else {
          currentValue += char;
        }
      }
    }
    if (currentValue !== "" || row.length > 0) {
      row.push(currentValue);
      lines.push(row);
    }
    return lines;
  };

  // Auth Listener
  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, async (firebaseUser) => {
      if (firebaseUser) {
        const userProfile: UserProfile = {
          uid: firebaseUser.uid,
          email: firebaseUser.email || '',
          displayName: firebaseUser.displayName || '사용자',
          photoURL: firebaseUser.photoURL || '',
        };
        setUser(userProfile);
        try {
          await setDocWithRetry(doc(db, 'users', firebaseUser.uid), userProfile, { merge: true });
        } catch (error) {
          console.error("User profile initialization failed:", error);
          setLoginError(error instanceof Error ? error.message : String(error));
        }
      } else {
        setUser(null);
      }
      setLoading(false);
    });
    return () => unsubscribe();
  }, []);

  // Restore the spreadsheet URL this user last synced on this device (there is no default sheet)
  useEffect(() => {
    if (!user?.uid) return;
    try {
      const saved = localStorage.getItem(`readingcare:spreadsheetUrl:${user.uid}`);
      if (saved) setSpreadsheetUrlInput(prev => prev || saved);
    } catch {
      // localStorage can be unavailable (e.g. private browsing); syncing still works without it.
    }
  }, [user?.uid]);

  // User Profile Document Realtime Listener (keeps familyCode synced)
  useEffect(() => {
    if (!user?.uid) return;

    const unsubscribeUser = subscribeWithRetry(
      () => doc(db, 'users', user.uid),
      (docSnap) => {
        if (docSnap.exists()) {
          const data = docSnap.data();
          setUser(prev => {
            if (!prev) return null;
            return {
              ...prev,
              displayName: data.displayName || prev.displayName,
              photoURL: data.photoURL || prev.photoURL,
              familyCode: data.familyCode || undefined,
            };
          });
        }
      },
      (error) => {
        if (auth.currentUser) {
          console.error("Realtime user profile sync failed:", error);
          setLoginError(error instanceof Error ? error.message : String(error));
        }
      },
      "user_profile"
    );

    return () => unsubscribeUser();
  }, [user?.uid]);

  // Family Members Document Realtime Listener
  useEffect(() => {
    if (!user || !user.familyCode) {
      setFamilyMembers([]);
      return;
    }

    const unsubscribeFamily = subscribeWithRetry(
      () => query(collection(db, 'users'), where('familyCode', '==', user.familyCode)),
      (snapshot) => {
        const members = snapshot.docs.map(docSnap => docSnap.data() as UserProfile);
        setFamilyMembers(members);
      },
      (error) => {
        if (auth.currentUser) {
          console.error("Realtime family members sync failed:", error);
          setFamilyError(error instanceof Error ? error.message : String(error));
        }
      },
      "family_members"
    );

    return () => unsubscribeFamily();
  }, [user?.uid, user?.familyCode]);

  // Firestore Listeners for family-shared or individual loans
  useEffect(() => {
    if (!user) return;

    // Determine the list of UIDs to fetch loans for
    let uidsToFetch = [user.uid];
    if (user.familyCode && familyMembers.length > 0) {
      uidsToFetch = familyMembers.map(m => m.uid);
    }

    const unsubscribeLoans = subscribeWithRetry(
      () => query(collection(db, 'loans'), where('uid', 'in', uidsToFetch)),
      (snapshot) => {
        setLoans(snapshot.docs.map(docSnap => ({ id: docSnap.id, ...docSnap.data() } as Loan)));
      },
      (error) => {
        if (auth.currentUser) {
          console.error("Realtime loans sync failed:", error);
          setLoginError(error instanceof Error ? error.message : String(error));
        }
      },
      "loans"
    );

    return () => unsubscribeLoans();
  }, [user?.uid, user?.familyCode, familyMembers]);

  // Automatic Clean-up of Invalid and Duplicate Books in Firestore (User's own books only)
  useEffect(() => {
    if (!user || loans.length === 0) return;

    // Only inspect the current user's own books. Doing this prevents Permission Denied errors
    // when trying to delete duplicates belonging to other family members.
    const myLoans = loans.filter(l => l.uid === user.uid);
    if (myLoans.length === 0) return;

    // 1. Detect invalid books (completely numeric titles, empty values, barcodes, date strings, or missing loan date)
    const invalidLoans = myLoans.filter(l => isInvalidTitle(l.title) || !l.loanDate || l.loanDate.trim() === '');
    
    // 2. Detect same-day duplicate entries (same title, same loanDate) and intelligently keep the best one
    const groupedByLoan = new Map<string, Loan[]>();
    for (const loan of myLoans) {
      if (isInvalidTitle(loan.title) || !loan.loanDate || loan.loanDate.trim() === '') continue;
      const key = `${loan.title.trim().toLowerCase()}_${loan.loanDate.trim()}`;
      if (!groupedByLoan.has(key)) {
        groupedByLoan.set(key, []);
      }
      groupedByLoan.get(key)!.push(loan);
    }

    const duplicatesToDelete: Loan[] = [];
    for (const [_, group] of groupedByLoan.entries()) {
      if (group.length > 1) {
        // Sort the group to select the best representative
        // Preference:
        // - A record with a valid, non-empty returnDate is preferred over one with empty/missing returnDate
        // - If both are valid, keep the older database document or first processed
        group.sort((a, b) => {
          const aHasReturn = !!a.returnDate && a.returnDate.trim() !== '';
          const bHasReturn = !!b.returnDate && b.returnDate.trim() !== '';
          if (aHasReturn && !bHasReturn) return -1;
          if (!aHasReturn && bHasReturn) return 1;
          return 0; // keep original order
        });

        // The first element is kept, all subsequent ones in the group are duplicates to be deleted
        for (let idx = 1; idx < group.length; idx++) {
          duplicatesToDelete.push(group[idx]);
        }
      }
    }

    const itemsToClean = [...invalidLoans, ...duplicatesToDelete];
    if (itemsToClean.length > 0) {
      console.log(`[Auto Clean-up] Found ${invalidLoans.length} invalid books and ${duplicatesToDelete.length} duplicates to remove.`);
      
      const executeCleanup = async () => {
        const BATCH_SIZE = 450;
        for (let i = 0; i < itemsToClean.length; i += BATCH_SIZE) {
          const chunk = itemsToClean.slice(i, i + BATCH_SIZE);
          const batch = writeBatch(db);
          for (const item of chunk) {
            batch.delete(doc(db, 'loans', item.id));
          }
          try {
            await batch.commit();
            console.log(`[Auto Clean-up] Successfully cleaned ${chunk.length} entries.`);
          } catch (err) {
            console.error("[Auto Clean-up] Batch deletion failed:", err);
          }
        }
      };
      executeCleanup();
    }
  }, [loans, user]);

  // Connection Test
  useEffect(() => {
    const testConnection = async () => {
      try {
        await getDocFromServer(doc(db, 'test', 'connection'));
      } catch (error) {
        if (error instanceof Error && error.message.includes('the client is offline')) {
          console.error("Firebase connection failed. Check config.");
        }
      }
    };
    testConnection();
  }, []);

  const handleLogin = async () => {
    setLoginError(null);
    try {
      const result = await signInWithPopup(auth, googleProvider);
      const credential = GoogleAuthProvider.credentialFromResult(result);
      if (credential?.accessToken) {
        setAccessToken(credential.accessToken);
      }
    } catch (error: any) {
      console.error("Login failed", error);
      let errMsg = "로그인 도중 오류가 발생했습니다. 잠시 후 다시 시도해 주세요.";
      const currentHost = window.location.hostname;
      if (error?.code === 'auth/operation-not-allowed' || error?.message?.includes('operation-not-allowed')) {
        errMsg = `Firebase Console의 Authentication 설정에서 'Google 로그인 제공업체(Sign-In Provider)'가 활성화되지 않았습니다.

[해결방법]
1. Firebase Console (https://console.firebase.google.com/)로 이동합니다.
2. 'my-library-app' 프로젝트를 선택합니다.
3. Build(빌드) > Authentication > Sign-in method 메뉴를 클릭합니다.
4. '새 제공업체 추가'를 누르고 'Google' 로그인을 선택하여 사용 설정(Enable)해 주세요.`;
      } else if (error?.code === 'auth/unauthorized-domain' || error?.message?.includes('unauthorized-domain')) {
        errMsg = `현재 도메인(${currentHost})이 Firebase Console의 '승인된 도메인(Authorized Domains)'에 등록되지 않아 구글 로그인이 차단되었습니다.

[해결방법 - 아주 간단합니다!]
1. Firebase Console (https://console.firebase.google.com/)로 이동합니다.
2. 'my-library-app' 프로젝트를 선택합니다.
3. Build(빌드) > Authentication > Settings(설정) 탭을 선택합니다.
4. 왼쪽 메뉴에서 'Authorized domains(승인된 도메인)' 항목을 찾습니다.
5. 'Add domain(도메인 추가)' 버튼을 클릭하고 아래의 도메인을 입력하여 추가해 주세요:
   👉   ${currentHost}

6. (권한 상실 방지) 미리보기 및 공유를 위해 아래 도메인도 함께 추가해 주시면 좋습니다:
   👉   ais-pre-vlbbvofqt5rxw2yjqzxy25-224050505061.asia-northeast1.run.app

7. 도메인 추가 후, 이 창에서 '새로고침'을 하신 뒤 다시 구글 로그인을 시도해 보세요!`;
      } else {
        errMsg = `로그인 오류가 발생했습니다: ${error?.message || error?.code || '알 수 없는 오류'}

[체크리스트]
1. Firebase Authentication에서 Google 로그인 제공업체가 활성화되어 있는지 확인해 주세요.
2. 파이어베이스의 '승인된 도메인(Authorized domains)' 목록에 현재 접속한 도메인(${currentHost})이 등록되어 있는지 확인해 주세요.`;
      }
      setLoginError(errMsg);
    }
  };

  const ensureAccessToken = async (): Promise<string | null> => {
    if (accessToken) return accessToken;
    try {
      const result = await signInWithPopup(auth, googleSheetsProvider);
      const credential = GoogleAuthProvider.credentialFromResult(result);
      if (credential?.accessToken) {
        setAccessToken(credential.accessToken);
        return credential.accessToken;
      }
    } catch (error) {
      console.error("Failed to acquire access token", error);
    }
    return null;
  };

  const handleUrlSync = async () => {
    if (!user) return;
    setIsSheetsSyncing(true);
    setSheetsSyncError(null);
    setSheetsSyncSuccess(null);

    try {
      let spreadsheetId = spreadsheetUrlInput.trim();
      
      // Extract Google Spreadsheet ID from URL
      const sheetIdMatch = spreadsheetId.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
      if (sheetIdMatch && sheetIdMatch[1]) {
        spreadsheetId = sheetIdMatch[1];
      }

      if (!spreadsheetId) {
        throw new Error("올바른 구글 스프레드시트 주소나 ID를 입력해주세요.");
      }

      // Method 1: Fetch directly as CSV export using public link (avoids Google auth warnings completely!)
      let res = await fetch(`https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?format=csv`);

      // Method 2: Fallback to token if direct public fetch is restricted
      if (!res.ok) {
        if (res.status === 401 || res.status === 403) {
          const token = await ensureAccessToken();
          if (token) {
            res = await fetch(`https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?format=csv`, {
              headers: { Authorization: `Bearer ${token}` },
            });
          }
        }
      }

      if (!res.ok) {
        if (res.status === 404) {
          throw new Error("스프레드시트를 찾을 수 없습니다. 주소가 올바른지 확인해주세요.");
        }
        throw new Error(
          "스프레드시트에 접근할 수 없습니다.\n" +
          "쉽고 편리한 동기화를 위해, 스프레드시트 우측 상단 '공유' 버튼을 눌러 공유 대상을 '링크가 있는 모든 사용자(뷰어)'로 설정하신 후 주소를 붙여넣어 주세요! 경고창 없이 즉시 완료됩니다."
        );
      }

      const csvText = await res.text();
      const values = parseCSV(csvText);

      if (!values || values.length === 0) {
        throw new Error("스프레드시트에 데이터가 없거나 형식이 올바르지 않습니다.");
      }

      await processAndImportBooks(values, '구글 스프레드시트');

      // Remember this URL on the device so the user does not have to paste it again
      try {
        if (user?.uid) {
          localStorage.setItem(`readingcare:spreadsheetUrl:${user.uid}`, spreadsheetUrlInput.trim());
        }
      } catch {
        // ignore storage errors
      }

    } catch (error: any) {
      console.error("Sheets sync failed:", error);
      setSheetsSyncError(error?.message || "스프레드시트를 읽는 도중 오류가 발생했습니다.");
    } finally {
      setIsSheetsSyncing(false);
    }
  };

  const processAndImportBooks = async (values: string[][], sourceName: string) => {
    if (!user) return;

    // Filter out empty rows
    const nonEmptyRows = values.filter(row => row && row.some(cell => cell.trim() !== ""));
    if (nonEmptyRows.length < 2) {
      throw new Error("가져올 수 있는 도서 데이터 행이 존재하지 않습니다.");
    }

    // Dynamic Header Detection: find the index where the headers actually start
    const headerRowIdx = findHeaderRowIndex(nonEmptyRows);

    // Parse headers from the detected header row
    const headers = nonEmptyRows[headerRowIdx].map((h: any) => (h || '').toString().trim());
    
    const { titleIdx, authorIdx, publisherIdx, publishDateIdx, loanDateIdx, returnDateIdx, libraryNameIdx } = findColumnIndices(headers, nonEmptyRows.slice(headerRowIdx));

    const existingKeysSet = new Set(loans.map(l => l.title.trim().toLowerCase() + "_" + safeNormalizeDate(l.loanDate)));

    let addedCount = 0;
    let dupInFileCount = 0;
    let dupInDbCount = 0;

    const seenInThisBatch = new Set<string>();
    const booksToInsert: any[] = [];

    // Loop through the data starting right after the detected header row
    for (let i = headerRowIdx + 1; i < nonEmptyRows.length; i++) {
      const row = nonEmptyRows[i];
      if (!row || row.length === 0) continue;

      const title = row[titleIdx]?.trim();
      if (isInvalidTitle(title)) continue;

      const normTitle = title.toLowerCase();

      const author = authorIdx !== -1 && row[authorIdx] ? row[authorIdx].trim() : '미상';
      const publisher = publisherIdx !== -1 && row[publisherIdx] ? row[publisherIdx].trim() : '';
      const publishDate = publishDateIdx !== -1 && row[publishDateIdx] ? row[publishDateIdx].trim() : '';
      
      const rawLoanDate = loanDateIdx !== -1 && row[loanDateIdx] ? row[loanDateIdx].trim() : '';
      const rawReturnDate = returnDateIdx !== -1 && row[returnDateIdx] ? row[returnDateIdx].trim() : '';
      const rawLibraryName = libraryNameIdx !== -1 && row[libraryNameIdx] ? row[libraryNameIdx].trim() : '';

      const loanDate = safeNormalizeDate(rawLoanDate);
      if (!loanDate || loanDate.trim() === '') {
        // Skip invalid rows without a loan date
        console.log(`[Import] Skipping row without valid loan date: "${title}"`);
        continue;
      }
      
      const returnDate = safeNormalizeDate(rawReturnDate);
      const status = returnDate ? 'returned' : 'borrowed';
      const libraryName = rawLibraryName || sourceName;

      const itemKey = normTitle + "_" + loanDate;

      // Duplication Check 1: Inside file (same book borrowed on the exact same date is a duplicate)
      if (seenInThisBatch.has(itemKey)) {
        dupInFileCount++;
        continue;
      }
      seenInThisBatch.add(itemKey);

      // Duplication Check 2: Against Firestore DB (checking same book + same borrow date) - bypassed in Overwrite Mode
      if (!isOverwriteMode && existingKeysSet.has(itemKey)) {
        dupInDbCount++;
        continue;
      }

      booksToInsert.push({
        uid: auth.currentUser?.uid || user.uid,
        accountId: sourceName === '구글 스프레드시트' ? 'google-sheets' : 'file-upload',
        title,
        author,
        publisher,
        publishDate,
        loanDate,
        returnDate,
        status,
        libraryName: libraryName
      });
    }

    // If Overwrite Mode is enabled, delete all current user loans from Firestore
    if (isOverwriteMode && booksToInsert.length > 0) {
      try {
        const qUserLoans = query(collection(db, 'loans'), where('uid', '==', user.uid));
        const snapshot = await getDocs(qUserLoans);
        const docsToDelete = snapshot.docs;
        
        const DELETE_BATCH_SIZE = 450;
        for (let i = 0; i < docsToDelete.length; i += DELETE_BATCH_SIZE) {
          const chunk = docsToDelete.slice(i, i + DELETE_BATCH_SIZE);
          const batch = writeBatch(db);
          for (const d of chunk) {
            batch.delete(d.ref);
          }
          await batch.commit();
        }
        // Safely clear the local state to match the clean database state
        setLoans([]);
      } catch (err) {
        console.error("Overwrite clean-up failed:", err);
      }
    }

    // High speed batch insertion using Firestore writeBatch (maximum 450 per batch to be safe under 500 limit)
    const BATCH_SIZE = 450;
    for (let i = 0; i < booksToInsert.length; i += BATCH_SIZE) {
      const chunk = booksToInsert.slice(i, i + BATCH_SIZE);
      const batch = writeBatch(db);

      for (const book of chunk) {
        const newDocRef = doc(collection(db, 'loans'));
        batch.set(newDocRef, book);
      }

      try {
        await batch.commit();
        addedCount += chunk.length;
      } catch (error) {
        console.error("Firestore batch commit failed", error);
        handleFirestoreError(error, OperationType.WRITE, 'loans');
      }
    }

    if (sourceName === '구글 스프레드시트') {
      setSheetsSyncSuccess({
        added: addedCount,
        dupFile: dupInFileCount,
        dupDb: dupInDbCount
      });
    } else {
      setUploadSuccess({
        added: addedCount,
        dupFile: dupInFileCount,
        dupDb: dupInDbCount
      });
    }
  };

  const processAndImportMultipleFiles = async (filesData: { name: string, values: string[][] }[]) => {
    if (!user) return;

    let totalAdded = 0;
    let totalDupFile = 0;
    let totalDupDb = 0;

    const existingKeysSet = new Set(loans.map(l => l.title.trim().toLowerCase() + "_" + safeNormalizeDate(l.loanDate)));
    const seenAcrossFiles = new Set<string>();
    const booksToInsert: any[] = [];

    for (const file of filesData) {
      const values = file.values;
      // Get filename without extension to use as default library name/source
      const sourceName = file.name.replace(/\.[^/.]+$/, "");

      // Filter out empty rows
      const nonEmptyRows = values.filter(row => row && row.some(cell => cell.trim() !== ""));
      if (nonEmptyRows.length < 2) continue; // Skip empty files

      // Dynamic Header Detection: find the index where the headers actually start
      const headerRowIdx = findHeaderRowIndex(nonEmptyRows);

      // Parse headers from the detected header row
      const headers = nonEmptyRows[headerRowIdx].map((h: any) => (h || '').toString().trim());
      
      const { titleIdx, authorIdx, publisherIdx, publishDateIdx, loanDateIdx, returnDateIdx, libraryNameIdx } = findColumnIndices(headers, nonEmptyRows.slice(headerRowIdx));

      // Loop through the data starting right after the detected header row
      for (let i = headerRowIdx + 1; i < nonEmptyRows.length; i++) {
        const row = nonEmptyRows[i];
        if (!row || row.length === 0) continue;

        const title = row[titleIdx]?.trim();
        if (isInvalidTitle(title)) continue;

        const normTitle = title.toLowerCase();

        const author = authorIdx !== -1 && row[authorIdx] ? row[authorIdx].trim() : '미상';
        const publisher = publisherIdx !== -1 && row[publisherIdx] ? row[publisherIdx].trim() : '';
        const publishDate = publishDateIdx !== -1 && row[publishDateIdx] ? row[publishDateIdx].trim() : '';
        
        const rawLoanDate = loanDateIdx !== -1 && row[loanDateIdx] ? row[loanDateIdx].trim() : '';
        const rawReturnDate = returnDateIdx !== -1 && row[returnDateIdx] ? row[returnDateIdx].trim() : '';
        const rawLibraryName = libraryNameIdx !== -1 && row[libraryNameIdx] ? row[libraryNameIdx].trim() : '';

        const loanDate = safeNormalizeDate(rawLoanDate);
        if (!loanDate || loanDate.trim() === '') {
          continue;
        }
        
        const returnDate = safeNormalizeDate(rawReturnDate);
        const status = returnDate ? 'returned' : 'borrowed';
        const libraryName = rawLibraryName || sourceName;

        const itemKey = normTitle + "_" + loanDate;

        // Duplication Check 1: Across all files being processed in this batch
        if (seenAcrossFiles.has(itemKey)) {
          totalDupFile++;
          continue;
        }
        seenAcrossFiles.add(itemKey);

        // Duplication Check 2: Against Firestore DB - bypassed in Overwrite Mode
        if (!isOverwriteMode && existingKeysSet.has(itemKey)) {
          totalDupDb++;
          continue;
        }

        booksToInsert.push({
          uid: auth.currentUser?.uid || user.uid,
          accountId: 'file-upload',
          title,
          author,
          publisher,
          publishDate,
          loanDate,
          returnDate,
          status,
          libraryName: libraryName
        });
      }
    }

    if (booksToInsert.length === 0) {
      setUploadSuccess({
        added: 0,
        dupFile: totalDupFile,
        dupDb: totalDupDb
      });
      return;
    }

    // If Overwrite Mode is enabled, delete all current user loans from Firestore
    if (isOverwriteMode) {
      try {
        const qUserLoans = query(collection(db, 'loans'), where('uid', '==', user.uid));
        const snapshot = await getDocs(qUserLoans);
        const docsToDelete = snapshot.docs;
        
        const DELETE_BATCH_SIZE = 450;
        for (let i = 0; i < docsToDelete.length; i += DELETE_BATCH_SIZE) {
          const chunk = docsToDelete.slice(i, i + DELETE_BATCH_SIZE);
          const batch = writeBatch(db);
          for (const d of chunk) {
            batch.delete(d.ref);
          }
          await batch.commit();
        }
        // Clear local state
        setLoans([]);
      } catch (err) {
        console.error("Overwrite clean-up failed:", err);
      }
    }

    // High speed batch insertion using Firestore writeBatch (maximum 450 per batch)
    const BATCH_SIZE = 450;
    for (let i = 0; i < booksToInsert.length; i += BATCH_SIZE) {
      const chunk = booksToInsert.slice(i, i + BATCH_SIZE);
      const batch = writeBatch(db);

      for (const book of chunk) {
        const newDocRef = doc(collection(db, 'loans'));
        batch.set(newDocRef, book);
      }

      try {
        await batch.commit();
        totalAdded += chunk.length;
      } catch (error) {
        console.error("Firestore batch commit failed", error);
        handleFirestoreError(error, OperationType.WRITE, 'loans');
      }
    }

    setUploadSuccess({
      added: totalAdded,
      dupFile: totalDupFile,
      dupDb: totalDupDb
    });
  };

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || files.length === 0 || !user) return;

    setIsUploading(true);
    setUploadError(null);
    setUploadSuccess(null);

    try {
      const filesData: { name: string, values: string[][] }[] = [];

      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        const fileExtension = file.name.split('.').pop()?.toLowerCase();
        let values: string[][] = [];

        if (fileExtension === 'csv') {
          const text = await file.text();
          values = parseCSV(text);
        } else if (fileExtension === 'xlsx' || fileExtension === 'xls') {
          const data = await file.arrayBuffer();
          const workbook = XLSX.read(data, { type: 'array' });
          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];
          const json: any[][] = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
          values = json.map(row => row.map(cell => cell !== null && cell !== undefined ? String(cell).trim() : ''));
        } else {
          throw new Error(`지원하지 않는 파일 형식입니다 (${file.name}). CSV 또는 Excel(.xlsx, .xls) 파일만 업로드 가능합니다.`);
        }

        filesData.push({ name: file.name, values });
      }

      await processAndImportMultipleFiles(filesData);

    } catch (error: any) {
      console.error("File parsing/import failed:", error);
      setUploadError(error?.message || "파일을 읽거나 분석하는 데 실패했습니다.");
    } finally {
      setIsUploading(false);
      // Reset input value to allow subsequent uploads properly
      e.target.value = '';
    }
  };

  const handleLogout = async () => {
    try {
      setLoginError(null);
      setFamilyError(null);
      setUser(null); // Clear user state immediately to unsubscribe active Firestore listeners!
      setLoans([]);
      setFamilyMembers([]);
      await signOut(auth);
    } catch (error) {
      console.error("Logout failed", error);
    }
  };

  const handleCreateFamily = async () => {
    if (!user) return;
    setIsFamilyProcessing(true);
    setFamilyError(null);

    try {
      // Generate a clean 6-digit random uppercase alphanumeric code
      const code = Math.random().toString(36).substring(2, 8).toUpperCase();
      await setDoc(doc(db, 'users', user.uid), { ...user, familyCode: code }, { merge: true });
    } catch (err) {
      console.error("Failed to create family group:", err);
      setFamilyError("가족 그룹 생성에 실패했습니다. 다시 시도해 주세요.");
    } finally {
      setIsFamilyProcessing(false);
    }
  };

  const handleJoinFamily = async () => {
    if (!user || !familyCodeInput.trim()) return;
    setIsFamilyProcessing(true);
    setFamilyError(null);

    const inputCode = familyCodeInput.trim().toUpperCase();

    try {
      // Verify if the code is valid by checking if any user has this familyCode
      const q = query(collection(db, 'users'), where('familyCode', '==', inputCode));
      const snap = await getDocs(q);

      if (snap.empty) {
        setFamilyError("존재하지 않거나 올바르지 않은 공유 코드입니다. 코드를 다시 확인해주세요.");
        setIsFamilyProcessing(false);
        return;
      }

      await setDoc(doc(db, 'users', user.uid), { ...user, familyCode: inputCode }, { merge: true });
      setFamilyCodeInput('');
    } catch (err) {
      console.error("Failed to join family group:", err);
      setFamilyError("가족 그룹 참여에 실패했습니다. 인터넷 연결을 확인해 주세요.");
    } finally {
      setIsFamilyProcessing(false);
    }
  };

  const handleLeaveFamily = async () => {
    if (!user) return;
    setIsFamilyProcessing(true);
    setFamilyError(null);

    try {
      // Remove familyCode by setting it to null (or deleting the key)
      await setDoc(doc(db, 'users', user.uid), { ...user, familyCode: null }, { merge: true });
    } catch (err) {
      console.error("Failed to leave family group:", err);
      setFamilyError("가족 그룹 나가기에 실패했습니다. 다시 시도해 주세요.");
    } finally {
      setIsFamilyProcessing(false);
    }
  };

  const handleSendCode = async () => {
    if (!user || !user.familyCode || !inviteEmailInput.trim()) return;
    setIsSendingCode(true);
    setFamilyError(null);
    setEmailPreviewUrl(null);

    try {
      const response = await fetch('/api/send-code', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          email: inviteEmailInput.trim(),
          familyCode: user.familyCode,
          senderName: user.displayName || user.email,
        }),
      });

      const data = await response.json();

      if (data.success) {
        if (data.previewUrl) {
          setEmailPreviewUrl(data.previewUrl);
        } else {
          alert('이메일로 가족 공유 코드를 전송했습니다! ✉️');
        }
        setInviteEmailInput('');
      } else {
        setFamilyError(data.message || '이메일 전송에 실패했습니다.');
      }
    } catch (err) {
      console.error("Failed to send family code via email:", err);
      setFamilyError("이메일 전송에 실패했습니다. 다시 시도해 주세요.");
    } finally {
      setIsSendingCode(false);
    }
  };

  // Smart deduplication: If a book has the exact same title, borrow date, and return date,
  // it is treated as a single loan entry for both display and counting (per family member).
  const processedLoans = useMemo(() => {
    const seen = new Set<string>();
    const uniq: Loan[] = [];
    for (const loan of loans) {
      const titleKey = (loan.title || '').trim().toLowerCase();
      const loanD = loan.loanDate || '';
      const returnD = loan.returnDate || '';
      // Scope to the specific user's UID so different family members' readings are preserved
      const key = `${titleKey}_${loanD}_${returnD}_${loan.uid}`;
      if (!seen.has(key)) {
        seen.add(key);
        uniq.push(loan);
      }
    }
    return uniq;
  }, [loans]);

  const loanCountMap = useMemo(() => {
    const counts: Record<string, number> = {};
    for (const loan of processedLoans) {
      const titleKey = loan.title.trim().toLowerCase();
      counts[titleKey] = (counts[titleKey] || 0) + 1;
    }
    return counts;
  }, [processedLoans]);

  const searchSuggestions = useMemo(() => {
    if (!searchQuery || searchQuery.trim().length < 2) return [];
    const query = searchQuery.toLowerCase().trim();
    const matchedTitles = new Set<string>();
    for (const loan of processedLoans) {
      if (loan.title.toLowerCase().includes(query)) {
        matchedTitles.add(loan.title.trim());
      }
    }
    return Array.from(matchedTitles).slice(0, 6);
  }, [processedLoans, searchQuery]);

  useEffect(() => {
    setCurrentPage(1);
  }, [searchQuery, activeTab]);

  const sortedLoans = useMemo(() => {
    return [...processedLoans].sort((a, b) => {
      const dateA = a.loanDate || '';
      const dateB = b.loanDate || '';
      if (dateA !== dateB) {
        return dateB.localeCompare(dateA); // Newest first
      }
      return (b.title || '').localeCompare(a.title || '');
    });
  }, [processedLoans]);

  const filteredLoans = useMemo(() => {
    const list = sortedLoans;
    
    if (!searchQuery) return list;
    
    return list.filter(l => 
      l.title.toLowerCase().includes(searchQuery.toLowerCase()) ||
      l.author.toLowerCase().includes(searchQuery.toLowerCase())
    );
  }, [sortedLoans, searchQuery]);

  const paginatedLoans = useMemo(() => {
    const startIndex = (currentPage - 1) * ITEMS_PER_PAGE;
    return filteredLoans.slice(startIndex, startIndex + ITEMS_PER_PAGE);
  }, [filteredLoans, currentPage]);

  const totalPages = useMemo(() => {
    return Math.ceil(filteredLoans.length / ITEMS_PER_PAGE);
  }, [filteredLoans.length]);

  const googleSheetsLoanCount = useMemo(() => {
    return processedLoans.filter(l => l.accountId === 'google-sheets').length;
  }, [processedLoans]);

  if (loading) {
    return (
      <div className="min-h-screen bg-brand-soft flex items-center justify-center">
        <Loader2 className="w-8 h-8 animate-spin text-brand-primary" />
      </div>
    );
  }

  if (!user) {
    return (
      <ErrorBoundary>
        <div className="min-h-screen bg-brand-soft flex flex-col items-center justify-center p-4 sm:p-6 text-center">
        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          className="max-w-sm w-full bg-white rounded-[32px] p-6 sm:p-10 shadow-xl border border-brand-primary/10 relative overflow-hidden"
        >
          <div className="absolute -top-10 -right-10 w-40 h-40 bg-brand-accent/20 rounded-full blur-3xl" />
          <div className="absolute -bottom-10 -left-10 w-40 h-40 bg-brand-secondary/20 rounded-full blur-3xl" />
          
          <div className="w-16 h-16 bg-brand-primary rounded-2xl flex items-center justify-center mx-auto mb-6 rotate-3 shadow-lg">
            <Library className="w-8 h-8 text-white" />
          </div>
          <h1 className="text-2xl sm:text-3xl font-serif font-black text-brand-ink mb-3">우리가족 도서관 📚</h1>
          <p className="text-brand-ink/70 mb-8 leading-relaxed text-xs sm:text-sm">
            아이들과 함께 읽은 책들을<br />
            재미있게 기록하고 찾아보아요!
          </p>

          {loginError && (
            loginError.toLowerCase().includes('permission') || loginError.toLowerCase().includes('insufficient') ? (
              <div className="mb-6 p-4 bg-amber-50 border-2 border-amber-300 rounded-2xl text-brand-ink text-left text-xs leading-relaxed max-h-96 overflow-y-auto">
                <h3 className="font-serif font-black text-amber-900 mb-1.5 flex items-center gap-1.5">
                  <ShieldAlert className="w-4 h-4 text-amber-700 animate-pulse shrink-0" />
                  <span>파이어베이스 보안 규칙 설정 필요 ⚠️</span>
                </h3>
                <p className="text-amber-800 mb-3 text-[11px] leading-relaxed">
                  사용자 정의 파이어베이스 프로젝트(<strong className="text-amber-950">my-library-app-493005</strong>)를 정상 연동하셨으나, Firestore Database 보안 규칙이 설정되어 있지 않아 접근이 차단되었습니다.
                  <br /><br />
                  아래 보안 규칙 코드를 복사하신 후, <a href="https://console.firebase.google.com/" target="_blank" rel="noopener noreferrer" className="underline font-bold text-amber-950 hover:text-amber-800">파이어베이스 콘솔</a>에 접속하셔서 <strong>Firestore Database &rarr; 규칙(Rules)</strong> 탭에 붙여넣고 <strong>게시(Publish)</strong>를 눌러주세요!
                </p>
                <div className="relative bg-amber-950 text-amber-100/90 rounded-xl p-3 font-mono text-[9px] max-h-32 overflow-y-auto mb-3 border border-amber-800/30 shadow-inner">
                  <button 
                    onClick={() => {
                      navigator.clipboard.writeText(FIRESTORE_RULES_TEXT);
                      alert("보안 규칙이 클립보드에 복사되었습니다! 파이어베이스 콘솔의 Firestore Rules에 전체 붙여넣기 해주세요.");
                    }}
                    className="absolute top-1 right-1 bg-amber-800 hover:bg-amber-700 text-white rounded-md px-2 py-0.5 text-[9px] font-sans font-bold transition-colors cursor-pointer"
                  >
                    규칙 복사 📋
                  </button>
                  <pre className="whitespace-pre-wrap">{FIRESTORE_RULES_TEXT}</pre>
                </div>
                <button 
                  onClick={() => {
                    setLoginError(null);
                    window.location.reload();
                  }}
                  className="w-full bg-amber-700 hover:bg-amber-800 text-white font-bold text-xs py-2 rounded-xl transition-all shadow-sm cursor-pointer"
                >
                  규칙 적용완료 후 새로고침 🔄
                </button>
              </div>
            ) : (
              <div className="mb-6 p-4 bg-red-50 text-red-700 rounded-xl text-[11px] sm:text-xs text-left border border-red-100 whitespace-pre-wrap leading-relaxed max-h-60 overflow-y-auto">
                <div className="font-bold mb-1 flex items-center gap-1">
                  <span>⚠️ 설정 확인 필요</span>
                </div>
                {loginError}
              </div>
            )
          )}

          <button 
            onClick={handleLogin}
            className="w-full bg-brand-primary text-white rounded-xl py-3 px-4 font-bold text-sm sm:text-base flex items-center justify-center gap-2 hover:bg-brand-primary/90 transition-all shadow-md hover:scale-[1.01] active:scale-[0.99] whitespace-nowrap cursor-pointer"
          >
            <User className="w-4 h-4 sm:w-5 sm:h-5 shrink-0" />
            <span>구글 계정으로 시작하기</span>
          </button>
        </motion.div>
      </div>
    </ErrorBoundary>
  );
}

  return (
    <ErrorBoundary>
      <div className="min-h-screen bg-brand-soft text-brand-ink font-sans pb-24">
      {/* Header */}
      <header className="bg-white/95 backdrop-blur-md border-b-2 border-brand-primary/25 px-4 sm:px-6 py-3 sm:py-4 sticky top-0 z-10 shadow-sm">
        <div className="max-w-2xl mx-auto flex items-center justify-between gap-3 sm:gap-6">
          <div className="flex items-center gap-2 sm:gap-3 shrink-0">
            <button 
              onClick={() => setIsSettingsOpen(true)}
              className="w-10 h-10 sm:w-12 sm:h-12 bg-brand-secondary rounded-xl sm:rounded-2xl flex items-center justify-center rotate-3 shadow-md hover:scale-105 active:scale-95 hover:bg-brand-secondary/95 transition-all cursor-pointer focus:outline-none focus:ring-4 focus:ring-brand-secondary/25 shrink-0"
              title="설정 및 가족 공유"
            >
              <Library className="w-5 h-5 sm:w-6 sm:h-6 text-white" />
            </button>
            <div>
              <h1 className="font-serif font-black text-sm sm:text-lg leading-tight whitespace-nowrap text-brand-ink">우리가족 도서관</h1>
              <p className="text-[8px] sm:text-[9px] text-brand-primary uppercase tracking-tighter font-black whitespace-nowrap">Family Reading Log</p>
            </div>
          </div>
          <div className="flex items-center gap-2 sm:gap-4 shrink-0">
            <div className="flex items-center gap-1.5 sm:gap-2 bg-white px-2 sm:px-3 py-1 sm:py-1.5 rounded-full border border-brand-primary/20 shadow-sm min-w-0 max-w-[120px] sm:max-w-none">
              <img src={user.photoURL} alt={user.displayName} className="w-5 h-5 sm:w-6 sm:h-6 rounded-full shrink-0" />
              <span className="text-[10px] sm:text-xs font-black text-brand-ink truncate max-w-[50px] sm:max-w-[100px] whitespace-nowrap block">{user.displayName}</span>
            </div>
            <button onClick={handleLogout} className="text-brand-ink/70 hover:text-red-600 p-1 transition-colors cursor-pointer shrink-0" title="로그아웃">
              <LogOut className="w-4 h-4 sm:w-5 sm:h-5 stroke-[2.5]" />
            </button>
          </div>
        </div>
      </header>

      <main className="max-w-2xl mx-auto p-6">
        {loginError && (loginError.toLowerCase().includes('permission') || loginError.toLowerCase().includes('insufficient')) && (
          <div className="mb-8 p-6 bg-amber-50 border-2 border-amber-300 rounded-[28px] text-brand-ink shadow-lg relative overflow-hidden text-left">
            <h3 className="font-serif font-black text-lg text-amber-900 mb-2 flex items-center gap-2">
              <ShieldAlert className="w-5 h-5 text-amber-700 animate-pulse shrink-0" />
              <span>파이어베이스 보안 규칙(Rules) 설정 필요 ⚠️</span>
            </h3>
            <p className="text-xs sm:text-sm text-amber-800 leading-relaxed mb-4">
              사용자 정의 파이어베이스 프로젝트(<strong className="text-amber-950">my-library-app-493005</strong>)를 정상 연동하셨으나, 파이어베이스 콘솔의 Firestore Database 보안 규칙이 설정되어 있지 않아서 데이터 저장 및 실시간 동기화가 차단되었습니다.
              <br /><br />
              아래의 보안 규칙 코드를 복사하신 후, <a href="https://console.firebase.google.com/" target="_blank" rel="noopener noreferrer" className="underline font-bold text-amber-950 hover:text-amber-800">파이어베이스 콘솔</a>에 접속하셔서 <strong>Build(빌드) &rarr; Firestore Database &rarr; 규칙(Rules)</strong> 탭에 전체 붙여넣고 <strong>게시(Publish)</strong>를 꼭 눌러주세요!
            </p>
            
            <div className="relative bg-amber-950 text-amber-100/90 rounded-2xl p-4 font-mono text-[10px] sm:text-xs max-h-48 overflow-y-auto mb-4 border border-amber-800/30 shadow-inner">
              <button 
                onClick={() => {
                  navigator.clipboard.writeText(FIRESTORE_RULES_TEXT);
                  alert("보안 규칙이 클립보드에 복사되었습니다! 파이어베이스 콘솔의 Firestore Rules에 전체 붙여넣기 해주세요.");
                }}
                className="absolute top-2 right-2 bg-amber-800 hover:bg-amber-700 text-white rounded-lg px-2.5 py-1 text-[10px] font-sans font-bold transition-colors cursor-pointer"
              >
                규칙 복사하기 📋
              </button>
              <pre className="whitespace-pre-wrap">{FIRESTORE_RULES_TEXT}</pre>
            </div>

            <div className="flex flex-wrap gap-2">
              <button 
                onClick={() => {
                  setLoginError(null);
                  window.location.reload();
                }}
                className="bg-amber-700 hover:bg-amber-800 text-white font-bold text-xs sm:text-sm px-4 py-2.5 rounded-xl transition-all shadow-md active:scale-95 cursor-pointer"
              >
                규칙 적용완료 후 새로고침 🔄
              </button>
              <button 
                onClick={() => setLoginError(null)}
                className="bg-amber-200/50 hover:bg-amber-200 text-amber-800 font-bold text-xs sm:text-sm px-4 py-2.5 rounded-xl transition-all cursor-pointer"
              >
                임시 닫기
              </button>
            </div>
          </div>
        )}

        {/* Search & Duplicate Check */}
        <div className="mb-8">
          <div className="relative">
            <Search className="absolute left-5 top-1/2 -translate-y-1/2 w-6 h-6 text-brand-primary stroke-[2.5]" />
            <input 
              type="text" 
              placeholder="궁금한 책 제목을 써보세요! ✨"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              className="w-full bg-white rounded-[28px] py-5 pl-14 pr-12 border-2 border-brand-primary/45 focus:outline-none focus:border-brand-primary focus:ring-4 focus:ring-brand-primary/20 shadow-lg transition-all text-lg placeholder:text-brand-ink/65 font-bold text-brand-ink"
            />
            {searchQuery && (
              <button 
                onClick={() => setSearchQuery('')}
                className="absolute right-5 top-1/2 -translate-y-1/2 text-brand-ink/60 hover:text-brand-ink/90 transition-colors cursor-pointer"
                type="button"
              >
                <X className="w-5 h-5" />
              </button>
            )}

            {/* Autocomplete suggestions */}
            <AnimatePresence>
              {searchSuggestions.length > 0 && (
                <motion.div 
                  initial={{ opacity: 0, y: -5 }}
                  animate={{ opacity: 1, y: 0 }}
                  exit={{ opacity: 0, y: -5 }}
                  className="absolute left-0 right-0 mt-2 bg-white rounded-[24px] border-2 border-brand-primary/20 shadow-2xl z-30 overflow-hidden max-h-60 overflow-y-auto"
                >
                  <div className="px-5 py-2.5 bg-brand-soft border-b border-brand-primary/5 text-[10px] font-black text-brand-primary uppercase tracking-wider flex justify-between items-center">
                    <span>💡 자동완성 추천 도서</span>
                    <span className="text-[9px] text-brand-ink/40">클릭하여 자동 검색</span>
                  </div>
                  {searchSuggestions.map(item => {
                    const count = loanCountMap[item.toLowerCase()] || 0;
                    return (
                      <button
                        key={item}
                        type="button"
                        onClick={() => setSearchQuery(item)}
                        className="w-full text-left px-5 py-3 hover:bg-brand-soft/50 transition-colors flex items-center justify-between border-b border-brand-primary/5 last:border-b-0 text-xs font-bold"
                      >
                        <span className="truncate text-brand-ink">{item}</span>
                        <span className="shrink-0 text-[10px] text-brand-primary font-black bg-brand-primary/10 px-2.5 py-1 rounded-full ml-3">총 {count}회 대출됨</span>
                      </button>
                    );
                  })}
                </motion.div>
              )}
            </AnimatePresence>
          </div>
        </div>

        {/* Tabs */}
        <div className="flex bg-white rounded-[24px] p-1.5 mb-8 shadow-lg border-2 border-brand-primary/25">
          <button 
            onClick={() => setActiveTab('history')}
            className={cn(
              "flex-1 py-3.5 rounded-[18px] text-sm font-black transition-all flex items-center justify-center gap-1.5 whitespace-nowrap",
              activeTab === 'history' ? "bg-brand-primary text-white shadow-md scale-[1.02]" : "text-brand-ink/75 hover:bg-brand-soft hover:text-brand-primary"
            )}
          >
            <BookOpen className="w-4 h-4" />
            읽은 책
          </button>
          <button 
            onClick={() => setActiveTab('upload')}
            className={cn(
              "flex-1 py-3.5 rounded-[18px] text-sm font-black transition-all flex items-center justify-center gap-1.5 whitespace-nowrap",
              activeTab === 'upload' ? "bg-brand-secondary text-white shadow-md scale-[1.02]" : "text-brand-ink/75 hover:bg-brand-soft hover:text-brand-secondary"
            )}
          >
            <Upload className="w-4 h-4" />
            업로드
          </button>
        </div>

        {/* Content */}
        <div className="space-y-6">
          {activeTab === 'upload' ? (
            <div className="space-y-8">
              {/* Overwrite or Append Mode Switcher */}
              <div className="bg-brand-soft border border-brand-primary/10 rounded-[28px] p-6 flex flex-col sm:flex-row items-center justify-between gap-4 shadow-sm">
                <div className="flex-1">
                  <h4 className="font-black text-xs text-brand-primary uppercase tracking-widest flex items-center gap-1.5">
                    ⚙️ 가져오기 방식 설정 (중요)
                  </h4>
                  <p className="text-[11px] text-brand-ink/70 font-bold mt-1 leading-relaxed">
                    {isOverwriteMode 
                      ? "⚠️ [덮어쓰기 모드] 기존 우리가족 도서관 목록을 모두 지우고, 업로드할 파일의 기록만으로 완전히 교체합니다. 과거에 잘못 연동되어 늘어난 중복 허수와 숫자책(오류)을 완벽히 정리하고 싶으실 때 선택해 주세요!" 
                      : "➕ [추가 모드] 기존 도서 목록을 안전하게 유지하면서, 새로 업로드할 파일에만 존재하는 신규 대출 기록을 추가로 덧붙입니다."}
                  </p>
                </div>
                <div className="flex items-center gap-1 bg-white rounded-full p-1.5 border border-brand-primary/5 select-none shrink-0 shadow-sm">
                  <button
                    type="button"
                    onClick={() => setIsOverwriteMode(false)}
                    className={cn(
                      "px-3.5 py-2 rounded-full text-xs font-black transition-all",
                      !isOverwriteMode ? "bg-brand-primary text-white shadow-sm" : "text-brand-ink/40 hover:bg-brand-soft"
                    )}
                  >
                    이어서 추가
                  </button>
                  <button
                    type="button"
                    onClick={() => setIsOverwriteMode(true)}
                    className={cn(
                      "px-3.5 py-2 rounded-full text-xs font-black transition-all",
                      isOverwriteMode ? "bg-red-500 text-white shadow-sm" : "text-brand-ink/40 hover:bg-brand-soft"
                    )}
                  >
                    덮어쓰기
                  </button>
                </div>
              </div>

              {/* Option 1: Direct File Upload */}
              <div className="bg-white rounded-[32px] p-8 shadow-lg border border-brand-primary/10">
                <div className="flex items-center gap-3 mb-6">
                  <div className="w-10 h-10 bg-brand-primary/10 rounded-xl flex items-center justify-center text-brand-primary">
                    <FileSpreadsheet className="w-5 h-5" />
                  </div>
                  <div>
                    <h3 className="font-black text-lg text-brand-ink">대출이력 엑셀/CSV 파일 직접 업로드 📤</h3>
                    <p className="text-xs text-brand-ink/50 font-bold">도서관 사이트에서 다운로드받은 여러 엑셀(.xlsx, .xls) 또는 CSV 파일들을 동시에 올려보세요!</p>
                  </div>
                </div>

                <div className="border-4 border-dashed border-brand-primary/15 hover:border-brand-primary/40 rounded-[24px] p-8 text-center transition-all relative bg-brand-soft/20 group">
                  <input 
                    type="file" 
                    multiple
                    accept=".xlsx,.xls,.csv" 
                    onChange={handleFileUpload} 
                    disabled={isUploading}
                    className="absolute inset-0 w-full h-full opacity-0 cursor-pointer z-10"
                  />
                  <div className="flex flex-col items-center justify-center pointer-events-none">
                    <div className="w-16 h-16 bg-white rounded-full flex items-center justify-center shadow-md mb-4 group-hover:scale-110 transition-transform">
                      {isUploading ? (
                        <Loader2 className="w-8 h-8 text-brand-primary animate-spin" />
                      ) : (
                        <Upload className="w-8 h-8 text-brand-primary" />
                      )}
                    </div>
                    <p className="font-black text-brand-ink text-base mb-1">
                      {isUploading ? '파일 분석 및 스마트 저장 중...' : '마우스로 여러 개의 파일을 끌어다 놓거나 클릭하여 선택하세요'}
                    </p>
                    <p className="text-xs text-brand-ink/40 font-bold">지원하는 형식: .xlsx, .xls, .csv (동시 선택/드래그앤드롭 지원)</p>
                  </div>
                </div>

                {uploadError && (
                  <div className="mt-4 bg-brand-warm/10 border-2 border-brand-warm/20 text-brand-ink/80 p-4 rounded-2xl text-xs font-bold flex items-center gap-2">
                    <AlertCircle className="w-5 h-5 text-brand-warm shrink-0" />
                    <span>{uploadError}</span>
                  </div>
                )}

                {uploadSuccess && (
                  <div className="mt-4 bg-emerald-50 border-2 border-emerald-200 text-emerald-800 p-5 rounded-2xl text-xs font-bold space-y-2">
                    <div className="flex items-center gap-2 text-sm font-black text-emerald-900">
                      <CheckCircle2 className="w-5 h-5 text-emerald-600 shrink-0" />
                      <span>스마트 도서 목록 업로드가 정상적으로 완료되었습니다! 🎉</span>
                    </div>
                    <div className="pl-7 text-[11px] space-y-1 text-emerald-700 font-bold">
                      <p>• 새로 등록된 도서: <strong className="text-emerald-900">{uploadSuccess.added}권</strong></p>
                      {uploadSuccess.dupFile > 0 && <p>• 파일 내부 중복 제거: <strong className="text-brand-ink/70">{uploadSuccess.dupFile}권</strong></p>}
                      {uploadSuccess.dupDb > 0 && <p>• 이미 등록되어 자동 단일화(제외)된 도서: <strong className="text-brand-primary">{uploadSuccess.dupDb}권</strong></p>}
                    </div>
                  </div>
                )}
              </div>

              {/* Option 2: Google Spreadsheet Sync */}
              <div className="bg-white rounded-[32px] p-8 shadow-lg border border-brand-primary/10 relative overflow-hidden">
                <div className="flex items-center gap-3 mb-6">
                  <div className="w-10 h-10 bg-brand-accent/20 rounded-xl flex items-center justify-center text-emerald-700">
                    <svg className="w-5 h-5" viewBox="0 0 24 24" fill="currentColor">
                      <path d="M19 3H5c-1.1 0-2 .9-2 2v14c0 1.1.9 2 2 2h14c1.1 0 2-.9 2-2V5c0-1.1-.9-2-2-2M9 17H7v-2h2v2m0-4H7v-2h2v2m0-4H7V7h2v2m4 8h-2v-2h2v2m0-4h-2v-2h2v2m0-4h-2V7h2v2m4 8h-2v-2h2v2m0-4h-2v-2h2v2m0-4h-2V7h2v2z"/>
                    </svg>
                  </div>
                  <div>
                    <h3 className="font-black text-lg text-brand-ink">구글 스프레드시트 주소로 동기화 📊</h3>
                    <p className="text-xs text-brand-ink/50 font-bold">사용자님이 작성하신 소중한 책 목록 구글 시트 주소를 활용해 동기화합니다.</p>
                  </div>
                </div>

                {/* Google Authentication Bypass Guide */}
                <div className="bg-emerald-50/70 border-2 border-emerald-100 rounded-[24px] p-5 mb-6 text-xs leading-relaxed text-emerald-950 font-bold space-y-2">
                  <p className="font-black text-emerald-900 text-sm flex items-center gap-1.5">
                    <CheckCircle2 className="w-4 h-4 text-emerald-600" />
                    💡 구글 보안인증 경고 없이 1초만에 연동하는 팁 (강력 추천!)
                  </p>
                  <p>
                    구글 스프레드시트 파일 우측 상단의 <strong className="text-emerald-900">공유(Share)</strong> 버튼을 누르고, 공유 대상을 <strong className="text-emerald-900">'링크가 있는 모든 사용자(뷰어)'</strong>로 변경해 주신 후 아래 칸에 URL 주소를 붙여넣어 보세요. 번거로운 구글 연동/보안 검토 경고창 없이 <span className="underline">즉각적으로 안전하게 동기화가 이루어집니다!</span>
                  </p>
                  <div className="border-t border-emerald-200/50 pt-2 text-[11px] text-brand-ink/60">
                    <span className="font-black text-brand-primary">참고:</span> 비공개 시트여서 구글 로그인이 꼭 필요할 때, <span className="font-black text-brand-ink/80">'Google hasn't verified this app'</span> 경고창이 뜨면 왼쪽 하단의 <strong className="text-brand-primary">Advanced(고급)</strong> 단추를 클릭하신 후, <strong className="text-brand-primary">'Go to 우리가족 도서관(unsafe)'</strong> 링크를 클릭하시면 정상적으로 동기화를 진행하실 수 있습니다.
                  </div>
                </div>

                <div className="space-y-4">
                  <div>
                    <label className="block text-[11px] font-black uppercase tracking-widest text-brand-primary mb-2 ml-2">구글 스프레드시트 주소 (URL) 또는 시트 ID</label>
                    <div className="flex gap-3">
                      <input 
                        type="text" 
                        value={spreadsheetUrlInput}
                        onChange={(e) => setSpreadsheetUrlInput(e.target.value)}
                        className="flex-1 bg-brand-soft rounded-2xl py-4 px-5 border-2 border-transparent focus:border-brand-primary focus:ring-0 transition-all font-bold placeholder:text-brand-ink/20 text-sm"
                        placeholder="https://docs.google.com/spreadsheets/d/..."
                      />
                      <button 
                        onClick={handleUrlSync}
                        disabled={isSheetsSyncing}
                        className="bg-brand-primary text-white font-black text-xs px-6 py-4 rounded-2xl hover:bg-brand-primary/90 transition-all hover:scale-105 active:scale-95 disabled:opacity-50 shadow-md flex items-center justify-center gap-2 whitespace-nowrap shrink-0"
                      >
                        <RefreshCw className={cn("w-4 h-4", isSheetsSyncing && "animate-spin")} />
                        {isSheetsSyncing ? '동기화 중...' : '기록 가져오기'}
                      </button>
                    </div>
                  </div>

                  {sheetsSyncError && (
                    <div className="mt-4 bg-brand-warm/10 border-2 border-brand-warm/20 text-brand-ink/80 p-4 rounded-2xl text-xs font-bold flex items-center gap-2">
                      <AlertCircle className="w-5 h-5 text-brand-warm shrink-0" />
                      <span>{sheetsSyncError}</span>
                    </div>
                  )}

                  {sheetsSyncSuccess && (
                    <div className="mt-4 bg-emerald-50 border-2 border-emerald-200 text-emerald-800 p-5 rounded-2xl text-xs font-bold space-y-2">
                      <div className="flex items-center gap-2 text-sm font-black text-emerald-900">
                        <CheckCircle2 className="w-5 h-5 text-emerald-600 shrink-0" />
                        <span>구글 스프레드시트 동기화가 성공적으로 완료되었습니다! 🎉</span>
                      </div>
                      <div className="pl-7 text-[11px] space-y-1 text-emerald-700 font-bold">
                        <p>• 새로 동기화된 도서: <strong className="text-emerald-900">{sheetsSyncSuccess.added}권</strong></p>
                        {sheetsSyncSuccess.dupFile > 0 && <p>• 시트 내부 중복 필터링: <strong className="text-brand-ink/70">{sheetsSyncSuccess.dupFile}권</strong></p>}
                        {sheetsSyncSuccess.dupDb > 0 && <p>• 이미 등록되어 건너뛴 도서: <strong className="text-brand-primary">{sheetsSyncSuccess.dupDb}권</strong></p>}
                      </div>
                    </div>
                  )}
                </div>
              </div>
            </div>
          ) : (
            <div className="space-y-6">
              <div className="flex items-center justify-between mb-2">
                <h2 className="font-serif font-bold text-xl whitespace-nowrap text-brand-ink flex items-center gap-2">
                  <span>읽은 책 목록 ({processedLoans.length}권) 📚</span>
                  {searchQuery && (
                    <span className="text-xs font-bold text-brand-primary bg-brand-primary/10 px-2.5 py-1 rounded-full">
                      검색됨 {filteredLoans.length}권
                    </span>
                  )}
                </h2>
              </div>

              {filteredLoans.length === 0 ? (
                <div className="bg-white rounded-[48px] p-20 text-center border-2 border-brand-primary/10 shadow-inner">
                  <div className="w-24 h-24 bg-brand-soft rounded-full flex items-center justify-center mx-auto mb-6">
                    <BookOpen className="w-12 h-12 text-brand-primary/20" />
                  </div>
                  <p className="text-brand-ink/40 font-bold text-xl">아직 책이 없어요! 📖</p>
                </div>
              ) : (
                <div className="space-y-8">
                  <div className="grid gap-4 grid-cols-1 sm:grid-cols-2">
                    {paginatedLoans.map(loan => (
                      <motion.div 
                        layout
                        key={loan.id} 
                        className="bg-white rounded-[32px] shadow-md border-2 border-brand-primary/15 flex items-center group hover:shadow-xl hover:-translate-y-1 transition-all relative overflow-hidden p-4 gap-4"
                      >
                        <div className={cn(
                          "absolute top-0 left-0 w-2.5 h-full",
                          loan.status === 'borrowed' ? "bg-brand-secondary" : "bg-brand-primary"
                        )} />
                        
                        <div className="flex-1 min-w-0">
                          <div className="flex items-center justify-between mb-1">
                            <div className="flex items-center gap-2">
                              <span className="text-[10px] font-black uppercase tracking-widest text-brand-primary/90">{loan.libraryName}</span>
                              <span className={cn(
                                "px-2 py-0.5 rounded-full text-[8.5px] font-black uppercase tracking-tighter shadow-sm",
                                loan.status === 'borrowed' ? "bg-brand-secondary text-white" : "bg-brand-primary text-white"
                              )}>
                                {loan.status === 'borrowed' ? '읽는 중' : '다 읽음'}
                              </span>
                            </div>
                          </div>

                          <h3 className="font-black text-brand-ink leading-tight pr-4 text-base mb-0.5">{loan.title}</h3>
                          
                          <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-xs font-bold text-brand-ink/80 mb-2">
                            <span>{loan.author}</span>
                            {loan.publisher && (
                              <>
                                <span className="w-1.5 h-1.5 bg-brand-ink/35 rounded-full" />
                                <span>{loan.publisher}</span>
                              </>
                            )}
                            {loan.publishDate && (
                              <>
                                <span className="w-1.5 h-1.5 bg-brand-ink/35 rounded-full" />
                                <span>{loan.publishDate}</span>
                              </>
                            )}
                          </div>

                          {/* Borrow & Return Dates in small text */}
                          <div className="text-[10.5px] text-brand-ink/75 mt-1 mb-3.5 flex flex-wrap items-center gap-x-2.5 gap-y-1 font-bold">
                            <span className="flex items-center gap-1">📅 빌린날: <strong className="text-brand-ink font-black">{safeFormatDate(loan.loanDate, 'yyyy.MM.dd') || '미상'}</strong></span>
                            <span className="text-brand-ink/30">|</span>
                            <span className="flex items-center gap-1">🔄 반납일: <strong className={cn("font-black", loan.status === 'borrowed' ? "text-brand-warm" : "text-brand-ink")}>{safeFormatDate(loan.returnDate, 'yyyy.MM.dd') || '미상'}</strong></span>
                            <span className="text-brand-ink/30">|</span>
                            <span className="flex items-center gap-1">🏛️ 소장기관: <strong className="text-brand-primary font-black">{loan.libraryName || '미상'}</strong></span>
                          </div>

                          <div className="flex flex-wrap items-center gap-2">
                            <div className="flex items-center gap-1 text-[11px] font-black text-brand-primary bg-brand-primary/10 border border-brand-primary/20 px-2.5 py-1 rounded-full w-fit">
                              <History className="w-3.5 h-3.5 stroke-[2]" />
                              <span>이 책은 총 {loanCountMap[loan.title.trim().toLowerCase()] || 0}번 빌렸어요!</span>
                            </div>
                            {user?.familyCode && (
                              <div className="flex items-center gap-1 text-[11px] font-black text-brand-ink bg-brand-soft border border-brand-primary/20 px-2.5 py-1 rounded-full w-fit">
                                <User className="w-3.5 h-3.5 text-brand-primary stroke-[2]" />
                                <span>독서가: {loan.uid === user.uid ? '나' : (familyMembers.find(m => m.uid === loan.uid)?.displayName || '가족')}</span>
                              </div>
                            )}
                          </div>
                        </div>
                      </motion.div>
                    ))}
                  </div>

                  {/* Pagination controls */}
                  {totalPages > 1 && (
                    <div className="flex items-center justify-center gap-2 mt-4 py-4">
                      <button
                        onClick={() => setCurrentPage(prev => Math.max(1, prev - 1))}
                        disabled={currentPage === 1}
                        className="p-2.5 rounded-xl bg-white border-2 border-brand-primary/25 text-brand-ink hover:bg-brand-soft hover:text-brand-primary disabled:opacity-30 transition-all font-black text-xs flex items-center justify-center gap-1 min-w-[44px] shadow-sm disabled:hover:bg-white disabled:hover:text-brand-ink"
                      >
                        이전
                      </button>

                      {getPageNumbers(currentPage, totalPages).map((p, index) => {
                        if (p === '...') {
                          return (
                            <span key={`ellipsis-${index}`} className="px-2 text-brand-ink/60 font-black text-sm">
                              ...
                            </span>
                          );
                        }

                        return (
                          <button
                            key={`page-${p}`}
                            onClick={() => setCurrentPage(Number(p))}
                            className={cn(
                              "w-10 h-10 rounded-xl font-black text-sm transition-all shadow-sm flex items-center justify-center border",
                              currentPage === p
                                ? "bg-brand-primary text-white scale-105 border-brand-primary"
                                : "bg-white border-brand-primary/25 text-brand-ink hover:bg-brand-soft hover:text-brand-primary"
                            )}
                          >
                            {p}
                          </button>
                        );
                      })}

                      <button
                        onClick={() => setCurrentPage(prev => Math.min(totalPages, prev + 1))}
                        disabled={currentPage === totalPages}
                        className="p-2.5 rounded-xl bg-white border-2 border-brand-primary/25 text-brand-ink hover:bg-brand-soft hover:text-brand-primary disabled:opacity-30 transition-all font-black text-xs flex items-center justify-center gap-1 min-w-[44px] shadow-sm disabled:hover:bg-white disabled:hover:text-brand-ink"
                      >
                        다음
                      </button>
                    </div>
                  )}
                </div>
              )}
            </div>
          )}
        </div>
      </main>

      {/* Bottom Nav (Mobile Style) */}
      <nav className="fixed bottom-0 left-0 right-0 bg-white/95 backdrop-blur-lg border-t-2 border-brand-primary/25 py-2 flex justify-around items-center md:hidden z-40 shadow-[0_-4px_20px_rgba(0,0,0,0.08)]">
        <button 
          onClick={() => setActiveTab('history')}
          className={cn(
            "flex flex-col items-center gap-1 py-1.5 px-6 rounded-2xl transition-all cursor-pointer", 
            activeTab === 'history' ? "text-brand-primary font-black scale-105" : "text-brand-ink/50"
          )}
        >
          <BookOpen className="w-6 h-6 stroke-[2.5]" />
          <span className="text-[10px] font-black">읽은 책</span>
        </button>
        <button 
          onClick={() => setActiveTab('upload')}
          className={cn(
            "flex flex-col items-center gap-1 py-1.5 px-6 rounded-2xl transition-all cursor-pointer", 
            activeTab === 'upload' ? "text-brand-secondary font-black scale-105" : "text-brand-ink/50"
          )}
        >
          <Upload className="w-6 h-6 stroke-[2.5]" />
          <span className="text-[10px] font-black">업로드</span>
        </button>
      </nav>

      {/* Settings and Family Sharing Side Drawer */}
      <AnimatePresence>
        {isSettingsOpen && (
          <motion.div 
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            className="fixed inset-0 bg-brand-ink/40 backdrop-blur-sm z-50 flex justify-start"
            onClick={() => setIsSettingsOpen(false)}
          >
            <motion.div 
              initial={{ x: "-100%" }}
              animate={{ x: 0 }}
              exit={{ x: "-100%" }}
              transition={{ type: "spring", damping: 26, stiffness: 220 }}
              className="bg-white h-full w-[50vw] min-w-[290px] sm:min-w-[380px] p-4 sm:p-5 border-r-2 border-brand-primary/15 shadow-2xl relative overflow-hidden flex flex-col justify-between"
              onClick={(e) => e.stopPropagation()}
            >
              <div>
                {/* Decorative elements */}
                <div className="absolute -top-12 -right-12 w-32 h-32 bg-brand-accent/15 rounded-full blur-2xl pointer-events-none" />
                <div className="absolute -bottom-12 -left-12 w-32 h-32 bg-brand-secondary/15 rounded-full blur-2xl pointer-events-none" />

                <div className="flex items-center justify-between mb-3.5 relative z-10">
                  <div className="flex items-center gap-2">
                    <div className="w-8 h-8 bg-brand-primary rounded-xl flex items-center justify-center shadow-md shrink-0">
                      <Library className="w-4 h-4 text-white" />
                    </div>
                    <div>
                      <h2 className="text-base sm:text-lg font-serif font-bold text-brand-ink leading-tight">설정 🏠</h2>
                      <p className="text-[9px] text-brand-primary font-black uppercase tracking-wider">Settings</p>
                    </div>
                  </div>
                  <button 
                    onClick={() => {
                      setIsSettingsOpen(false);
                      setFamilyError(null);
                    }}
                    className="w-7 h-7 rounded-full bg-brand-soft flex items-center justify-center text-brand-ink/50 hover:text-brand-ink hover:bg-brand-primary/15 transition-colors cursor-pointer border border-brand-primary/10 shrink-0"
                  >
                    <X className="w-3.5 h-3.5 stroke-[2.5]" />
                  </button>
                </div>

                <div className="space-y-3 relative z-10">
                  {/* Family Sharing Section */}
                  <div className="bg-brand-soft border-2 border-brand-primary/15 rounded-2xl p-3 sm:p-3.5">
                    <h3 className="font-black text-xs sm:text-sm text-brand-ink mb-2.5 flex items-center gap-1.5">
                      <span>👨‍👩‍👧‍👦 우리 가족 공유</span>
                    </h3>

                    {isFamilyProcessing ? (
                      <div className="py-4 flex flex-col items-center justify-center gap-1.5">
                        <Loader2 className="w-5 h-5 animate-spin text-brand-primary" />
                        <span className="text-xs text-brand-ink/50 font-bold">처리 중...</span>
                      </div>
                    ) : user?.familyCode ? (
                      <div className="space-y-2.5">
                        <div className="bg-white rounded-xl p-2.5 border border-brand-primary/15 shadow-sm">
                          <span className="text-[9px] font-black text-brand-primary uppercase tracking-wider block mb-1">가족 공유 코드</span>
                          <div className="flex items-center gap-1.5">
                            <span className="font-mono text-sm sm:text-base font-black text-brand-ink tracking-wider bg-brand-soft px-2 py-1 rounded-lg border border-brand-primary/10 flex-1 select-all text-center">
                              {user.familyCode}
                            </span>
                            <button 
                              onClick={() => {
                                navigator.clipboard.writeText(user.familyCode || '');
                                alert('공유 코드가 복사되었습니다! 📋');
                              }}
                              className="bg-brand-primary text-white text-[10px] sm:text-[11px] px-2.5 py-1.5 rounded-md font-black hover:bg-brand-primary/90 transition-all shadow-sm shrink-0 cursor-pointer text-center"
                            >
                              복사
                            </button>
                          </div>
                        </div>

                        {/* Send invitation code to family via email */}
                        <div className="bg-white rounded-xl p-2.5 border border-brand-primary/15 shadow-sm space-y-2">
                          <span className="text-[9px] font-black text-brand-primary uppercase tracking-wider block mb-1">가족에게 코드 보내기 (이메일)</span>
                          <div className="flex items-center gap-1.5">
                            <input 
                              type="email"
                              placeholder="가족 이메일 입력"
                              value={inviteEmailInput}
                              onChange={(e) => setInviteEmailInput(e.target.value)}
                              className="bg-brand-soft border border-brand-primary/20 rounded-md px-2 py-1 text-xs font-bold w-full min-w-0 placeholder:text-brand-ink/40 focus:outline-none focus:border-brand-primary"
                            />
                            <button
                              onClick={handleSendCode}
                              disabled={isSendingCode || !inviteEmailInput.trim()}
                              className="bg-brand-secondary text-white text-[10px] sm:text-[11px] h-7 px-2.5 rounded-md font-black hover:bg-brand-secondary/90 transition-all shadow-sm shrink-0 flex items-center justify-center gap-1 disabled:opacity-40 cursor-pointer"
                            >
                              <span>{isSendingCode ? '전송...' : 'GO'}</span>
                              {!isSendingCode && <Send className="w-2.5 h-2.5" />}
                            </button>
                          </div>

                          {emailPreviewUrl && (
                            <div className="p-2 bg-amber-50 border border-amber-200 rounded-lg text-[10px] text-amber-900 leading-relaxed space-y-1.5 text-left">
                              <p className="font-bold flex items-center gap-1">
                                <span>✉️ 가상 테스트 메일 발송 완료!</span>
                              </p>
                              <p className="text-amber-800">
                                현재 시스템이 개발/테스트용 메일 서버를 사용 중이므로 실제 수신자의 메일함 대신 가상 메일함으로 전송되었습니다.
                              </p>
                              <div className="flex gap-1.5 pt-1">
                                <a 
                                  href={emailPreviewUrl} 
                                  target="_blank" 
                                  rel="noopener noreferrer" 
                                  className="inline-block bg-amber-700 hover:bg-amber-800 text-white font-black px-2 py-1 rounded text-[9px] transition-all"
                                >
                                  전송된 메일 보기 🔍
                                </a>
                                <button 
                                  onClick={() => setEmailPreviewUrl(null)} 
                                  className="text-[9px] text-amber-700 hover:text-amber-950 underline cursor-pointer"
                                >
                                  닫기
                                </button>
                              </div>
                            </div>
                          )}
                        </div>

                        {/* Family Members List */}
                        <div className="bg-white rounded-xl p-2.5 border border-brand-primary/15 shadow-sm">
                          <span className="text-[9px] font-black text-brand-primary uppercase tracking-wider block mb-1">참여 가족 ({familyMembers.length}명)</span>
                          <div className="space-y-1 max-h-24 overflow-y-auto pr-1">
                            {familyMembers.map(member => (
                              <div key={member.uid} className="flex items-center gap-1.5 py-0.5 border-b border-brand-soft last:border-0">
                                <img 
                                  src={member.photoURL || 'https://via.placeholder.com/150'} 
                                  alt={member.displayName} 
                                  className="w-4 h-4 rounded-full border border-brand-primary/10 shrink-0" 
                                  referrerPolicy="no-referrer"
                                />
                                <div className="min-w-0 flex-1">
                                  <p className="text-[10px] font-black text-brand-ink truncate flex items-center gap-1">
                                    <span>{member.displayName}</span>
                                    {member.uid === user.uid && (
                                      <span className="text-[7px] bg-brand-primary/10 text-brand-primary px-1 rounded font-black">나</span>
                                    )}
                                  </p>
                                </div>
                              </div>
                            ))}
                          </div>
                        </div>

                        {/* Leave Group Button */}
                        <button 
                          onClick={async () => {
                            if (window.confirm('가족 그룹 공유를 해제하시겠습니까?')) {
                              await handleLeaveFamily();
                            }
                          }}
                          className="w-full text-center text-[10px] sm:text-[11px] font-black text-red-600 bg-red-50 hover:bg-red-100/75 py-1.5 rounded-lg transition-all border border-red-200 cursor-pointer"
                        >
                          가족 그룹 나가기
                        </button>
                      </div>
                    ) : (
                      <div className="space-y-2.5">
                        {/* Create a New Family */}
                        <div className="bg-white rounded-xl p-2.5 border border-brand-primary/15 shadow-sm">
                          <button 
                            onClick={handleCreateFamily}
                            className="w-full bg-brand-secondary text-white text-[10px] sm:text-[11px] py-2 rounded-md font-black hover:bg-brand-secondary/90 hover:scale-[1.01] active:scale-[0.99] transition-all shadow-sm flex items-center justify-center gap-1 cursor-pointer"
                          >
                            <span>새 그룹 만들기</span>
                          </button>
                        </div>

                        <div className="flex items-center justify-center gap-1.5 py-0.5">
                          <div className="h-[1px] bg-brand-primary/15 flex-1" />
                          <span className="text-[9px] text-brand-ink/40 font-black uppercase">또는</span>
                          <div className="h-[1px] bg-brand-primary/15 flex-1" />
                        </div>

                        {/* Join Existing Family */}
                        <div className="bg-white rounded-xl p-2.5 border border-brand-primary/15 shadow-sm">
                          <p className="text-[10px] font-black text-brand-ink/75 mb-1.5 text-center">가족 코드 입력</p>
                          <div className="flex flex-col gap-1.5">
                            <input 
                              type="text" 
                              placeholder="코드 6자리" 
                              value={familyCodeInput}
                              onChange={(e) => {
                                setFamilyCodeInput(e.target.value.toUpperCase().slice(0, 12));
                                setFamilyError(null);
                              }}
                              className="bg-brand-soft border border-brand-primary/20 rounded-md px-2 py-1 text-xs font-black tracking-wider font-mono text-center placeholder:text-brand-ink/40 focus:outline-none focus:border-brand-primary focus:ring-2 focus:ring-brand-primary/10 uppercase"
                            />
                            <button 
                              onClick={handleJoinFamily}
                              disabled={!familyCodeInput.trim()}
                              className="bg-brand-primary text-white text-xs py-1.5 rounded-md font-black hover:bg-brand-primary/90 transition-all shadow-sm disabled:opacity-40 cursor-pointer"
                            >
                              참여하기
                            </button>
                          </div>
                        </div>
                      </div>
                    )}

                    {familyError && (
                      <p className="text-[9px] text-red-600 font-bold mt-2 flex items-center justify-center gap-1">
                        <AlertCircle className="w-3 h-3 shrink-0" />
                        <span>{familyError}</span>
                      </p>
                    )}
                  </div>
                </div>
              </div>

              {/* App Info / Credits */}
              <div className="text-center text-[9px] text-brand-ink/40 font-black border-t border-brand-soft pt-2.5 mt-3 z-10 shrink-0">
                <p>우리가족 도서관 • 공유 완료</p>
              </div>
            </motion.div>
          </motion.div>
        )}
      </AnimatePresence>
    </div>
  </ErrorBoundary>
);
}
