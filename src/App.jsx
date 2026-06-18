import React, { useState, useEffect, useMemo, useRef } from 'react';
import * as XLSX from 'xlsx';
import { 
  TrendingUp, 
  TrendingDown, 
  Wallet, 
  Upload, 
  FileSpreadsheet, 
  Plus, 
  Edit, 
  Trash2, 
  Printer, 
  Download, 
  Settings, 
  CreditCard, 
  ArrowUpRight, 
  ArrowDownRight, 
  Calendar, 
  ChevronRight, 
  Search, 
  Filter, 
  Sparkles, 
  Moon, 
  Sun, 
  RefreshCw, 
  Check, 
  AlertCircle, 
  X,
  PieChart,
  FileText,
  Copy
} from 'lucide-react';
import './App.css';

// ----------------------------------------------------
// DEFAULT DUMMY DATA FOR INITIAL WOW EFFECT
// ----------------------------------------------------
const DEFAULT_ACCOUNTS = [
  { id: 'acc_1', bankName: '신한은행', accountName: '운영자금통장', accountNumber: '110-123-456789', carryoverBalance: 125000000, currency: 'KRW', exchangeRate: 1 },
  { id: 'acc_2', bankName: '국민은행', accountName: '매출수금통장', accountNumber: '407-910-123456', carryoverBalance: 45000000, currency: 'KRW', exchangeRate: 1 },
  { id: 'acc_3', bankName: 'IBK기업은행', accountName: '구매 및 급여통장', accountNumber: '010-9876-54321', carryoverBalance: 80000000, currency: 'KRW', exchangeRate: 1 },
  { id: 'acc_4', bankName: '하나은행', accountName: '외화해외송금통장', accountNumber: '291-910-555555', carryoverBalance: 30000, currency: 'USD', exchangeRate: 1380 }
];

// Helper to get dates relative to today
const getRelativeDateStr = (daysAgo) => {
  const d = new Date();
  d.setDate(d.getDate() - daysAgo);
  return d.toISOString().split('T')[0];
};

const DEFAULT_TRANSACTIONS = [
  // Current month (May 2026 / relative to current system date)
  { id: 'tx_1', accountId: 'acc_2', date: getRelativeDateStr(24), description: '주식회사 에이비씨 매출 대금 수금', deposit: 15500000, withdrawal: 0, category: '매출수익', isManual: false },
  { id: 'tx_2', accountId: 'acc_1', date: getRelativeDateStr(20), description: '사무실 월세 (5월분 임차료)', deposit: 0, withdrawal: 3500000, category: '일반경비', isManual: false },
  { id: 'tx_3', accountId: 'acc_3', date: getRelativeDateStr(18), description: '협력사 원자재 납품 대금 결제', deposit: 0, withdrawal: 8400000, category: '제조원가(원재료)', isManual: false },
  { id: 'tx_4', accountId: 'acc_2', date: getRelativeDateStr(14), description: '디에스 테크놀로지 추가 매출 대금', deposit: 22000000, withdrawal: 0, category: '매출수익', isManual: false },
  { id: 'tx_usd1', accountId: 'acc_4', date: getRelativeDateStr(12), description: '글로벌 무역 수주 대금 수금 (USD)', deposit: 8500, withdrawal: 0, category: '매출수익', isManual: false },
  { id: 'tx_5', accountId: 'acc_1', date: getRelativeDateStr(10), description: '페이스북 및 구글 키워드 온라인 광고비', deposit: 0, withdrawal: 2200000, category: '일반경비', isManual: false },
  { id: 'tx_6', accountId: 'acc_3', date: getRelativeDateStr(4), description: '5월 임직원 정기 급여 이체', deposit: 0, withdrawal: 15800000, category: '급여', isManual: false },
  { id: 'tx_usd2', accountId: 'acc_4', date: getRelativeDateStr(3), description: 'AWS 해외 클라우드 호스팅 결제 (USD)', deposit: 0, withdrawal: 1200, category: '일반경비', isManual: false },
  { id: 'tx_7', accountId: 'acc_1', date: getRelativeDateStr(3), description: '신한 정기예금 이자 수익 수취', deposit: 350000, withdrawal: 0, category: '기타수익', isManual: false },
  { id: 'tx_8', accountId: 'acc_3', date: getRelativeDateStr(2), description: '부가세 예정 고지 납부', deposit: 0, withdrawal: 4200000, category: '세금과공과', isManual: false },
  { id: 'tx_9', accountId: 'acc_1', date: getRelativeDateStr(1), description: '사무용 프린터 토너 및 A4용지 구매', deposit: 0, withdrawal: 450000, category: '일반경비', isManual: true },
  { id: 'tx_10', accountId: 'acc_2', date: getRelativeDateStr(0), description: '케이엠 솔루션 납품 잔금 입금', deposit: 18500000, withdrawal: 0, category: '매출수익', isManual: false },
  
  // Previous months for chart comparison (April 2026 / March 2026)
  { id: 'tx_prev1', accountId: 'acc_2', date: '2026-04-10', description: '4월 총 매출 정산 수금', deposit: 68000000, withdrawal: 0, category: '매출수익', isManual: false },
  { id: 'tx_prev2', accountId: 'acc_3', date: '2026-04-25', description: '4월 정기 급여 및 상여금 지출', deposit: 0, withdrawal: 18500000, category: '급여', isManual: false },
  { id: 'tx_prev3', accountId: 'acc_1', date: '2026-04-28', description: '4월 연구소 장비 리스료 결제', deposit: 0, withdrawal: 6200000, category: '일반경비', isManual: false },
  
  { id: 'tx_prev4', accountId: 'acc_2', date: '2026-03-12', description: '3월 매출 분기 수입 정산', deposit: 55000000, withdrawal: 0, category: '매출수익', isManual: false },
  { id: 'tx_prev5', accountId: 'acc_3', date: '2026-03-25', description: '3월 정기 급여 지출', deposit: 0, withdrawal: 15800000, category: '급여', isManual: false },
  { id: 'tx_prev6', accountId: 'acc_1', date: '2026-03-27', description: '법인 종합소득세 선납', deposit: 0, withdrawal: 7800000, category: '세금과공과', isManual: false }
];

const CATEGORY_KEYWORDS = [
  { key: '급여', cat: '급여' },
  { key: '상여', cat: '급여' },
  { key: '임차', cat: '일반경비' },
  { key: '월세', cat: '일반경비' },
  { key: '세금', cat: '세금과공과' },
  { key: '공과', cat: '세금과공과' },
  { key: '부가세', cat: '세금과공과' },
  { key: '법인세', cat: '세금과공과' },
  { key: '원재료', cat: '제조원가(원재료)' },
  { key: '원자재', cat: '제조원가(원재료)' },
  { key: '매입', cat: '제조원가(원재료)' },
  { key: '매출', cat: '매출수익' },
  { key: '수금', cat: '매출수익' },
  { key: '입금', cat: '매출수익' },
  { key: '이자수익', cat: '기타수익' },
  { key: '이자비용', cat: '이자비용' },
  { key: '이자 납부', cat: '이자비용' },
  { key: '연구', cat: '경상연구개발비' },
  { key: '개발', cat: '경상연구개발비' },
  { key: '광고', cat: '일반경비' },
  { key: '소모품', cat: '일반경비' },
  { key: '야근', cat: '일반경비' },
  { key: '교통', cat: '일반경비' },
  { key: '접대', cat: '일반경비' }
];

// Helper to auto-categorize based on description
const autoCategorize = (desc) => {
  if (!desc) return '기타';
  for (const item of CATEGORY_KEYWORDS) {
    if (desc.includes(item.key)) {
      return item.cat;
    }
  }
  return '일반경비';
};

export default function App() {
  // ----------------------------------------------------
  // CORE STATE
  // ----------------------------------------------------
  const [accounts, setAccounts] = useState(() => {
    const saved = localStorage.getItem('sme_accounts');
    if (saved) {
      const parsed = JSON.parse(saved);
      const needsMigration = !parsed.some(acc => acc.id === 'acc_4');
      if (needsMigration) {
        const migrated = [
          ...parsed.map(acc => ({ ...acc, currency: acc.currency || 'KRW', exchangeRate: acc.exchangeRate || 1 })),
          { id: 'acc_4', bankName: '하나은행', accountName: '외화해외송금통장', accountNumber: '291-910-555555', carryoverBalance: 30000, currency: 'USD', exchangeRate: 1380 }
        ];
        localStorage.setItem('sme_accounts', JSON.stringify(migrated));
        return migrated;
      }
      return parsed;
    }
    return DEFAULT_ACCOUNTS;
  });

  const [transactions, setTransactions] = useState(() => {
    const saved = localStorage.getItem('sme_transactions');
    const CATEGORY_MAP_OLD_TO_NEW = {
      '매출': '매출수익',
      '원재료매입': '제조원가(원재료)',
      '임차료': '일반경비',
      '기타': '기타비용'
    };
    const normalizeCategory = (cat) => CATEGORY_MAP_OLD_TO_NEW[cat] || cat;

    if (saved) {
      const parsed = JSON.parse(saved).map(tx => ({ ...tx, category: normalizeCategory(tx.category) }));
      const needsMigration = !parsed.some(tx => tx.id === 'tx_usd1');
      if (needsMigration) {
        const migrated = [
          ...parsed,
          { id: 'tx_usd1', accountId: 'acc_4', date: getRelativeDateStr(12), description: '글로벌 무역 수주 대금 수금 (USD)', deposit: 8500, withdrawal: 0, category: '매출수익', isManual: false },
          { id: 'tx_usd2', accountId: 'acc_4', date: getRelativeDateStr(3), description: 'AWS 해외 클라우드 호스팅 결제 (USD)', deposit: 0, withdrawal: 1200, category: '일반경비', isManual: false }
        ];
        localStorage.setItem('sme_transactions', JSON.stringify(migrated));
        return migrated;
      }
      return parsed;
    }
    return DEFAULT_TRANSACTIONS;
  });

  const [activeTab, setActiveTab] = useState('dashboard');
  const [theme, setTheme] = useState(() => {
    return localStorage.getItem('sme_theme') || 'light';
  });

  // Modals & Forms State
  const [showAddAccModal, setShowAddAccModal] = useState(false);
  const [editingAccount, setEditingAccount] = useState(null);
  const [newAccData, setNewAccData] = useState({
    bankName: '', accountName: '', accountNumber: '', carryoverBalance: ''
  });

  const [showAddTxModal, setShowAddTxModal] = useState(false);
  const [editingTransaction, setEditingTransaction] = useState(null);
  const [newTxData, setNewTxData] = useState({
    accountId: '', date: new Date().toISOString().split('T')[0],
    description: '', amount: '', type: 'withdrawal', category: '일반경비'
  });

  // Table Filters State
  const [searchQuery, setSearchQuery] = useState('');
  const [filterAccount, setFilterAccount] = useState('all');
  const [filterType, setFilterType] = useState('all');
  const [filterDateStart, setFilterDateStart] = useState('');
  const [filterDateEnd, setFilterDateEnd] = useState('');

  // Selected transactions state for bulk delete
  const [selectedTxIds, setSelectedTxIds] = useState([]);

  // Auto-reset selection on filter change
  useEffect(() => {
    setSelectedTxIds([]);
  }, [searchQuery, filterAccount, filterType, filterDateStart, filterDateEnd]);

  // Bulk delete transactions handler
  const handleDeleteSelectedTransactions = () => {
    if (window.confirm(`선택한 ${selectedTxIds.length}건의 거래 내역을 정말로 삭제하시겠습니까?`)) {
      setTransactions(prev => prev.filter(tx => !selectedTxIds.includes(tx.id)));
      setSelectedTxIds([]);
      addToast('선택한 거래 내역이 성공적으로 삭제되었습니다.', 'info');
    }
  };

  // Report Date Selection
  const [reportDate, setReportDate] = useState(new Date().toISOString().split('T')[0]);

  // Approval signature blocks state
  const [approvalSignatures, setApprovalSignatures] = useState({
    title1: '담당', stamp1: '재무담당',
    title2: '검토', stamp2: '',
    title3: '승인', stamp3: '대표이사'
  });

  // Copy the entire Daily Cash Flow Report as a beautifully styled HTML table to clipboard
  const handleCopyEntireReport = () => {
    const printTime = new Date().toLocaleString('ko-KR');
    
    // 1. Build the Approval block HTML
    const approvalHtml = `
<table border="1" style="border-collapse: collapse; border: 1px solid #cbd5e1; text-align: center; font-family: sans-serif; font-size: 13px; float: right; margin-bottom: 20px;">
  <tr>
    <td rowspan="2" style="width: 24px; padding: 8px; background-color: #f8fafc; font-weight: bold; color: #475569; border: 1px solid #cbd5e1; vertical-align: middle;">결<br/>재</td>
    <td style="width: 80px; padding: 6px; background-color: #f8fafc; font-weight: bold; color: #475569; border: 1px solid #cbd5e1;">${approvalSignatures.title1 || ''}</td>
    <td style="width: 80px; padding: 6px; background-color: #f8fafc; font-weight: bold; color: #475569; border: 1px solid #cbd5e1;">${approvalSignatures.title2 || ''}</td>
    <td style="width: 80px; padding: 6px; background-color: #f8fafc; font-weight: bold; color: #475569; border: 1px solid #cbd5e1;">${approvalSignatures.title3 || ''}</td>
  </tr>
  <tr style="height: 55px;">
    <td style="vertical-align: middle; padding: 4px; border: 1px solid #cbd5e1; color: #64748b;">${approvalSignatures.stamp1 || ''}</td>
    <td style="vertical-align: middle; padding: 4px; border: 1px solid #cbd5e1; color: #64748b;">${approvalSignatures.stamp2 || ''}</td>
    <td style="vertical-align: middle; padding: 4px; border: 1px solid #cbd5e1; color: #64748b;">${approvalSignatures.stamp3 || ''}</td>
  </tr>
</table>
<div style="clear: both;"></div>
    `;

    // 2. Build Account Summary Table
    let summaryRowsHtml = '';
    dailyReportData.accountsSummary.forEach(acc => {
      const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
      const formattedCarryover = formatCurrency(acc.priorBalance, acc.currency);
      const formattedCarryoverKRW = acc.currency !== 'KRW' ? ` (${formatKRW(acc.priorBalance * rate).replace('₩ ', '')}원)` : '';
      
      const formattedDeposit = formatCurrency(acc.todayDeposit, acc.currency);
      const formattedDepositKRW = acc.currency !== 'KRW' ? ` (${formatKRW(acc.todayDeposit * rate).replace('₩ ', '')}원)` : '';

      const formattedWithdrawal = formatCurrency(acc.todayWithdrawal, acc.currency);
      const formattedWithdrawalKRW = acc.currency !== 'KRW' ? ` (${formatKRW(acc.todayWithdrawal * rate).replace('₩ ', '')}원)` : '';

      const formattedEnding = formatCurrency(acc.endingBalance, acc.currency);
      const formattedEndingKRW = acc.currency !== 'KRW' ? ` (${formatKRW(acc.endingBalance * rate).replace('₩ ', '')}원)` : '';

      summaryRowsHtml += `
        <tr style="height: 35px;">
          <td style="padding: 8px; border: 1px solid #e2e8f0; font-weight: bold; color: #1e293b;">${acc.bankName}</td>
          <td style="padding: 8px; border: 1px solid #e2e8f0; color: #475569; font-family: monospace;">${formatAccNo(acc.accountNumber)}</td>
          <td style="padding: 8px; border: 1px solid #e2e8f0; color: #64748b;">${acc.accountName}</td>
          <td style="padding: 8px; border: 1px solid #e2e8f0; text-align: right; color: #334155;">${formattedCarryover}${formattedCarryoverKRW}</td>
          <td style="padding: 8px; border: 1px solid #e2e8f0; text-align: right; color: #15803d; font-weight: bold;">+${formattedDeposit}${formattedDepositKRW}</td>
          <td style="padding: 8px; border: 1px solid #e2e8f0; text-align: right; color: #b91c1c; font-weight: bold;">-${formattedWithdrawal}${formattedWithdrawalKRW}</td>
          <td style="padding: 8px; border: 1px solid #e2e8f0; text-align: right; color: #0f172a; font-weight: bold; background-color: #f8fafc;">${formattedEnding}${formattedEndingKRW}</td>
        </tr>
      `;
    });

    const totalRowHtml = `
      <tr style="height: 38px; background-color: #f1f5f9; font-weight: bold;">
        <td colspan="3" style="padding: 8px; border: 1px solid #cbd5e1; text-align: center; color: #1e293b;">통합 합계액 (KRW 환산 총액)</td>
        <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: right; color: #1e293b;">${formatKRW(dailyReportData.totals.priorBalance).replace('₩ ', '')}원</td>
        <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: right; color: #15803d;">+${formatKRW(dailyReportData.totals.todayDeposit).replace('₩ ', '')}원</td>
        <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: right; color: #b91c1c;">-${formatKRW(dailyReportData.totals.todayWithdrawal).replace('₩ ', '')}원</td>
        <td style="padding: 8px; border: 1px solid #cbd5e1; text-align: right; color: #4338ca; font-weight: 900; background-color: #e2e8f0;">${formatKRW(dailyReportData.totals.endingBalance).replace('₩ ', '')}원</td>
      </tr>
    `;

    // 3. Build Transactions Details Table
    let detailRowsHtml = '';
    if (dailyReportData.transactionsDetails.length === 0) {
      detailRowsHtml = `
        <tr style="height: 50px;">
          <td colspan="6" style="padding: 12px; border: 1px solid #e2e8f0; text-align: center; color: #94a3b8; font-style: italic;">
            기준일(${reportDate})에 등록된 입출금 상세 내역이 존재하지 않습니다.
          </td>
        </tr>
      `;
    } else {
      dailyReportData.transactionsDetails.forEach((tx, idx) => {
        const acc = accountBalances[tx.accountId] || {};
        const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
        
        let typeText = '';
        let typeColor = '';
        if (tx.deposit > 0) {
          typeText = '입금';
          typeColor = '#15803d';
        } else {
          typeText = '출금';
          typeColor = '#b91c1c';
        }

        const formattedDeposit = tx.deposit > 0 ? `+${formatCurrency(tx.deposit, acc.currency)}${acc.currency !== 'KRW' ? ` (${formatKRW(tx.deposit * rate).replace('₩ ', '')}원)` : ''}` : '-';
        const formattedWithdrawal = tx.withdrawal > 0 ? `-${formatCurrency(tx.withdrawal, acc.currency)}${acc.currency !== 'KRW' ? ` (${formatKRW(tx.withdrawal * rate).replace('₩ ', '')}원)` : ''}` : '-';

        detailRowsHtml += `
          <tr style="height: 35px;">
            <td style="padding: 8px; border: 1px solid #e2e8f0; text-align: center; color: #475569;">${tx.date}</td>
            <td style="padding: 8px; border: 1px solid #e2e8f0; color: #1e293b;">
              <strong>${acc.bankName || '미지정'}</strong>
              <div style="font-size: 11px; color: #64748b;">${acc.accountName || '-'}</div>
            </td>
            <td style="padding: 8px; border: 1px solid #e2e8f0; text-align: center;">
              <span style="display: inline-block; padding: 2px 6px; font-size: 11px; font-weight: bold; border-radius: 4px; background-color: ${tx.deposit > 0 ? '#dcfce7' : '#fee2e2'}; color: ${typeColor};">
                ${typeText}
              </span>
            </td>
            <td style="padding: 8px; border: 1px solid #e2e8f0; text-align: right; color: #15803d; font-weight: bold;">${formattedDeposit}</td>
            <td style="padding: 8px; border: 1px solid #e2e8f0; text-align: right; color: #b91c1c; font-weight: bold;">${formattedWithdrawal}</td>
            <td style="padding: 8px; border: 1px solid #e2e8f0; color: #334155;">${tx.description}</td>
          </tr>
        `;
      });
    }

    // 4. Assemble the full document HTML with inlined style
    const fullHtml = `
<div style="width: 100%; max-width: 800px; padding: 20px; font-family: 'Malgun Gothic', '맑은 고딕', sans-serif; color: #1e293b; background-color: #ffffff; margin: 0 auto; line-height: 1.5;">
  
  <!-- Header Table -->
  <table style="width: 100%; border-collapse: collapse; margin-bottom: 20px;">
    <tr>
      <td style="vertical-align: top; text-align: left;">
        <h2 style="margin: 0; font-size: 24px; font-weight: bold; color: #0f172a; letter-spacing: 2px;">자 금 일 보</h2>
        <div style="font-size: 12px; color: #64748b; margin-top: 4px;">Daily Cash Flow Report</div>
        <div style="font-size: 13px; color: #475569; margin-top: 15px;">
          작성기준일: <strong style="color: #0f172a;">${reportDate}</strong><br/>
          출력일시: ${printTime}
        </div>
      </td>
      <td style="text-align: right; vertical-align: top;">
        ${approvalHtml}
      </td>
    </tr>
  </table>
  
  <!-- Section 1 -->
  <div style="margin-top: 30px;">
    <h3 style="font-size: 14px; font-weight: bold; color: #0f172a; border-left: 4px solid #4f46e5; padding-left: 8px; margin-bottom: 12px; text-align: left;">
      1. 계좌별 자금 총괄 증감표
    </h3>
    <table style="width: 100%; border-collapse: collapse; font-size: 12px; border: 1px solid #cbd5e1; text-align: left;">
      <thead>
        <tr style="background-color: #f8fafc; height: 35px; text-align: center; font-weight: bold; color: #334155;">
          <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: center;">은행명</th>
          <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: center;">계좌번호</th>
          <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: center;">계좌구분(용도)</th>
          <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: right;">전일 잔액 (A)</th>
          <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: right;">금일 입금 (B)</th>
          <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: right;">금일 출금 (C)</th>
          <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: right;">금일 마감 잔액 (A+B-C)</th>
        </tr>
      </thead>
      <tbody>
        ${summaryRowsHtml}
        ${totalRowHtml}
      </tbody>
    </table>
  </div>
  
  <!-- Section 2 -->
  <div style="margin-top: 35px;">
    <h3 style="font-size: 14px; font-weight: bold; color: #0f172a; border-left: 4px solid #4f46e5; padding-left: 8px; margin-bottom: 12px; text-align: left;">
      2. 금일 입출금 세부 내역
    </h3>
    <table style="width: 100%; border-collapse: collapse; font-size: 12px; border: 1px solid #cbd5e1; text-align: left;">
      <thead>
        <tr style="background-color: #f8fafc; height: 35px; text-align: center; font-weight: bold; color: #334155;">
          <th style="padding: 8px; border: 1px solid #cbd5e1; width: 90px; text-align: center;">거래일자</th>
          <th style="padding: 8px; border: 1px solid #cbd5e1; width: 140px; text-align: center;">은행/계좌</th>
          <th style="padding: 8px; border: 1px solid #cbd5e1; width: 60px; text-align: center;">구분</th>
          <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: right;">입금액</th>
          <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: right;">출금액</th>
          <th style="padding: 8px; border: 1px solid #cbd5e1; text-align: center;">거래내용 (적요)</th>
        </tr>
      </thead>
      <tbody>
        ${detailRowsHtml}
      </tbody>
    </table>
  </div>

  <div style="margin-top: 30px; font-size: 11px; color: #64748b; text-align: right;">
    * 본 보고서는 RADIANT (ON) Cashflow 자금운용대장 시스템에서 자동 생성되었습니다.
  </div>

</div>
    `;

    const plainText = `[자금일보]\n작성기준일: ${reportDate}\n\n상세 자금 증감 현황 및 거래 내역은 HTML 표 형식으로 클립보드에 복사되었습니다. 그룹웨어 기안창에 붙여넣기(Ctrl+V) 하세요.`;

    try {
      if (navigator.clipboard && window.ClipboardItem) {
        const clipboardItem = new ClipboardItem({
          "text/html": new Blob([fullHtml], { type: "text/html" }),
          "text/plain": new Blob([plainText], { type: "text/plain" })
        });
        navigator.clipboard.write([clipboardItem]).then(() => {
          addToast('자금일보 전체 내용이 표(HTML) 형식으로 복사되었습니다! 사내 그룹웨어 기안창이나 메일 본문에 붙여넣기(Ctrl+V) 하시면 결재 문서가 바로 완성됩니다.', 'success');
        });
      } else {
        navigator.clipboard.writeText(plainText).then(() => {
          addToast('클립보드에 텍스트가 복사되었습니다.', 'success');
        });
      }
    } catch (err) {
      console.error(err);
      addToast('클립보드 복사에 실패했습니다.', 'error');
    }
  };

  // Excel Upload States
  const [excelData, setExcelData] = useState(null);
  const [excelRawRows, setExcelRawRows] = useState([]);
  const [excelHeaders, setExcelHeaders] = useState([]);
  const [excelRows, setExcelRows] = useState([]);
  const [hasHeaderRow, setHasHeaderRow] = useState(true);
  const [columnMapping, setColumnMapping] = useState({
    date: '', description: '', deposit: '', withdrawal: '', accountNumber: ''
  });
  const [uploadTargetAccountId, setUploadTargetAccountId] = useState('');
  const [dragActive, setDragActive] = useState(false);

  // Helper to convert index to Excel column letters (e.g. 0 -> A, 1 -> B, 26 -> AA)
  const getExcelColumnLetter = (colIdx) => {
    let temp = colIdx;
    let letter = '';
    while (temp >= 0) {
      letter = String.fromCharCode((temp % 26) + 65) + letter;
      temp = Math.floor(temp / 26) - 1;
    }
    return letter;
  };

  // Dynamically map headers and rows when raw rows or header config toggles
  useEffect(() => {
    if (excelRawRows.length === 0) return;

    if (hasHeaderRow) {
      // First row as headers
      const headers = excelRawRows[0].map((h, i) => h ? String(h).trim() : `열_${getExcelColumnLetter(i)}`);
      const rows = excelRawRows.slice(1);
      setExcelHeaders(headers);
      setExcelRows(rows);

      // Auto-match headers based on keywords
      const mapping = { date: '', description: '', deposit: '', withdrawal: '', accountNumber: '' };
      headers.forEach((h) => {
        const lh = h.toLowerCase();
        if (lh.includes('일자') || lh.includes('날짜') || lh.includes('거래일') || lh.includes('date')) {
          mapping.date = h;
        } else if (lh.includes('적요') || lh.includes('내용') || lh.includes('거래내용') || lh.includes('description') || lh.includes('summary')) {
          mapping.description = h;
        } else if (lh.includes('입금') || lh.includes('맡기신') || lh.includes('수납') || lh.includes('deposit') || lh.includes('inflow')) {
          mapping.deposit = h;
        } else if (lh.includes('출금') || lh.includes('찾으신') || lh.includes('지출') || lh.includes('withdrawal') || lh.includes('outflow')) {
          mapping.withdrawal = h;
        } else if (lh.includes('계좌') || lh.includes('계좌번호') || lh.includes('account')) {
          mapping.accountNumber = h;
        }
      });
      setColumnMapping(mapping);
    } else {
      // Columns as letters A, B, C, D...
      const maxColCount = Math.max(...excelRawRows.map(r => r.length), 0);
      const headers = Array.from({ length: maxColCount }, (_, i) => getExcelColumnLetter(i));
      const rows = excelRawRows; // First row is also data!
      setExcelHeaders(headers);
      setExcelRows(rows);

      // Fallback mapping: A: Date, B: Desc, C: Deposit, D: Withdrawal
      setColumnMapping({
        date: headers[0] || '',
        description: headers[1] || '',
        deposit: headers[2] || '',
        withdrawal: headers[3] || '',
        accountNumber: ''
      });
    }
  }, [hasHeaderRow, excelRawRows]);

  // Toast State
  const [toasts, setToasts] = useState([]);

  // Active Tooltip for SVG chart
  const [activeChartTooltip, setActiveChartTooltip] = useState(null);

  // ----------------------------------------------------
  // PERSIST STATE & THEME EFFECT
  // ----------------------------------------------------
  useEffect(() => {
    localStorage.setItem('sme_accounts', JSON.stringify(accounts));
  }, [accounts]);

  useEffect(() => {
    localStorage.setItem('sme_transactions', JSON.stringify(transactions));
  }, [transactions]);

  useEffect(() => {
    localStorage.setItem('sme_theme', theme);
    document.documentElement.setAttribute('data-theme', theme);
  }, [theme]);

  // Add toast helper
  const addToast = (message, type = 'success') => {
    const id = Date.now();
    setToasts(prev => [...prev, { id, message, type }]);
    setTimeout(() => {
      setToasts(prev => prev.filter(t => t.id !== id));
    }, 4000);
  };

  // ----------------------------------------------------
  // CALCULATIONS / DERIVED VALUES
  // ----------------------------------------------------
  
  // Calculate Current balance for each account: carryoverBalance + SUM(deposits) - SUM(withdrawals)
  const accountBalances = useMemo(() => {
    const balances = {};
    accounts.forEach(acc => {
      balances[acc.id] = {
        ...acc,
        currentBalance: acc.carryoverBalance,
        totalDeposits: 0,
        totalWithdrawals: 0
      };
    });

    transactions.forEach(tx => {
      if (balances[tx.accountId]) {
        balances[tx.accountId].currentBalance += (tx.deposit - tx.withdrawal);
        balances[tx.accountId].totalDeposits += tx.deposit;
        balances[tx.accountId].totalWithdrawals += tx.withdrawal;
      }
    });

    return balances;
  }, [accounts, transactions]);

  // Total Consolidated Cash (converted to KRW)
  const consolidatedCash = useMemo(() => {
    let sum = 0;
    Object.values(accountBalances).forEach(acc => {
      const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
      sum += acc.currentBalance * rate;
    });
    return sum;
  }, [accountBalances]);

  // Total Carryover Cash (from Dec 31 last year, converted to KRW)
  const totalCarryoverCash = useMemo(() => {
    let sum = 0;
    accounts.forEach(acc => {
      const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
      sum += acc.carryoverBalance * rate;
    });
    return sum;
  }, [accounts]);

  // Monthly totals for current month (converted to KRW)
  const currentMonthSummary = useMemo(() => {
    const now = new Date();
    const curYearMonth = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`; // YYYY-MM
    let depositSum = 0;
    let withdrawalSum = 0;

    transactions.forEach(tx => {
      if (tx.date.startsWith(curYearMonth)) {
        const acc = accountBalances[tx.accountId] || {};
        const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
        depositSum += tx.deposit * rate;
        withdrawalSum += tx.withdrawal * rate;
      }
    });

    return {
      deposits: depositSum,
      withdrawals: withdrawalSum,
      net: depositSum - withdrawalSum
    };
  }, [transactions, accountBalances]);

  // ----------------------------------------------------
  // FILTERED LEDGER TRANSACTIONS
  // ----------------------------------------------------
  const sortedAndFilteredTransactions = useMemo(() => {
    let list = [...transactions];

    // Filter by Search Query
    if (searchQuery.trim() !== '') {
      const q = searchQuery.toLowerCase();
      list = list.filter(tx => 
        tx.description.toLowerCase().includes(q) ||
        tx.category.toLowerCase().includes(q) ||
        (accountBalances[tx.accountId]?.bankName.toLowerCase().includes(q)) ||
        (accountBalances[tx.accountId]?.accountName.toLowerCase().includes(q))
      );
    }

    // Filter by Account
    if (filterAccount !== 'all') {
      list = list.filter(tx => tx.accountId === filterAccount);
    }

    // Filter by Type
    if (filterType === 'deposit') {
      list = list.filter(tx => tx.deposit > 0);
    } else if (filterType === 'withdrawal') {
      list = list.filter(tx => tx.withdrawal > 0);
    }

    // Filter by Date
    if (filterDateStart !== '') {
      list = list.filter(tx => tx.date >= filterDateStart);
    }
    if (filterDateEnd !== '') {
      list = list.filter(tx => tx.date <= filterDateEnd);
    }

    // Sort descending by date, then by id
    return list.sort((a, b) => b.date.localeCompare(a.date) || b.id.localeCompare(a.id));
  }, [transactions, searchQuery, filterAccount, filterType, filterDateStart, filterDateEnd, accountBalances]);

  // Helper to format currency
  const formatKRW = (val) => {
    return new Intl.NumberFormat('ko-KR', { style: 'currency', currency: 'KRW' }).format(val).replace('₩', '₩ ');
  };

  // Helper to format foreign and KRW currency
  const formatCurrency = (val, currency = 'KRW') => {
    if (currency === 'USD') {
      return new Intl.NumberFormat('en-US', { style: 'currency', currency: 'USD' }).format(val);
    } else if (currency === 'JPY') {
      return new Intl.NumberFormat('ja-JP', { style: 'currency', currency: 'JPY' }).format(val);
    } else if (currency === 'EUR') {
      return new Intl.NumberFormat('de-DE', { style: 'currency', currency: 'EUR' }).format(val);
    }
    return new Intl.NumberFormat('ko-KR', { style: 'currency', currency: 'KRW' }).format(val).replace('₩', '₩ ');
  };

  // Helper to format account numbers safely
  const formatAccNo = (no) => {
    return no || '계좌 정보 없음';
  };

  // ----------------------------------------------------
  // CRUD FOR BANK ACCOUNTS
  // ----------------------------------------------------
  const handleOpenAddAccount = () => {
    setEditingAccount(null);
    setNewAccData({ bankName: '', accountName: '', accountNumber: '', carryoverBalance: '', currency: 'KRW', exchangeRate: '1' });
    setShowAddAccModal(true);
  };

  const handleOpenEditAccount = (acc) => {
    setEditingAccount(acc.id);
    setNewAccData({
      bankName: acc.bankName,
      accountName: acc.accountName,
      accountNumber: acc.accountNumber,
      carryoverBalance: String(acc.carryoverBalance),
      currency: acc.currency || 'KRW',
      exchangeRate: String(acc.exchangeRate || 1)
    });
    setShowAddAccModal(true);
  };

  const handleSaveAccount = (e) => {
    e.preventDefault();
    if (!newAccData.bankName || !newAccData.accountName || !newAccData.accountNumber || !newAccData.carryoverBalance) {
      addToast('모든 필수 정보를 올바르게 입력해주세요.', 'error');
      return;
    }

    const carryoverNum = parseFloat(newAccData.carryoverBalance.replace(/,/g, '')) || 0;
    const rateNum = newAccData.currency === 'KRW' ? 1 : (parseFloat(newAccData.exchangeRate) || 1);

    if (editingAccount) {
      // Edit mode
      setAccounts(prev => prev.map(acc => 
        acc.id === editingAccount 
          ? { 
              ...acc, 
              bankName: newAccData.bankName, 
              accountName: newAccData.accountName, 
              accountNumber: newAccData.accountNumber, 
              carryoverBalance: carryoverNum,
              currency: newAccData.currency,
              exchangeRate: rateNum
            }
          : acc
      ));
      addToast('기본 계좌 정보가 성공적으로 수정되었습니다.', 'success');
    } else {
      // Add mode
      const newId = `acc_${Date.now()}`;
      setAccounts(prev => [...prev, {
        id: newId,
        bankName: newAccData.bankName,
        accountName: newAccData.accountName,
        accountNumber: newAccData.accountNumber,
        carryoverBalance: carryoverNum,
        currency: newAccData.currency,
        exchangeRate: rateNum
      }]);
      addToast('새로운 계좌가 성공적으로 추가되었습니다.', 'success');
    }

    setShowAddAccModal(false);
  };

  const handleDeleteAccount = (accId) => {
    if (window.confirm('이 계좌를 정말 삭제하시겠습니까? 계좌 삭제 시 해당 계좌의 거래 내역들도 모두 연동할 수 없게 됩니다.')) {
      setAccounts(prev => prev.filter(acc => acc.id !== accId));
      setTransactions(prev => prev.filter(tx => tx.accountId !== accId));
      addToast('계좌 및 거래 내역이 성공적으로 삭제되었습니다.', 'info');
    }
  };

  // ----------------------------------------------------
  // CRUD FOR MANUAL TRANSACTIONS
  // ----------------------------------------------------
  const handleOpenAddTx = () => {
    if (accounts.length === 0) {
      addToast('거래 내역을 입력하기 전에 최소 하나 이상의 계좌를 등록해 주세요.', 'error');
      return;
    }
    setEditingTransaction(null);
    setNewTxData({
      accountId: accounts[0].id,
      date: new Date().toISOString().split('T')[0],
      description: '',
      amount: '',
      type: 'withdrawal',
      category: '일반경비'
    });
    setShowAddTxModal(true);
  };

  const handleOpenEditTx = (tx) => {
    setEditingTransaction(tx.id);
    setNewTxData({
      accountId: tx.accountId,
      date: tx.date,
      description: tx.description,
      amount: String(tx.deposit > 0 ? tx.deposit : tx.withdrawal),
      type: tx.deposit > 0 ? 'deposit' : 'withdrawal',
      category: tx.category
    });
    setShowAddTxModal(true);
  };

  const handleSaveTransaction = (e) => {
    e.preventDefault();
    if (!newTxData.accountId || !newTxData.date || !newTxData.description || !newTxData.amount) {
      addToast('모든 필수 정보를 기입해주세요.', 'error');
      return;
    }

    const amtNum = parseFloat(newTxData.amount.replace(/,/g, '')) || 0;
    const isDeposit = newTxData.type === 'deposit';

    const txObj = {
      accountId: newTxData.accountId,
      date: newTxData.date,
      description: newTxData.description,
      deposit: isDeposit ? amtNum : 0,
      withdrawal: isDeposit ? 0 : amtNum,
      category: newTxData.category || autoCategorize(newTxData.description),
      isManual: true
    };

    if (editingTransaction) {
      setTransactions(prev => prev.map(t => 
        t.id === editingTransaction ? { ...t, ...txObj } : t
      ));
      addToast('거래 정보가 성공적으로 업데이트되었습니다.', 'success');
    } else {
      setTransactions(prev => [...prev, { ...txObj, id: `tx_${Date.now()}` }]);
      addToast('새로운 입출금 거래 정보가 수동 등록되었습니다.', 'success');
    }

    setShowAddTxModal(false);
  };

  const handleDeleteTransaction = (txId) => {
    if (window.confirm('해당 거래 기록을 정말 삭제하시겠습니까?')) {
      setTransactions(prev => prev.filter(t => t.id !== txId));
      addToast('거래 내역이 성공적으로 삭제되었습니다.', 'info');
    }
  };

  // ----------------------------------------------------
  // DUAL-THEME SWITCHER
  // ----------------------------------------------------
  const toggleTheme = () => {
    setTheme(prev => prev === 'light' ? 'dark' : 'light');
  };

  // ----------------------------------------------------
  // DATA PARSING & DUMMY DOWNLOAD FOR EXCEL WIZARD
  // ----------------------------------------------------
  const handleDrag = (e) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.type === "dragenter" || e.type === "dragover") {
      setDragActive(true);
    } else if (e.type === "dragleave") {
      setDragActive(false);
    }
  };

  const handleDrop = (e) => {
    e.preventDefault();
    e.stopPropagation();
    setDragActive(false);

    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      processExcelFile(e.dataTransfer.files[0]);
    }
  };

  const handleFileInputChange = (e) => {
    if (e.target.files && e.target.files[0]) {
      processExcelFile(e.target.files[0]);
    }
  };

  // Read Excel/CSV with SheetJS
  const processExcelFile = (file) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array', cellDates: true, dateNF: 'yyyy-mm-dd' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        
        // Convert sheet to 2D array representing raw rows including header
        const rawRows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
        
        if (rawRows.length < 1) {
          addToast('엑셀 파일에 유효한 데이터가 존재하지 않습니다.', 'error');
          return;
        }

        setExcelData(file.name);
        setExcelRawRows(rawRows);
        setHasHeaderRow(true); // Default to having header row when uploading new file
        
        // If there's a pre-existing bank account matching
        if (accounts.length > 0) {
          setUploadTargetAccountId(accounts[0].id);
        }
        
        addToast('엑셀 파일을 성공적으로 파싱했습니다. 칼럼을 확인해주세요.', 'info');
      } catch (err) {
        console.error(err);
        addToast('파일 읽기 오류. 올바른 엑셀/CSV 규격인지 확인해 주세요.', 'error');
      }
    };
    reader.readAsArrayBuffer(file);
  };

  // Complete column mapping and commit imports
  const handleImportExcel = () => {
    if (!columnMapping.date || !columnMapping.description) {
      addToast('필수 항목(날짜, 거래내용)의 엑셀 열 매핑을 지정해주세요.', 'error');
      return;
    }
    if (!columnMapping.deposit && !columnMapping.withdrawal) {
      addToast('최소한 입금액 또는 출금액 중 하나의 엑셀 열 매핑이 지정되어야 합니다.', 'error');
      return;
    }

    const dateIdx = excelHeaders.indexOf(columnMapping.date);
    const descIdx = excelHeaders.indexOf(columnMapping.description);
    const depIdx = columnMapping.deposit ? excelHeaders.indexOf(columnMapping.deposit) : -1;
    const witIdx = columnMapping.withdrawal ? excelHeaders.indexOf(columnMapping.withdrawal) : -1;
    const accIdx = columnMapping.accountNumber ? excelHeaders.indexOf(columnMapping.accountNumber) : -1;

    let importedCount = 0;
    const newTxs = [];

    excelRows.forEach((row, rIndex) => {
      // Parse Date
      let rawDate = row[dateIdx];
      let formattedDate = '';
      
      if (rawDate) {
        if (rawDate instanceof Date) {
          formattedDate = rawDate.toISOString().split('T')[0];
        } else {
          // parse string like YYYY.MM.DD or YYYY-MM-DD
          const cleanStr = String(rawDate).replace(/[\.\/]/g, '-').trim();
          const match = cleanStr.match(/\d{4}-\d{2}-\d{2}/);
          formattedDate = match ? match[0] : new Date().toISOString().split('T')[0];
        }
      } else {
        formattedDate = new Date().toISOString().split('T')[0];
      }

      // Parse Description
      const description = row[descIdx] ? String(row[descIdx]).trim() : '엑셀 업로드 항목';

      // Parse amounts
      let deposit = 0;
      let withdrawal = 0;

      if (depIdx !== -1 && row[depIdx] !== undefined) {
        deposit = parseFloat(String(row[depIdx]).replace(/[^0-9\.-]/g, '')) || 0;
      }
      if (witIdx !== -1 && row[witIdx] !== undefined) {
        withdrawal = parseFloat(String(row[witIdx]).replace(/[^0-9\.-]/g, '')) || 0;
      }

      // If single column of amounts with sign (e.g. positive is deposit, negative is withdrawal)
      if (depIdx !== -1 && depIdx === witIdx) {
        const amt = parseFloat(String(row[depIdx]).replace(/[^0-9\.-]/g, '')) || 0;
        if (amt >= 0) {
          deposit = amt;
          withdrawal = 0;
        } else {
          deposit = 0;
          withdrawal = Math.abs(amt);
        }
      }

      // Determine Target Account:
      // Case A: Row has Account Number mapping
      // Case B: Else fallback to selected Target Account ID
      let finalAccountId = uploadTargetAccountId;
      if (accIdx !== -1 && row[accIdx]) {
        const accNoRaw = String(row[accIdx]).replace(/[^0-9]/g, '');
        const matchedAcc = accounts.find(a => a.accountNumber.replace(/[^0-9]/g, '').includes(accNoRaw));
        if (matchedAcc) {
          finalAccountId = matchedAcc.id;
        }
      }

      // We only import rows that have at least some transaction amount or info
      if (finalAccountId && (deposit > 0 || withdrawal > 0 || description !== '')) {
        newTxs.push({
          id: `tx_imported_${Date.now()}_${rIndex}`,
          accountId: finalAccountId,
          date: formattedDate,
          description,
          deposit,
          withdrawal,
          category: autoCategorize(description),
          isManual: false
        });
        importedCount++;
      }
    });

    if (newTxs.length > 0) {
      setTransactions(prev => [...newTxs, ...prev]);
      addToast(`${importedCount}건의 엑셀 입출금 거래 데이터가 성공적으로 일괄 이관되었습니다.`, 'success');
      
      // Clean up excel parse states
      setExcelData(null);
      setExcelHeaders([]);
      setExcelRows([]);
      setActiveTab('transactions');
    } else {
      addToast('가져올 수 있는 유효한 행 데이터가 없습니다. 매핑이나 파일을 확인해주세요.', 'error');
    }
  };

  // Real Excel File Downloader using SheetJS to download dummy template
  const handleDownloadTemplate = () => {
    try {
      const wb = XLSX.utils.book_new();
      
      // We write beautiful column headers that are automatically detected
      const data = [
        ["거래일자", "거래내용(적요)", "입금액(원)", "출금액(원)", "계좌번호(선택사항)"],
        [getRelativeDateStr(2), "에이치엠 수주 계약금 입금", 15000000, 0, "407-910-123456"],
        [getRelativeDateStr(2), "관리비 및 수도공과금 지출", 0, 1850000, "110-123-456789"],
        [getRelativeDateStr(1), "임직원 복리후생 식대 결제", 0, 320000, "010-9876-54321"],
        [getRelativeDateStr(1), "디지털마케팅 대행사 수수료", 0, 1500000, "110-123-456789"],
        [getRelativeDateStr(0), "케이아이 정기 매출 잔금 입금", 24000000, 0, "407-910-123456"]
      ];
      
      const ws = XLSX.utils.aoa_to_sheet(data);
      
      // Adjust column widths for beautiful excel opening
      ws['!cols'] = [
        { wch: 15 }, // 거래일자
        { wch: 30 }, // 거래내용
        { wch: 15 }, // 입금액
        { wch: 15 }, // 출금액
        { wch: 20 }  // 계좌번호
      ];

      XLSX.utils.book_append_sheet(wb, ws, "자금업로드_양식");
      XLSX.writeFile(wb, "SME_스마트자금관리_통합업로드양식.xlsx");
      addToast('양식 엑셀 템플릿 다운로드가 완료되었습니다.', 'success');
    } catch (err) {
      console.error(err);
      addToast('양식 생성 도중 오류가 발생했습니다.', 'error');
    }
  };

  // Reset all uploaded Excel wizard data
  const handleCancelExcelUpload = () => {
    setExcelData(null);
    setExcelHeaders([]);
    setExcelRows([]);
    setExcelRawRows([]);
  };

  // ----------------------------------------------------
  // INTEGRATED CORPORATE DAILY REPORT WIDGET (자금 일보)
  // ----------------------------------------------------
  
  // Calculate carryover and flows for each account relative to reportDate
  const dailyReportData = useMemo(() => {
    const reportDateStr = reportDate;
    const results = {};

    accounts.forEach(acc => {
      results[acc.id] = {
        ...acc,
        priorBalance: acc.carryoverBalance,
        todayDeposit: 0,
        todayWithdrawal: 0,
        endingBalance: acc.carryoverBalance
      };
    });

    // We sort transactions from oldest to newest to compute chronologically relative to reportDate
    const chronologicalTxs = [...transactions].sort((a, b) => a.date.localeCompare(b.date));

    chronologicalTxs.forEach(tx => {
      const acc = results[tx.accountId];
      if (acc) {
        if (tx.date < reportDateStr) {
          // Prior to selected date, affects priorBalance & endingBalance
          acc.priorBalance += (tx.deposit - tx.withdrawal);
          acc.endingBalance += (tx.deposit - tx.withdrawal);
        } else if (tx.date === reportDateStr) {
          // On selected date, affects today's flow and endingBalance
          acc.todayDeposit += tx.deposit;
          acc.todayWithdrawal += tx.withdrawal;
          acc.endingBalance += (tx.deposit - tx.withdrawal);
        }
        // Future dates do not affect the report relative to this date!
      }
    });

    // Today's details
    const todayTxs = transactions.filter(tx => tx.date === reportDateStr);

    return {
      accountsSummary: Object.values(results),
      transactionsDetails: todayTxs,
      totals: Object.values(results).reduce((totalsAcc, curr) => {
        const rate = curr.currency === 'KRW' ? 1 : (curr.exchangeRate || 1);
        return {
          priorBalance: totalsAcc.priorBalance + curr.priorBalance * rate,
          todayDeposit: totalsAcc.todayDeposit + curr.todayDeposit * rate,
          todayWithdrawal: totalsAcc.todayWithdrawal + curr.todayWithdrawal * rate,
          endingBalance: totalsAcc.endingBalance + curr.endingBalance * rate
        };
      }, { priorBalance: 0, todayDeposit: 0, todayWithdrawal: 0, endingBalance: 0 })
    };
  }, [accounts, transactions, reportDate]);

  // ----------------------------------------------------
  // INTERACTIVE GRAPH CALCULATIONS (PURE SVG)
  // ----------------------------------------------------
  
  // A. Daily Running Balance for Current Month Trend Line
  const dailyBalanceTrendChart = useMemo(() => {
    const now = new Date();
    const curYear = now.getFullYear();
    const curMonth = now.getMonth() + 1;
    const curYearMonth = `${curYear}-${String(curMonth).padStart(2, '0')}`;
    
    // Get total days in month
    const totalDays = new Date(curYear, curMonth, 0).getDate();
    const dailyBalances = [];

    // Base balance before this month starts: Dec 31 + all transactions before current month
    let runningBalance = totalCarryoverCash;
    transactions.forEach(tx => {
      if (tx.date < `${curYearMonth}-01`) {
        const acc = accountBalances[tx.accountId] || {};
        const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
        runningBalance += (tx.deposit - tx.withdrawal) * rate;
      }
    });

    // For each day, aggregate deposits and withdrawals
    for (let day = 1; day <= totalDays; day++) {
      const dateStr = `${curYearMonth}-${String(day).padStart(2, '0')}`;
      let dayDeposit = 0;
      let dayWithdrawal = 0;

      transactions.forEach(tx => {
        if (tx.date === dateStr) {
          const acc = accountBalances[tx.accountId] || {};
          const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
          dayDeposit += tx.deposit * rate;
          dayWithdrawal += tx.withdrawal * rate;
        }
      });

      runningBalance += (dayDeposit - dayWithdrawal);
      dailyBalances.push({
        day,
        dateStr,
        balance: runningBalance,
        deposit: dayDeposit,
        withdrawal: dayWithdrawal
      });
    }

    // Determine min/max for scaling
    const balances = dailyBalances.map(d => d.balance);
    const maxBal = Math.max(...balances, consolidatedCash, 1000000) * 1.1; // 10% padding top
    const minBal = Math.min(...balances, totalCarryoverCash, 0) * 0.9;     // 10% padding bottom

    return {
      points: dailyBalances,
      maxBal,
      minBal,
      totalDays
    };
  }, [transactions, totalCarryoverCash, consolidatedCash, accountBalances]);

  // B. Last 4 Months Deposits & Withdrawals (Bar Chart)
  const monthlyFlowsChart = useMemo(() => {
    // Generate label names for last 4 months chronologically
    const months = [];
    const d = new Date();
    for (let i = 3; i >= 0; i--) {
      const past = new Date(d.getFullYear(), d.getMonth() - i, 1);
      months.push({
        label: `${past.getMonth() + 1}월`,
        yearMonth: `${past.getFullYear()}-${String(past.getMonth() + 1).padStart(2, '0')}`
      });
    }

    const data = months.map(m => {
      let inflow = 0;
      let outflow = 0;
      transactions.forEach(tx => {
        if (tx.date.startsWith(m.yearMonth)) {
          const acc = accountBalances[tx.accountId] || {};
          const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
          inflow += tx.deposit * rate;
          outflow += tx.withdrawal * rate;
        }
      });
      return {
        ...m,
        inflow,
        outflow
      };
    });

    const maxVal = Math.max(...data.map(d => Math.max(d.inflow, d.outflow)), 1000000) * 1.15;

    return {
      data,
      maxVal
    };
  }, [transactions, accountBalances]);

  // C. Expense breakdown categories (Donut Chart)
  const expenseCategoriesBreakdown = useMemo(() => {
    const categoriesMap = {
      '제조원가(원재료)': 0,
      '제조원가(기타비용)': 0,
      '급여': 0,
      '일반경비': 0,
      '세금과공과': 0,
      '경상연구개발비': 0,
      '이자비용': 0,
      '기타비용': 0
    };

    let totalWithdrawalSum = 0;

    // We calculate expenses only in the current year or last 60 days
    transactions.forEach(tx => {
      if (tx.withdrawal > 0) {
        const acc = accountBalances[tx.accountId] || {};
        const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
        const cat = categoriesMap[tx.category] !== undefined ? tx.category : '기타비용';
        categoriesMap[cat] += tx.withdrawal * rate;
        totalWithdrawalSum += tx.withdrawal * rate;
      }
    });

    const list = Object.entries(categoriesMap)
      .map(([name, val]) => ({
        name,
        value: val,
        percentage: totalWithdrawalSum > 0 ? (val / totalWithdrawalSum) * 100 : 0
      }))
      .filter(item => item.value > 0)
      .sort((a, b) => b.value - a.value);

    // Color mapper for expenses
    const colors = {
      '제조원가(원재료)': '#8b5cf6',
      '제조원가(기타비용)': '#a78bfa',
      '급여': '#6366f1',
      '일반경비': '#0ea5e9',
      '세금과공과': '#ef4444',
      '경상연구개발비': '#10b981',
      '이자비용': '#f59e0b',
      '기타비용': '#64748b'
    };

    return {
      categories: list.map(item => ({ ...item, color: colors[item.name] || '#cbd5e1' })),
      totalWithdrawals: totalWithdrawalSum
    };
  }, [transactions, accountBalances]);

  // ----------------------------------------------------
  // DOWNLOAD CONSOLIDATED LEDGER IN REAL EXCEL
  // ----------------------------------------------------
  const handleExportLedgerExcel = () => {
    try {
      const wb = XLSX.utils.book_new();
      
      // Build Ledger Row data
      const excelRows = [
        ["No", "거래일자", "은행명", "통장구분", "계좌번호", "거래내용(적요)", "구분", "통화", "거래금액(외화)", "입금액(원화환산)", "출금액(원화환산)", "거래유형"]
      ];

      sortedAndFilteredTransactions.forEach((tx, idx) => {
        const acc = accountBalances[tx.accountId] || {};
        const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
        const originalAmount = tx.deposit > 0 ? tx.deposit : tx.withdrawal;
        excelRows.push([
          sortedAndFilteredTransactions.length - idx,
          tx.date,
          acc.bankName || '미지정',
          acc.accountName || '미지정',
          acc.accountNumber || '-',
          tx.description,
          tx.category,
          acc.currency || 'KRW',
          acc.currency !== 'KRW' ? originalAmount : '-',
          tx.deposit * rate,
          tx.withdrawal * rate,
          tx.isManual ? '수동등록' : '엑셀이관'
        ]);
      });

      const ws = XLSX.utils.aoa_to_sheet(excelRows);
      
      // Adjust column widths
      ws['!cols'] = [
        { wch: 6 },  // No
        { wch: 13 }, // 거래일자
        { wch: 12 }, // 은행명
        { wch: 16 }, // 통장구분
        { wch: 18 }, // 계좌번호
        { wch: 30 }, // 거래내용
        { wch: 12 }, // 구분
        { wch: 8 },  // 통화
        { wch: 15 }, // 거래금액(외화)
        { wch: 18 }, // 입금액(원화환산)
        { wch: 18 }, // 출금액(원화환산)
        { wch: 12 }  // 거래유형
      ];

      XLSX.utils.book_append_sheet(wb, ws, "입출금통합대장");
      XLSX.writeFile(wb, `SME_통합자금대장_${new Date().toISOString().split('T')[0]}.xlsx`);
      addToast('성공적으로 필터링된 통합 대장이 엑셀로 내보내졌습니다.', 'success');
    } catch (err) {
      console.error(err);
      addToast('엑셀 추출 도중 에러가 발생했습니다.', 'error');
    }
  };

  return (
    <div className="app-container">
      
      {/* Toast Notification area */}
      <div className="toast-container">
        {toasts.map(t => (
          <div key={t.id} className={`toast toast-${t.type}`}>
            {t.type === 'success' && <Check size={16} />}
            {t.type === 'error' && <AlertCircle size={16} />}
            {t.type === 'info' && <Sparkles size={16} />}
            <span>{t.message}</span>
          </div>
        ))}
      </div>

      {/* ----------------------------------------------------
          1. NAVIGATION SIDEBAR
          ---------------------------------------------------- */}
      <aside className="sidebar">
        <div className="brand-section">
          <div className="brand-logo">R</div>
          <span className="brand-name">RADIANT (ON) Cashflow</span>
        </div>

        <nav className="nav-menu">
          <button 
            className={`nav-item ${activeTab === 'dashboard' ? 'active' : ''}`}
            onClick={() => setActiveTab('dashboard')}
          >
            <TrendingUp size={16} />
            <span>종합 대시보드</span>
          </button>
          <button 
            className={`nav-item ${activeTab === 'accounts' ? 'active' : ''}`}
            onClick={() => setActiveTab('accounts')}
          >
            <Wallet size={16} />
            <span>기초 계좌 설정</span>
          </button>
          <button 
            className={`nav-item ${activeTab === 'transactions' ? 'active' : ''}`}
            onClick={() => setActiveTab('transactions')}
          >
            <CreditCard size={16} />
            <span>입출금 통합 대장</span>
          </button>
          <button 
            className={`nav-item ${activeTab === 'upload' ? 'active' : ''}`}
            onClick={() => setActiveTab('upload')}
          >
            <Upload size={16} />
            <span>데일리 엑셀 업로드</span>
          </button>
          <button 
            className={`nav-item ${activeTab === 'reports' ? 'active' : ''}`}
            onClick={() => setActiveTab('reports')}
          >
            <FileText size={16} />
            <span>자금 일보 / 보고서</span>
          </button>
        </nav>

        <div className="sidebar-footer">
          <div className="user-profile">
            <div className="avatar">관리</div>
            <div className="user-info">
              <span className="user-name">재무담당자</span>
              <span className="user-role">SME 경영관리실</span>
            </div>
          </div>

          <div className="theme-switch">
            <span>{theme === 'light' ? '라이트 모드' : 'midnight 다크'}</span>
            <button className="theme-switch-btn" onClick={toggleTheme}>
              {theme === 'light' ? <Moon size={16} /> : <Sun size={16} />}
            </button>
          </div>
        </div>
      </aside>

      {/* ----------------------------------------------------
          2. MAIN CONTENT AREA
          ---------------------------------------------------- */}
      <main className="main-content">
        
        {/* Main Content Dynamic Header */}
        <header className="app-header">
          <div className="header-title-area">
            <h1>
              {activeTab === 'dashboard' && '종합 자금 현황'}
              {activeTab === 'accounts' && '기초 계좌 설정 및 잔액'}
              {activeTab === 'transactions' && '실시간 통합 입출금 대장'}
              {activeTab === 'upload' && '매일의 입출금 데이터 스마트 업로드'}
              {activeTab === 'reports' && '공식 기업용 자금일보'}
            </h1>
            <p>
              {activeTab === 'dashboard' && '실시간 전체 계좌 잔액 모니터링 및 흐름 시각화'}
              {activeTab === 'accounts' && '전년 12.31일 잔액을 기초로 하여 현재 잔액을 통합 이월 관리합니다.'}
              {activeTab === 'transactions' && '수동 작성 및 엑셀 일관 업로드 데이터의 검색, 정밀 필터링 및 수정'}
              {activeTab === 'upload' && '시중 은행의 입출금 엑셀 파일을 가져와 간단한 열 매핑을 통해 통합 DB로 즉시 이관합니다.'}
              {activeTab === 'reports' && '선택한 특정 영업일의 계좌 잔액 변동과 입출 세부 명세를 결재용 양식으로 즉각 출력 가능합니다.'}
            </p>
          </div>

          <div className="header-actions">
            {activeTab === 'accounts' && (
              <button className="btn btn-primary" onClick={handleOpenAddAccount}>
                <Plus size={16} />
                <span>계좌 새로 등록</span>
              </button>
            )}
            {activeTab === 'transactions' && (
              <div style={{ display: 'flex', gap: '8px' }}>
                <button className="btn btn-secondary" onClick={handleExportLedgerExcel}>
                  <Download size={16} />
                  <span>대장 다운로드 (Excel)</span>
                </button>
                <button className="btn btn-primary" onClick={handleOpenAddTx}>
                  <Plus size={16} />
                  <span>수동 거래 등록</span>
                </button>
              </div>
            )}
            {activeTab === 'reports' && (
              <button className="btn btn-primary" onClick={() => window.print()}>
                <Printer size={16} />
                <span>결재용 자금일보 인쇄</span>
              </button>
            )}
          </div>
        </header>

        {/* ----------------------------------------------------
            TAB A: DASHBOARD VIEW
            ---------------------------------------------------- */}
        {activeTab === 'dashboard' && (
          <>
            {/* Real-time Tickers Grid */}
            <div className="dashboard-grid">
              
              <div className="card card-gradient-1">
                <div className="card-header-flex">
                  <span className="card-label">실시간 총 가용 자금</span>
                  <div className="card-icon-container card-icon-primary">
                    <Wallet size={18} />
                  </div>
                </div>
                <div className="card-value">{formatKRW(consolidatedCash)}</div>
                <div className="card-footer-flex">
                  <span>총 {accounts.length}개 보유 계좌 합계</span>
                </div>
              </div>

              <div className="card card-gradient-2">
                <div className="card-header-flex">
                  <span className="card-label">당월 총 입금액</span>
                  <div className="card-icon-container card-icon-deposit">
                    <ArrowUpRight size={18} />
                  </div>
                </div>
                <div className="card-value">{formatKRW(currentMonthSummary.deposits)}</div>
                <div className="card-footer-flex">
                  <span className="trend-badge trend-up">
                    <TrendingUp size={12} /> 당월 유입액
                  </span>
                </div>
              </div>

              <div className="card card-gradient-3">
                <div className="card-header-flex">
                  <span className="card-label">당월 총 출금액</span>
                  <div className="card-icon-container card-icon-withdrawal">
                    <ArrowDownRight size={18} />
                  </div>
                </div>
                <div className="card-value">{formatKRW(currentMonthSummary.withdrawals)}</div>
                <div className="card-footer-flex">
                  <span className="trend-badge trend-down">
                    <TrendingDown size={12} /> 당월 유출액
                  </span>
                </div>
              </div>

              <div className="card card-gradient-4">
                <div className="card-header-flex">
                  <span className="card-label">전년 이월 자금 현황</span>
                  <div className="card-icon-container card-icon-purple">
                    <Sparkles size={18} />
                  </div>
                </div>
                <div className="card-value">{formatKRW(totalCarryoverCash)}</div>
                <div className="card-footer-flex">
                  <span>이월 기준일: 전년 12.31</span>
                </div>
              </div>

            </div>

            {/* Visual Analytics SVG Charts Grid */}
            <div className="charts-grid">
              
              {/* Line Chart: Daily Balance Trend */}
              <div className="card chart-card">
                <div className="chart-card-header">
                  <h2>당월 일자별 자금 추이 (Ending Balance)</h2>
                  <div className="trend-badge trend-up" style={{ fontSize: '12px' }}>
                    실시간 동적 시뮬레이션
                  </div>
                </div>
                
                <div className="chart-container">
                  <svg className="svg-chart" viewBox="0 0 600 240">
                    <defs>
                      <linearGradient id="chart-gradient" x1="0" y1="0" x2="0" y2="1">
                        <stop offset="0%" stopColor="var(--primary)" stopOpacity="0.4" />
                        <stop offset="100%" stopColor="var(--primary)" stopOpacity="0" />
                      </linearGradient>
                    </defs>

                    {/* Grid Lines */}
                    {[0, 1, 2, 3, 4].map(i => (
                      <line 
                        key={i} 
                        x1="40" 
                        y1={30 + i * 40} 
                        x2="560" 
                        y2={30 + i * 40} 
                        className="svg-grid-line" 
                      />
                    ))}

                    {/* Rendering the continuous area and path line */}
                    {(() => {
                      const { points, minBal, maxBal, totalDays } = dailyBalanceTrendChart;
                      if (points.length === 0) return null;

                      // Map points to SVG coordinates
                      const coords = points.map((p, idx) => {
                        const x = 40 + (idx / (totalDays - 1)) * 520;
                        // normalize Y
                        const normY = (p.balance - minBal) / (maxBal - minBal);
                        const y = 200 - normY * 160; // scale between 40 and 200
                        return { x, y, data: p };
                      });

                      // Construct path string
                      const linePath = coords.map((c, i) => `${i === 0 ? 'M' : 'L'} ${c.x} ${c.y}`).join(' ');
                      const areaPath = `${linePath} L ${coords[coords.length - 1].x} 200 L ${coords[0].x} 200 Z`;

                      return (
                        <>
                          {/* Shaded Area */}
                          <path d={areaPath} className="svg-area-path" />

                          {/* Line */}
                          <path d={linePath} className="svg-line-path" />

                          {/* Interactive Dot Triggers */}
                          {coords.map((c, idx) => (
                            <circle 
                              key={idx}
                              cx={c.x}
                              cy={c.y}
                              r={activeChartTooltip === idx ? "7" : "3.5"}
                              fill={activeChartTooltip === idx ? "var(--primary)" : "var(--bg-card)"}
                              stroke="var(--primary)"
                              strokeWidth="2"
                              style={{ cursor: 'pointer', transition: 'all 0.1s ease' }}
                              onMouseEnter={() => setActiveChartTooltip(idx)}
                              onMouseLeave={() => setActiveChartTooltip(null)}
                            />
                          ))}

                          {/* Render simple axis markers */}
                          <text x="40" y="220" className="svg-axis-text">1일</text>
                          <text x="300" y="220" className="svg-axis-text" textAnchor="middle">15일</text>
                          <text x="560" y="220" className="svg-axis-text" textAnchor="end">{totalDays}일</text>
                          
                          {/* Y-Axis Min Max */}
                          <text x="35" y="34" className="svg-axis-text" textAnchor="end">{formatKRW(maxBal / 10000).replace('₩ ', '')}만</text>
                          <text x="35" y="200" className="svg-axis-text" textAnchor="end">{formatKRW(minBal / 10000).replace('₩ ', '')}만</text>
                        </>
                      );
                    })()}
                  </svg>

                  {/* Render Chart Tooltip when hovered */}
                  {activeChartTooltip !== null && (() => {
                    const dataPoint = dailyBalanceTrendChart.points[activeChartTooltip];
                    const { totalDays } = dailyBalanceTrendChart;
                    const posX = 40 + (activeChartTooltip / (totalDays - 1)) * 520;
                    
                    return (
                      <div 
                        className="chart-tooltip" 
                        style={{ 
                          left: `${(posX / 600) * 100}%`,
                          top: '30px', 
                          opacity: 1 
                        }}
                      >
                        <div className="chart-tooltip-title">{dataPoint.day}일 자금 마감</div>
                        <div style={{ color: 'var(--primary)', fontWeight: 'bold' }}>
                          잔액: {formatKRW(dataPoint.balance)}
                        </div>
                        {dataPoint.deposit > 0 && <div style={{ color: 'var(--deposit)' }}>+ 입금: {formatKRW(dataPoint.deposit)}</div>}
                        {dataPoint.withdrawal > 0 && <div style={{ color: 'var(--withdrawal)' }}>- 출금: {formatKRW(dataPoint.withdrawal)}</div>}
                      </div>
                    );
                  })()}
                </div>
              </div>

              {/* Pie/Donut Chart: Expense breakdown */}
              <div className="card chart-card">
                <div className="chart-card-header">
                  <h2>용도별 지출 분석 (누계)</h2>
                </div>

                <div className="chart-container" style={{ height: '200px' }}>
                  <svg className="svg-chart" viewBox="0 0 200 200" style={{ width: '180px', height: '180px' }}>
                    <circle cx="100" cy="100" r="70" className="donut-circle-bg" />
                    
                    {(() => {
                      const { categories, totalWithdrawals } = expenseCategoriesBreakdown;
                      if (totalWithdrawals === 0) {
                        return (
                          <text x="100" y="100" className="donut-center-text donut-center-lbl">지출 기록 없음</text>
                        );
                      }

                      let accumulatedPercent = 0;
                      const circumference = 2 * Math.PI * 70; // ~439.8

                      return categories.map((cat, idx) => {
                        const dashArray = `${(cat.percentage / 100) * circumference} ${circumference}`;
                        const dashOffset = -((accumulatedPercent / 100) * circumference);
                        accumulatedPercent += cat.percentage;

                        return (
                          <circle 
                            key={idx}
                            cx="100"
                            cy="100"
                            r="70"
                            className="donut-segment"
                            stroke={cat.color}
                            strokeDasharray={dashArray}
                            strokeDashoffset={dashOffset}
                            transform="rotate(-90 100 100)"
                          />
                        );
                      });
                    })()}

                    {/* Donut Center Label */}
                    <g className="donut-center-text">
                      <text y="92" className="donut-center-lbl">누적 총지출액</text>
                      <text y="112" className="donut-center-val">
                        {expenseCategoriesBreakdown.totalWithdrawals > 100000000 
                          ? `${(expenseCategoriesBreakdown.totalWithdrawals / 100000000).toFixed(1)}억` 
                          : `${(expenseCategoriesBreakdown.totalWithdrawals / 10000).toFixed(0)}만`}
                      </text>
                    </g>
                  </svg>
                </div>

                {/* Donut Chart Legend */}
                <div className="legend-grid">
                  {expenseCategoriesBreakdown.categories.map((cat, idx) => (
                    <div key={idx} className="legend-item">
                      <div className="legend-left">
                        <div className="legend-color" style={{ backgroundColor: cat.color }}></div>
                        <span className="legend-name">{cat.name}</span>
                        <span className="legend-pct">{cat.percentage.toFixed(1)}%</span>
                      </div>
                      <span className="legend-val">{formatKRW(cat.value / 10000).replace('₩ ', '')}만원</span>
                    </div>
                  ))}
                  {expenseCategoriesBreakdown.categories.length === 0 && (
                    <div style={{ textAlign: 'center', fontSize: '13px', color: 'var(--text-muted)' }}>
                      등록된 출금 거래 내역이 없습니다.
                    </div>
                  )}
                </div>

              </div>

            </div>

            {/* Quick Multi-Bank Accounts Overview Grid */}
            <div className="section-header">
              <h2>기초 등록 계좌 실시간 마감 현황</h2>
              <button className="btn btn-secondary" onClick={() => setActiveTab('accounts')}>
                <span>계좌 기초자료 상세 보기</span>
                <ChevronRight size={14} />
              </button>
            </div>

            <div className="accounts-grid">
              {accounts.map(acc => {
                const balInfo = accountBalances[acc.id] || { currentBalance: acc.carryoverBalance };
                return (
                  <div key={acc.id} className="account-card">
                    <div className="account-card-header">
                      <div className="bank-logo-text">
                        <div className="bank-logo-badge">{acc.bankName.slice(0,1)}</div>
                        <span>{acc.bankName}</span>
                      </div>
                      <span className="account-type-tag">{acc.accountName}</span>
                    </div>
                    <div className="account-card-body">
                      <span className="account-number-lbl">{formatAccNo(acc.accountNumber)}</span>
                      <div className="account-carryover-lbl">
                        <span>전년 이월:</span>
                        <span>{formatCurrency(acc.carryoverBalance, acc.currency)}</span>
                      </div>
                      <div className="account-balance-val">{formatCurrency(balInfo.currentBalance, acc.currency)}</div>
                      {acc.currency && acc.currency !== 'KRW' && (
                        <div className="account-carryover-lbl" style={{ marginTop: '4px', justifyContent: 'flex-end', fontSize: '11px', color: 'var(--text-muted)' }}>
                          <span>원화 환산: {formatKRW(balInfo.currentBalance * (acc.exchangeRate || 1))}</span>
                        </div>
                      )}
                    </div>
                  </div>
                );
              })}
              {accounts.length === 0 && (
                <div className="empty-state" style={{ gridColumn: 'span 3' }}>
                  <AlertCircle size={24} />
                  <p>등록된 기본 계좌가 없습니다. 기초 계좌 정보를 입력해 자금관리를 시작해보세요.</p>
                </div>
              )}
            </div>

            {/* Monthly Deposits and Withdrawals Bar Chart (SVG-based) */}
            <div className="card">
              <div className="chart-card-header">
                <h2>최근 4개월 입금 및 출금액 비교 (Inflow vs Outflow)</h2>
              </div>
              
              <div className="chart-container" style={{ height: '240px' }}>
                <svg className="svg-chart" viewBox="0 0 500 240">
                  {/* Grid Lines */}
                  {[0, 1, 2, 3, 4].map(i => (
                    <line key={i} x1="50" y1={30 + i * 40} x2="480" y2={30 + i * 40} className="svg-grid-line" />
                  ))}

                  {(() => {
                    const { data, maxVal } = monthlyFlowsChart;
                    
                    return data.map((m, idx) => {
                      const barWidth = 28;
                      const gap = 4;
                      // Group X position
                      const groupX = 80 + idx * 105;
                      
                      // Map heights
                      const inHeight = (m.inflow / maxVal) * 160;
                      const outHeight = (m.outflow / maxVal) * 160;

                      // Y positions
                      const inY = 190 - inHeight;
                      const outY = 190 - outHeight;

                      return (
                        <g key={idx}>
                          {/* Inflow Bar (Green) */}
                          <rect 
                            x={groupX} 
                            y={inY} 
                            width={barWidth} 
                            height={inHeight > 0 ? inHeight : 2} 
                            rx="3" 
                            className="svg-bar svg-bar-inflow"
                          />
                          {/* Outflow Bar (Red) */}
                          <rect 
                            x={groupX + barWidth + gap} 
                            y={outY} 
                            width={barWidth} 
                            height={outHeight > 0 ? outHeight : 2} 
                            rx="3" 
                            className="svg-bar svg-bar-outflow"
                          />
                          {/* Label Month */}
                          <text x={groupX + barWidth} y="215" className="svg-axis-text" textAnchor="middle">
                            {m.label}
                          </text>
                        </g>
                      );
                    });
                  })()}

                  {/* Y Axis min/max scale */}
                  <text x="40" y="34" className="svg-axis-text" textAnchor="end">
                    {formatKRW(monthlyFlowsChart.maxVal / 10000).replace('₩ ', '')}만
                  </text>
                  <text x="40" y="194" className="svg-axis-text" textAnchor="end">0</text>
                </svg>
              </div>

              <div style={{ display: 'flex', justifyContent: 'center', gap: '24px', fontSize: '13px', marginTop: '8px' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <div style={{ width: '12px', height: '12px', borderRadius: '3px', backgroundColor: 'var(--deposit)' }}></div>
                  <span>입금액 (Inflows)</span>
                </div>
                <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <div style={{ width: '12px', height: '12px', borderRadius: '3px', backgroundColor: 'var(--withdrawal)' }}></div>
                  <span>출금액 (Outflows)</span>
                </div>
              </div>
            </div>
          </>
        )}

        {/* ----------------------------------------------------
            TAB B: BASIC ACCOUNTS SETUP
            ---------------------------------------------------- */}
        {activeTab === 'accounts' && (
          <div className="card">
            <div className="section-header">
              <h2>기초 자본 명세서 (기초이월잔액 일괄 제어)</h2>
              <p className="sub-header-text">전년 12.31일 최종 잔고를 등록하면, 그 이후의 모든 입출금 기록이 반영되어 실시간 통장 잔액이 도출됩니다.</p>
            </div>

            <div className="table-container">
              <table className="custom-table">
                <thead>
                  <tr>
                    <th>은행명</th>
                    <th>통장명(용도)</th>
                    <th>계좌번호</th>
                    <th style={{ textAlign: 'right' }}>전년 12.31일 마지막 잔액</th>
                    <th style={{ textAlign: 'right' }}>실시간 현재 잔액</th>
                    <th style={{ textAlign: 'center' }}>동작</th>
                  </tr>
                </thead>
                <tbody>
                  {accounts.map(acc => {
                    const balInfo = accountBalances[acc.id] || { currentBalance: acc.carryoverBalance };
                    const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
                    return (
                      <tr key={acc.id}>
                        <td>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
                            <div className="bank-logo-badge">{acc.bankName.slice(0,1)}</div>
                            <div style={{ display: 'flex', flexDirection: 'column' }}>
                              <span style={{ fontWeight: 600 }}>{acc.bankName}</span>
                              {acc.currency && acc.currency !== 'KRW' && (
                                <span style={{ fontSize: '10px', color: 'var(--text-muted)' }}>환율: {acc.exchangeRate}원 ({acc.currency})</span>
                              )}
                            </div>
                          </div>
                        </td>
                        <td>{acc.accountName}</td>
                        <td style={{ fontFamily: 'var(--mono)' }}>{formatAccNo(acc.accountNumber)}</td>
                        <td style={{ textAlign: 'right', fontWeight: 600, color: 'var(--text-muted)' }}>
                          <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end' }}>
                            <span>{formatCurrency(acc.carryoverBalance, acc.currency)}</span>
                            {acc.currency && acc.currency !== 'KRW' && (
                              <span style={{ fontSize: '10px', color: 'var(--text-muted)' }}>({formatKRW(acc.carryoverBalance * rate).replace('₩ ', '')}원)</span>
                            )}
                          </div>
                        </td>
                        <td style={{ textAlign: 'right', fontWeight: 700, fontSize: '15px', color: 'var(--primary)' }}>
                          <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end' }}>
                            <span>{formatCurrency(balInfo.currentBalance, acc.currency)}</span>
                            {acc.currency && acc.currency !== 'KRW' && (
                              <span style={{ fontSize: '10px', color: 'var(--text-muted)' }}>({formatKRW(balInfo.currentBalance * rate).replace('₩ ', '')}원)</span>
                            )}
                          </div>
                        </td>
                        <td>
                          <div className="action-btns" style={{ justifyContent: 'center' }}>
                            <button className="btn-sm-icon" onClick={() => handleOpenEditAccount(acc)}>
                              <Edit size={14} />
                            </button>
                            <button className="btn-sm-icon btn-sm-icon-danger" onClick={() => handleDeleteAccount(acc.id)}>
                              <Trash2 size={14} />
                            </button>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                  {accounts.length === 0 && (
                    <tr>
                      <td colSpan="6" style={{ textAlign: 'center', padding: '40px', color: 'var(--text-muted)' }}>
                        등록된 통장 기초 계좌 정보가 없습니다. 상단 우측의 [계좌 새로 등록] 버튼을 눌러 정보를 입력해주세요.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
            
            <div style={{ marginTop: '24px', backgroundColor: 'var(--bg-input)', padding: '20px', borderRadius: '12px', border: '1px solid var(--border)' }}>
              <h3 style={{ fontSize: '14px', fontWeight: 700, color: 'var(--text-main)', marginBottom: '8px' }}>💡 중소기업 자금조정 노하우</h3>
              <p style={{ fontSize: '13px', color: 'var(--text-muted)', lineHeight: '1.6' }}>
                당 앱은 <strong>이월 잔액법 (Carryover Balance Method)</strong>을 완벽히 지원합니다. 은행 지점별 전년 12월 31일의 폐장 잔액(마지막 잔액)을 1회만 정확히 입력하시면, 
                매일 작성되거나 파일로 업로드되는 날짜순 입출 거래 기록들이 자동 소급 적용되어 정확한 시점의 마감 잔액을 자동으로 산출합니다. 오차가 발생할 시 기초 이월잔액을 수정하시거나 
                누락된 당일 입출금 엑셀을 업로드하면 실시간 밸런싱이 끝납니다.
              </p>
            </div>
          </div>
        )}

        {/* ----------------------------------------------------
            TAB C: CONSOLIDATED TRANSACTIONS LEDGER
            ---------------------------------------------------- */}
        {activeTab === 'transactions' && (
          <div className="card">
            
            {/* Extended Filter and Search Controls */}
            <div className="table-filter-bar">
              <div className="filter-group">
                <div className="search-input-wrapper">
                  <Search size={16} />
                  <input 
                    type="text" 
                    placeholder="적요, 카테고리, 은행명 검색..." 
                    className="input-style input-search"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                  />
                </div>

                <select 
                  className="select-style"
                  value={filterAccount}
                  onChange={(e) => setFilterAccount(e.target.value)}
                >
                  <option value="all">전체 계좌 보기</option>
                  {accounts.map(acc => (
                    <option key={acc.id} value={acc.id}>{acc.bankName} ({acc.accountName})</option>
                  ))}
                </select>

                <select 
                  className="select-style"
                  value={filterType}
                  onChange={(e) => setFilterType(e.target.value)}
                >
                  <option value="all">전체 거래 (입/출금)</option>
                  <option value="deposit">입금만 보기</option>
                  <option value="withdrawal">출금만 보기</option>
                </select>
              </div>

              <div className="filter-group">
                <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <Calendar size={14} style={{ color: 'var(--text-muted)' }} />
                  <input 
                    type="date" 
                    className="input-style" 
                    style={{ padding: '8px 12px' }}
                    value={filterDateStart}
                    onChange={(e) => setFilterDateStart(e.target.value)}
                  />
                  <span style={{ fontSize: '13px', color: 'var(--text-muted)' }}>~</span>
                  <input 
                    type="date" 
                    className="input-style" 
                    style={{ padding: '8px 12px' }}
                    value={filterDateEnd}
                    onChange={(e) => setFilterDateEnd(e.target.value)}
                  />
                </div>
                
                {(searchQuery || filterAccount !== 'all' || filterType !== 'all' || filterDateStart || filterDateEnd) && (
                  <button 
                    className="btn btn-secondary btn-icon-only" 
                    title="필터 초기화"
                    onClick={() => {
                      setSearchQuery('');
                      setFilterAccount('all');
                      setFilterType('all');
                      setFilterDateStart('');
                      setFilterDateEnd('');
                    }}
                  >
                    <RefreshCw size={14} />
                  </button>
                )}
              </div>
            </div>

            {/* Bulk Delete Banner */}
            {selectedTxIds.length > 0 && (
              <div style={{
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                padding: '12px 20px',
                backgroundColor: 'rgba(239, 68, 68, 0.08)',
                border: '1px solid rgba(239, 68, 68, 0.2)',
                borderRadius: '8px',
                marginBottom: '16px',
                animation: 'slideDown 0.2s ease'
              }}>
                <span style={{ fontSize: '13px', fontWeight: 600, color: 'var(--withdrawal)' }}>
                  선택된 거래 내역: {selectedTxIds.length}건
                </span>
                <button 
                  className="btn btn-primary" 
                  style={{ backgroundColor: 'var(--withdrawal)', borderColor: 'var(--withdrawal)', padding: '6px 14px', fontSize: '12px', display: 'flex', alignItems: 'center', gap: '6px' }}
                  onClick={handleDeleteSelectedTransactions}
                >
                  <Trash2 size={13} />
                  <span>선택 항목 전체 삭제</span>
                </button>
              </div>
            )}

            {/* Dynamic Table Output */}
            <div className="table-container">
              <table className="custom-table">
                <thead>
                  <tr>
                    <th style={{ width: '40px', textAlign: 'center' }}>
                      <input 
                        type="checkbox" 
                        checked={sortedAndFilteredTransactions.length > 0 && selectedTxIds.length === sortedAndFilteredTransactions.length}
                        onChange={(e) => {
                          if (e.target.checked) {
                            setSelectedTxIds(sortedAndFilteredTransactions.map(tx => tx.id));
                          } else {
                            setSelectedTxIds([]);
                          }
                        }}
                      />
                    </th>
                    <th>날짜</th>
                    <th>은행/계좌</th>
                    <th>거래내용(적요)</th>
                    <th>구분</th>
                    <th style={{ textAlign: 'right' }}>입금액</th>
                    <th style={{ textAlign: 'right' }}>출금액</th>
                    <th>이력방식</th>
                    <th style={{ textAlign: 'center' }}>동작</th>
                  </tr>
                </thead>
                <tbody>
                  {sortedAndFilteredTransactions.map((tx, idx) => {
                    const acc = accountBalances[tx.accountId] || {};
                    const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
                    return (
                      <tr key={tx.id} style={{ backgroundColor: selectedTxIds.includes(tx.id) ? 'rgba(99, 102, 241, 0.04)' : 'inherit' }}>
                        <td style={{ textAlign: 'center' }}>
                          <input 
                            type="checkbox" 
                            checked={selectedTxIds.includes(tx.id)}
                            onChange={(e) => {
                              if (e.target.checked) {
                                setSelectedTxIds(prev => [...prev, tx.id]);
                              } else {
                                setSelectedTxIds(prev => prev.filter(id => id !== tx.id));
                              }
                            }}
                          />
                        </td>
                        <td style={{ fontWeight: 500 }}>{tx.date}</td>
                        <td>
                          <div style={{ display: 'flex', flexDirection: 'column' }}>
                            <span style={{ fontWeight: 600, fontSize: '13px' }}>{acc.bankName || '미지정'}</span>
                            <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>{acc.accountName || '-'}</span>
                          </div>
                        </td>
                        <td style={{ fontWeight: 500 }}>{tx.description}</td>
                        <td>
                          <span className={`badge badge-account`}>
                            {tx.category}
                          </span>
                        </td>
                        <td style={{ textAlign: 'right' }}>
                          {tx.deposit > 0 ? (
                            <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end' }}>
                              <span className="amount-deposit">+{formatCurrency(tx.deposit, acc.currency)}</span>
                              {acc.currency && acc.currency !== 'KRW' && (
                                <span style={{ fontSize: '10px', color: 'var(--text-muted)' }}>
                                  ({formatKRW(tx.deposit * rate).replace('₩ ', '')}원)
                                </span>
                              )}
                            </div>
                          ) : '-'}
                        </td>
                        <td style={{ textAlign: 'right' }}>
                          {tx.withdrawal > 0 ? (
                            <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end' }}>
                              <span className="amount-withdrawal">-{formatCurrency(tx.withdrawal, acc.currency)}</span>
                              {acc.currency && acc.currency !== 'KRW' && (
                                <span style={{ fontSize: '10px', color: 'var(--text-muted)' }}>
                                  ({formatKRW(tx.withdrawal * rate).replace('₩ ', '')}원)
                                </span>
                              )}
                            </div>
                          ) : '-'}
                        </td>
                        <td>
                          <span className={`badge ${tx.isManual ? 'badge-withdrawal' : 'badge-deposit'}`} style={{ fontSize: '10px' }}>
                            {tx.isManual ? '수동등록' : '엑셀이관'}
                          </span>
                        </td>
                        <td>
                          <div className="action-btns" style={{ justifyContent: 'center' }}>
                            <button className="btn-sm-icon" onClick={() => handleOpenEditTx(tx)}>
                              <Edit size={14} />
                            </button>
                            <button className="btn-sm-icon btn-sm-icon-danger" onClick={() => handleDeleteTransaction(tx.id)}>
                              <Trash2 size={14} />
                            </button>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                  {sortedAndFilteredTransactions.length === 0 && (
                    <tr>
                      <td colSpan="8" style={{ textAlign: 'center', padding: '50px', color: 'var(--text-muted)' }}>
                        {transactions.length === 0 
                          ? '데이터베이스가 비어있습니다. 계좌 설정 후 [데일리 엑셀 업로드] 탭에서 매일의 엑셀 명세를 등록하시거나 [수동 거래 등록]을 통해 전표를 입력하세요.'
                          : '설정한 검색/필터 필터 조건에 매칭되는 거래 세부 내역이 발견되지 않았습니다.'}
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
            
            {/* Quick summary below table */}
            <div style={{ marginTop: '16px', display: 'flex', justifyContent: 'flex-end', gap: '20px', fontSize: '13px', fontWeight: 600, color: 'var(--text-muted)' }}>
              <span>조회된 전표: {sortedAndFilteredTransactions.length}건</span>
              <span>총 입금합계(원화 환산): <span style={{ color: 'var(--deposit)' }}>+{formatKRW(sortedAndFilteredTransactions.reduce((sum, curr) => {
                const acc = accountBalances[curr.accountId] || {};
                const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
                return sum + curr.deposit * rate;
              }, 0))}</span></span>
              <span>총 출금합계(원화 환산): <span style={{ color: 'var(--withdrawal)' }}>-{formatKRW(sortedAndFilteredTransactions.reduce((sum, curr) => {
                const acc = accountBalances[curr.accountId] || {};
                const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
                return sum + curr.withdrawal * rate;
              }, 0))}</span></span>
            </div>
          </div>
        )}

        {/* ----------------------------------------------------
            TAB D: DAILY EXCEL IMPORT WIZARD
            ---------------------------------------------------- */}
        {activeTab === 'upload' && (
          <div className="card" style={{ display: 'flex', flexDirection: 'column', gap: '24px' }}>
            
            <div className="section-header">
              <h2>인공지능 탑재 엑셀 열 매핑 변환기 (Smart Excel Importer)</h2>
              <a 
                href="/SME_스마트자금관리_통합업로드양식.xlsx" 
                download="SME_스마트자금관리_통합업로드양식.xlsx"
                className="btn btn-secondary" 
                style={{ textDecoration: 'none', display: 'inline-flex', alignItems: 'center', gap: '8px' }}
              >
                <Download size={14} />
                <span>엑셀 샘플 파일 양식 다운로드</span>
              </a>
            </div>

            {/* Standard drag active state */}
            {!excelData ? (
              <div 
                className={`upload-zone ${dragActive ? 'dragging' : ''}`}
                onDragEnter={handleDrag}
                onDragOver={handleDrag}
                onDragLeave={handleDrag}
                onDrop={handleDrop}
              >
                <div className="upload-icon">
                  <FileSpreadsheet size={32} />
                </div>
                <div className="upload-text">
                  <span className="upload-title">은행 및 세무용 자금 엑셀 파일을 이 자리에 끌어다 놓으세요</span>
                  <span className="upload-desc">Excel (.xlsx, .xls) 또는 CSV 텍스트 지원, 최대 10MB</span>
                </div>
                <button className="btn btn-primary" style={{ pointerEvents: 'none' }}>
                  로컬 파일 탐색기 열기
                </button>
                <input 
                  type="file" 
                  className="file-input" 
                  accept=".xlsx, .xls, .csv" 
                  onChange={handleFileInputChange}
                />
              </div>
            ) : (
              /* Mapping Wizard UI */
              <div className="mapper-container">
                <div className="excel-preview-info">
                  <Check size={18} />
                  <span>로드된 파일: <strong>{excelData}</strong> ({excelRows.length}개의 거래명세 탐색됨)</span>
                </div>

                <div style={{ backgroundColor: 'var(--bg-hover)', padding: '20px', borderRadius: '12px', border: '1px solid var(--border)' }}>
                  <h3 style={{ fontSize: '14px', fontWeight: 700, color: 'var(--text-main)', marginBottom: '12px' }}>
                    ⚙️ 1단계: 엑셀 열 매핑 지정
                  </h3>
                  <p style={{ fontSize: '12px', color: 'var(--text-muted)', marginBottom: '16px' }}>
                    엑셀 파일 내의 특정 열이 우리 솔루션의 날짜, 적요, 금액 필드에 매칭되도록 드롭다운을 지정하세요. 
                    시스템이 자동으로 열 이름을 분석하여 유력한 매핑을 자동 선택해두었습니다.
                  </p>

                  {/* Header row toggle switch */}
                  <div style={{ display: 'flex', alignItems: 'center', gap: '12px', backgroundColor: 'var(--bg-card)', padding: '12px 16px', borderRadius: '8px', border: '1px solid var(--border)', marginBottom: '20px' }}>
                    <label className="switch-control">
                      <input 
                        type="checkbox" 
                        id="has-header-checkbox"
                        checked={hasHeaderRow}
                        onChange={(e) => setHasHeaderRow(e.target.checked)}
                      />
                      <span className="switch-slider"></span>
                    </label>
                    <div style={{ display: 'flex', flexDirection: 'column' }}>
                      <span style={{ fontSize: '13px', fontWeight: 700, color: 'var(--text-main)' }}>첫 번째 행에 열 제목(헤더)이 포함되어 있습니다.</span>
                      <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>
                        {hasHeaderRow 
                          ? '예: 엑셀 첫 줄에 "거래일자", "적요", "입금액" 등이 적혀있는 경우 (권장)' 
                          : '아니오 (첫 행부터 바로 입출 데이터가 시작됨): 열 지정을 "A열", "B열", "C열"과 같이 Excel 열 문자 주소로 직접 매칭합니다.'}
                      </span>
                    </div>
                  </div>

                  <div className="mapper-grid">
                    
                    <div className={`mapper-card ${columnMapping.date ? 'mapped' : ''}`}>
                      <div className="mapper-card-title date">
                        <span>거래 일자 (필수)</span>
                        <Calendar size={16} />
                      </div>
                      <p>거래 날짜를 의미하는 날짜 포맷 열</p>
                      <select 
                        className="select-style" 
                        value={columnMapping.date}
                        onChange={(e) => setColumnMapping(prev => ({ ...prev, date: e.target.value }))}
                      >
                        <option value="">-- 열 선택 --</option>
                        {excelHeaders.map((h, i) => {
                          const sampleVal = excelRawRows[hasHeaderRow ? 1 : 0] && excelRawRows[hasHeaderRow ? 1 : 0][i] !== undefined 
                            ? String(excelRawRows[hasHeaderRow ? 1 : 0][i]).slice(0, 15) 
                            : '';
                          const sampleText = sampleVal ? ` (예시: ${sampleVal})` : '';
                          return (
                            <option key={i} value={h}>{hasHeaderRow ? `${h}${sampleText}` : `${h}열${sampleText}`}</option>
                          );
                        })}
                      </select>
                    </div>

                    <div className={`mapper-card ${columnMapping.description ? 'mapped' : ''}`}>
                      <div className="mapper-card-title desc">
                        <span>거래 내용/적요 (필수)</span>
                        <FileText size={16} />
                      </div>
                      <p>거래 내용, 보낸이, 출처 등을 담은 텍스트 열</p>
                      <select 
                        className="select-style" 
                        value={columnMapping.description}
                        onChange={(e) => setColumnMapping(prev => ({ ...prev, description: e.target.value }))}
                      >
                        <option value="">-- 열 선택 --</option>
                        {excelHeaders.map((h, i) => {
                          const sampleVal = excelRawRows[hasHeaderRow ? 1 : 0] && excelRawRows[hasHeaderRow ? 1 : 0][i] !== undefined 
                            ? String(excelRawRows[hasHeaderRow ? 1 : 0][i]).slice(0, 15) 
                            : '';
                          const sampleText = sampleVal ? ` (예시: ${sampleVal})` : '';
                          return (
                            <option key={i} value={h}>{hasHeaderRow ? `${h}${sampleText}` : `${h}열${sampleText}`}</option>
                          );
                        })}
                      </select>
                    </div>

                    <div className={`mapper-card ${columnMapping.deposit ? 'mapped' : ''}`}>
                      <div className="mapper-card-title inflow">
                        <span>입금액 (원)</span>
                        <ArrowUpRight size={16} />
                      </div>
                      <p>통장에 입금 유입된 금액 숫자 열</p>
                      <select 
                        className="select-style" 
                        value={columnMapping.deposit}
                        onChange={(e) => setColumnMapping(prev => ({ ...prev, deposit: e.target.value }))}
                      >
                        <option value="">-- 열 선택 (미지정시 자동 분석) --</option>
                        {excelHeaders.map((h, i) => {
                          const sampleVal = excelRawRows[hasHeaderRow ? 1 : 0] && excelRawRows[hasHeaderRow ? 1 : 0][i] !== undefined 
                            ? String(excelRawRows[hasHeaderRow ? 1 : 0][i]).slice(0, 15) 
                            : '';
                          const sampleText = sampleVal ? ` (예시: ${sampleVal})` : '';
                          return (
                            <option key={i} value={h}>{hasHeaderRow ? `${h}${sampleText}` : `${h}열${sampleText}`}</option>
                          );
                        })}
                      </select>
                    </div>

                    <div className={`mapper-card ${columnMapping.withdrawal ? 'mapped' : ''}`}>
                      <div className="mapper-card-title outflow">
                        <span>출금액 (원)</span>
                        <ArrowDownRight size={16} />
                      </div>
                      <p>통장 밖으로 출금 유출된 금액 숫자 열</p>
                      <select 
                        className="select-style" 
                        value={columnMapping.withdrawal}
                        onChange={(e) => setColumnMapping(prev => ({ ...prev, withdrawal: e.target.value }))}
                      >
                        <option value="">-- 열 선택 (미지정시 자동 분석) --</option>
                        {excelHeaders.map((h, i) => {
                          const sampleVal = excelRawRows[hasHeaderRow ? 1 : 0] && excelRawRows[hasHeaderRow ? 1 : 0][i] !== undefined 
                            ? String(excelRawRows[hasHeaderRow ? 1 : 0][i]).slice(0, 15) 
                            : '';
                          const sampleText = sampleVal ? ` (예시: ${sampleVal})` : '';
                          return (
                            <option key={i} value={h}>{hasHeaderRow ? `${h}${sampleText}` : `${h}열${sampleText}`}</option>
                          );
                        })}
                      </select>
                    </div>

                  </div>

                  <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px', marginTop: '16px' }}>
                    <div className="form-group">
                      <label>선택 열: 계좌번호 매칭용 열 (선택사항)</label>
                      <select 
                        className="select-style" 
                        value={columnMapping.accountNumber}
                        onChange={(e) => setColumnMapping(prev => ({ ...prev, accountNumber: e.target.value }))}
                      >
                        <option value="">-- 계좌번호 매치 열 없음 (아래의 고정 계좌로 강제 할당) --</option>
                        {excelHeaders.map((h, i) => {
                          const sampleVal = excelRawRows[hasHeaderRow ? 1 : 0] && excelRawRows[hasHeaderRow ? 1 : 0][i] !== undefined 
                            ? String(excelRawRows[hasHeaderRow ? 1 : 0][i]).slice(0, 15) 
                            : '';
                          const sampleText = sampleVal ? ` (예시: ${sampleVal})` : '';
                          return (
                            <option key={i} value={h}>{hasHeaderRow ? `${h}${sampleText}` : `${h}열${sampleText}`}</option>
                          );
                        })}
                      </select>
                    </div>

                    <div className="form-group">
                      <label>이관 대상 기본 계좌 지정 (계좌번호 열이 매치 안될 시 강제 할당)</label>
                      <select 
                        className="select-style" 
                        value={uploadTargetAccountId}
                        onChange={(e) => setUploadTargetAccountId(e.target.value)}
                      >
                        {accounts.map(acc => (
                          <option key={acc.id} value={acc.id}>{acc.bankName} ({acc.accountName})</option>
                        ))}
                      </select>
                    </div>
                  </div>
                </div>

                {/* Step 2: Live preview grid */}
                <div>
                  <h3 style={{ fontSize: '14px', fontWeight: 700, color: 'var(--text-main)', marginBottom: '12px' }}>
                    🔍 2단계: 가져오기 데이터 미리보기 (실시간 매핑 변환 프리뷰)
                  </h3>
                  
                  <div className="table-container" style={{ maxHeight: '200px' }}>
                    <table className="custom-table" style={{ fontSize: '12px' }}>
                      <thead>
                        <tr>
                          <th>행 번호</th>
                          <th>변환 날짜</th>
                          <th>거래 대상 계좌</th>
                          <th>거래 내용(적요)</th>
                          <th style={{ textAlign: 'right' }}>입금액(원)</th>
                          <th style={{ textAlign: 'right' }}>출금액(원)</th>
                        </tr>
                      </thead>
                      <tbody>
                        {excelRows.slice(0, 5).map((row, rIndex) => {
                          const dateIdx = excelHeaders.indexOf(columnMapping.date);
                          const descIdx = excelHeaders.indexOf(columnMapping.description);
                          const depIdx = columnMapping.deposit ? excelHeaders.indexOf(columnMapping.deposit) : -1;
                          const witIdx = columnMapping.withdrawal ? excelHeaders.indexOf(columnMapping.withdrawal) : -1;
                          const accIdx = columnMapping.accountNumber ? excelHeaders.indexOf(columnMapping.accountNumber) : -1;

                          let rawDate = row[dateIdx];
                          let showDate = '';
                          if (rawDate instanceof Date) {
                            showDate = rawDate.toISOString().split('T')[0];
                          } else {
                            showDate = String(rawDate || '').split(' ')[0] || '-';
                          }

                          let showDesc = row[descIdx] ? String(row[descIdx]) : '-';
                          
                          let depAmt = 0;
                          let witAmt = 0;

                          if (depIdx !== -1 && row[depIdx] !== undefined) {
                            depAmt = parseFloat(String(row[depIdx]).replace(/[^0-9\.-]/g, '')) || 0;
                          }
                          if (witIdx !== -1 && row[witIdx] !== undefined) {
                            witAmt = parseFloat(String(row[witIdx]).replace(/[^0-9\.-]/g, '')) || 0;
                          }

                          let targetAccName = '기본 설정 계좌';
                          if (accIdx !== -1 && row[accIdx]) {
                            const accNoRaw = String(row[accIdx]).replace(/[^0-9]/g, '');
                            const matchedAcc = accounts.find(a => a.accountNumber.replace(/[^0-9]/g, '').includes(accNoRaw));
                            if (matchedAcc) {
                              targetAccName = `${matchedAcc.bankName} (${matchedAcc.accountName})`;
                            }
                          } else if (uploadTargetAccountId) {
                            const found = accounts.find(a => a.id === uploadTargetAccountId);
                            if (found) targetAccName = `${found.bankName} (${found.accountName})`;
                          }

                          return (
                            <tr key={rIndex}>
                              <td>{hasHeaderRow ? rIndex + 2 : rIndex + 1}행</td>
                              <td>{showDate}</td>
                              <td>{targetAccName}</td>
                              <td>{showDesc}</td>
                              <td style={{ textAlign: 'right', color: 'var(--deposit)', fontWeight: 'bold' }}>{formatKRW(depAmt)}</td>
                              <td style={{ textAlign: 'right', color: 'var(--withdrawal)', fontWeight: 'bold' }}>{formatKRW(witAmt)}</td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                  <p style={{ fontSize: '11px', color: 'var(--text-muted)', marginTop: '8px' }}>
                    * 총 {excelRows.length}개의 데이터 행 중 상위 5개 행만 우선 미리보기로 보여집니다.
                  </p>
                </div>

                {/* Import and Reset Controls */}
                <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '12px' }}>
                  <button className="btn btn-secondary" onClick={handleCancelExcelUpload}>
                    <X size={14} />
                    <span>초기화 / 취소</span>
                  </button>
                  <button className="btn btn-primary" onClick={handleImportExcel}>
                    <Check size={14} />
                    <span>자금 관리 데이터베이스로 즉시 가져오기 실행</span>
                  </button>
                </div>

              </div>
            )}

            {/* Template guidelines */}
            <div className="excel-template-box">
              <h3 style={{ fontSize: '14px', fontWeight: 700, color: 'var(--text-main)' }}>
                ℹ️ 어떤 엑셀 양식이든지 매핑할 수 있습니다
              </h3>
              <p style={{ fontSize: '13px', color: 'var(--text-muted)', lineHeight: '1.6' }}>
                당사의 <strong>스마트 열 감지 AI 변환기</strong>는 특정 엑셀 폼을 고집하지 않습니다. 시중 주거래은행(신한, 국민, 하나, 우리, IBK 등)에서 
                다운받으신 입출금명세를 가공 없이 그대로 업로드하셔도 됩니다. 칼럼 헤더 행이 파일의 최상단에 존재하기만 하면, 열 매퍼를 통해 간편하게 매치할 수 있습니다.
              </p>
              
              <div className="excel-template-columns">
                <span className="excel-col-pill required">거래일자 (필수)</span>
                <span className="excel-col-pill required">거래내용/적요 (필수)</span>
                <span className="excel-col-pill optional">입금액 (선택)</span>
                <span className="excel-col-pill optional">출금액 (선택)</span>
                <span className="excel-col-pill optional">계좌번호 (자동매치용)</span>
              </div>
            </div>

          </div>
        )}

        {/* ----------------------------------------------------
            TAB E: CORPORATE REPORT VIEW (자금일보 양식)
            ---------------------------------------------------- */}
        {activeTab === 'reports' && (
          <>
            {/* Filter Date Selection for report */}
            <div className="card no-print" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '16px' }}>
              <div className="filter-group" style={{ marginBottom: 0 }}>
                <label style={{ fontSize: '14px', fontWeight: 600, color: 'var(--text-main)' }}>
                  자금 보고서 작성 기준일 선택:
                </label>
                <input 
                  type="date" 
                  className="input-style"
                  value={reportDate}
                  onChange={(e) => setReportDate(e.target.value)}
                />
                <span style={{ fontSize: '12px', color: 'var(--text-muted)', marginLeft: '10px' }}>
                  * 기준일의 거래 명세를 반영하여 잔액 증감을 표기합니다.
                </span>
              </div>
              <div style={{ display: 'flex', gap: '10px' }}>
                <button className="btn btn-primary" onClick={handleCopyEntireReport} style={{ display: 'flex', alignItems: 'center', gap: '8px', padding: '8px 16px', fontSize: '13px', fontWeight: 600 }} title="자금일보 본문 전체를 스타일이 적용된 HTML 표 양식으로 복사하여 그룹웨어 전자결재 기안기 등에 붙여넣을 수 있습니다.">
                  <Copy size={14} />
                  <span>자금일보 전체 복사 (그룹웨어 기안용)</span>
                </button>
              </div>
            </div>

            {/* Print ready corporate sheet */}
            <div className="report-view">
              
              <div className="report-header">
                <div className="report-title-box">
                  <h2>자 금 일 보</h2>
                  <p style={{ fontSize: '13px', color: 'var(--text-muted)', marginTop: '4px' }}>
                    Daily Cash Flow Report
                  </p>
                </div>
                
                <div className="report-meta-box">
                  <div>작성기준일: <strong>{reportDate}</strong></div>
                  <div>출력일시: {new Date().toLocaleString('ko-KR')}</div>
                </div>

                <div className="report-sign-area">
                  <div className="report-sign-box">
                    <input 
                      type="text" 
                      style={{ width: '100%', textAlign: 'center', border: 'none', borderBottom: '1px dashed var(--border)', background: 'transparent', fontWeight: 600, fontSize: '13px', color: 'var(--text-main)', padding: '2px 0', outline: 'none' }}
                      value={approvalSignatures.title1} 
                      onChange={(e) => setApprovalSignatures(prev => ({ ...prev, title1: e.target.value }))}
                      placeholder="담당"
                    />
                    <input 
                      type="text" 
                      style={{ width: '100%', textAlign: 'center', border: 'none', background: 'transparent', fontSize: '12px', color: 'var(--text-muted)', padding: '6px 0', outline: 'none', marginTop: '12px' }}
                      value={approvalSignatures.stamp1} 
                      onChange={(e) => setApprovalSignatures(prev => ({ ...prev, stamp1: e.target.value }))}
                      placeholder="재무담당"
                    />
                  </div>
                  <div className="report-sign-box">
                    <input 
                      type="text" 
                      style={{ width: '100%', textAlign: 'center', border: 'none', borderBottom: '1px dashed var(--border)', background: 'transparent', fontWeight: 600, fontSize: '13px', color: 'var(--text-main)', padding: '2px 0', outline: 'none' }}
                      value={approvalSignatures.title2} 
                      onChange={(e) => setApprovalSignatures(prev => ({ ...prev, title2: e.target.value }))}
                      placeholder="검토"
                    />
                    <input 
                      type="text" 
                      style={{ width: '100%', textAlign: 'center', border: 'none', background: 'transparent', fontSize: '12px', color: 'var(--text-muted)', padding: '6px 0', outline: 'none', marginTop: '12px' }}
                      value={approvalSignatures.stamp2} 
                      onChange={(e) => setApprovalSignatures(prev => ({ ...prev, stamp2: e.target.value }))}
                      placeholder="검토자"
                    />
                  </div>
                  <div className="report-sign-box">
                    <input 
                      type="text" 
                      style={{ width: '100%', textAlign: 'center', border: 'none', borderBottom: '1px dashed var(--border)', background: 'transparent', fontWeight: 600, fontSize: '13px', color: 'var(--text-main)', padding: '2px 0', outline: 'none' }}
                      value={approvalSignatures.title3} 
                      onChange={(e) => setApprovalSignatures(prev => ({ ...prev, title3: e.target.value }))}
                      placeholder="승인"
                    />
                    <input 
                      type="text" 
                      style={{ width: '100%', textAlign: 'center', border: 'none', background: 'transparent', fontSize: '12px', color: 'var(--text-muted)', padding: '6px 0', outline: 'none', marginTop: '12px' }}
                      value={approvalSignatures.stamp3} 
                      onChange={(e) => setApprovalSignatures(prev => ({ ...prev, stamp3: e.target.value }))}
                      placeholder="대표이사"
                    />
                  </div>
                </div>
              </div>

              {/* Accounts balance adjustment grid table */}
              <div>
                <h3 style={{ fontSize: '14px', fontWeight: 700, color: 'var(--text-main)', marginBottom: '10px' }}>
                  1. 계좌별 자금 총괄 증감표
                </h3>
                
                <table className="report-summary-table">
                  <thead>
                    <tr>
                      <th>은행명</th>
                      <th>계좌번호</th>
                      <th>계좌구분(용도)</th>
                      <th style={{ textAlign: 'right' }}>전일 잔액 (A)</th>
                      <th style={{ textAlign: 'right' }}>금일 입금 (B)</th>
                      <th style={{ textAlign: 'right' }}>금일 출금 (C)</th>
                      <th style={{ textAlign: 'right' }}>금일 마감 잔액 (A+B-C)</th>
                    </tr>
                  </thead>
                  <tbody>
                    {dailyReportData.accountsSummary.map(acc => {
                      const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
                      return (
                        <tr key={acc.id}>
                          <td style={{ fontWeight: 600 }}>{acc.bankName}</td>
                          <td style={{ fontFamily: 'var(--mono)' }}>{formatAccNo(acc.accountNumber)}</td>
                          <td>
                            <div style={{ display: 'flex', flexDirection: 'column' }}>
                              <span>{acc.accountName}</span>
                              {acc.currency && acc.currency !== 'KRW' && (
                                <span style={{ fontSize: '10px', color: 'var(--text-muted)' }}>
                                  ({acc.currency} / 환율: {acc.exchangeRate}원)
                                </span>
                              )}
                            </div>
                          </td>
                          <td style={{ textAlign: 'right' }}>
                            <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end' }}>
                              <span>{formatCurrency(acc.priorBalance, acc.currency)}</span>
                              {acc.currency && acc.currency !== 'KRW' && (
                                <span style={{ fontSize: '10px', color: 'var(--text-muted)' }}>
                                  ({formatKRW(acc.priorBalance * rate).replace('₩ ', '')}원)
                                </span>
                              )}
                            </div>
                          </td>
                          <td style={{ textAlign: 'right', color: acc.todayDeposit > 0 ? 'var(--deposit)' : 'inherit', fontWeight: acc.todayDeposit > 0 ? 600 : 'normal' }}>
                            {acc.todayDeposit > 0 ? (
                              <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end' }}>
                                <span>+{formatCurrency(acc.todayDeposit, acc.currency)}</span>
                                {acc.currency && acc.currency !== 'KRW' && (
                                  <span style={{ fontSize: '10px', color: 'var(--text-muted)' }}>
                                    ({formatKRW(acc.todayDeposit * rate).replace('₩ ', '')}원)
                                  </span>
                                )}
                              </div>
                            ) : '-'}
                          </td>
                          <td style={{ textAlign: 'right', color: acc.todayWithdrawal > 0 ? 'var(--withdrawal)' : 'inherit', fontWeight: acc.todayWithdrawal > 0 ? 600 : 'normal' }}>
                            {acc.todayWithdrawal > 0 ? (
                              <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end' }}>
                                <span>-{formatCurrency(acc.todayWithdrawal, acc.currency)}</span>
                                {acc.currency && acc.currency !== 'KRW' && (
                                  <span style={{ fontSize: '10px', color: 'var(--text-muted)' }}>
                                    ({formatKRW(acc.todayWithdrawal * rate).replace('₩ ', '')}원)
                                  </span>
                                )}
                              </div>
                            ) : '-'}
                          </td>
                          <td style={{ textAlign: 'right', fontWeight: 700 }}>
                            <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end' }}>
                              <span>{formatCurrency(acc.endingBalance, acc.currency)}</span>
                              {acc.currency && acc.currency !== 'KRW' && (
                                <span style={{ fontSize: '10px', color: 'var(--text-muted)' }}>
                                  ({formatKRW(acc.endingBalance * rate).replace('₩ ', '')}원)
                                </span>
                              )}
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                    
                    {/* Summation Row */}
                    <tr className="total-row">
                      <td colSpan="3" style={{ textAlign: 'center' }}>종합 가용자금 합계 (원화 환산)</td>
                      <td style={{ textAlign: 'right' }}>{formatKRW(dailyReportData.totals.priorBalance).replace('₩ ', '')}</td>
                      <td style={{ textAlign: 'right', color: 'var(--deposit)' }}>
                        +{formatKRW(dailyReportData.totals.todayDeposit).replace('₩ ', '')}
                      </td>
                      <td style={{ textAlign: 'right', color: 'var(--withdrawal)' }}>
                        -{formatKRW(dailyReportData.totals.todayWithdrawal).replace('₩ ', '')}
                      </td>
                      <td style={{ textAlign: 'right', fontSize: '14px', color: 'var(--primary)', fontWeight: 700 }}>
                        {formatKRW(dailyReportData.totals.endingBalance).replace('₩ ', '')}
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>

              {/* Daily details breakdown report */}
              <div>
                <h3 style={{ fontSize: '14px', fontWeight: 700, color: 'var(--text-main)', marginBottom: '10px' }}>
                  2. 금일 입출 거래 세부 명세서
                </h3>
                
                <table className="report-summary-table">
                  <thead>
                    <tr>
                      <th style={{ width: '8%' }}>시간순</th>
                      <th style={{ width: '20%' }}>입출금 계좌</th>
                      <th>거래내용(적요)</th>
                      <th style={{ width: '12%' }}>구분</th>
                      <th style={{ width: '15%', textAlign: 'right' }}>입금액</th>
                      <th style={{ width: '15%', textAlign: 'right' }}>출금액</th>
                    </tr>
                  </thead>
                  <tbody>
                    {dailyReportData.transactionsDetails.map((tx, idx) => {
                      const acc = accountBalances[tx.accountId] || {};
                      const rate = acc.currency === 'KRW' ? 1 : (acc.exchangeRate || 1);
                      return (
                        <tr key={tx.id}>
                          <td style={{ textAlign: 'center' }}>{idx + 1}</td>
                          <td>{acc.bankName} ({acc.accountName})</td>
                          <td style={{ fontWeight: 500 }}>{tx.description}</td>
                          <td style={{ textAlign: 'center' }}>{tx.category}</td>
                          <td style={{ textAlign: 'right', color: 'var(--deposit)', fontWeight: tx.deposit > 0 ? 600 : 'normal' }}>
                            {tx.deposit > 0 ? (
                              <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end' }}>
                                <span>{formatCurrency(tx.deposit, acc.currency)}</span>
                                {acc.currency && acc.currency !== 'KRW' && (
                                  <span style={{ fontSize: '10px', color: 'var(--text-muted)' }}>
                                    ({formatKRW(tx.deposit * rate).replace('₩ ', '')}원)
                                  </span>
                                )}
                              </div>
                            ) : '-'}
                          </td>
                          <td style={{ textAlign: 'right', color: 'var(--withdrawal)', fontWeight: tx.withdrawal > 0 ? 600 : 'normal' }}>
                            {tx.withdrawal > 0 ? (
                              <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end' }}>
                                <span>{formatCurrency(tx.withdrawal, acc.currency)}</span>
                                {acc.currency && acc.currency !== 'KRW' && (
                                  <span style={{ fontSize: '10px', color: 'var(--text-muted)' }}>
                                    ({formatKRW(tx.withdrawal * rate).replace('₩ ', '')}원)
                                  </span>
                                )}
                              </div>
                            ) : '-'}
                          </td>
                        </tr>
                      );
                    })}
                    {dailyReportData.transactionsDetails.length === 0 && (
                      <tr>
                        <td colSpan="6" style={{ textAlign: 'center', padding: '30px', color: 'var(--text-muted)' }}>
                          기준일({reportDate})에 등록된 입금 및 출금 상세 내역이 존재하지 않습니다.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>

              {/* Corporate Footer Legal stamp */}
              <div style={{ marginTop: '20px', borderTop: '1px solid var(--border)', paddingTop: '20px', fontSize: '11px', color: 'var(--text-muted)', display: 'flex', justifyContent: 'space-between' }}>
                <span>* 본 보고서는 이월 기초 잔고를 바탕으로 계통 연동된 가상 원장에 의하여 자동 집계되었습니다.</span>
                <span>SME 자금관리 솔루션 RADIANT (ON) Cashflow</span>
              </div>

            </div>
          </>
        )}

      </main>

      {/* ----------------------------------------------------
          3. DIALOG MODAL: ADD / EDIT ACCOUNT
          ---------------------------------------------------- */}
      {showAddAccModal && (
        <div className="modal-overlay">
          <div className="modal-content">
            
            <div className="modal-header">
              <h3>{editingAccount ? '기본 계좌 정보 수정' : '신규 가용 계좌 등록'}</h3>
              <button className="btn-sm-icon" onClick={() => setShowAddAccModal(false)}>
                <X size={16} />
              </button>
            </div>

            <form onSubmit={handleSaveAccount}>
              <div className="modal-body">
                
                <div className="form-group">
                  <label>시중 은행명 (필수)</label>
                  <input 
                    type="text" 
                    placeholder="예: 신한은행, 국민은행, 하나은행 등" 
                    className="input-style"
                    value={newAccData.bankName}
                    onChange={(e) => setNewAccData(prev => ({ ...prev, bankName: e.target.value }))}
                    required
                  />
                </div>

                <div className="form-group">
                  <label>통장명 / 용도 (필수)</label>
                  <input 
                    type="text" 
                    placeholder="예: 주거래 운영자금, 세금우대통장, 급여전용 등" 
                    className="input-style"
                    value={newAccData.accountName}
                    onChange={(e) => setNewAccData(prev => ({ ...prev, accountName: e.target.value }))}
                    required
                  />
                </div>

                <div className="form-group">
                  <label>계좌번호 (필수)</label>
                  <input 
                    type="text" 
                    placeholder="예: 110-123-456789" 
                    className="input-style"
                    value={newAccData.accountNumber}
                    onChange={(e) => setNewAccData(prev => ({ ...prev, accountNumber: e.target.value }))}
                    required
                  />
                </div>

                <div className="form-group">
                  <label>전년 12.31일 최종 폐장 잔액 (이월 기초 원금, 필수)</label>
                  <input 
                    type="text" 
                    placeholder="예: 45,000,000" 
                    className="input-style"
                    value={newAccData.carryoverBalance}
                    onChange={(e) => {
                      // Allow only numbers and format as local string
                      const clean = e.target.value.replace(/[^0-9\.]/g, ''); // support float for USD/EUR etc
                      let formatted = clean;
                      if (!clean.includes('.')) {
                        formatted = clean ? parseInt(clean, 10).toLocaleString('ko-KR') : '';
                      }
                      setNewAccData(prev => ({ ...prev, carryoverBalance: formatted }));
                    }}
                    required
                  />
                  <span style={{ fontSize: '11px', color: 'var(--text-muted)' }}>
                    * 이월 기초 자본금은 이후에 등록되는 입출금 명세서의 마감 계산의 주춧돌이 됩니다.
                  </span>
                </div>

                <div className="form-group">
                  <label>통장 화폐 구분</label>
                  <select 
                    className="select-style"
                    value={newAccData.currency || 'KRW'}
                    onChange={(e) => setNewAccData(prev => ({ ...prev, currency: e.target.value, exchangeRate: e.target.value === 'KRW' ? '1' : prev.exchangeRate }))}
                  >
                    <option value="KRW">원화 (KRW)</option>
                    <option value="USD">미국 달러 (USD)</option>
                    <option value="JPY">일본 엔화 (JPY)</option>
                    <option value="EUR">유럽 유로 (EUR)</option>
                  </select>
                </div>

                {newAccData.currency !== 'KRW' && (
                  <div className="form-group">
                    <label>기준 환율 (1외화당 원화 환산액)</label>
                    <input 
                      type="number" 
                      step="0.01" 
                      placeholder="예: 1380" 
                      className="input-style"
                      value={newAccData.exchangeRate}
                      onChange={(e) => setNewAccData(prev => ({ ...prev, exchangeRate: e.target.value }))}
                      required
                    />
                  </div>
                )}

              </div>

              <div className="modal-footer">
                <button type="button" className="btn btn-secondary" onClick={() => setShowAddAccModal(false)}>
                  취소
                </button>
                <button type="submit" className="btn btn-primary">
                  보관저장 완료
                </button>
              </div>
            </form>

          </div>
        </div>
      )}

      {/* ----------------------------------------------------
          4. DIALOG MODAL: ADD / EDIT TRANSACTION
          ---------------------------------------------------- */}
      {showAddTxModal && (
        <div className="modal-overlay">
          <div className="modal-content">
            
            <div className="modal-header">
              <h3>{editingTransaction ? '거래내역 상세 수정' : '당일 수동 입출금 등록'}</h3>
              <button className="btn-sm-icon" onClick={() => setShowAddTxModal(false)}>
                <X size={16} />
              </button>
            </div>

            <form onSubmit={handleSaveTransaction}>
              <div className="modal-body">
                
                <div className="form-group">
                  <label>입출금 발생 계좌 지정</label>
                  <select 
                    className="select-style"
                    value={newTxData.accountId}
                    onChange={(e) => setNewTxData(prev => ({ ...prev, accountId: e.target.value }))}
                    required
                  >
                    {accounts.map(acc => (
                      <option key={acc.id} value={acc.id}>{acc.bankName} ({acc.accountName})</option>
                    ))}
                  </select>
                </div>

                <div className="form-group">
                  <label>거래 발생 일자 (필수)</label>
                  <input 
                    type="date" 
                    className="input-style"
                    value={newTxData.date}
                    onChange={(e) => setNewTxData(prev => ({ ...prev, date: e.target.value }))}
                    required
                  />
                </div>

                <div className="form-group">
                  <label>거래 구분 (유형)</label>
                  <div style={{ display: 'flex', gap: '12px' }}>
                    <label className="switch-control" style={{ flex: 1, padding: '10px', border: '1px solid var(--border)', borderRadius: '8px', justifyContent: 'center' }}>
                      <input 
                        type="radio" 
                        name="txtype" 
                        value="deposit"
                        checked={newTxData.type === 'deposit'}
                        onChange={() => setNewTxData(prev => ({ ...prev, type: 'deposit' }))}
                      />
                      <span style={{ color: 'var(--deposit)', fontWeight: 'bold' }}>➕ 입금 (Inflow)</span>
                    </label>
                    <label className="switch-control" style={{ flex: 1, padding: '10px', border: '1px solid var(--border)', borderRadius: '8px', justifyContent: 'center' }}>
                      <input 
                        type="radio" 
                        name="txtype" 
                        value="withdrawal"
                        checked={newTxData.type === 'withdrawal'}
                        onChange={() => setNewTxData(prev => ({ ...prev, type: 'withdrawal' }))}
                      />
                      <span style={{ color: 'var(--withdrawal)', fontWeight: 'bold' }}>➖ 출금 (Outflow)</span>
                    </label>
                  </div>
                </div>

                <div className="form-group">
                  <label>거래 적요 / 사유 (필수)</label>
                  <input 
                    type="text" 
                    placeholder="예: 5월분 전기 공과금 납부, 거래처 대금 수금 등" 
                    className="input-style"
                    value={newTxData.description}
                    onChange={(e) => setNewTxData(prev => ({ ...prev, description: e.target.value }))}
                    required
                  />
                </div>

                <div className="form-group">
                  <label>거래 금액 (원, 필수)</label>
                  <input 
                    type="text" 
                    placeholder="금액을 입력하세요" 
                    className="input-style"
                    value={newTxData.amount}
                    onChange={(e) => {
                      const clean = e.target.value.replace(/[^0-9]/g, '');
                      const formatted = clean ? parseInt(clean, 10).toLocaleString('ko-KR') : '';
                      setNewTxData(prev => ({ ...prev, amount: formatted }));
                    }}
                    required
                  />
                </div>

                <div className="form-group">
                  <label>용도구분 (카테고리)</label>
                  <select 
                    className="select-style"
                    value={newTxData.category}
                    onChange={(e) => setNewTxData(prev => ({ ...prev, category: e.target.value }))}
                  >
                    <option value="매출수익">매출수익</option>
                    <option value="기타수익">기타수익</option>
                    <option value="제조원가(원재료)">제조원가(원재료)</option>
                    <option value="제조원가(기타비용)">제조원가(기타비용)</option>
                    <option value="급여">급여</option>
                    <option value="일반경비">일반경비</option>
                    <option value="세금과공과">세금과공과</option>
                    <option value="경상연구개발비">경상연구개발비</option>
                    <option value="이자비용">이자비용</option>
                    <option value="기타비용">기타비용</option>
                  </select>
                </div>

              </div>

              <div className="modal-footer">
                <button type="button" className="btn btn-secondary" onClick={() => setShowAddTxModal(false)}>
                  취소
                </button>
                <button type="submit" className="btn btn-primary">
                  거래 장부 등재
                </button>
              </div>
            </form>

          </div>
        </div>
      )}

    </div>
  );
}
