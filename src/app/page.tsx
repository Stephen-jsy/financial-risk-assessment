'use client';

import { useState, useRef, useCallback } from 'react';
import { Button } from '@/components/ui/button';
import { Input } from '@/components/ui/input';
import { Card, CardContent, CardHeader, CardTitle, CardDescription } from '@/components/ui/card';
import { Tabs, TabsContent, TabsList, TabsTrigger } from '@/components/ui/tabs';
import { Upload, FileSpreadsheet, AlertTriangle, CheckCircle, TrendingUp, TrendingDown, BarChart3, PiggyBank, Activity, DollarSign, Loader2, FileText, Download } from 'lucide-react';
import * as XLSX from 'xlsx';
import jsPDF from 'jspdf';
import html2canvas from 'html2canvas';

// 财务数据类型定义
interface FinancialData {
  companyName: string; // 公司名称
  unit: string; // 数据单位（元、万元、百万元、亿元等）
  years: string[]; // 提取的年份列表（动态）
  // 清算风险
  totalAssets: { [year: string]: number }; // 总资产
  totalLiabilities: { [year: string]: number }; // 总负债
  // 偿债风险
  currentAssets: { [year: string]: number }; // 流动资产
  currentLiabilities: { [year: string]: number }; // 流动负债
  monetaryFunds: { [year: string]: number }; // 货币资金
  shortTermBorrowings: { [year: string]: number }; // 短期借款
  // 造血能力风险
  operatingCashFlow: { [year: string]: number }; // 经营性现金流净额
  // 持续经营风险
  endingMonetaryFunds: { [year: string]: number }; // 期末货币资金
  // 经营业绩风险
  revenue: { [year: string]: number }; // 营业收入
  netProfit: { [year: string]: number }; // 净利润
}

// 风险评级类型
type RiskLevel = 'high' | 'medium' | 'low' | 'unknown';

// 7个指标的风险评估结果
interface IndicatorRiskAssessment {
  netAssets: RiskLevel; // 净资产（清算风险）
  currentRatio: RiskLevel; // 流动比率（偿债风险）
  shortTermSolvency: RiskLevel; // 短期偿债能力（偿债风险）
  cashFlowTrend: RiskLevel; // 经营性现金流趋势（造血能力风险）
  cashBurnMonths: RiskLevel; // 现金消耗时间（持续经营风险）
  revenueGrowth: RiskLevel; // 营业收入同比（经营业绩风险）
  profitGrowth: RiskLevel; // 净利润同比（经营业绩风险）
}

// 整体风险等级
type OverallRiskLevel = 'none' | 'low' | 'medium' | 'high';

// 初始化空数据
const initialData: FinancialData = {
  companyName: '',
  unit: '',
  years: ['2022', '2023', '2024', '2025'],
  totalAssets: { '2022': 0, '2023': 0, '2024': 0, '2025': 0 },
  totalLiabilities: { '2022': 0, '2023': 0, '2024': 0, '2025': 0 },
  currentAssets: { '2022': 0, '2023': 0, '2024': 0, '2025': 0 },
  currentLiabilities: { '2022': 0, '2023': 0, '2024': 0, '2025': 0 },
  monetaryFunds: { '2022': 0, '2023': 0, '2024': 0, '2025': 0 },
  shortTermBorrowings: { '2022': 0, '2023': 0, '2024': 0, '2025': 0 },
  operatingCashFlow: { '2022': 0, '2023': 0, '2024': 0, '2025': 0 },
  endingMonetaryFunds: { '2022': 0, '2023': 0, '2024': 0, '2025': 0 },
  revenue: { '2022': 0, '2023': 0, '2024': 0, '2025': 0 },
  netProfit: { '2022': 0, '2023': 0, '2024': 0, '2025': 0 },
};

const years = ['2022', '2023', '2024', '2025'];

export default function Home() {
  const [financialData, setFinancialData] = useState<FinancialData>(initialData);
  const [activeTab, setActiveTab] = useState('input');
  const [isProcessing, setIsProcessing] = useState(false);
  const [processStatus, setProcessStatus] = useState('');
  const [toast, setToast] = useState<{ show: boolean; message: string; type: 'success' | 'error' }>({ show: false, message: '', type: 'success' });
  const fileInputRef = useRef<HTMLInputElement>(null);

  // 显示 toast 通知
  const showToast = (message: string, type: 'success' | 'error' = 'success') => {
    setToast({ show: true, message, type });
    setTimeout(() => {
      setToast({ show: false, message: '', type: 'success' });
    }, 2000);
  };

  // 处理输入变更（支持千分位）
  const handleInputChange = (field: keyof FinancialData, year: string, value: string) => {
    // companyName字段不处理（字符串类型）
    if (field === 'companyName') return;
    
    // 移除逗号后解析
    const cleanedValue = value.replace(/,/g, '');
    const numValue = cleanedValue === '' ? 0 : parseFloat(cleanedValue) || 0;
    setFinancialData(prev => ({
      ...prev,
      [field]: {
        ...prev[field] as { [year: string]: number },
        [year]: numValue
      }
    }));
  };

  // Excel文件上传处理
  const handleFileUpload = useCallback(async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    setIsProcessing(true);
    setProcessStatus('正在解析Excel文件...');

    const reader = new FileReader();
    reader.onload = (e) => {
        try {
          const data = e.target?.result;
          const workbook = XLSX.read(data, { type: 'array' });
          const sheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[sheetName];
          const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 }) as unknown[][];
          
          const newData = { ...initialData };
          
          // 第一步：查找表头行位置
          let headerRowIndex = -1;
          let headerRow: unknown[] = [];
          
          for (let i = 0; i < jsonData.length; i++) {
            const row = jsonData[i] as unknown[];
            if (!Array.isArray(row) || row.length === 0) continue;
            
            // 检查是否包含"指标"或"风险类型"
            const rowStr = row.map(cell => String(cell || '')).join(' ');
            if (rowStr.includes('指标') || rowStr.includes('风险类型')) {
              headerRowIndex = i;
              headerRow = row;
              break;
            }
          }
          
          if (headerRowIndex === -1) {
            throw new Error('未找到表头行，请检查Excel格式');
          }
          
          // 第二步：从表头行之前提取公司名称
          // 查找包含"公司名称"的行
          for (let i = 0; i < headerRowIndex; i++) {
            const row = jsonData[i] as unknown[];
            if (!Array.isArray(row) || row.length < 2) continue;
            
            const firstCell = String(row[0] || '').trim();
            if (firstCell === '公司名称' || firstCell.includes('公司名称')) {
              const companyName = String(row[1] || '').trim();
              if (companyName && companyName !== 'undefined' && companyName !== 'null' && companyName !== '') {
                newData.companyName = companyName;
                break;
              }
            }
          }
          
          // 第三步：从表头行动态提取年份
          // 年份通常从第4列开始（索引3），也可能是其他位置
          const extractedYears: string[] = [];
          const yearMapping: { [key: number]: string } = {};
          
          // 遍历表头行的所有列，寻找年份
          headerRow.forEach((cell, idx) => {
            const cellStr = String(cell || '').trim();
            
            // 尝试多种方式识别年份
            let year = parseInt(cellStr);
            // 方式2：提取数字部分（如"2022年" -> 2022）
            if (isNaN(year)) {
              const match = cellStr.match(/\d{4}/);
              if (match) {
                year = parseInt(match[0]);
              }
            }
            
            // 有效年份范围：2000-2030
            if (!isNaN(year) && year >= 2000 && year <= 2030) {
              yearMapping[idx] = String(year);
              if (!extractedYears.includes(String(year))) {
                extractedYears.push(String(year));
              }
            }
          });
          
          // 如果没有提取到年份，使用默认年份
          if (extractedYears.length === 0) {
            extractedYears.push('2022', '2023', '2024', '2025');
          }
          
          // 确保年份按升序排列
          extractedYears.sort();
          newData.years = extractedYears;
          
          // 第四步：识别单位
          // 方法1：从数据行的单位列提取（通常是第3列，索引2）
          let extractedUnit = '';
          for (let i = headerRowIndex + 1; i < Math.min(headerRowIndex + 10, jsonData.length); i++) {
            const row = jsonData[i] as unknown[];
            if (!Array.isArray(row) || row.length < 3) continue;
            
            // 第3列通常是单位列
            const unitCell = String(row[2] || '').trim();
            if (unitCell.includes('亿元') || unitCell.includes('百万元') || unitCell.includes('万元') || unitCell.includes('元')) {
              if (unitCell.includes('亿元')) {
                extractedUnit = '亿元';
              } else if (unitCell.includes('百万元')) {
                extractedUnit = '百万元';
              } else if (unitCell.includes('万元')) {
                extractedUnit = '万元';
              } else if (unitCell.includes('元')) {
                extractedUnit = '元';
              }
              break;
            }
          }
          
          // 方法2：如果方法1失败，从所有单元格中查找
          if (!extractedUnit) {
            for (let i = headerRowIndex; i < Math.min(headerRowIndex + 20, jsonData.length); i++) {
              const row = jsonData[i] as unknown[];
              if (!Array.isArray(row)) continue;
              for (const cell of row) {
                const cellStr = String(cell || '').trim();
                if (cellStr.includes('亿元')) {
                  extractedUnit = '亿元';
                  break;
                } else if (cellStr.includes('百万元')) {
                  extractedUnit = '百万元';
                  break;
                } else if (cellStr.includes('万元')) {
                  extractedUnit = '万元';
                  break;
                } else if (cellStr.includes('元')) {
                  extractedUnit = '元';
                  break;
                }
              }
              if (extractedUnit) break;
            }
          }
          
          newData.unit = extractedUnit || '亿元'; // 默认使用亿元
          
          // 第五步：初始化年份数据对象
          const initYearData = (defaultValue: any) => {
            const result: { [key: string]: any } = {};
            extractedYears.forEach(year => {
              result[year] = defaultValue;
            });
            return result;
          };
          
          newData.totalAssets = initYearData(0);
          newData.totalLiabilities = initYearData(0);
          newData.currentAssets = initYearData(0);
          newData.currentLiabilities = initYearData(0);
          newData.monetaryFunds = initYearData(0);
          newData.shortTermBorrowings = initYearData(0);
          newData.operatingCashFlow = initYearData(0);
          newData.endingMonetaryFunds = initYearData(0);
          newData.revenue = initYearData(0);
          newData.netProfit = initYearData(0);
          
          // 第六步：处理数据行
          // 判断表头列数
          const headerColCount = headerRow.length;
          
          // 判断是否有风险类型列（第一列是否包含"风险类型"）
          const firstCell = String(headerRow[0] || '').trim();
          const hasRiskTypeColumn = firstCell.includes('风险类型');
          
          // 判断指标列位置（有风险类型列时在第2列，否则在第1列）
          const indicatorColIndex = hasRiskTypeColumn ? 1 : 0;
          
          // 年份列起始位置
          const yearColStartIndex = hasRiskTypeColumn ? 3 : 2; // 风险类型、指标、单位（年份） 或 指标、单位（年份）
          
          // 从表头行下一行开始处理数据
          for (let i = headerRowIndex + 1; i < jsonData.length; i++) {
            const row = jsonData[i] as unknown[];
            if (!Array.isArray(row) || row.length <= indicatorColIndex) continue;
            
            const indicator = String(row[indicatorColIndex] || '').trim();
            if (!indicator) continue; // 跳过空指标行
            
            // 动态提取各年份数据
            const yearData: { [year: string]: number } = initYearData(0);
            extractedYears.forEach((year) => {
              // 根据年份映射找到对应的列索引
              const colIndex = Object.keys(yearMapping).find(key => yearMapping[parseInt(key)] === year);
              if (colIndex !== undefined) {
                const idx = parseInt(colIndex);
                const cellValue = row[idx];
                // 检查是否为空值
                if (cellValue === undefined || cellValue === null || cellValue === '' || String(cellValue).trim() === '' || String(cellValue).trim() === '-') {
                  yearData[year] = 0; // 用0表示空值
                } else {
                  yearData[year] = parseFloat(String(cellValue)) || 0;
                }
              }
            });
            
            // 根据指标名称匹配数据
            if (indicator.includes('总资产') && !indicator.includes('负债')) {
              newData.totalAssets = yearData;
            } else if (indicator.includes('总负债')) {
              newData.totalLiabilities = yearData;
            } else if (indicator.includes('流动资产')) {
              newData.currentAssets = yearData;
            } else if (indicator.includes('流动负债')) {
              newData.currentLiabilities = yearData;
            } else if (indicator.includes('货币资金') && !indicator.includes('期末')) {
              newData.monetaryFunds = yearData;
            } else if (indicator.includes('短期借款')) {
              newData.shortTermBorrowings = yearData;
            } else if (indicator.includes('经营性现金流') || indicator.includes('经营性现金流净额')) {
              newData.operatingCashFlow = yearData;
            } else if (indicator.includes('期末货币资金')) {
              newData.endingMonetaryFunds = yearData;
            } else if (indicator.includes('营业收入')) {
              newData.revenue = yearData;
            } else if (indicator.includes('净利润')) {
              newData.netProfit = yearData;
            }
          }
          
          setFinancialData(newData);
          setIsProcessing(false);
          setProcessStatus('');
          showToast('Excel数据导入成功！提取到年份：' + extractedYears.join(', '));
        } catch (error) {
          console.error('解析Excel失败:', error);
          setIsProcessing(false);
          setProcessStatus('');
          showToast('解析Excel失败：' + (error as Error).message, 'error');
        }
    };
    reader.readAsArrayBuffer(file);

    event.target.value = '';
  }, []);

  // 计算净资产
  const calculateNetAssets = (year: string): number => {
    return (financialData.totalAssets[year] || 0) - (financialData.totalLiabilities[year] || 0);
  };

  // 计算流动比率
  const calculateCurrentRatio = (year: string): number => {
    const currentLiab = financialData.currentLiabilities[year] || 0;
    if (currentLiab === 0) return 0;
    return (financialData.currentAssets[year] || 0) / currentLiab;
  };

  // 计算短期偿债能力指标
  const calculateShortTermSolvency = (year: string): number => {
    return (financialData.monetaryFunds[year] || 0) - (financialData.shortTermBorrowings[year] || 0);
  };

  // 计算现金消耗时间（月）
  // 公式：期末货币资金 / 年现金流 * 12
  // 结果为负：表示现金消耗时间（能维持的月数）
  // 结果为正：表示现金增长时间
  const calculateCashBurnMonths = (year: string): number => {
    const cashFlow = financialData.operatingCashFlow[year] || 0;
    const endingCash = financialData.endingMonetaryFunds[year] || 0;
    
    // 如果现金流为0，无法计算
    if (cashFlow === 0) return 0;
    
    // 现金消耗时间 = 期末货币资金 / 年现金流 * 12
    // 负数表示消耗（能维持的月数），正数表示增长
    return (endingCash / cashFlow) * 12;
  };

  // 计算营业收入同比增速
  const calculateRevenueGrowth = (year: string): number => {
    const yearsNum = years.map(y => parseInt(y));
    const yearIndex = yearsNum.indexOf(parseInt(year));
    if (yearIndex <= 0) return 0;
    const prevYear = years[yearIndex - 1];
    const prevRevenue = financialData.revenue[prevYear] || 0;
    if (prevRevenue === 0) return 0;
    return ((financialData.revenue[year] || 0) - prevRevenue) / Math.abs(prevRevenue);
  };

  // 计算净利润同比增速
  // 公式：(今年净利润 - 去年净利润) / 去年净利润 * 100%
  const calculateNetProfitGrowth = (year: string): number => {
    const yearsNum = years.map(y => parseInt(y));
    const yearIndex = yearsNum.indexOf(parseInt(year));
    if (yearIndex <= 0) return 0;
    const prevYear = years[yearIndex - 1];
    const prevProfit = financialData.netProfit[prevYear] || 0;
    const currentProfit = financialData.netProfit[year] || 0;
    
    // 如果去年净利润为0，无法计算增速
    if (prevProfit === 0) return 0;
    
    // 净利润同比增速 = (今年净利润 - 去年净利润) / 去年净利润
    return (currentProfit - prevProfit) / prevProfit;
  };

  // 按指标评估风险（7个指标）
  const assessIndicatorRisks = (): IndicatorRiskAssessment => {
    const latestYear = financialData.years.length > 0 ? financialData.years[financialData.years.length - 1] : '2025';
    const prevYear = financialData.years.length > 1 ? financialData.years[financialData.years.length - 2] : '2024';
    
    // 指标1：净资产（清算风险）
    const netAssets = calculateNetAssets(latestYear);
    const netAssetsRisk: RiskLevel = netAssets <= 0 ? 'high' : 'low';

    // 指标2：流动比率（偿债风险）
    const currentRatio = calculateCurrentRatio(latestYear);
    let currentRatioRisk: RiskLevel = 'low';
    if (currentRatio < 1) {
      currentRatioRisk = 'high';
    } else if (currentRatio < 1.5) {
      currentRatioRisk = 'medium';
    }

    // 指标3：短期偿债能力（偿债风险）
    const shortTermSolvency = calculateShortTermSolvency(latestYear);
    const shortTermSolvencyRisk: RiskLevel = shortTermSolvency < 0 ? 'high' : 'low';

    // 指标4：经营性现金流趋势（造血能力风险）
    const latestCashFlow = financialData.operatingCashFlow[latestYear] || 0;
    const prevCashFlow = financialData.operatingCashFlow[prevYear] || 0;
    let cashFlowTrendRisk: RiskLevel = 'low';
    if (latestCashFlow < 0 && prevCashFlow < 0) {
      cashFlowTrendRisk = 'high';
    } else if (latestCashFlow < 0) {
      cashFlowTrendRisk = 'medium';
    }

    // 指标5：现金消耗时间（持续经营风险）
    const cashBurnMonths = calculateCashBurnMonths(latestYear);
    let cashBurnMonthsRisk: RiskLevel = 'low';
    if (cashBurnMonths < 0 && Math.abs(cashBurnMonths) < 6) {
      cashBurnMonthsRisk = 'high';
    } else if (cashBurnMonths < 0) {
      cashBurnMonthsRisk = 'medium';
    }

    // 指标6：营业收入同比（经营业绩风险）
    // 标准：上一个年度营业收入同比比率 < -30%
    const revenueGrowth = calculateRevenueGrowth(prevYear);
    const revenueGrowthRisk: RiskLevel = revenueGrowth < -0.3 ? 'high' : 'low';

    // 指标7：净利润同比（经营业绩风险）
    // 标准：上一个年度净利润 < 0，且同比亏损巨大
    const prevNetProfit = financialData.netProfit[prevYear] || 0;
    const profitGrowth = calculateNetProfitGrowth(prevYear);
    let profitGrowthRisk: RiskLevel = 'low';
    if (prevNetProfit < 0 && profitGrowth < -0.5) {
      profitGrowthRisk = 'high';
    }

    return { 
      netAssets: netAssetsRisk, 
      currentRatio: currentRatioRisk, 
      shortTermSolvency: shortTermSolvencyRisk, 
      cashFlowTrend: cashFlowTrendRisk, 
      cashBurnMonths: cashBurnMonthsRisk, 
      revenueGrowth: revenueGrowthRisk, 
      profitGrowth: profitGrowthRisk 
    };
  };

  // 计算整体风险等级
  const calculateOverallRiskLevel = (): OverallRiskLevel => {
    const indicatorRisks = assessIndicatorRisks();
    const triggeredCount = Object.values(indicatorRisks).filter(r => r === 'high' || r === 'medium').length;
    
    if (triggeredCount === 0) {
      return 'none';
    } else if (triggeredCount === 1) {
      return 'low';
    } else if (triggeredCount === 2) {
      return 'medium';
    } else {
      return 'high';
    }
  };

  const indicatorRiskAssessment = assessIndicatorRisks();
  const overallRiskLevel = calculateOverallRiskLevel();

  // 生成财务总结
  const generateSummary = (): string[] => {
    const summaries: string[] = [];
    const latestYear = '2025';
    const prevYear = '2024';

    const netAssets = calculateNetAssets(latestYear);
    if (netAssets <= 0) {
      summaries.push(`⚠️ 清算风险预警：公司${latestYear}年净资产为${formatNumber(netAssets)}元，处于资不抵债状态，存在严重的清算风险。`);
    } else {
      summaries.push(`✅ 资产状况：公司${latestYear}年净资产为${formatNumber(netAssets)}元，资产状况良好。`);
    }

    const currentRatio = calculateCurrentRatio(latestYear);
    const shortTermSolvency = calculateShortTermSolvency(latestYear);
    if (currentRatio < 1) {
      summaries.push(`⚡ 偿债能力提示：公司流动比率为${currentRatio.toFixed(2)}，建议关注短期偿债能力。`);
    } else if (currentRatio < 1.5) {
      summaries.push(`⚡ 偿债能力提示：公司流动比率为${currentRatio.toFixed(2)}，短期偿债能力偏弱。`);
    } else {
      summaries.push(`✅ 偿债能力：公司流动比率为${currentRatio.toFixed(2)}，短期偿债能力良好。`);
    }

    if (shortTermSolvency < 0) {
      summaries.push(`⚡ 资金状况提示：货币资金(${formatNumber(financialData.monetaryFunds[latestYear] || 0)}元)低于短期借款(${formatNumber(financialData.shortTermBorrowings[latestYear] || 0)}元)。`);
    }

    const latestCashFlow = financialData.operatingCashFlow[latestYear] || 0;
    const prevCashFlow = financialData.operatingCashFlow[prevYear] || 0;
    if (latestCashFlow < 0 && prevCashFlow < 0) {
      summaries.push(`⚡ 现金流提示：公司连续两年经营性现金流净额为负（${prevYear}年：${formatNumber(prevCashFlow)}元，${latestYear}年：${formatNumber(latestCashFlow)}元）。`);
    } else if (latestCashFlow < 0) {
      summaries.push(`⚡ 现金流提示：${latestYear}年经营性现金流净额为${formatNumber(latestCashFlow)}元，建议关注后续趋势。`);
    } else {
      summaries.push(`✅ 现金流状况：${latestYear}年经营性现金流净额为${formatNumber(latestCashFlow)}元，经营状况正常。`);
    }

    const revenueGrowth = calculateRevenueGrowth(prevYear);
    const netProfit = financialData.netProfit[prevYear] || 0;
    if (revenueGrowth < -0.3) {
      summaries.push(`⚡ 营收提示：${prevYear}年营业收入同比下降${Math.abs(revenueGrowth * 100).toFixed(1)}%，建议关注市场环境变化。`);
    } else if (revenueGrowth < 0) {
      summaries.push(`⚡ 营收提示：${prevYear}年营业收入同比下降${Math.abs(revenueGrowth * 100).toFixed(1)}%，需持续关注。`);
    } else {
      summaries.push(`✅ 营收增长：${prevYear}年营业收入同比增长${(revenueGrowth * 100).toFixed(1)}%，经营态势良好。`);
    }

    if (netProfit < 0) {
      summaries.push(`⚡ 盈利提示：${prevYear}年净利润为${formatNumber(netProfit)}元，建议关注盈利改善情况。`);
    }

    return summaries;
  };

  // 生成综合分析结论
  // 从采购角度生成综合分析结论
  const generateConclusion = (): string => {
    const latestYear = financialData.years.length > 0 ? financialData.years[financialData.years.length - 1] : '2025';
    const prevYear = financialData.years.length > 1 ? financialData.years[financialData.years.length - 2] : '2024';
    const prev2Year = financialData.years.length > 2 ? financialData.years[financialData.years.length - 3] : '2023';
    
    // 计算各年度关键指标
    const years3 = financialData.years.length >= 3 ? financialData.years.slice(-3) : financialData.years;
    const netAssetsData = years3.map(y => calculateNetAssets(y));
    const currentRatioData = years3.map(y => calculateCurrentRatio(y));
    const cashFlowData = years3.map(y => financialData.operatingCashFlow[y] || 0);
    const netProfitData = years3.map(y => financialData.netProfit[y] || 0);
    const revenueData = years3.map(y => financialData.revenue[y] || 0);
    const totalAssetsData = years3.map(y => financialData.totalAssets[y] || 0);
    const totalLiabilitiesData = years3.map(y => financialData.totalLiabilities[y] || 0);
    const currentAssetsData = years3.map(y => financialData.currentAssets[y] || 0);
    const currentLiabilitiesData = years3.map(y => financialData.currentLiabilities[y] || 0);
    const monetaryFundsData = years3.map(y => financialData.monetaryFunds[y] || 0);
    const shortTermBorrowingsData = years3.map(y => financialData.shortTermBorrowings[y] || 0);
    const endingMonetaryFundsData = years3.map(y => financialData.endingMonetaryFunds[y] || 0);
    
    // 分析趋势函数
    const analyzeTrend = (data: number[]): { trend: string } => {
      if (data.length < 2) {
        return { trend: '数据不足' };
      }
      
      const [yPrev2, yPrev, yLatest] = data.length >= 3 ? data : [data[0], data[0], data[1]];
      
      // 判断整体趋势
      if (yLatest > yPrev && yPrev > yPrev2) {
        return { trend: '呈现上升态势' };
      } else if (yLatest < yPrev && yPrev < yPrev2) {
        return { trend: '呈现下降态势' };
      } else if (yLatest > yPrev) {
        return { trend: '呈现回升态势' };
      } else if (yLatest < yPrev) {
        return { trend: '呈现下降态势' };
      } else {
        return { trend: '保持稳定' };
      }
    };
    
    // 分析各指标趋势
    const netAssetsTrend = analyzeTrend(netAssetsData);
    const currentRatioTrend = analyzeTrend(currentRatioData);
    const cashFlowTrend = analyzeTrend(cashFlowData);
    const netProfitTrend = analyzeTrend(netProfitData);
    const revenueTrend = analyzeTrend(revenueData);
    const liabilityTrend = analyzeTrend(totalLiabilitiesData);
    
    // 计算触发风险和未触发风险的数量
    const triggeredCount = Object.values(indicatorRiskAssessment).filter(r => r === 'high' || r === 'medium').length;
    const untriggeredCount = Object.values(indicatorRiskAssessment).filter(r => r === 'low').length;
    const highRiskCount = Object.values(indicatorRiskAssessment).filter(r => r === 'high').length;
    
    // 生成采购建议
    const generateProcurementAdvice = (): string => {
      if (triggeredCount >= 3) {
        return `基于财务数据分析，建议采购团队关注以下方面：①建议评估备选供应商资源，确保供应渠道多元化；②对于正在执行的订单，可考虑加强生产进度跟踪；③建议审慎评估预付款比例，平衡资金风险与合作关系；④可根据订单重要性，适当分散采购渠道。`;
      } else if (triggeredCount >= 1) {
        return `基于财务数据分析，建议采购团队关注以下方面：①建议保持适度的订单规模，平衡供应集中度与成本效率；②可在合同中约定关键条款，明确双方权责；③建议定期跟进供应商经营状况，及时获取最新财务信息；④可提前储备替代供应渠道，以备不时之需。`;
      } else {
        return `基于财务数据分析，该供应商财务状况较为稳健：①具备建立长期合作关系的财务基础；②可在保障供应安全的前提下，评估采购规模优化空间；③建议建立定期复核机制，持续跟踪财务健康状况；④可在合作过程中探讨更优的合作模式。`;
      }
    };
    
    // 生成风险总结
    const generateRiskSummary = (): string => {
      const risks: string[] = [];
      if (indicatorRiskAssessment.netAssets === 'high' || indicatorRiskAssessment.netAssets === 'medium') {
        risks.push(indicatorRiskAssessment.netAssets === 'high' ? '净资产风险（净资产为负）' : '净资产风险');
      }
      if (indicatorRiskAssessment.currentRatio === 'high' || indicatorRiskAssessment.currentRatio === 'medium') {
        risks.push(indicatorRiskAssessment.currentRatio === 'high' ? '流动比率风险（比率过低）' : '流动比率风险');
      }
      if (indicatorRiskAssessment.shortTermSolvency === 'high' || indicatorRiskAssessment.shortTermSolvency === 'medium') {
        risks.push(indicatorRiskAssessment.shortTermSolvency === 'high' ? '短期偿债能力风险（资金不足）' : '短期偿债能力风险');
      }
      if (indicatorRiskAssessment.cashFlowTrend === 'high' || indicatorRiskAssessment.cashFlowTrend === 'medium') {
        risks.push(indicatorRiskAssessment.cashFlowTrend === 'high' ? '现金流风险（连续两年为负）' : '现金流风险');
      }
      if (indicatorRiskAssessment.cashBurnMonths === 'high' || indicatorRiskAssessment.cashBurnMonths === 'medium') {
        risks.push(indicatorRiskAssessment.cashBurnMonths === 'high' ? '现金消耗风险（消耗过快）' : '现金消耗风险');
      }
      if (indicatorRiskAssessment.revenueGrowth === 'high' || indicatorRiskAssessment.revenueGrowth === 'medium') {
        risks.push(indicatorRiskAssessment.revenueGrowth === 'high' ? '营业收入风险（大幅下滑）' : '营业收入风险');
      }
      if (indicatorRiskAssessment.profitGrowth === 'high' || indicatorRiskAssessment.profitGrowth === 'medium') {
        risks.push(indicatorRiskAssessment.profitGrowth === 'high' ? '净利润风险（大幅亏损）' : '净利润风险');
      }
      return risks.length > 0 ? risks.join('、') : '无风险提示';
    };
    
    // 生成供应商风险提示
    const generateRiskAlerts = (): string => {
      if (triggeredCount >= 3 || highRiskCount >= 2) {
        return '多项财务指标显示风险信号，建议采购团队综合评估合作风险与收益，审慎决策';
      } else if (triggeredCount >= 1) {
        return '部分财务指标需关注，建议在合作过程中加强风险管控措施';
      } else {
        return '财务指标整体健康，具备良好的合作基础';
      }
    };
    
    // 整体风险等级
    const getOverallRiskLevel = (): string => {
      if (overallRiskLevel === 'none') {
        return '无风险（A级）';
      } else if (overallRiskLevel === 'low') {
        return '低风险（B级）';
      } else if (overallRiskLevel === 'medium') {
        return '中风险（C级）';
      } else {
        return '高风险（D级）';
      }
    };
    
    let conclusion = `【供应商财务风险评估报告】
${financialData.companyName ? `公司名称：${financialData.companyName}\n\n` : ''}一、整体财务状况：${getOverallRiskLevel()}

该供应商在7个风险指标中，${triggeredCount}项存在风险提示，${untriggeredCount}项财务指标正常。风险提示项：${generateRiskSummary()}。

二、风险指标详细评估`;

    // 只分析触发风险的指标
    const unit = financialData.unit || '元';
    
    // 1. 净资产风险（清算风险）
    if (indicatorRiskAssessment.netAssets === 'high' || indicatorRiskAssessment.netAssets === 'medium') {
      conclusion += `\n\n【1. 净资产风险】风险等级：${indicatorRiskAssessment.netAssets === 'high' ? '高风险' : '中风险'}
近三年净资产数据：
${years3[0]}年：${formatNumber(netAssetsData[0])}${unit}
${years3[1]}年：${formatNumber(netAssetsData[1])}${unit}
${years3[2]}年：${formatNumber(netAssetsData[2])}${unit}
风险触发原因：`;
      if (netAssetsData[2] <= 0) {
        conclusion += `最新年度净资产为${formatNumber(netAssetsData[2])}${unit}，处于资不抵债状态，总资产不足以覆盖总负债，存在严重的清算风险。这意味着公司已经丧失了基本的资本基础，若无法及时改善，可能面临破产清算的风险。`;
      } else if (netAssetsData[2] > 0 && netAssetsData[2] < financialData.totalAssets[latestYear] * 0.1) {
        conclusion += `最新年度净资产为${formatNumber(netAssetsData[2])}${unit}，仅占总资产的${((netAssetsData[2] / financialData.totalAssets[latestYear]) * 100).toFixed(1)}%，资本结构较为脆弱，抗风险能力偏弱。`;
      }
      conclusion += ` 近三年净资产${netAssetsTrend.trend}。`;
    }

    // 2. 流动比率风险（偿债风险）
    if (indicatorRiskAssessment.currentRatio === 'high' || indicatorRiskAssessment.currentRatio === 'medium') {
      conclusion += `\n\n【2. 流动比率风险】风险等级：${indicatorRiskAssessment.currentRatio === 'high' ? '高风险' : '中风险'}
近三年流动比率数据：
${years3[0]}年：${currentRatioData[0].toFixed(2)}
${years3[1]}年：${currentRatioData[1].toFixed(2)}
${years3[2]}年：${currentRatioData[2].toFixed(2)}
风险触发原因：`;
      if (currentRatioData[2] < 1) {
        conclusion += `最新年度流动比率为${currentRatioData[2].toFixed(2)}，低于安全线1.0，说明流动资产不足以覆盖流动负债。具体来看，流动资产为${formatNumber(currentAssetsData[2])}${unit}，而流动负债为${formatNumber(currentLiabilitiesData[2])}${unit}，资金缺口为${formatNumber(currentAssetsData[2] - currentLiabilitiesData[2])}${unit}。这表明公司在短期内可能面临偿债压力，存在资金链断裂的风险。`;
      } else if (currentRatioData[2] >= 1 && currentRatioData[2] < 1.5) {
        conclusion += `最新年度流动比率为${currentRatioData[2].toFixed(2)}，处于1.0至1.5之间，虽然超过安全线1.0，但低于健康线1.5。流动资产为${formatNumber(currentAssetsData[2])}${unit}，流动负债为${formatNumber(currentLiabilitiesData[2])}${unit}，流动资产对流动负债的覆盖程度有限，短期偿债能力偏弱，需关注其资金周转情况。`;
      }
      conclusion += ` 近三年流动比率${currentRatioTrend.trend}。`;
    }

    // 3. 短期偿债能力风险（偿债风险）
    if (indicatorRiskAssessment.shortTermSolvency === 'high' || indicatorRiskAssessment.shortTermSolvency === 'medium') {
      conclusion += `\n\n【3. 短期偿债能力风险】风险等级：${indicatorRiskAssessment.shortTermSolvency === 'high' ? '高风险' : '中风险'}
近三年货币资金与短期借款对比：
${years3[0]}年：货币资金${formatNumber(monetaryFundsData[0])}${unit}，短期借款${formatNumber(shortTermBorrowingsData[0])}${unit}，差额${formatNumber(monetaryFundsData[0] - shortTermBorrowingsData[0])}${unit}
${years3[1]}年：货币资金${formatNumber(monetaryFundsData[1])}${unit}，短期借款${formatNumber(shortTermBorrowingsData[1])}${unit}，差额${formatNumber(monetaryFundsData[1] - shortTermBorrowingsData[1])}${unit}
${years3[2]}年：货币资金${formatNumber(monetaryFundsData[2])}${unit}，短期借款${formatNumber(shortTermBorrowingsData[2])}${unit}，差额${formatNumber(monetaryFundsData[2] - shortTermBorrowingsData[2])}${unit}
风险触发原因：最新年度货币资金为${formatNumber(monetaryFundsData[2])}${unit}，短期借款为${formatNumber(shortTermBorrowingsData[2])}${unit}，资金缺口为${formatNumber(monetaryFundsData[2] - shortTermBorrowingsData[2])}${unit}。这意味着公司手头的现金不足以偿还短期债务，需要通过其他途径（如借款、出售资产等）来填补缺口，短期偿债压力较大。`;
    }

    // 4. 经营性现金流趋势风险（造血能力风险）
    if (indicatorRiskAssessment.cashFlowTrend === 'high' || indicatorRiskAssessment.cashFlowTrend === 'medium') {
      conclusion += `\n\n【4. 经营性现金流趋势风险】风险等级：${indicatorRiskAssessment.cashFlowTrend === 'high' ? '高风险' : '中风险'}
近三年经营性现金流数据：
${years3[0]}年：${formatNumber(cashFlowData[0])}${unit}
${years3[1]}年：${formatNumber(cashFlowData[1])}${unit}
${years3[2]}年：${formatNumber(cashFlowData[2])}${unit}
风险触发原因：`;
      if (cashFlowData[2] < 0 && cashFlowData[1] < 0) {
        conclusion += `公司连续两年经营性现金流为负，最新年度为${formatNumber(cashFlowData[2])}${unit}，上一年度为${formatNumber(cashFlowData[1])}${unit}。这表明公司主营业务造血能力严重不足，经营活动不仅没有产生现金流，反而持续消耗现金。连续两年的负现金流意味着公司可能需要依赖外部融资或其他非经营性活动来维持运营，存在较大的流动性风险。`;
      } else if (cashFlowData[2] < 0) {
        conclusion += `最新年度经营性现金流为负值${formatNumber(cashFlowData[2])}${unit}，说明公司主营业务造血能力存在缺口，经营活动消耗现金。需要持续关注后续趋势，看是否能够恢复正向现金流。`;
      }
      conclusion += ` 近三年经营性现金流${cashFlowTrend.trend}。`;
    }

    // 5. 现金消耗时间风险（持续经营风险）
    if (indicatorRiskAssessment.cashBurnMonths === 'high' || indicatorRiskAssessment.cashBurnMonths === 'medium') {
      const cashBurnMonths = calculateCashBurnMonths(latestYear);
      conclusion += `\n\n【5. 现金消耗时间风险】风险等级：${indicatorRiskAssessment.cashBurnMonths === 'high' ? '高风险' : '中风险'}
最新年度现金流数据：
期末货币资金：${formatNumber(endingMonetaryFundsData[2])}${unit}
经营性现金流：${formatNumber(cashFlowData[2])}${unit}
现金消耗时间：${formatCashBurnMonths(cashBurnMonths)}
风险触发原因：现金消耗时间为负值，说明公司现金正在消耗。按当前消耗速度计算，可维持约${Math.abs(cashBurnMonths).toFixed(1)}个月。这表明公司在当前的经营状况下，现金储备不足以支撑长期运营，如果经营状况无法改善，可能面临资金枯竭的风险，影响持续经营能力。`;
    }

    // 6. 营业收入同比风险（经营业绩风险）
    if (indicatorRiskAssessment.revenueGrowth === 'high' || indicatorRiskAssessment.revenueGrowth === 'medium') {
      const revenueGrowth2024 = calculateRevenueGrowth(prevYear);
      const revenueGrowth2025 = calculateRevenueGrowth(latestYear);
      conclusion += `\n\n【6. 营业收入同比风险】风险等级：${indicatorRiskAssessment.revenueGrowth === 'high' ? '高风险' : '中风险'}
近三年营业收入数据：
${years3[0]}年：${formatNumber(revenueData[0])}${unit}
${years3[1]}年：${formatNumber(revenueData[1])}${unit}，同比增长${(revenueGrowth2024 * 100).toFixed(1)}%
${years3[2]}年：${formatNumber(revenueData[2])}${unit}，同比增长${(revenueGrowth2025 * 100).toFixed(1)}%
风险触发原因：`;
      if (revenueGrowth2025 < -0.3) {
        conclusion += `最新年度营业收入同比下降${Math.abs(revenueGrowth2025 * 100).toFixed(1)}%，从上一年度的${formatNumber(revenueData[1])}${unit}下降至${formatNumber(revenueData[2])}${unit}，降幅较大。这表明公司业务规模呈现明显收缩态势，可能受到市场竞争加剧、产品需求下降、行业周期性调整等因素影响，市场份额可能正在流失。`;
      } else if (revenueGrowth2025 < 0) {
        conclusion += `最新年度营业收入同比下降${Math.abs(revenueGrowth2025 * 100).toFixed(1)}%，从上一年度的${formatNumber(revenueData[1])}${unit}下降至${formatNumber(revenueData[2])}${unit}，业务规模呈现下降态势，需关注市场环境变化。`;
      }
      conclusion += ` 近三年营业收入${revenueTrend.trend}。`;
    }

    // 7. 净利润同比风险（经营业绩风险）
    if (indicatorRiskAssessment.profitGrowth === 'high' || indicatorRiskAssessment.profitGrowth === 'medium') {
      const profitGrowth2024 = calculateNetProfitGrowth(prevYear);
      const profitGrowth2025 = calculateNetProfitGrowth(latestYear);
      conclusion += `\n\n【7. 净利润同比风险】风险等级：${indicatorRiskAssessment.profitGrowth === 'high' ? '高风险' : '中风险'}
近三年净利润数据：
${years3[0]}年：${formatNumber(netProfitData[0])}${unit}
${years3[1]}年：${formatNumber(netProfitData[1])}${unit}，同比增长${(profitGrowth2024 * 100).toFixed(1)}%
${years3[2]}年：${formatNumber(netProfitData[2])}${unit}，同比增长${(profitGrowth2025 * 100).toFixed(1)}%
风险触发原因：`;
      if (netProfitData[1] < 0 && profitGrowth2025 < -0.5) {
        conclusion += `公司上一年度净利润为负值${formatNumber(netProfitData[1])}${unit}，且最新年度净利润同比下降${Math.abs(profitGrowth2025 * 100).toFixed(1)}%，亏损幅度进一步扩大至${formatNumber(netProfitData[2])}${unit}。这表明公司不仅持续亏损，而且亏损态势正在加剧，盈利能力严重不足，经营质量需要重点关注。`;
      } else if (netProfitData[2] < 0) {
        conclusion += `最新年度净利润为负值${formatNumber(netProfitData[2])}${unit}，公司处于亏损状态，盈利能力需要关注，建议持续跟踪经营改善情况。`;
      }
      conclusion += ` 近三年净利润${netProfitTrend.trend}。`;
    }

    // 如果没有触发风险，显示一句话
    if (triggeredCount === 0) {
      conclusion += `\n\n经评估，该供应商所有财务指标均在正常范围内，未发现明显的风险信号。`;
    }

    conclusion += `\n\n三、采购决策参考建议

${generateProcurementAdvice()}`;
    
    return conclusion;
  };

  // 格式化数字
  const formatNumber = (num: number): string => {
    if (num === 0) return '0';
    
    const unit = financialData.unit || '元';
    
    // 根据数据单位格式化数字
    if (unit.includes('亿')) {
      return num.toFixed(2);
    } else if (unit.includes('百万元')) {
      return num.toFixed(2);
    } else if (unit.includes('万')) {
      return num.toFixed(2);
    } else if (unit.includes('元')) {
      // 如果单位是元，显示千分位
      return num.toLocaleString('zh-CN', { maximumFractionDigits: 2 });
    }
    
    return num.toFixed(2);
  };

  // 格式化数字为千分位（用于输入框显示，不保留小数）
  const formatNumberWithComma = (num: number): string => {
    if (num === 0) return '';
    return Math.round(num).toLocaleString('zh-CN');
  };

  // 解析带千分位的数字
  const parseFormattedNumber = (value: string): number => {
    const cleaned = value.replace(/,/g, '');
    return parseFloat(cleaned) || 0;
  };

  // 格式化现金消耗月数
  const formatCashBurnMonths = (months: number): string => {
    if (months === 0) return '0';
    const absMonths = Math.abs(months);
    if (absMonths < 1) {
      const days = (absMonths * 30).toFixed(0);
      return months < 0 ? `-${days}天` : `${days}天`;
    }
    const formatted = absMonths.toFixed(1);
    return months < 0 ? `-${formatted}个月` : `${formatted}个月`;
  };

  // 渲染风险指示器 - 只显示圆圈，不带文字
  const renderRiskIndicator = (level: RiskLevel, size: 'sm' | 'lg' = 'sm') => {
    const sizeClass = size === 'lg' ? 'w-5 h-5' : 'w-4 h-4';
    const isTriggered = level === 'high' || level === 'medium';
    
    if (isTriggered) {
      return <div className={`${sizeClass} rounded-full bg-red-500 shadow-lg shadow-red-500/50 animate-pulse mx-auto`} title="触发风险"></div>;
    } else {
      return <div className={`${sizeClass} rounded-full bg-green-500 shadow-lg shadow-green-500/50 mx-auto`} title="未触发风险"></div>;
    }
  };

  // 检查数据是否为空
  const hasData = Object.values(financialData).some(field => 
    Object.values(field).some(val => val !== 0)
  );

  // 导出PDF文档
  const exportPDF = async () => {
    try {
      showToast('正在生成PDF，请稍候...');
      
      // 创建PDF
      const pdf = new jsPDF({
        orientation: 'portrait',
        unit: 'mm',
        format: 'a4'
      });

      const pageWidth = 210;
      const pageHeight = 297;
      const margin = 15;
      const contentWidth = pageWidth - margin * 2;
      let y = margin;

      // 格式化数字
      const formatNum = (num: number): string => {
        if (num === 0) return '0';
        if (Math.abs(num) >= 100000000) return (num / 100000000).toFixed(2) + '亿';
        if (Math.abs(num) >= 10000) return (num / 10000).toFixed(2) + '万';
        return num.toFixed(2);
      };

      const getRiskLevelText = (level: RiskLevel) => {
        // high 和 medium 都视为"触发风险"，low 视为"未触发风险"
        if (level === 'high' || level === 'medium') return '触发风险';
        return '未触发风险';
      };

      const getRiskLevelColor = (level: RiskLevel) => {
        // 触发风险为红色，未触发风险为绿色
        if (level === 'high' || level === 'medium') return [220, 38, 38];
        return [22, 163, 74];
      };

      // 检查分页
      const checkPage = (needHeight: number) => {
        if (y + needHeight > pageHeight - margin) {
          pdf.addPage();
          y = margin;
        }
      };

      // 绘制标题
      const drawTitle = (text: string, fontSize: number = 14) => {
        pdf.setFontSize(fontSize);
        pdf.setFont('helvetica', 'bold');
        pdf.setTextColor(30, 64, 175);
        const textWidth = pdf.getTextWidth(text);
        pdf.text(text, (pageWidth - textWidth) / 2, y);
        y += fontSize * 0.5 + 5;
        pdf.setFont('helvetica', 'normal');
        pdf.setTextColor(0, 0, 0);
      };

      // 绘制章节标题
      const drawSectionTitle = (text: string) => {
        checkPage(15);
        pdf.setFontSize(14);
        pdf.setFont('helvetica', 'bold');
        pdf.setTextColor(30, 64, 175);
        pdf.text(text, margin, y);
        y += 2;
        pdf.setDrawColor(59, 130, 246);
        pdf.setLineWidth(0.5);
        pdf.line(margin, y, pageWidth - margin, y);
        y += 8;
        pdf.setFont('helvetica', 'normal');
        pdf.setTextColor(0, 0, 0);
      };

      // 绘制小标题
      const drawSubTitle = (text: string) => {
        checkPage(10);
        pdf.setFontSize(11);
        pdf.setFont('helvetica', 'bold');
        pdf.setTextColor(51, 65, 85);
        pdf.text(text, margin, y);
        y += 6;
        pdf.setFont('helvetica', 'normal');
        pdf.setTextColor(0, 0, 0);
      };

      // 绘制表格
      const drawTable = (headers: string[], rows: string[][]) => {
        const colWidth = contentWidth / headers.length;
        const rowHeight = 8;
        const cellPadding = 2;

        checkPage(rowHeight * (rows.length + 2));

        // 表头
        pdf.setFillColor(241, 245, 249);
        pdf.setDrawColor(203, 213, 225);
        pdf.rect(margin, y, contentWidth, rowHeight, 'FD');
        pdf.setFontSize(9);
        pdf.setFont('helvetica', 'bold');
        headers.forEach((header, i) => {
          const textWidth = pdf.getTextWidth(header);
          pdf.text(header, margin + colWidth * i + (colWidth - textWidth) / 2, y + rowHeight / 2 + 1);
        });
        y += rowHeight;

        // 数据行
        pdf.setFont('helvetica', 'normal');
        rows.forEach((row, rowIndex) => {
          if (rowIndex % 2 === 1) {
            pdf.setFillColor(248, 250, 252);
            pdf.rect(margin, y, contentWidth, rowHeight, 'F');
          }
          pdf.setDrawColor(203, 213, 225);
          pdf.rect(margin, y, contentWidth, rowHeight, 'D');
          
          row.forEach((cell, i) => {
            const textWidth = pdf.getTextWidth(cell);
            pdf.text(cell, margin + colWidth * i + (colWidth - textWidth) / 2, y + rowHeight / 2 + 1);
          });
          y += rowHeight;
        });
        y += 5;
      };

      // 绘制文本
      const drawText = (text: string, fontSize: number = 10) => {
        pdf.setFontSize(fontSize);
        const lines = pdf.splitTextToSize(text, contentWidth);
        checkPage(lines.length * 5 + 5);
        lines.forEach((line: string) => {
          pdf.text(line, margin, y);
          y += 5;
        });
        y += 3;
      };

      // 绘制列表项
      const drawListItem = (text: string, isPositive: boolean = true) => {
        pdf.setFontSize(9);
        const prefix = isPositive ? '[+] ' : '[-] ';
        const color = isPositive ? [22, 163, 74] : [220, 38, 38];
        pdf.setTextColor(color[0], color[1], color[2]);
        
        const lines = pdf.splitTextToSize(prefix + text, contentWidth - 5);
        checkPage(lines.length * 5 + 3);
        lines.forEach((line: string) => {
          pdf.text(line, margin + 3, y);
          y += 5;
        });
        pdf.setTextColor(0, 0, 0);
      };

      // ===== 开始生成PDF内容 =====
      
      // 报告标题
      drawTitle('公司财务风险评估报告', 18);
      pdf.setFontSize(10);
      pdf.setTextColor(100, 116, 139);
      const dateText = `报告生成时间：${new Date().toLocaleDateString('zh-CN', { year: 'numeric', month: 'long', day: 'numeric' })}`;
      const dateWidth = pdf.getTextWidth(dateText);
      pdf.text(dateText, (pageWidth - dateWidth) / 2, y);
      y += 15;
      pdf.setTextColor(0, 0, 0);

      // 一、数据输入
      drawSectionTitle('一、数据输入');
      
      drawSubTitle('清算风险数据');
      drawTable(
        ['指标', '2022年', '2023年', '2024年', '2025年'],
        [
          ['总资产', ...years.map(y => formatNum(financialData.totalAssets[y] || 0))],
          ['总负债', ...years.map(y => formatNum(financialData.totalLiabilities[y] || 0))]
        ]
      );

      drawSubTitle('偿债风险数据');
      drawTable(
        ['指标', '2022年', '2023年', '2024年', '2025年'],
        [
          ['流动资产', ...years.map(y => formatNum(financialData.currentAssets[y] || 0))],
          ['流动负债', ...years.map(y => formatNum(financialData.currentLiabilities[y] || 0))],
          ['货币资金', ...years.map(y => formatNum(financialData.monetaryFunds[y] || 0))],
          ['短期借款', ...years.map(y => formatNum(financialData.shortTermBorrowings[y] || 0))]
        ]
      );

      drawSubTitle('造血能力风险数据');
      drawTable(
        ['指标', '2022年', '2023年', '2024年', '2025年'],
        [['经营性现金流净额', ...years.map(y => formatNum(financialData.operatingCashFlow[y] || 0))]]
      );

      drawSubTitle('持续经营风险数据');
      drawTable(
        ['指标', '2022年', '2023年', '2024年', '2025年'],
        [['期末货币资金', ...years.map(y => formatNum(financialData.endingMonetaryFunds[y] || 0))]]
      );

      drawSubTitle('经营业绩风险数据');
      drawTable(
        ['指标', '2022年', '2023年', '2024年', '2025年'],
        [
          ['营业收入', ...years.map(y => formatNum(financialData.revenue[y] || 0))],
          ['净利润', ...years.map(y => formatNum(financialData.netProfit[y] || 0))]
        ]
      );

      // 二、风险评价
      pdf.addPage();
      y = margin;
      drawSectionTitle('二、风险评价');

      drawSubTitle('1. 清算风险');
      drawTable(
        ['年度', '总资产', '总负债', '净资产'],
        years.map(y => [
          y,
          formatNum(financialData.totalAssets[y] || 0),
          formatNum(financialData.totalLiabilities[y] || 0),
          formatNum(calculateNetAssets(y))
        ])
      );

      drawSubTitle('2. 偿债风险');
      drawTable(
        ['年度', '流动资产', '流动负债', '流动比率', '资金缺口'],
        years.map(y => [
          y,
          formatNum(financialData.currentAssets[y] || 0),
          formatNum(financialData.currentLiabilities[y] || 0),
          calculateCurrentRatio(y).toFixed(2),
          formatNum(calculateShortTermSolvency(y))
        ])
      );

      drawSubTitle('3. 造血能力风险');
      drawTable(
        ['年度', '经营性现金流净额'],
        years.map(y => [y, formatNum(financialData.operatingCashFlow[y] || 0)])
      );

      drawSubTitle('4. 持续经营风险');
      drawTable(
        ['年度', '期末货币资金', '现金消耗时间'],
        ['2023', '2024', '2025'].map(y => [
          y,
          formatNum(financialData.endingMonetaryFunds[y] || 0),
          formatCashBurnMonths(calculateCashBurnMonths(y))
        ])
      );

      drawSubTitle('5. 经营业绩风险');
      drawTable(
        ['年度', '营收同比增速', '净利润同比增速'],
        ['2023', '2024', '2025'].map(y => [
          y,
          (calculateRevenueGrowth(y) * 100).toFixed(1) + '%',
          (calculateNetProfitGrowth(y) * 100).toFixed(1) + '%'
        ])
      );

      // 三、财务总结
      pdf.addPage();
      y = margin;
      drawSectionTitle('三、财务总结');

      drawSubTitle('风险状态分布');
      checkPage(30);
      const riskItems = [
        { key: 'netAssets', label: '净资产' },
        { key: 'currentRatio', label: '流动比率' },
        { key: 'shortTermSolvency', label: '短期偿债能力' },
        { key: 'cashFlowTrend', label: '现金流趋势' },
        { key: 'cashBurnMonths', label: '现金消耗' },
        { key: 'revenueGrowth', label: '营业收入同比' },
        { key: 'profitGrowth', label: '净利润同比' }
      ];
      riskItems.forEach(item => {
        const level = indicatorRiskAssessment[item.key as keyof IndicatorRiskAssessment];
        const color = getRiskLevelColor(level);
        pdf.setFillColor(248, 250, 252);
        pdf.setDrawColor(226, 232, 240);
        pdf.roundedRect(margin, y, contentWidth, 7, 1, 1, 'FD');
        pdf.setFontSize(9);
        pdf.setTextColor(51, 65, 85);
        pdf.text(item.label, margin + 3, y + 5);
        pdf.setTextColor(color[0], color[1], color[2]);
        const levelText = getRiskLevelText(level);
        const levelWidth = pdf.getTextWidth(levelText);
        pdf.text(levelText, pageWidth - margin - levelWidth - 3, y + 5);
        y += 9;
      });
      pdf.setTextColor(0, 0, 0);
      y += 5;

      drawSubTitle('供应商财务风险分析结论');
      const conclusion = generateConclusion();
      const conclusionLines = pdf.splitTextToSize(conclusion, contentWidth - 10);
      
      // 计算需要的高度
      const conclusionHeight = Math.min(conclusionLines.length * 5 + 15, 100);
      checkPage(conclusionHeight + 10);
      
      pdf.setFillColor(240, 249, 255);
      pdf.setDrawColor(59, 130, 246);
      pdf.roundedRect(margin, y, contentWidth, conclusionHeight, 2, 2, 'FD');
      pdf.setFontSize(8);
      let conclusionY = y + 6;
      conclusionLines.forEach((line: string) => {
        if (conclusionY < y + conclusionHeight - 5) {
          pdf.text(line, margin + 5, conclusionY);
          conclusionY += 4;
        }
      });
      y += conclusionHeight + 10;

      // 页脚
      y = pageHeight - 20;
      pdf.setFontSize(8);
      pdf.setTextColor(148, 163, 184);
      pdf.text('本报告由公司财务风险评估工具自动生成，仅供参考。', margin, y);
      y += 4;
      pdf.text('所有数据仅在本地处理，不会上传至服务器。', margin, y);

      // 保存PDF
      const fileName = `财务风险评估报告_${new Date().toISOString().split('T')[0]}.pdf`;
      pdf.save(fileName);
      
      showToast('PDF导出成功！');

    } catch (error) {
      console.error('PDF导出失败:', error);
      showToast('PDF导出失败，请重试', 'error');
    }
  };

  return (
    <div className="min-h-screen bg-gradient-to-br from-slate-50 to-slate-100 dark:from-slate-900 dark:to-slate-800">
      <div className="container mx-auto px-4 py-8 max-w-7xl">
        {/* 标题 */}
        <div className="text-center mb-8">
          <h1 className="text-3xl font-bold text-slate-800 dark:text-white mb-2 flex items-center justify-center gap-3">
            <BarChart3 className="w-8 h-8 text-blue-600" />
            公司财务风险评估工具
          </h1>
          <p className="text-slate-600 dark:text-slate-300">输入财务数据，智能评估企业风险状况</p>
        </div>

        {/* Toast 通知 */}
        {toast.show && (
          <div className={`fixed top-4 right-4 z-50 px-4 py-2 rounded-lg shadow-lg text-sm font-medium transition-all duration-300 ${
            toast.type === 'success' 
              ? 'bg-green-500 text-white' 
              : 'bg-red-500 text-white'
          }`}>
            {toast.type === 'success' ? '✓ ' : '✕ '}{toast.message}
          </div>
        )}

        {/* 主要内容 */}
        <Tabs value={activeTab} onValueChange={setActiveTab} className="w-full">
          <TabsList className="grid w-full grid-cols-3 mb-6">
            <TabsTrigger value="input" className="flex items-center gap-2">
              <FileSpreadsheet className="w-4 h-4" />
              数据输入
            </TabsTrigger>
            <TabsTrigger value="assessment" className="flex items-center gap-2" disabled={!hasData}>
              <Activity className="w-4 h-4" />
              风险评价
            </TabsTrigger>
            <TabsTrigger value="summary" className="flex items-center gap-2" disabled={!hasData}>
              <TrendingUp className="w-4 h-4" />
              财务总结
            </TabsTrigger>
          </TabsList>

          {/* 第一部分：数据输入 */}
          <TabsContent value="input">
            <Card className="shadow-lg">
              <CardHeader>
                <CardTitle className="flex items-center gap-2">
                  <PiggyBank className="w-5 h-5 text-blue-600" />
                  财务数据输入
                </CardTitle>
                <CardDescription>
                  请输入各年度财务指标数据，或上传 Excel 文件自动填充
                </CardDescription>
              </CardHeader>
              <CardContent>
                {/* 上传区域 */}
                <div className="mb-6 p-6 border-2 border-dashed border-slate-300 dark:border-slate-600 rounded-lg bg-slate-50 dark:bg-slate-800/50">
                  <div className="flex flex-col items-center gap-4">
                    <input
                      ref={fileInputRef}
                      type="file"
                      accept=".xlsx,.xls,.csv"
                      onChange={handleFileUpload}
                      className="hidden"
                    />
                    
                    <Button 
                      onClick={() => fileInputRef.current?.click()}
                      disabled={isProcessing}
                      className="flex items-center gap-2 min-w-[180px]"
                    >
                      <Upload className="w-4 h-4" />
                      上传数据
                    </Button>

                    {/* 处理状态 */}
                    {isProcessing && (
                      <div className="flex items-center gap-2 text-blue-600">
                        <Loader2 className="w-4 h-4 animate-spin" />
                        <span>{processStatus}</span>
                      </div>
                    )}

                    <span className="text-sm text-slate-500 dark:text-slate-400 text-center">
                      支持 Excel 文件（.xlsx, .xls, .csv）
                    </span>
                  </div>
                </div>

                {/* 公司名称显示 */}
                {financialData.companyName && (
                  <div className="mb-4 p-3 bg-blue-50 dark:bg-blue-900/20 border border-blue-200 dark:border-blue-800 rounded-lg">
                    <div className="flex items-center gap-2">
                      <span className="text-sm font-medium text-slate-600 dark:text-slate-400">公司名称：</span>
                      <span className="text-base font-semibold text-blue-700 dark:text-blue-300">{financialData.companyName}</span>
                    </div>
                  </div>
                )}

                {/* 数据单位显示 */}
                {financialData.unit && (
                  <div className="mb-4 p-3 bg-green-50 dark:bg-green-900/20 border border-green-200 dark:border-green-800 rounded-lg">
                    <div className="flex items-center gap-2">
                      <span className="text-sm font-medium text-slate-600 dark:text-slate-400">数据单位：</span>
                      <span className="text-base font-semibold text-green-700 dark:text-green-300">{financialData.unit}</span>
                    </div>
                  </div>
                )}

                {/* 数据表格 */}
                <div className="overflow-x-auto">
                  <table className="w-full border-collapse">
                    <thead>
                      <tr className="bg-slate-100 dark:bg-slate-800">
                        <th className="border border-slate-300 dark:border-slate-600 px-4 py-3 text-left font-semibold">风险类型</th>
                        <th className="border border-slate-300 dark:border-slate-600 px-4 py-3 text-left font-semibold">指标</th>
                        {financialData.years.map(year => (
                          <th key={year} className="border border-slate-300 dark:border-slate-600 px-4 py-3 text-center font-semibold min-w-[120px]">{year}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {/* 清算风险 */}
                      <tr className="bg-blue-50/50 dark:bg-blue-900/20">
                        <td rowSpan={2} className="border border-slate-300 dark:border-slate-600 px-4 py-3 font-medium align-middle">清算风险</td>
                        <td className="border border-slate-300 dark:border-slate-600 px-4 py-3">总资产</td>
                        {financialData.years.map(year => (
                          <td key={year} className="border border-slate-300 dark:border-slate-600 px-2 py-2">
                            <Input
                              type="text"
                              value={formatNumberWithComma(financialData.totalAssets[year] || 0)}
                              onChange={(e) => handleInputChange('totalAssets', year, e.target.value)}
                              placeholder="0"
                              className="text-center"
                            />
                          </td>
                        ))}
                      </tr>
                      <tr className="bg-blue-50/30 dark:bg-blue-900/10">
                        <td className="border border-slate-300 dark:border-slate-600 px-4 py-3">总负债</td>
                        {financialData.years.map(year => (
                          <td key={year} className="border border-slate-300 dark:border-slate-600 px-2 py-2">
                            <Input
                              type="text"
                              value={formatNumberWithComma(financialData.totalLiabilities[year] || 0)}
                              onChange={(e) => handleInputChange('totalLiabilities', year, e.target.value)}
                              placeholder="0"
                              className="text-center"
                            />
                          </td>
                        ))}
                      </tr>

                      {/* 偿债风险 */}
                      <tr className="bg-orange-50/50 dark:bg-orange-900/20">
                        <td rowSpan={4} className="border border-slate-300 dark:border-slate-600 px-4 py-3 font-medium align-middle">偿债风险</td>
                        <td className="border border-slate-300 dark:border-slate-600 px-4 py-3">流动资产</td>
                        {financialData.years.map(year => (
                          <td key={year} className="border border-slate-300 dark:border-slate-600 px-2 py-2">
                            <Input
                              type="text"
                              value={formatNumberWithComma(financialData.currentAssets[year] || 0)}
                              onChange={(e) => handleInputChange('currentAssets', year, e.target.value)}
                              placeholder="0"
                              className="text-center"
                            />
                          </td>
                        ))}
                      </tr>
                      <tr className="bg-orange-50/30 dark:bg-orange-900/10">
                        <td className="border border-slate-300 dark:border-slate-600 px-4 py-3">流动负债</td>
                        {financialData.years.map(year => (
                          <td key={year} className="border border-slate-300 dark:border-slate-600 px-2 py-2">
                            <Input
                              type="text"
                              value={formatNumberWithComma(financialData.currentLiabilities[year] || 0)}
                              onChange={(e) => handleInputChange('currentLiabilities', year, e.target.value)}
                              placeholder="0"
                              className="text-center"
                            />
                          </td>
                        ))}
                      </tr>
                      <tr className="bg-orange-50/50 dark:bg-orange-900/20">
                        <td className="border border-slate-300 dark:border-slate-600 px-4 py-3">货币资金</td>
                        {financialData.years.map(year => (
                          <td key={year} className="border border-slate-300 dark:border-slate-600 px-2 py-2">
                            <Input
                              type="text"
                              value={formatNumberWithComma(financialData.monetaryFunds[year] || 0)}
                              onChange={(e) => handleInputChange('monetaryFunds', year, e.target.value)}
                              placeholder="0"
                              className="text-center"
                            />
                          </td>
                        ))}
                      </tr>
                      <tr className="bg-orange-50/30 dark:bg-orange-900/10">
                        <td className="border border-slate-300 dark:border-slate-600 px-4 py-3">短期借款</td>
                        {financialData.years.map(year => (
                          <td key={year} className="border border-slate-300 dark:border-slate-600 px-2 py-2">
                            <Input
                              type="text"
                              value={formatNumberWithComma(financialData.shortTermBorrowings[year] || 0)}
                              onChange={(e) => handleInputChange('shortTermBorrowings', year, e.target.value)}
                              placeholder="0"
                              className="text-center"
                            />
                          </td>
                        ))}
                      </tr>

                      {/* 造血能力风险 */}
                      <tr className="bg-purple-50/50 dark:bg-purple-900/20">
                        <td className="border border-slate-300 dark:border-slate-600 px-4 py-3 font-medium">造血能力风险</td>
                        <td className="border border-slate-300 dark:border-slate-600 px-4 py-3">经营性现金流净额</td>
                        {financialData.years.map(year => (
                          <td key={year} className="border border-slate-300 dark:border-slate-600 px-2 py-2">
                            <Input
                              type="text"
                              value={formatNumberWithComma(financialData.operatingCashFlow[year] || 0)}
                              onChange={(e) => handleInputChange('operatingCashFlow', year, e.target.value)}
                              placeholder="0"
                              className="text-center"
                            />
                          </td>
                        ))}
                      </tr>

                      {/* 持续经营风险 */}
                      <tr className="bg-cyan-50/50 dark:bg-cyan-900/20">
                        <td className="border border-slate-300 dark:border-slate-600 px-4 py-3 font-medium">持续经营风险</td>
                        <td className="border border-slate-300 dark:border-slate-600 px-4 py-3">期末货币资金</td>
                        {financialData.years.map(year => (
                          <td key={year} className="border border-slate-300 dark:border-slate-600 px-2 py-2">
                            <Input
                              type="text"
                              value={formatNumberWithComma(financialData.endingMonetaryFunds[year] || 0)}
                              onChange={(e) => handleInputChange('endingMonetaryFunds', year, e.target.value)}
                              placeholder="0"
                              className="text-center"
                            />
                          </td>
                        ))}
                      </tr>

                      {/* 经营业绩风险 */}
                      <tr className="bg-green-50/50 dark:bg-green-900/20">
                        <td rowSpan={2} className="border border-slate-300 dark:border-slate-600 px-4 py-3 font-medium align-middle">经营业绩风险</td>
                        <td className="border border-slate-300 dark:border-slate-600 px-4 py-3">营业收入</td>
                        {financialData.years.map(year => (
                          <td key={year} className="border border-slate-300 dark:border-slate-600 px-2 py-2">
                            <Input
                              type="text"
                              value={formatNumberWithComma(financialData.revenue[year] || 0)}
                              onChange={(e) => handleInputChange('revenue', year, e.target.value)}
                              placeholder="0"
                              className="text-center"
                            />
                          </td>
                        ))}
                      </tr>
                      <tr className="bg-green-50/30 dark:bg-green-900/10">
                        <td className="border border-slate-300 dark:border-slate-600 px-4 py-3">净利润</td>
                        {financialData.years.map(year => (
                          <td key={year} className="border border-slate-300 dark:border-slate-600 px-2 py-2">
                            <Input
                              type="text"
                              value={formatNumberWithComma(financialData.netProfit[year] || 0)}
                              onChange={(e) => handleInputChange('netProfit', year, e.target.value)}
                              placeholder="0"
                              className="text-center"
                            />
                          </td>
                        ))}
                      </tr>
                    </tbody>
                  </table>
                </div>

                {/* 计算指标展示 */}
                <div className="mt-6 grid grid-cols-1 md:grid-cols-3 gap-4">
                  <Card className="bg-blue-50 dark:bg-blue-900/30">
                    <CardContent className="pt-4">
                      <div className="text-sm text-slate-600 dark:text-slate-400">2025年净资产</div>
                      <div className={`text-xl font-bold ${calculateNetAssets('2025') <= 0 ? 'text-red-600' : 'text-green-600'}`}>
                        {formatNumber(calculateNetAssets('2025'))} 元
                      </div>
                    </CardContent>
                  </Card>
                  <Card className="bg-orange-50 dark:bg-orange-900/30">
                    <CardContent className="pt-4">
                      <div className="text-sm text-slate-600 dark:text-slate-400">2025年流动比率</div>
                      <div className={`text-xl font-bold ${calculateCurrentRatio('2025') < 1 ? 'text-red-600' : calculateCurrentRatio('2025') < 1.5 ? 'text-yellow-600' : 'text-green-600'}`}>
                        {calculateCurrentRatio('2025').toFixed(2)}
                      </div>
                    </CardContent>
                  </Card>
                  <Card className="bg-purple-50 dark:bg-purple-900/30">
                    <CardContent className="pt-4">
                      <div className="text-sm text-slate-600 dark:text-slate-400">2025年经营现金流</div>
                      <div className={`text-xl font-bold ${(financialData.operatingCashFlow['2025'] || 0) < 0 ? 'text-red-600' : 'text-green-600'}`}>
                        {formatNumber(financialData.operatingCashFlow['2025'] || 0)} 元
                      </div>
                    </CardContent>
                  </Card>
                </div>

                {/* 下一步按钮 */}
                <div className="mt-6 flex justify-end">
                  <Button 
                    onClick={() => setActiveTab('assessment')}
                    disabled={!hasData}
                    className="flex items-center gap-2"
                  >
                    查看风险评价
                    <TrendingUp className="w-4 h-4" />
                  </Button>
                </div>
              </CardContent>
            </Card>
          </TabsContent>

          {/* 第二部分：风险评价 */}
          <TabsContent value="assessment">
            <Card className="shadow-lg">
              <CardHeader>
                <CardTitle className="flex items-center gap-2">
                  <Activity className="w-5 h-5 text-blue-600" />
                  财务风险评价标准
                </CardTitle>
                <CardDescription>
                  根据输入数据自动评估各指标风险等级
                </CardDescription>
              </CardHeader>
              <CardContent>
                {/* 整体风险等级 */}
                <div className="mb-6 p-4 bg-blue-50 dark:bg-blue-900/20 border border-blue-200 dark:border-blue-800 rounded-lg">
                  <div className="flex items-center justify-center gap-4">
                    <span className="text-sm font-medium text-slate-600 dark:text-slate-400">整体风险等级：</span>
                    <span className={`text-lg font-bold ${
                      overallRiskLevel === 'none' ? 'text-green-600' :
                      overallRiskLevel === 'low' ? 'text-blue-600' :
                      overallRiskLevel === 'medium' ? 'text-yellow-600' :
                      'text-red-600'
                    }`}>
                      {overallRiskLevel === 'none' ? '无风险' :
                       overallRiskLevel === 'low' ? '低风险' :
                       overallRiskLevel === 'medium' ? '中风险' :
                       '高风险'}
                    </span>
                  </div>
                  <div className="text-center text-xs text-slate-500 mt-1">
                    {Object.values(indicatorRiskAssessment).filter(r => r === 'high' || r === 'medium').length} 个指标触发风险
                  </div>
                </div>

                {/* 风险总览 */}
                <div className="grid grid-cols-1 md:grid-cols-7 gap-4 mb-8">
                  <Card className="text-center p-4">
                    <div className="flex justify-center mb-2">{renderRiskIndicator(indicatorRiskAssessment.netAssets, 'lg')}</div>
                    <div className="font-medium text-slate-700 dark:text-slate-300">净资产</div>
                    <div className="text-sm text-slate-500">清算风险</div>
                  </Card>
                  <Card className="text-center p-4">
                    <div className="flex justify-center mb-2">{renderRiskIndicator(indicatorRiskAssessment.currentRatio, 'lg')}</div>
                    <div className="font-medium text-slate-700 dark:text-slate-300">流动比率</div>
                    <div className="text-sm text-slate-500">偿债风险</div>
                  </Card>
                  <Card className="text-center p-4">
                    <div className="flex justify-center mb-2">{renderRiskIndicator(indicatorRiskAssessment.shortTermSolvency, 'lg')}</div>
                    <div className="font-medium text-slate-700 dark:text-slate-300">短期偿债能力</div>
                    <div className="text-sm text-slate-500">偿债风险</div>
                  </Card>
                  <Card className="text-center p-4">
                    <div className="flex justify-center mb-2">{renderRiskIndicator(indicatorRiskAssessment.cashFlowTrend, 'lg')}</div>
                    <div className="font-medium text-slate-700 dark:text-slate-300">现金流趋势</div>
                    <div className="text-sm text-slate-500">造血能力风险</div>
                  </Card>
                  <Card className="text-center p-4">
                    <div className="flex justify-center mb-2">{renderRiskIndicator(indicatorRiskAssessment.cashBurnMonths, 'lg')}</div>
                    <div className="font-medium text-slate-700 dark:text-slate-300">现金消耗</div>
                    <div className="text-sm text-slate-500">持续经营风险</div>
                  </Card>
                  <Card className="text-center p-4">
                    <div className="flex justify-center mb-2">{renderRiskIndicator(indicatorRiskAssessment.revenueGrowth, 'lg')}</div>
                    <div className="font-medium text-slate-700 dark:text-slate-300">营业收入同比</div>
                    <div className="text-sm text-slate-500">经营业绩风险</div>
                  </Card>
                  <Card className="text-center p-4">
                    <div className="flex justify-center mb-2">{renderRiskIndicator(indicatorRiskAssessment.profitGrowth, 'lg')}</div>
                    <div className="font-medium text-slate-700 dark:text-slate-300">净利润同比</div>
                    <div className="text-sm text-slate-500">经营业绩风险</div>
                  </Card>
                </div>

                {/* 风险评判标准表格 */}
                <div className="overflow-x-auto">
                  <table className="w-full border-collapse text-sm">
                    <thead>
                      <tr className="bg-slate-50 dark:bg-slate-800">
                        <th className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-center font-semibold text-slate-700 dark:text-slate-300">风险类型</th>
                        <th className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-left font-semibold text-slate-700 dark:text-slate-300">指标</th>
                        {financialData.years.map(year => (
                          <th key={year} className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-center font-semibold text-slate-700 dark:text-slate-300">{year}</th>
                        ))}
                        <th className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-left font-semibold text-slate-700 dark:text-slate-300">风险判断标准</th>
                        <th className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-center font-semibold text-slate-700 dark:text-slate-300">状态</th>
                      </tr>
                    </thead>
                    <tbody>
                      {/* 指标1：净资产（清算风险） */}
                      <tr className="hover:bg-slate-50 dark:hover:bg-slate-800/50 transition-colors">
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 font-semibold text-slate-700 dark:text-slate-300 text-center align-middle">清算风险</td>
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-slate-600 dark:text-slate-400 font-semibold">
                          净资产（{financialData.unit || '元'}）
                        </td>
                        {financialData.years.map(year => (
                          <td key={year} className={`border border-slate-200 dark:border-slate-700 px-4 py-3 text-center ${calculateNetAssets(year) <= 0 ? 'text-red-600 font-bold' : 'text-slate-600 dark:text-slate-400'}`}>
                            {formatNumber(calculateNetAssets(year))}
                          </td>
                        ))}
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-slate-500 dark:text-slate-400 text-sm">最近一个期间净资产 ≤ 0，表明企业资不抵债，存在破产清算风险</td>
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-center align-middle">
                          {renderRiskIndicator(indicatorRiskAssessment.netAssets)}
                        </td>
                      </tr>

                      {/* 指标2：流动比率（偿债风险） */}
                      <tr className="bg-slate-50/50 dark:bg-slate-800/30 hover:bg-slate-50 dark:hover:bg-slate-800/50 transition-colors">
                        <td rowSpan={2} className="border border-slate-200 dark:border-slate-700 px-4 py-3 font-semibold text-slate-700 dark:text-slate-300 text-center align-middle">偿债风险</td>
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-slate-600 dark:text-slate-400 font-semibold">流动比率</td>
                        {financialData.years.map(year => (
                          <td key={year} className={`border border-slate-200 dark:border-slate-700 px-4 py-3 text-center ${calculateCurrentRatio(year) < 1 ? 'text-red-600 font-bold' : 'text-slate-600 dark:text-slate-400'}`}>
                            {calculateCurrentRatio(year).toFixed(2)}
                          </td>
                        ))}
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-slate-500 dark:text-slate-400 text-sm">最近一个期间流动比率 &lt; 1，流动资产不足以覆盖流动负债，短期偿债能力严重不足</td>
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-center align-middle">
                          {renderRiskIndicator(indicatorRiskAssessment.currentRatio)}
                        </td>
                      </tr>

                      {/* 指标3：短期偿债能力（偿债风险） */}
                      <tr className="bg-slate-50/50 dark:bg-slate-800/30 hover:bg-slate-50 dark:hover:bg-slate-800/50 transition-colors">
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-slate-600 dark:text-slate-400 font-semibold">
                          短期偿债能力（{financialData.unit || '元'}）
                        </td>
                        {financialData.years.map(year => (
                          <td key={year} className={`border border-slate-200 dark:border-slate-700 px-4 py-3 text-center ${calculateShortTermSolvency(year) < 0 ? 'text-red-600 font-bold' : 'text-slate-600 dark:text-slate-400'}`}>
                            {formatNumber(calculateShortTermSolvency(year))}
                          </td>
                        ))}
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-slate-500 dark:text-slate-400 text-sm">最新一个期间货币资金 &lt; 短期借款，存在短期偿债缺口，资金周转压力大</td>
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-center align-middle">
                          {renderRiskIndicator(indicatorRiskAssessment.shortTermSolvency)}
                        </td>
                      </tr>

                      {/* 指标4：现金流趋势（造血能力风险） */}
                      <tr className="hover:bg-slate-50 dark:hover:bg-slate-800/50 transition-colors">
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 font-semibold text-slate-700 dark:text-slate-300 text-center align-middle">造血能力风险</td>
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-slate-600 dark:text-slate-400 font-semibold">
                          经营性现金流净额（{financialData.unit || '元'}）
                        </td>
                        {financialData.years.map(year => (
                          <td key={year} className={`border border-slate-200 dark:border-slate-700 px-4 py-3 text-center ${(financialData.operatingCashFlow[year] || 0) < 0 ? 'text-red-600 font-bold' : 'text-slate-600 dark:text-slate-400'}`}>
                            {formatNumber(financialData.operatingCashFlow[year] || 0)}
                          </td>
                        ))}
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-slate-500 dark:text-slate-400 text-sm">最近一个期间经营性现金流净额 &lt; 0，且上一年度经营性现金流净额 &lt; 0，连续两年主营业务造血能力不足</td>
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-center align-middle">
                          {renderRiskIndicator(indicatorRiskAssessment.cashFlowTrend)}
                        </td>
                      </tr>

                      {/* 指标5：现金消耗时间（持续经营风险） */}
                      <tr className="bg-slate-50/50 dark:bg-slate-800/30 hover:bg-slate-50 dark:hover:bg-slate-800/50 transition-colors">
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 font-semibold text-slate-700 dark:text-slate-300 text-center align-middle">持续经营风险</td>
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-slate-600 dark:text-slate-400 font-semibold">现金消耗时间</td>
                        {financialData.years.map(year => {
                          const months = calculateCashBurnMonths(year);
                          // 负数（现金消耗）- 红色加粗
                          if (months < 0) {
                            return (
                              <td key={year} className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-center text-red-600 font-bold">
                                {formatCashBurnMonths(months)}
                              </td>
                            );
                          }
                          // 正数（现金增长）或0 - 黑色普通字体
                          return (
                            <td key={year} className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-center text-slate-600 dark:text-slate-400">
                              {formatCashBurnMonths(months)}
                            </td>
                          );
                        })}
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-slate-500 dark:text-slate-400 text-sm">现金消耗时间 &lt; 6个月，公司现金消耗较快，持续经营能力需要重点关注</td>
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-center align-middle">
                          {renderRiskIndicator(indicatorRiskAssessment.cashBurnMonths)}
                        </td>
                      </tr>

                      {/* 指标6：营业收入同比（经营业绩风险） */}
                      <tr className="hover:bg-slate-50 dark:hover:bg-slate-800/50 transition-colors">
                        <td rowSpan={2} className="border border-slate-200 dark:border-slate-700 px-4 py-3 font-semibold text-slate-700 dark:text-slate-300 text-center align-middle">经营业绩风险</td>
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-slate-600 dark:text-slate-400 font-semibold">营业收入同比增速</td>
                        {financialData.years.map(year => {
                          const growth = calculateRevenueGrowth(year);
                          return (
                            <td key={year} className={`border border-slate-200 dark:border-slate-700 px-4 py-3 text-center ${growth < 0 ? 'text-red-600 font-bold' : 'text-slate-600 dark:text-slate-400'}`}>
                              {(growth * 100).toFixed(1)}%
                            </td>
                          );
                        })}
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-slate-500 dark:text-slate-400 text-sm">上一个年度营业收入同比比率 &lt; -30%，业务规模呈现下降态势</td>
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-center align-middle">
                          {renderRiskIndicator(indicatorRiskAssessment.revenueGrowth)}
                        </td>
                      </tr>

                      {/* 指标7：净利润同比（经营业绩风险） */}
                      <tr className="hover:bg-slate-50 dark:hover:bg-slate-800/50 transition-colors">
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-slate-600 dark:text-slate-400 font-semibold">净利润同比增速</td>
                        {financialData.years.map(year => {
                          const growth = calculateNetProfitGrowth(year);
                          return (
                            <td key={year} className={`border border-slate-200 dark:border-slate-700 px-4 py-3 text-center ${growth < 0 ? 'text-red-600 font-bold' : 'text-slate-600 dark:text-slate-400'}`}>
                              {(growth * 100).toFixed(1)}%
                            </td>
                          );
                        })}
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-slate-500 dark:text-slate-400 text-sm">上一个年度净利润 &lt; 0，且同比亏损巨大</td>
                        <td className="border border-slate-200 dark:border-slate-700 px-4 py-3 text-center align-middle">
                          {renderRiskIndicator(indicatorRiskAssessment.profitGrowth)}
                        </td>
                      </tr>
                    </tbody>
                  </table>
                </div>

                {/* 图例说明 */}
                <div className="mt-6 flex items-center justify-center gap-8">
                  <div className="flex items-center gap-2">
                    <div className="w-4 h-4 rounded-full bg-red-500 animate-pulse"></div>
                    <span className="text-sm font-medium text-red-600">触发风险</span>
                  </div>
                  <div className="flex items-center gap-2">
                    <div className="w-4 h-4 rounded-full bg-green-500"></div>
                    <span className="text-sm font-medium text-green-600">未触发风险</span>
                  </div>
                </div>

                {/* 下一步按钮 */}
                <div className="mt-6 flex justify-between">
                  <Button 
                    variant="outline"
                    onClick={() => setActiveTab('input')}
                    className="flex items-center gap-2"
                  >
                    <TrendingDown className="w-4 h-4" />
                    返回数据输入
                  </Button>
                  <Button 
                    onClick={() => setActiveTab('summary')}
                    className="flex items-center gap-2"
                  >
                    查看财务总结
                    <TrendingUp className="w-4 h-4" />
                  </Button>
                </div>
              </CardContent>
            </Card>
          </TabsContent>

          {/* 第三部分：财务总结 */}
          <TabsContent value="summary">
            <Card className="shadow-lg">
              <CardHeader>
                <CardTitle className="flex items-center gap-2">
                  <DollarSign className="w-5 h-5 text-blue-600" />
                  财务情况总结
                </CardTitle>
                <CardDescription>
                  基于财务数据的综合分析与建议
                </CardDescription>
              </CardHeader>
              <CardContent>
                {/* 公司名称显示 */}
                {financialData.companyName && (
                  <div className="mb-6 p-3 bg-blue-50 dark:bg-blue-900/20 border border-blue-200 dark:border-blue-800 rounded-lg">
                    <div className="flex items-center gap-2">
                      <span className="text-sm font-medium text-slate-600 dark:text-slate-400">公司名称：</span>
                      <span className="text-base font-semibold text-blue-700 dark:text-blue-300">{financialData.companyName}</span>
                    </div>
                  </div>
                )}
                
                {/* 风险概览卡片 */}
                <div className="mb-8">
                  <Card className="p-6">
                    <h3 className="font-semibold mb-4 flex items-center gap-2">
                      <AlertTriangle className="w-5 h-5 text-yellow-500" />
                      风险状态分布
                    </h3>
                    <div className="grid grid-cols-1 md:grid-cols-7 gap-4">
                      {Object.entries(indicatorRiskAssessment).map(([key, level]) => {
                        const labels: Record<string, string> = {
                          netAssets: '净资产',
                          currentRatio: '流动比率',
                          shortTermSolvency: '短期偿债能力',
                          cashFlowTrend: '现金流趋势',
                          cashBurnMonths: '现金消耗',
                          revenueGrowth: '营业收入同比',
                          profitGrowth: '净利润同比'
                        };
                        const isTriggered = level === 'high' || level === 'medium';
                        return (
                          <div key={key} className={`flex flex-col items-center p-4 rounded-lg border ${isTriggered ? 'border-red-200 bg-red-50 dark:bg-red-900/10' : 'border-green-200 bg-green-50 dark:bg-green-900/10'}`}>
                            <span className="text-sm text-slate-600 dark:text-slate-400 mb-2">{labels[key]}</span>
                            <div className="flex items-center gap-2">
                              {isTriggered ? (
                                <>
                                  <div className="w-3 h-3 rounded-full bg-red-500 animate-pulse"></div>
                                  <span className="text-sm font-semibold text-red-600">触发风险</span>
                                </>
                              ) : (
                                <>
                                  <div className="w-3 h-3 rounded-full bg-green-500"></div>
                                  <span className="text-sm font-semibold text-green-600">未触发风险</span>
                                </>
                              )}
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  </Card>
                </div>

                {/* 综合结论 */}
                <Card className="p-6">
                  <h3 className="font-semibold mb-4 flex items-center gap-2 text-slate-700 dark:text-slate-300">
                    <FileText className="w-5 h-5 text-blue-500" />
                    供应商财务风险分析结论
                  </h3>
                  <div className="p-4 rounded-lg bg-slate-50 dark:bg-slate-800/50 border border-slate-200 dark:border-slate-700">
                    <pre className="whitespace-pre-wrap leading-relaxed text-slate-600 dark:text-slate-400 font-sans text-sm">{generateConclusion()}</pre>
                  </div>
                  <div className="mt-4 text-sm text-slate-500 dark:text-slate-400 text-right">
                    <p>报告生成时间：{new Date().toLocaleDateString('zh-CN', { year: 'numeric', month: 'long', day: 'numeric' })}</p>
                  </div>
                </Card>

                {/* 返回按钮 */}
                <div className="mt-6 flex justify-between flex-wrap gap-4">
                  <Button 
                    variant="outline"
                    onClick={() => setActiveTab('assessment')}
                    className="flex items-center gap-2"
                  >
                    <TrendingDown className="w-4 h-4" />
                    返回风险评价
                  </Button>
                  <Button 
                    onClick={() => setActiveTab('input')}
                    className="flex items-center gap-2"
                  >
                    重新输入数据
                    <FileSpreadsheet className="w-4 h-4" />
                  </Button>
                </div>
              </CardContent>
            </Card>
          </TabsContent>
        </Tabs>

        {/* 页脚 */}
        <div className="mt-8 text-center text-sm text-slate-500 dark:text-slate-400">
          <p>提示：所有数据仅在本地处理，不会上传至服务器。刷新页面后数据将重置。</p>
        </div>
      </div>
    </div>
  );
}
