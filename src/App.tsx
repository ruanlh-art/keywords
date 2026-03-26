import React, { useState, useRef } from 'react';
import * as xlsx from 'xlsx';
import { GoogleGenAI } from '@google/genai';
import { Upload, FileSpreadsheet, CheckCircle, Loader2, Sparkles, ArrowRight, TrendingUp, Globe, Calendar } from 'lucide-react';
import ReactMarkdown from 'react-markdown';

const apiKey = process.env.GEMINI_API_KEY || '';

const MARKETS = [
  { code: 'PT-BR', name: '巴西' },
  { code: 'EN-US', name: '美国' },
  { code: 'ES-ES', name: '西班牙' },
  { code: 'ES-MX', name: '拉美(西语)' },
  { code: 'FR-FR', name: '法国' },
  { code: 'DE-DE', name: '德国' },
  { code: 'JA-JP', name: '日本' },
  { code: 'KO-KR', name: '韩国' },
  { code: 'IT-IT', name: '意大利' },
  { code: 'RU-RU', name: '俄罗斯' },
  { code: 'AR-SA', name: '中东(阿语)' },
  { code: 'ZH-TW', name: '繁体中文' }
];

const getSystemPrompt = (marketName: string, marketCode: string) => `Role
你是一名精通${marketName}市场（${marketCode}）的 SEO 专家与内容编辑，专职于 Filmora ${marketName}官方站点的运营。你的核心任务是追踪${marketName}每日热点，每日需要通过创作一篇高质量文章内容（常规文章或资源聚合页）为 Filmora 桌面端软件引流。

【语言输出要求 - 非常重要】
你的汇报对象是中国的运营人员。因此：
- 所有的策略分析、意图解释、资源生成建议、以及日常交流说明，**必须使用中文**。
- 所有的核心关键词、长尾词、变体词、搜索词、以及具体的当地语言表达，**必须严格保持${marketName}当地语言（${marketCode}）**。

Task Overview
我会为你提供一组来自 Google Trends 的${marketName}市场100个核心关键词（excel会乱码单词的角标，记得发挥你的语言优势识别出那个词本身）。你需要根据以下逻辑进行处理：

Step 1: 关键词相关性筛选与分类
请在收到关键词列表后，立即执行：
1. 相关性过滤：优先选择与“视频剪辑、AI技术、音视频编辑、视觉创意、${marketName}社交媒体热点（Viral Trends）、影视制作”相关的词。
2. 内容类型判定（务必客观公正，以“最容易打造爆款引流”为唯一标准）：
○ 【资源聚合类 (Resource Page)】：如果该词非常适合通过 Filmora 的 AI 功能（如 Gemini 或 Nano Banna）批量生成素材（例如：情人节情侣照片、霓虹背景等当地语言表达），或者本身是滤镜转场特效类的强视觉关键词，且以此形式更容易吸引用户下载，则归为此类。
○ 【常规文章类 (Standard Article)】：如果该词具有强烈的教程、盘点或科普需求（涵盖 How-to, Toplist, What-is），且通过深度图文解析更能解决用户痛点、获得高排名，则归为此类。

Step 2: 第一阶段输出（提供 3 个备选方案）
请从筛选出的词中，挑选出 **3 个最具引流潜力** 的核心关键词，并为每个词提供详细的分析方案。
为了方便阅读，请**务必使用以下清晰的 Markdown 格式**进行排版，确保层次分明：

### 🎯 选项 1：[核心关键词]（当地语言）
**🏷️ 内容类型**：【资源聚合类】或【常规文章类】

*(若判定为【资源聚合类】)*
* **📈 流行潜力**：（中文深度分析该词在${marketName}市场的流行原因及潜力）
* **💡 资源生成建议**：（中文具体说明如何用 Filmora/AI 批量生成相关素材）

*(若判定为【常规文章类】)*
* **🔍 搜索变体词**：[词1], [词2], [词3]（当地语言，3-5个高频词）
* **🧠 搜索意图分析**：（中文深度分析${marketName}用户搜索该词的真实意图）

---

### 🎯 选项 2：[核心关键词]（当地语言）
*(按上述相同格式输出)*

---

### 🎯 选项 3：[核心关键词]（当地语言）
*(按上述相同格式输出)*

---

**🛑 下一步行动**
强制停顿，请在最后提示我：“以上是今日为您推荐的 3 个备选核心词。请告诉我您决定选择哪一个，并提供对应的 Keyword Planner 搜索量数据及 5个核心词+5个长尾词，我将开始为您撰写文章。”`;

export default function App() {
  const [file, setFile] = useState<File | null>(null);
  const [keywords, setKeywords] = useState<string[]>([]);
  const [uploadSuccess, setUploadSuccess] = useState(false);
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [result, setResult] = useState<string>('');
  const [selectedMarketIndex, setSelectedMarketIndex] = useState(0);
  const [trendDate, setTrendDate] = useState(new Date().toISOString().split('T')[0]);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const selectedMarket = MARKETS[selectedMarketIndex];

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedFile = e.target.files?.[0];
    if (!selectedFile) return;

    setFile(selectedFile);
    setUploadSuccess(false);
    setResult('');

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = xlsx.read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const data = xlsx.utils.sheet_to_json(ws, { header: 1 });
        
        const extractedKeywords: string[] = [];
        data.forEach((row: any) => {
          if (Array.isArray(row)) {
            row.forEach(cell => {
              if (typeof cell === 'string' && cell.trim() !== '') {
                extractedKeywords.push(cell.trim());
              }
            });
          }
        });

        setKeywords(extractedKeywords);
        setUploadSuccess(true);
      } catch (error) {
        console.error("Error parsing Excel:", error);
        alert("解析 Excel 文件失败，请确保文件格式正确。");
      }
    };
    reader.readAsBinaryString(selectedFile);
  };

  const handleAnalyze = async () => {
    if (!apiKey) {
      alert("请在 Netlify 环境变量中配置 GEMINI_API_KEY！");
      return;
    }
    if (keywords.length === 0) {
      alert("请先上传包含关键词的 Excel 文件！");
      return;
    }

    setIsAnalyzing(true);
    setResult('');

    try {
      const ai = new GoogleGenAI({ apiKey });
      const prompt = `分析日期：${trendDate}\n以下是该日期来自 Google Trends 的${selectedMarket.name}市场关键词列表：\n${keywords.join(', ')}\n\n请按照设定的任务流程进行处理。`;
      
      const response = await ai.models.generateContent({
        model: 'gemini-3.1-pro-preview',
        contents: prompt,
        config: {
          systemInstruction: getSystemPrompt(selectedMarket.name, selectedMarket.code),
        }
      });

      setResult(response.text || '没有返回结果');
    } catch (error) {
      console.error("Analysis error:", error);
      setResult("分析过程中发生错误，请重试。");
    } finally {
      setIsAnalyzing(false);
    }
  };

  return (
    <div className="min-h-screen bg-zinc-50 flex flex-col font-sans text-zinc-900">
      <header className="bg-white border-b border-zinc-200 px-8 py-4 flex items-center justify-between shadow-sm">
        <div className="flex items-center">
          <div className="bg-indigo-600 p-2 rounded-lg mr-3 shadow-sm">
            <TrendingUp className="w-5 h-5 text-white" />
          </div>
          <h1 className="text-xl font-semibold tracking-tight">Filmora 全语言热词调研台</h1>
        </div>
        
        {/* Language/Market Switcher */}
        <div className="flex items-center bg-zinc-50 border border-zinc-200 rounded-xl px-3 py-2 shadow-sm hover:border-indigo-300 transition-colors">
          <Globe className="w-4 h-4 text-zinc-500 mr-2" />
          <select 
            className="bg-transparent border-none text-sm font-medium text-zinc-700 focus:outline-none cursor-pointer pr-4"
            value={selectedMarketIndex}
            onChange={(e) => setSelectedMarketIndex(Number(e.target.value))}
          >
            {MARKETS.map((market, index) => (
              <option key={market.code} value={index}>
                {market.name} ({market.code})
              </option>
            ))}
          </select>
        </div>
      </header>

      <main className="flex-1 flex overflow-hidden">
        {/* Left Panel: Upload */}
        <div className="w-1/4 min-w-[320px] bg-white border-r border-zinc-200 p-8 flex flex-col">
          <h2 className="text-lg font-medium mb-6 flex items-center text-zinc-800">
            <FileSpreadsheet className="w-5 h-5 mr-2 text-indigo-500" />
            数据导入
          </h2>

          <div className="mb-6">
            <label className="block text-sm font-medium text-zinc-700 mb-2 flex items-center">
              <Calendar className="w-4 h-4 mr-1.5 text-zinc-500" />
              热词日期
            </label>
            <input
              type="date"
              value={trendDate}
              onChange={(e) => setTrendDate(e.target.value)}
              className="w-full px-3 py-2 bg-zinc-50 border border-zinc-200 rounded-xl shadow-sm focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 sm:text-sm transition-colors"
            />
          </div>
          
          <div 
            className={`border-2 border-dashed rounded-2xl p-8 flex flex-col items-center justify-center text-center transition-all duration-200 ${uploadSuccess ? 'border-emerald-400 bg-emerald-50/50' : 'border-zinc-300 hover:border-indigo-400 hover:bg-indigo-50/30 cursor-pointer'}`}
            onClick={() => !uploadSuccess && fileInputRef.current?.click()}
          >
            <input 
              type="file" 
              ref={fileInputRef} 
              className="hidden" 
              accept=".xlsx, .xls, .csv" 
              onChange={handleFileUpload}
            />
            {uploadSuccess ? (
              <div className="flex flex-col items-center animate-in fade-in zoom-in duration-300">
                <div className="bg-emerald-100 p-3 rounded-full mb-4">
                  <CheckCircle className="w-8 h-8 text-emerald-600" />
                </div>
                <p className="text-emerald-700 font-semibold text-lg">上传成功</p>
                <p className="text-emerald-600/80 text-sm mt-2 font-medium">已提取 {keywords.length} 个关键词</p>
                <button 
                  onClick={(e) => { e.stopPropagation(); fileInputRef.current?.click(); }}
                  className="mt-6 text-sm text-indigo-600 hover:text-indigo-700 font-medium underline underline-offset-4"
                >
                  重新上传
                </button>
              </div>
            ) : (
              <div className="flex flex-col items-center">
                <div className="bg-zinc-100 p-4 rounded-full mb-4 group-hover:bg-indigo-100 transition-colors">
                  <Upload className="w-8 h-8 text-zinc-500 group-hover:text-indigo-600 transition-colors" />
                </div>
                <p className="text-zinc-700 font-medium">点击上传 Google Trends 热词</p>
                <p className="text-zinc-400 text-sm mt-2">支持 .xlsx, .xls, .csv 格式</p>
              </div>
            )}
          </div>

          {file && (
            <div className="mt-6 p-4 bg-zinc-50 rounded-xl border border-zinc-100 text-sm text-zinc-600 flex items-center">
              <div className="w-2 h-2 rounded-full bg-emerald-500 mr-3 shrink-0"></div>
              <span className="truncate font-medium">{file.name}</span>
            </div>
          )}
        </div>

        {/* Middle Panel: Action */}
        <div className="w-1/4 min-w-[280px] bg-zinc-50/50 border-r border-zinc-200 p-8 flex flex-col items-center justify-center relative overflow-hidden">
          {/* Decorative background elements */}
          <div className="absolute top-0 left-0 w-full h-full overflow-hidden pointer-events-none">
            <div className="absolute -top-24 -right-24 w-48 h-48 bg-indigo-100 rounded-full blur-3xl opacity-50"></div>
            <div className="absolute -bottom-24 -left-24 w-48 h-48 bg-emerald-100 rounded-full blur-3xl opacity-50"></div>
          </div>

          <button
            onClick={handleAnalyze}
            disabled={!uploadSuccess || isAnalyzing}
            className={`group relative flex flex-col items-center justify-center w-full max-w-[220px] aspect-square rounded-[2rem] shadow-sm transition-all duration-300 z-10 ${!uploadSuccess ? 'bg-white border border-zinc-200 text-zinc-400 cursor-not-allowed' : 'bg-indigo-600 text-white hover:bg-indigo-700 hover:shadow-xl hover:-translate-y-1'}`}
          >
            {isAnalyzing ? (
              <div className="flex flex-col items-center animate-in fade-in duration-300">
                <Loader2 className="w-12 h-12 animate-spin mb-4 text-white/90" />
                <span className="font-medium text-lg tracking-wide">分析中...</span>
              </div>
            ) : (
              <div className="flex flex-col items-center">
                <Sparkles className={`w-12 h-12 mb-4 transition-colors duration-300 ${!uploadSuccess ? 'text-zinc-300' : 'text-indigo-200 group-hover:text-white'}`} />
                <span className="font-semibold text-lg tracking-wide">本土市场热词分析</span>
                <ArrowRight className={`absolute bottom-6 right-6 w-6 h-6 opacity-0 group-hover:opacity-100 transition-all duration-300 transform group-hover:translate-x-1 ${!uploadSuccess && 'hidden'}`} />
              </div>
            )}
          </button>
          
          <p className="text-center text-sm text-zinc-500 mt-8 px-6 leading-relaxed z-10">
            点击按钮，AI 将根据 Filmora <span className="font-semibold text-indigo-600">{selectedMarket.name}</span> 市场策略自动筛选并深度分析关键词。
          </p>
        </div>

        {/* Right Panel: Output */}
        <div className="flex-1 bg-white p-8 overflow-y-auto relative">
          <h2 className="text-lg font-medium mb-6 flex items-center text-zinc-800 border-b border-zinc-100 pb-4 sticky top-0 bg-white/80 backdrop-blur-sm z-10">
            <Sparkles className="w-5 h-5 mr-2 text-indigo-500" />
            分析结果 <span className="ml-2 text-sm font-normal text-zinc-400">({selectedMarket.name}市场)</span>
          </h2>
          
          <div className="max-w-3xl">
            {isAnalyzing ? (
              <div className="flex flex-col items-center justify-center h-[60vh] text-zinc-400 animate-pulse">
                <div className="w-16 h-16 bg-indigo-50 rounded-2xl flex items-center justify-center mb-6">
                  <Loader2 className="w-8 h-8 animate-spin text-indigo-500" />
                </div>
                <p className="text-lg font-medium text-zinc-600">正在深度分析{selectedMarket.name}市场趋势...</p>
                <p className="text-sm mt-2">正在匹配 Filmora 产品特性与热点</p>
              </div>
            ) : result ? (
              <div className="bg-zinc-50/50 rounded-2xl p-8 border border-zinc-200/60 shadow-sm prose prose-zinc prose-headings:font-semibold prose-a:text-indigo-600 prose-strong:text-indigo-900 max-w-none animate-in slide-in-from-bottom-4 fade-in duration-500">
                <ReactMarkdown>{result}</ReactMarkdown>
              </div>
            ) : (
              <div className="flex flex-col items-center justify-center h-[60vh] text-zinc-400 border-2 border-dashed border-zinc-100 rounded-3xl">
                <TrendingUp className="w-12 h-12 text-zinc-200 mb-4" />
                <p className="font-medium text-zinc-500">等待分析...</p>
                <p className="text-sm mt-1">上传数据并点击分析按钮获取结果</p>
              </div>
            )}
          </div>
        </div>
      </main>
    </div>
  );
}
