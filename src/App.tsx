import { useState, useRef } from 'react';
import { 
  Upload, 
  FileText, 
  Sparkles, 
  Download, 
  Loader2, 
  Image as ImageIcon,
  X,
  CheckCircle2,
  Workflow,
  AlertCircle
} from 'lucide-react';
import { 
  Card, 
  CardContent, 
  CardDescription, 
  CardHeader, 
  CardTitle,
  CardFooter
} from '@/components/ui/card';
import { Button } from '@/components/ui/button';
import { Badge } from '@/components/ui/badge';
import { 
  Table, 
  TableBody, 
  TableCell, 
  TableHead, 
  TableHeader, 
  TableRow 
} from '@/components/ui/table';
import { Textarea } from '@/components/ui/textarea';
import { Label } from '@/components/ui/label';
import { ScrollArea } from '@/components/ui/scroll-area';
import { motion, AnimatePresence } from 'motion/react';
import { GoogleGenAI, Type } from "@google/genai";
import * as XLSX from 'xlsx';
import { GeneratedTestCase, Priority } from './types';

const PRIORITY_COLORS: Record<Priority, string> = {
  '低': 'bg-slate-100 text-slate-700',
  '中': 'bg-blue-100 text-blue-700',
  '高': 'bg-orange-100 text-orange-700',
  '紧急': 'bg-red-100 text-red-700'
};

export default function App() {
  const [mode, setMode] = useState<'prototype' | 'flowchart'>('prototype');
  const [image, setImage] = useState<string | null>(null);
  const [imageMimeType, setImageMimeType] = useState<string>('');
  const [description, setDescription] = useState('');
  const [isGenerating, setIsGenerating] = useState(false);
  const [testCases, setTestCases] = useState<GeneratedTestCase[]>([]);
  const [error, setError] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleImageUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      const reader = new FileReader();
      reader.onloadend = () => {
        const base64String = reader.result as string;
        setImage(base64String.split(',')[1]);
        setImageMimeType(file.type);
      };
      reader.readAsDataURL(file);
    }
  };

  const removeImage = () => {
    setImage(null);
    setImageMimeType('');
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const generateTestCases = async () => {
    if (!image) {
      setError('请先上传原型图');
      return;
    }
    
    setIsGenerating(true);
    setError(null);
    setTestCases([]);

    try {
      const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });
      
      const systemPrompt = mode === 'prototype' 
        ? `你是一名资深软件测试专家。请深度分析这张原型图，并结合以下说明生成极其详尽的测试用例：
           说明：${description || '无额外说明'}
           
           要求：
           1. **全方位覆盖**：包括但不限于核心功能流、UI/UX 交互细节、各种边界值、异常输入（负面测试）、安全性（如敏感信息脱敏）、兼容性以及性能弱点。
           2. **测试点丰富**：请尽可能挖掘所有潜在的测试场景，确保无死角，生成的用例数量应尽可能多且全面。
           3. **步骤详尽**：每个用例的步骤必须清晰、可执行，预期结果必须具体且可验证。
           4. **优先级准确**：根据业务影响度合理分配优先级。`
        : `你是一名资深软件测试专家。请深度分析这张流程图，识别所有的起始点、决策节点、处理过程、子流程和结束点，并结合以下说明生成极其详尽的测试用例：
           说明：${description || '无额外说明'}
           
           要求：
           1. **路径全覆盖**：必须包含主路径（Happy Path）、所有可能的分支路径（Alternative Paths）、循环路径以及所有的异常/错误处理路径。
           2. **逻辑深度**：针对每个决策节点，生成正向和反向的测试场景。
           3. **数据驱动**：考虑不同输入数据对流程走向的影响。
           4. **步骤详尽**：每个用例的步骤必须清晰描述流程跳转，预期结果必须明确指向流程的最终状态或输出。
           5. **测试场景丰富**：请尽可能生成更多的测试场景以确保逻辑严密性。`;

      const response = await ai.models.generateContent({
        model: "gemini-3-flash-preview",
        contents: {
          parts: [
            {
              inlineData: {
                data: image,
                mimeType: imageMimeType
              }
            },
            {
              text: systemPrompt
            }
          ]
        },
        config: {
          responseMimeType: "application/json",
          responseSchema: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                id: { type: Type.STRING },
                title: { type: Type.STRING },
                description: { type: Type.STRING },
                steps: { 
                  type: Type.ARRAY,
                  items: { type: Type.STRING }
                },
                expectedResult: { type: Type.STRING },
                priority: { 
                  type: Type.STRING,
                  enum: ['低', '中', '高', '紧急']
                }
              },
              required: ['id', 'title', 'description', 'steps', 'expectedResult', 'priority']
            }
          }
        }
      });

      const result = JSON.parse(response.text || '[]');
      setTestCases(result);
    } catch (err) {
      console.error("Generation Error:", err);
      setError('生成失败，请检查网络或 API 配置后重试。');
    } finally {
      setIsGenerating(false);
    }
  };

  const exportToExcel = () => {
    if (testCases.length === 0) return;

    const data = testCases.map(tc => ({
      '用例编号': tc.id,
      '标题': tc.title,
      '描述': tc.description,
      '测试步骤': tc.steps.join('\n'),
      '预期结果': tc.expectedResult,
      '优先级': tc.priority
    }));

    const worksheet = XLSX.utils.json_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "测试用例");
    
    // Set column widths
    const wscols = [
      { wch: 10 },
      { wch: 30 },
      { wch: 40 },
      { wch: 50 },
      { wch: 40 },
      { wch: 10 }
    ];
    worksheet['!cols'] = wscols;

    XLSX.writeFile(workbook, `测试用例_${new Date().getTime()}.xlsx`);
  };

  return (
    <div className="min-h-screen bg-[#f8fafc] flex flex-col font-sans text-slate-900">
      {/* Header */}
      <header className="h-16 bg-white border-b border-slate-200 flex items-center justify-between px-8 sticky top-0 z-10 shadow-sm">
        <div className="flex items-center gap-3">
          <div className="w-10 h-10 bg-indigo-600 rounded-xl flex items-center justify-center text-white shadow-lg shadow-indigo-100">
            <Sparkles size={24} />
          </div>
          <div>
            <h1 className="text-xl font-bold tracking-tight text-slate-800">AI 原型测绘</h1>
            <p className="text-[10px] text-slate-400 uppercase tracking-widest font-semibold">AI Prototype Tester</p>
          </div>
        </div>
        <div className="flex items-center gap-4">
          {testCases.length > 0 && (
            <Button 
              variant="outline" 
              onClick={exportToExcel}
              className="border-indigo-200 text-indigo-700 hover:bg-indigo-50"
            >
              <Download className="mr-2" size={18} />
              导出 Excel
            </Button>
          )}
          <div className="w-8 h-8 rounded-full bg-indigo-100 border border-indigo-200 flex items-center justify-center text-indigo-700 font-bold text-xs">
            QA
          </div>
        </div>
      </header>

      <main className="flex-1 p-8 max-w-7xl mx-auto w-full grid grid-cols-1 lg:grid-cols-12 gap-8">
        {/* Left Column: Input */}
        <div className="lg:col-span-5 space-y-6">
          <div className="flex p-1 bg-slate-100 rounded-xl gap-1">
            <button
              onClick={() => setMode('prototype')}
              className={`flex-1 flex items-center justify-center gap-2 py-2.5 rounded-lg text-sm font-medium transition-all ${
                mode === 'prototype' 
                  ? 'bg-white text-indigo-600 shadow-sm' 
                  : 'text-slate-500 hover:text-slate-700 hover:bg-slate-200/50'
              }`}
            >
              <ImageIcon size={16} />
              原型图分析
            </button>
            <button
              onClick={() => setMode('flowchart')}
              className={`flex-1 flex items-center justify-center gap-2 py-2.5 rounded-lg text-sm font-medium transition-all ${
                mode === 'flowchart' 
                  ? 'bg-white text-indigo-600 shadow-sm' 
                  : 'text-slate-500 hover:text-slate-700 hover:bg-slate-200/50'
              }`}
            >
              <Workflow size={16} />
              流程图分析
            </button>
          </div>

          <Card className="border-none shadow-md overflow-hidden">
            <CardHeader className="bg-white border-b border-slate-100">
              <CardTitle className="text-lg flex items-center gap-2">
                {mode === 'prototype' ? <ImageIcon className="text-indigo-600" size={20} /> : <Workflow className="text-indigo-600" size={20} />}
                上传{mode === 'prototype' ? '原型图' : '流程图'}
              </CardTitle>
              <CardDescription>
                {mode === 'prototype' 
                  ? '上传功能原型或 UI 设计图，AI 将自动识别并生成用例。' 
                  : '上传业务流程图或逻辑图，AI 将自动识别路径并生成用例。'}
              </CardDescription>
            </CardHeader>
            <CardContent className="p-6">
              {!image ? (
                <div 
                  onClick={() => fileInputRef.current?.click()}
                  className="border-2 border-dashed border-slate-200 rounded-2xl p-12 flex flex-col items-center justify-center gap-4 hover:border-indigo-400 hover:bg-indigo-50/30 transition-all cursor-pointer group"
                >
                  <div className="w-16 h-16 bg-slate-50 rounded-full flex items-center justify-center text-slate-400 group-hover:text-indigo-500 group-hover:bg-indigo-50 transition-colors">
                    <Upload size={32} />
                  </div>
                  <div className="text-center">
                    <p className="font-semibold text-slate-700">点击或拖拽上传</p>
                    <p className="text-sm text-slate-400">支持 PNG, JPG, WebP</p>
                  </div>
                  <input 
                    type="file" 
                    ref={fileInputRef} 
                    onChange={handleImageUpload} 
                    accept="image/*" 
                    className="hidden" 
                  />
                </div>
              ) : (
                <div className="relative rounded-xl overflow-hidden border border-slate-200 shadow-sm group">
                  <img 
                    src={`data:${imageMimeType};base64,${image}`} 
                    alt="Prototype" 
                    className="w-full h-auto max-h-[400px] object-contain bg-slate-100"
                  />
                  <button 
                    onClick={removeImage}
                    className="absolute top-3 right-3 w-8 h-8 bg-white/90 backdrop-blur rounded-full flex items-center justify-center text-slate-600 hover:text-red-600 shadow-md transition-colors"
                  >
                    <X size={18} />
                  </button>
                </div>
              )}
            </CardContent>
          </Card>

          <Card className="border-none shadow-md">
            <CardHeader className="bg-white border-b border-slate-100">
              <CardTitle className="text-lg flex items-center gap-2">
                <FileText className="text-indigo-600" size={20} />
                需求说明
              </CardTitle>
              <CardDescription>补充功能逻辑、业务规则或特殊测试点。</CardDescription>
            </CardHeader>
            <CardContent className="p-6">
              <Textarea 
                placeholder="例如：登录页面需要支持图形验证码，密码必须包含大写字母..."
                className="min-h-[120px] resize-none border-slate-200 focus:ring-indigo-500"
                value={description}
                onChange={(e) => setDescription(e.target.value)}
              />
            </CardContent>
            <CardFooter className="bg-slate-50/50 p-6">
              <Button 
                onClick={generateTestCases}
                disabled={isGenerating || !image}
                className="w-full bg-indigo-600 hover:bg-indigo-700 h-12 text-lg font-semibold shadow-lg shadow-indigo-100"
              >
                {isGenerating ? (
                  <>
                    <Loader2 className="animate-spin mr-2" size={20} />
                    AI 正在深度分析中...
                  </>
                ) : (
                  <>
                    <Sparkles className="mr-2" size={20} />
                    生成测试用例
                  </>
                )}
              </Button>
            </CardFooter>
          </Card>

          {error && (
            <motion.div 
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              className="p-4 bg-red-50 border border-red-100 rounded-xl flex items-center gap-3 text-red-700 text-sm"
            >
              <AlertCircle size={18} />
              {error}
            </motion.div>
          )}
        </div>

        {/* Right Column: Results */}
        <div className="lg:col-span-7">
          <Card className="h-full border-none shadow-md flex flex-col">
            <CardHeader className="bg-white border-b border-slate-100 flex flex-row items-center justify-between">
              <div>
                <CardTitle className="text-lg">生成的测试用例</CardTitle>
                <CardDescription>
                  {testCases.length > 0 ? `共生成 ${testCases.length} 条用例` : '等待生成...'}
                </CardDescription>
              </div>
              {testCases.length > 0 && (
                <Badge variant="outline" className="bg-green-50 text-green-700 border-green-200">
                  <CheckCircle2 size={12} className="mr-1" />
                  生成成功
                </Badge>
              )}
            </CardHeader>
            <CardContent className="flex-1 p-0 overflow-hidden">
              <ScrollArea className="h-[calc(100vh-280px)]">
                {testCases.length > 0 ? (
                  <div className="p-6">
                    <Table>
                      <TableHeader>
                        <TableRow className="hover:bg-transparent border-slate-100">
                          <TableHead className="w-[80px]">ID</TableHead>
                          <TableHead>测试标题</TableHead>
                          <TableHead className="w-[100px]">优先级</TableHead>
                        </TableRow>
                      </TableHeader>
                      <TableBody>
                        {testCases.map((tc) => (
                          <TableRow key={tc.id} className="group border-slate-50">
                            <TableCell className="font-mono text-xs text-slate-400">{tc.id}</TableCell>
                            <TableCell>
                              <div className="space-y-1">
                                <p className="font-semibold text-slate-800">{tc.title}</p>
                                <p className="text-xs text-slate-500 line-clamp-1">{tc.description}</p>
                                <div className="hidden group-hover:block pt-2 animate-in fade-in slide-in-from-top-1 duration-200">
                                  <div className="bg-slate-50 p-3 rounded-lg space-y-2">
                                    <p className="text-[10px] font-bold text-slate-400 uppercase tracking-wider">测试步骤</p>
                                    <ul className="text-xs space-y-1 list-decimal list-inside text-slate-600">
                                      {tc.steps.map((step, i) => <li key={i}>{step}</li>)}
                                    </ul>
                                    <p className="text-[10px] font-bold text-slate-400 uppercase tracking-wider pt-1">预期结果</p>
                                    <p className="text-xs text-indigo-600 font-medium">{tc.expectedResult}</p>
                                  </div>
                                </div>
                              </div>
                            </TableCell>
                            <TableCell>
                              <Badge variant="secondary" className={`${PRIORITY_COLORS[tc.priority]} border-none`}>
                                {tc.priority}
                              </Badge>
                            </TableCell>
                          </TableRow>
                        ))}
                      </TableBody>
                    </Table>
                  </div>
                ) : (
                  <div className="h-full flex flex-col items-center justify-center p-12 text-center space-y-4 opacity-40">
                    <div className="w-20 h-20 bg-slate-100 rounded-full flex items-center justify-center text-slate-300">
                      <FileText size={40} />
                    </div>
                    <div>
                      <p className="font-semibold text-slate-600">暂无用例</p>
                      <p className="text-sm text-slate-400">在左侧上传原型并点击生成</p>
                    </div>
                  </div>
                )}
              </ScrollArea>
            </CardContent>
          </Card>
        </div>
      </main>
    </div>
  );
}
