
import React, { useState, useRef, useEffect } from 'react';
import { ViewState, Message, Sender } from './types';
import Navigation from './components/Navigation';
import ChatBubble from './components/ChatBubble';
import { 
  generateDeepTutorResponse, 
  generateMathVisual, 
  solveMathProblem, 
  quickExplain, 
  generatePresentationContent,
  generateSlideImage,
  fileToBase64 
} from './services/geminiService';
import { Send, Sparkles, ImagePlus, Loader2, Menu } from 'lucide-react';
import PptxGenJS from 'pptxgenjs';

const App: React.FC = () => {
  const [view, setView] = useState<ViewState>(ViewState.TUTOR);
  const [presentationStep, setPresentationStep] = useState<'TOPIC' | 'COUNT' | 'GENERATING'>('TOPIC');
  const [presentationTopic, setPresentationTopic] = useState('');
  
  const [messages, setMessages] = useState<Record<ViewState, Message[]>>({
    [ViewState.TUTOR]: [{ id: '1', sender: Sender.AI, text: "مرحباً! أنا معلم الرياضيات المتقدم. كيف يمكنني مساعدتك اليوم؟ يمكنك سؤالي عن أي مفهوم رياضي وسأشرحه لك بعمق.", timestamp: Date.now() }],
    [ViewState.VISUALIZER]: [{ id: '1', sender: Sender.AI, text: "صِف شكلاً هندسياً أو مفهماً بيانياً وسأقوم برسمه لك بدقة.", timestamp: Date.now() }],
    [ViewState.SOLVER]: [{ id: '1', sender: Sender.AI, text: "ارفع صورة لمسألة رياضية أو اكتبها وسأقوم بشرح الحل خطوة بخطوة.", timestamp: Date.now() }],
    [ViewState.EXPLORER]: [{ id: '1', sender: Sender.AI, text: "اسألني أي شيء في عالم الرياضيات وسأبحث لك عن أدق المعلومات.", timestamp: Date.now() }],
    [ViewState.PRESENTATION]: [{ id: '1', sender: Sender.AI, text: "مرحباً بك في صانع العروض التقديمية الاحترافي. ما هو الموضوع الذي ترغب في إنشاء عرض عنه؟", timestamp: Date.now() }],
  });

  const [inputText, setInputText] = useState('');
  const [isLoading, setIsLoading] = useState(false);
  const [showMobileNav, setShowMobileNav] = useState(false);
  
  const [visualSize] = useState<"1K" | "2K" | "4K">("1K");
  const [explorerMode, setExplorerMode] = useState<'search' | 'fast'>('search');
  
  const fileInputRef = useRef<HTMLInputElement>(null);
  const messagesEndRef = useRef<HTMLDivElement>(null);

  const scrollToBottom = () => {
    messagesEndRef.current?.scrollIntoView({ behavior: "smooth" });
  };
  useEffect(() => {
    scrollToBottom();
  }, [messages, view]);

  useEffect(() => {
    if (view === ViewState.PRESENTATION && messages[ViewState.PRESENTATION].length <= 1) {
      setPresentationStep('TOPIC');
    }
  }, [view]);

  const addMessage = (viewId: ViewState, msg: Message) => {
    setMessages(prev => ({
      ...prev,
      [viewId]: [...prev[viewId], msg]
    }));
  };

  const handleSendMessage = async () => {
    if (!inputText.trim()) return;
    
    const userMsg: Message = {
      id: Date.now().toString(),
      sender: Sender.USER,
      text: inputText,
      timestamp: Date.now()
    };
    
    addMessage(view, userMsg);
    setInputText('');
    
    if (view === ViewState.PRESENTATION) {
      await handlePresentationFlow(userMsg.text);
    } else {
      await handleStandardFlow(userMsg);
    }
  };

  const handlePresentationFlow = async (input: string) => {
    setIsLoading(true);
    try {
      if (presentationStep === 'TOPIC') {
        setPresentationTopic(input);
        setPresentationStep('COUNT');
        addMessage(ViewState.PRESENTATION, {
          id: Date.now().toString(),
          sender: Sender.AI,
          text: `موضوع ممتاز عن "${input}". كم عدد الشرائح التي تريدها لهذا العرض؟ (يمكنك اختيار رقم بين 5 و 20 شريحة)`,
          timestamp: Date.now()
        });
        setIsLoading(false);
        return;
      }

      if (presentationStep === 'COUNT') {
        const count = Math.min(Math.max(parseInt(input) || 5, 5), 20);
        setPresentationStep('GENERATING');
        addMessage(ViewState.PRESENTATION, {
          id: Date.now().toString(),
          sender: Sender.AI,
          text: `بدأت العمل على عرض تقديمي شامل مكون من ${count} شريحة لـ "${presentationTopic}"... يرجى الانتظار لأن توليد عدد كبير من الشرائح والصور يستغرق وقتاً أطول.`,
          timestamp: Date.now()
        });

        const data = await generatePresentationContent(presentationTopic, count);
        const slidesWithImages = [];
        
        // جاري معالجة الشرائح وتوليد الصور
        for (const slide of data.slides) {
           let imageBase64 = null;
           try {
             if (slide.imageDescription) {
               imageBase64 = await generateSlideImage(slide.imageDescription);
             }
           } catch (e) { console.warn("Failed to generate image for slide:", slide.title); }
           slidesWithImages.push({ ...slide, imageBase64 });
        }

        const pres = new PptxGenJS();
        pres.rtlMode = true;
        pres.layout = 'LAYOUT_16x9';
        
        // Title Slide
        let titleSlide = pres.addSlide();
        titleSlide.background = { color: 'FFFFFF' };
        titleSlide.addText(data.title || presentationTopic, { 
          x: '10%', y: '35%', w: '80%', fontSize: 44, align: 'center', bold: true, color: '1e293b' 
        });
        titleSlide.addText('تم الإنشاء بواسطة MathMind AI - عرض تعليمي متطور', { 
          x: '10%', y: '55%', w: '80%', fontSize: 18, align: 'center', color: '64748b' 
        });

        // Content Slides
        slidesWithImages.forEach(s => {
          let slide = pres.addSlide();
          slide.addText(s.title || '...', { 
            x: 0.5, y: 0.2, w: '90%', fontSize: 28, bold: true, align: 'right', color: '4f46e5' 
          });

          const hasImage = !!s.imageBase64;
          if (hasImage) {
             slide.addImage({ 
               data: s.imageBase64!, 
               x: 0.5, y: 1.0, w: 4.5, h: 3.5,
               sizing: { type: 'contain', w: 4.5, h: 3.5 } 
             });
             
             const bullets = (s.bullets || []).map(b => ({ 
               text: b, 
               options: { fontSize: 18, color: '334155', bullet: true, align: 'right' } 
             }));
             slide.addText(bullets, { 
               x: 5.2, y: 1.0, w: 4.3, h: 3.5, 
               align: 'right', valign: 'top', rtl: true, shrinkText: true 
             });
          } else {
             const bullets = (s.bullets || []).map(b => ({ 
               text: b, 
               options: { fontSize: 22, color: '334155', bullet: true, align: 'right' } 
             }));
             slide.addText(bullets, { 
               x: 1.0, y: 1.2, w: 8.0, h: 3.5, 
               align: 'right', valign: 'top', rtl: true, shrinkText: true 
             });
          }

          if (s.examples && s.examples.length > 0) {
            slide.addText("أمثلة: " + s.examples.join(' | '), { 
              x: 0.5, y: 4.8, w: '90%', fontSize: 14, italic: true, color: '94a3b8', align: 'center' 
            });
          }
          if (s.speakerNotes) slide.addNotes(s.speakerNotes);
        });

        const fileName = `MathMind_${presentationTopic.replace(/\s+/g, '_')}_Full.pptx`;
        await pres.writeFile({ fileName });

        addMessage(ViewState.PRESENTATION, {
          id: Date.now().toString(),
          sender: Sender.AI,
          text: `تم الانتهاء بنجاح من إنشاء عرض تقديمي من ${slidesWithImages.length} شريحة! تم تحميل الملف تلقائياً.`,
          timestamp: Date.now()
        });
        setPresentationStep('TOPIC');
      }
    } catch (error: any) {
      console.error(error);
      addMessage(ViewState.PRESENTATION, {
        id: Date.now().toString(),
        sender: Sender.AI,
        text: `حدث خطأ: ${error.message || "فشل النظام في إنشاء هذا العرض التقديمي الضخم، يرجى تجربة عدد أقل من الشرائح."}`,
        timestamp: Date.now()
      });
      setPresentationStep('TOPIC');
    } finally {
      setIsLoading(false);
    }
  };

  const handleStandardFlow = async (userMsg: Message) => {
    setIsLoading(true);
    try {
      let aiText = '';
      let sources: { uri: string; title: string }[] | undefined;
      
      if (view === ViewState.TUTOR) {
        const history = messages[ViewState.TUTOR].map(m => ({
          role: m.sender === Sender.USER ? 'user' : 'model',
          parts: [{ text: m.text }]
        }));
        history.push({ role: 'user', parts: [{ text: userMsg.text }]});
        aiText = await generateDeepTutorResponse(userMsg.text, history);
      } else if (view === ViewState.VISUALIZER) {
        const imageUrl = await generateMathVisual(userMsg.text, visualSize);
        if (imageUrl) {
          addMessage(view, {
            id: (Date.now() + 1).toString(),
            sender: Sender.AI,
            text: `إليك الرسم التوضيحي لـ "${userMsg.text}":`,
            image: imageUrl,
            timestamp: Date.now()
          });
          setIsLoading(false);
          return;
        } else {
          aiText = "عذراً، لم أتمكن من رسم هذا المفهوم حالياً. حاول بكلمات مختلفة.";
        }
      } else if (view === ViewState.EXPLORER) {
        const result = await quickExplain(userMsg.text, explorerMode === 'search');
        aiText = result.text || "لم أجد معلومات محددة.";
        sources = result.sources;
      } else if (view === ViewState.SOLVER) {
        aiText = await solveMathProblem('', userMsg.text);
      }

      addMessage(view, {
        id: (Date.now() + 1).toString(),
        sender: Sender.AI,
        text: aiText,
        sources,
        timestamp: Date.now()
      });
    } catch (error) {
      console.error(error);
      addMessage(view, {
        id: Date.now().toString(),
        sender: Sender.AI,
        text: "حدث خطأ غير متوقع أثناء المعالجة.",
        timestamp: Date.now()
      });
    } finally {
      setIsLoading(false);
    }
  };

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setIsLoading(true);
    try {
      const base64 = await fileToBase64(file);
      addMessage(view, {
        id: Date.now().toString(),
        sender: Sender.USER,
        text: "تحليل هذه الصورة...",
        image: `data:${file.type};base64,${base64}`,
        timestamp: Date.now()
      });
      const result = await solveMathProblem(base64, "حل هذه المسألة الرياضية بالتفصيل.");
      addMessage(view, {
        id: (Date.now() + 1).toString(),
        sender: Sender.AI,
        text: result,
        timestamp: Date.now()
      });
    } catch (error) {
       console.error(error);
    } finally {
      setIsLoading(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const handleKeyDown = (e: React.KeyboardEvent) => {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      handleSendMessage();
    }
  };

  return (
    <div className="flex h-screen w-full bg-slate-950 text-slate-100 overflow-hidden" dir="rtl">
      <div className="hidden md:block h-full shadow-2xl z-30">
        <Navigation currentView={view} setView={setView} />
      </div>
      {showMobileNav && (
        <div className="fixed inset-0 z-50 bg-slate-950 md:hidden animate-in slide-in-from-right">
          <Navigation currentView={view} setView={setView} onClose={() => setShowMobileNav(false)} />
        </div>
      )}
      <div className="flex-1 flex flex-col h-full relative">
        <div className="md:hidden p-4 border-b border-slate-800 bg-slate-900 flex justify-between items-center z-20">
           <h1 className="font-bold text-lg text-white">MathMind AI</h1>
           <button onClick={() => setShowMobileNav(true)} className="p-2 text-slate-300 border border-slate-700 rounded-lg">
             <Menu size={24} />
           </button>
        </div>
        <div className="p-4 border-b border-slate-800 bg-slate-900/50 backdrop-blur-md z-10 flex items-center justify-between gap-3">
          <h2 className="text-lg font-medium text-slate-200 flex items-center gap-2">
            {view === ViewState.TUTOR && "المعلم الذكي"}
            {view === ViewState.VISUALIZER && "المرسم الهندسي"}
            {view === ViewState.SOLVER && "حل المسائل"}
            {view === ViewState.EXPLORER && "مستكشف المفاهيم"}
            {view === ViewState.PRESENTATION && "صانع العروض"}
          </h2>
          {view === ViewState.EXPLORER && (
            <div className="flex gap-1 bg-slate-800 p-1 rounded-lg border border-slate-700">
              <button onClick={() => setExplorerMode('search')} className={`px-3 py-1 rounded-md text-xs transition-all ${explorerMode === 'search' ? 'bg-indigo-600 text-white shadow-lg' : 'text-slate-400 hover:bg-slate-700'}`}>بحث الويب</button>
              <button onClick={() => setExplorerMode('fast')} className={`px-3 py-1 rounded-md text-xs transition-all ${explorerMode === 'fast' ? 'bg-indigo-900 text-indigo-200' : 'text-slate-400 hover:bg-slate-700'}`}>سريع</button>
            </div>
          )}
        </div>
        <div className="flex-1 overflow-y-auto p-4 md:p-8 space-y-6">
          <div className="max-w-4xl mx-auto space-y-6">
            {messages[view].map((msg) => (
              <ChatBubble key={msg.id} message={msg} />
            ))}
            {isLoading && (
              <div className="flex justify-start w-full animate-pulse">
                <div className="bg-slate-800 px-5 py-4 rounded-2xl rounded-tr-none flex items-center gap-3 text-slate-300 text-sm border border-slate-700 shadow-lg">
                  <Sparkles size={18} className="animate-spin text-indigo-400" />
                  جاري تحليل الطلب وإنتاج أفضل محتوى...
                </div>
              </div>
            )}
            <div ref={messagesEndRef} />
          </div>
        </div>
        <div className="p-4 bg-slate-900/80 backdrop-blur-md border-t border-slate-800">
          <div className="max-w-4xl mx-auto flex items-end gap-3">
            {view === ViewState.SOLVER && (
              <>
                <input type="file" ref={fileInputRef} className="hidden" accept="image/*" onChange={handleFileUpload}/>
                <button 
                  onClick={() => fileInputRef.current?.click()} 
                  className="p-3 rounded-xl bg-slate-800 text-slate-400 hover:text-indigo-400 border border-slate-700 transition-all shadow-lg hover:shadow-indigo-500/10 active:scale-95"
                  title="تحميل صورة"
                >
                  <ImagePlus size={22} />
                </button>
              </>
            )}
            <div className="flex-1 bg-slate-800/80 rounded-2xl border border-slate-700 focus-within:border-indigo-500 transition-all shadow-inner relative overflow-hidden">
              <textarea
                value={inputText}
                onChange={(e) => setInputText(e.target.value)}
                onKeyDown={handleKeyDown}
                placeholder={
                  view === ViewState.PRESENTATION 
                    ? (presentationStep === 'TOPIC' ? "ما هو موضوع العرض؟ (مثال: حساب المثلثات)" : "كم عدد الشرائح؟ (5-20)") 
                    : "اكتب سؤالك هنا (يدعم LaTeX)..."
                }
                className="w-full bg-transparent border-none text-slate-200 px-5 py-4 focus:ring-0 resize-none min-h-[56px] max-h-40 font-sans"
                rows={1}
                dir="rtl"
              />
            </div>
            <button
              onClick={handleSendMessage}
              disabled={isLoading || !inputText.trim()}
              className={`p-4 rounded-2xl transition-all shadow-xl flex items-center justify-center ${isLoading || !inputText.trim() ? 'bg-slate-800 text-slate-600' : 'bg-indigo-600 text-white hover:bg-indigo-500 active:scale-95'}`}
            >
              {isLoading ? <Loader2 size={24} className="animate-spin" /> : <Send size={24} className="rotate-180" />}
            </button>
          </div>
          <div className="max-w-4xl mx-auto mt-2 px-2">
             <p className="text-[10px] text-slate-500 text-center">قد يخطئ الذكاء الاصطناعي أحياناً، يرجى مراجعة النتائج الهامة.</p>
          </div>
        </div>
      </div>
    </div>
  );
};

export default App;
