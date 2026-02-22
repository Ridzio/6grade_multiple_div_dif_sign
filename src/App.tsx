/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState } from 'react';
import { motion, AnimatePresence } from 'motion/react';
import { 
  BookOpen, 
  PenTool, 
  Presentation, 
  CheckCircle2, 
  XCircle, 
  Download, 
  ChevronRight, 
  ChevronLeft,
  RefreshCw,
  Info
} from 'lucide-react';
import pptxgen from 'pptxgenjs';

// --- Types ---

interface Task {
  id: number;
  question: React.ReactNode;
  correctAnswer: string | string[];
  type: 'choice' | 'input';
  options?: string[];
  hint?: string;
}

// --- Components ---

const Fraction: React.FC<{ num: React.ReactNode; den: React.ReactNode; sign?: string }> = ({ num, den, sign }) => (
  <span className="inline-flex items-center mx-1 align-middle">
    {sign && <span className="mr-1">{sign}</span>}
    <span className="flex flex-col items-center">
      <span className="border-b border-slate-400 px-1 text-sm leading-tight">{num}</span>
      <span className="text-sm px-1 leading-tight">{den}</span>
    </span>
  </span>
);

const MathBlock: React.FC<{ children: React.ReactNode }> = ({ children }) => (
  <div className="bg-slate-50 p-4 rounded-xl border border-slate-200 my-4 font-mono text-lg overflow-x-auto">
    {children}
  </div>
);

const RuleBox: React.FC<{ title: string; children: React.ReactNode; color: string }> = ({ title, children, color }) => (
  <div className={`border-l-4 ${color} bg-white p-6 rounded-r-xl shadow-sm mb-6`}>
    <h3 className="text-xl font-bold mb-3 flex items-center gap-2">
      <Info className="w-5 h-5" />
      {title}
    </h3>
    <div className="text-slate-700 leading-relaxed">
      {children}
    </div>
  </div>
);

// --- Main App ---

export default function App() {
  const [activeTab, setActiveTab] = useState<'theory' | 'tasks'>('theory');
  const [currentTaskIndex, setCurrentTaskIndex] = useState(0);
  const [answers, setAnswers] = useState<Record<number, string>>({});
  const [results, setResults] = useState<Record<number, boolean | null>>({});

  const tasks: Task[] = [
    {
      id: 1,
      type: 'choice',
      question: "Выбери верное предложение.",
      options: [
        "При умножении положительного числа на отрицательное в результате получается отрицательное число",
        "При умножении отрицательного числа на положительное в результате получается положительное число"
      ],
      correctAnswer: "При умножении положительного числа на отрицательное в результате получается отрицательное число"
    },
    {
      id: 2,
      type: 'choice',
      question: "Отметь правильное утверждение.",
      options: [
        "При делении отрицательного числа на положительное в результате получается отрицательное число",
        "При делении отрицательного числа на положительное в результате получается положительное число"
      ],
      correctAnswer: "При делении отрицательного числа на положительное в результате получается отрицательное число"
    },
    {
      id: 3,
      type: 'input',
      question: <span>Вычисли: <br/> 8 ⋅ (−4) = ?</span>,
      correctAnswer: "-32"
    },
    {
      id: 4,
      type: 'input',
      question: <span>Вычисли: <br/> −5 ⋅ (−0,4) = ?</span>,
      correctAnswer: "2"
    },
    {
      id: 5,
      type: 'input',
      question: <span>Вычисли: <br/> −4,6 ⋅ 0,02 = ?</span>,
      correctAnswer: "-0,092"
    },
    {
      id: 6,
      type: 'choice',
      question: "Произведение пяти отрицательных чисел есть число...",
      options: ["положительное", "отрицательное"],
      correctAnswer: "отрицательное"
    },
    {
      id: 7,
      type: 'input',
      question: <span>Выполни умножение: <br/> а) −26,82 ⋅ 1 = ? <br/> б) (−1) ⋅ (−193) = ? <br/> (Запиши ответы через точку с запятой)</span>,
      correctAnswer: "-26,82; 193"
    },
    {
      id: 8,
      type: 'input',
      question: <span>Умножь, сначала постарайся сократить (ответ — целое число): <br/> <Fraction num="−9" den="10" /> ⋅ (−90) = ?</span>,
      correctAnswer: "81"
    },
    {
      id: 9,
      type: 'input',
      question: <span>Выполни деление (результат — целое число): <br/> −54 : <Fraction num="9" den="10" /> = ?</span>,
      correctAnswer: "-60"
    },
    {
      id: 10,
      type: 'input',
      question: <span>Вычисли значение выражения: <br/> 3 ⋅ (−3) ⋅ (−1) ⋅ (−2) = ?</span>,
      correctAnswer: "-18"
    },
    {
      id: 11,
      type: 'input',
      question: <span>Выполни деление: <br/> 1,89 : (−2,7) = ?</span>,
      correctAnswer: "-0,7"
    },
    {
      id: 12,
      type: 'input',
      question: <span>Найди частное: <br/> (−75,2) : (−0,08) = ?</span>,
      correctAnswer: "940"
    },
    {
      id: 13,
      type: 'input',
      question: <span>Выполни умножение: <br/> −20 ⋅ (−2 <Fraction num="3" den="4" />) = ?</span>,
      correctAnswer: "55"
    },
    {
      id: 14,
      type: 'input',
      question: <span>Вычисли (ответ в виде десятичной дроби): <br/> −6,3 ⋅ (−<Fraction num="1" den="4" />) = ?</span>,
      correctAnswer: "1,575"
    },
    {
      id: 15,
      type: 'input',
      question: <span>Выполни умножение (ответ в виде десятичной дроби): <br/> −0,3 ⋅ (−5 <Fraction num="1" den="3" />) = ?</span>,
      correctAnswer: "1,6"
    },
    {
      id: 16,
      type: 'input',
      question: <span>Выполни деление дроби на отрицательное число и результат сократи: <br/> <Fraction num="9" den="17" /> : (−3) = ?</span>,
      correctAnswer: "-3/17"
    },
    {
      id: 17,
      type: 'input',
      question: <span>Раздели смешанное число на целое (Запиши сокращённую правильную дробь): <br/> −18 <Fraction num="5" den="7" /> : 9 = ?</span>,
      correctAnswer: "-2 5/63"
    },
    {
      id: 18,
      type: 'input',
      question: <span>Выполни деление: <br/> −1 : <Fraction num="1" den="20" /> = ?</span>,
      correctAnswer: "-20"
    },
    {
      id: 19,
      type: 'input',
      question: <span>Выполни деление (ответ в виде десятичной дроби): <br/> 0,048 : (−<Fraction num="1" den="25" />) = ?</span>,
      correctAnswer: "-1,2"
    },
    {
      id: 20,
      type: 'input',
      question: <span>Вычисли (если результат отрицательный, знак «−» запиши в числителе): <br/> (−3 <Fraction num="2" den="7" />) : (−10 <Fraction num="1" den="7" />) = ?</span>,
      correctAnswer: "23/71"
    },
    {
      id: 21,
      type: 'input',
      question: <span>Выполни умножение. Дробь сократи: <br/> −<Fraction num="4" den="5" /> ⋅ <Fraction num="4" den="3" /> ⋅ (−<Fraction num="1" den="28" />) = ?</span>,
      correctAnswer: "4/105"
    },
    {
      id: 22,
      type: 'input',
      question: <span>Выполни действия с дробями. Приведи к несократимой дроби: <br/> <Fraction num="1" den="3" /> : (−<Fraction num="35" den="4" />) ⋅ (−<Fraction num="5" den="5" />) = ?</span>,
      correctAnswer: "4/105"
    },
    {
      id: 23,
      type: 'input',
      question: <span>Реши уравнение: <br/> −42 : |x| = 0,03 − 7,03 <br/> x1 = ?; x2 = ? (меньший корень первым)</span>,
      correctAnswer: "-6; 6"
    },
    {
      id: 24,
      type: 'input',
      question: <span>Реши уравнение: <br/> −14 ⋅ |x| + 3 = −2 <br/> x1 = ?; x2 = ? (меньшее число первым)</span>,
      correctAnswer: "-5/14; 5/14"
    },
    {
      id: 25,
      type: 'input',
      question: <span>Найди неизвестный член пропорции: <br/> <Fraction num="x" den="−1,3" /> = <Fraction num="−5,4" den="−2,6" /> <br/> x = ?</span>,
      correctAnswer: "-2,7"
    }
  ];

  const handleCheck = () => {
    const task = tasks[currentTaskIndex];
    const userAnswer = answers[task.id]?.trim().toLowerCase();
    
    if (!userAnswer) return;

    let isCorrect = false;
    if (Array.isArray(task.correctAnswer)) {
      isCorrect = task.correctAnswer.some(ans => ans.toLowerCase() === userAnswer);
    } else {
      // Basic normalization for math answers (commas vs dots)
      const normalizedUser = userAnswer.replace(',', '.');
      const normalizedCorrect = task.correctAnswer.toLowerCase().replace(',', '.');
      
      // Handle multiple answers separated by semicolon
      if (normalizedCorrect.includes(';')) {
        const userParts = normalizedUser.split(';').map(p => p.trim()).sort();
        const correctParts = normalizedCorrect.split(';').map(p => p.trim()).sort();
        isCorrect = JSON.stringify(userParts) === JSON.stringify(correctParts);
      } else {
        isCorrect = normalizedUser === normalizedCorrect;
      }
    }

    setResults({ ...results, [task.id]: isCorrect });
  };

  const generatePPTX = () => {
    const pres = new pptxgen();
    
    // Title Slide
    let slide = pres.addSlide();
    slide.background = { color: "F1F5F9" };
    slide.addText("Умножение и деление чисел с разными знаками", {
      x: 1, y: 1, w: 8, h: 2,
      fontSize: 36, color: "1E293B", bold: true, align: "center"
    });
    slide.addText("Математика 6 класс", {
      x: 1, y: 3, w: 8, h: 1,
      fontSize: 24, color: "64748B", align: "center"
    });

    // Rule 1: Multiplication different signs
    slide = pres.addSlide();
    slide.addText("Умножение чисел с разными знаками", { x: 0.5, y: 0.5, fontSize: 28, bold: true, color: "0F172A" });
    slide.addText("Чтобы перемножить два числа с разными знаками, надо:\n1. Перемножить модули этих чисел;\n2. Перед полученным числом поставить знак «−».", {
      x: 0.5, y: 1.5, w: 9, fontSize: 20, color: "334155"
    });
    slide.addText("Пример: -25 * 2 = -(25 * 2) = -50", { x: 0.5, y: 4, fontSize: 22, color: "EF4444", italic: true });

    // Rule 2: Multiplication same signs
    slide = pres.addSlide();
    slide.addText("Умножение чисел с одинаковыми знаками", { x: 0.5, y: 0.5, fontSize: 28, bold: true, color: "0F172A" });
    slide.addText("Чтобы перемножить два отрицательных числа, надо перемножить их модули.", {
      x: 0.5, y: 1.5, w: 9, fontSize: 20, color: "334155"
    });
    slide.addText("Пример: -12 * (-3) = 12 * 3 = 36", { x: 0.5, y: 4, fontSize: 22, color: "10B981", italic: true });

    // Rule 3: Division different signs
    slide = pres.addSlide();
    slide.addText("Деление чисел с разными знаками", { x: 0.5, y: 0.5, fontSize: 28, bold: true, color: "0F172A" });
    slide.addText("Чтобы разделить два числа с разными знаками, надо:\n1. Разделить модуль делимого на модуль делителя;\n2. Перед полученным числом поставить знак «−».", {
      x: 0.5, y: 1.5, w: 9, fontSize: 20, color: "334155"
    });
    slide.addText("Пример: -25 : 5 = -5", { x: 0.5, y: 4, fontSize: 22, color: "EF4444", italic: true });

    // Rule 4: Division same signs
    slide = pres.addSlide();
    slide.addText("Деление чисел с одинаковыми знаками", { x: 0.5, y: 0.5, fontSize: 28, bold: true, color: "0F172A" });
    slide.addText("Чтобы разделить отрицательное число на отрицательное, надо разделить модуль делимого на модуль делителя.", {
      x: 0.5, y: 1.5, w: 9, fontSize: 20, color: "334155"
    });
    slide.addText("Пример: -35 : (-7) = 5", { x: 0.5, y: 4, fontSize: 22, color: "10B981", italic: true });

    pres.writeFile({ fileName: "Math_6_Signs.pptx" });
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans selection:bg-indigo-100 selection:text-indigo-900">
      {/* Header */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-10 backdrop-blur-md bg-white/80">
        <div className="max-w-5xl mx-auto px-4 h-16 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 bg-indigo-600 rounded-xl flex items-center justify-center text-white shadow-lg shadow-indigo-200">
              <BookOpen className="w-6 h-6" />
            </div>
            <h1 className="font-bold text-lg hidden sm:block">Математика 6 класс</h1>
          </div>
          
          <nav className="flex gap-1 bg-slate-100 p-1 rounded-lg">
            <button 
              onClick={() => setActiveTab('theory')}
              className={`px-4 py-1.5 rounded-md text-sm font-medium transition-all ${activeTab === 'theory' ? 'bg-white shadow-sm text-indigo-600' : 'text-slate-600 hover:text-slate-900'}`}
            >
              Теория
            </button>
            <button 
              onClick={() => setActiveTab('tasks')}
              className={`px-4 py-1.5 rounded-md text-sm font-medium transition-all ${activeTab === 'tasks' ? 'bg-white shadow-sm text-indigo-600' : 'text-slate-600 hover:text-slate-900'}`}
            >
              Задачник
            </button>
          </nav>

          <button 
            onClick={generatePPTX}
            className="flex items-center gap-2 bg-slate-900 text-white px-4 py-2 rounded-lg text-sm font-medium hover:bg-slate-800 transition-colors"
          >
            <Presentation className="w-4 h-4" />
            <span className="hidden md:inline">Презентация</span>
            <Download className="w-4 h-4" />
          </button>
        </div>
      </header>

      <main className="max-w-4xl mx-auto px-4 py-12">
        <AnimatePresence mode="wait">
          {activeTab === 'theory' ? (
            <motion.div 
              key="theory"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -20 }}
              className="space-y-12"
            >
              <section>
                <h2 className="text-3xl font-black mb-8 tracking-tight text-slate-900">Умножение чисел</h2>
                
                <RuleBox title="Умножение чисел с разными знаками" color="border-red-500">
                  <p className="mb-4">Чтобы перемножить два числа с разными знаками, надо:</p>
                  <ol className="list-decimal list-inside space-y-2 mb-4 ml-2">
                    <li>перемножить модули этих чисел;</li>
                    <li>перед полученным числом поставить знак «−».</li>
                  </ol>
                  <MathBlock>
                    а) −25 ⋅ 2 = −(25 ⋅ 2) = −50;<br/>
                    б) 25 ⋅ (−2) = −(25 ⋅ 2) = −50.
                  </MathBlock>
                  <MathBlock>
                    а) −0,5 ⋅ 1,4 = −(0,5 ⋅ 1,4) = −0,7;<br/>
                    б) 0,01 ⋅ (−7,8) = −(0,01 ⋅ 7,8) = −0,078.
                  </MathBlock>
                  <div className="bg-red-50 p-3 rounded-lg border border-red-100 inline-block font-bold text-red-700">
                    (−) ⋅ (+) = (−) ; (+) ⋅ (−) = (−)
                  </div>
                </RuleBox>

                <RuleBox title="Умножение чисел с одинаковыми знаками" color="border-emerald-500">
                  <p className="mb-4">Чтобы перемножить два отрицательных числа, надо перемножить их модули.</p>
                  <MathBlock>
                    −12 ⋅ (−3) = |−12| ⋅ |−3| = 36.<br/>
                    Обычно пишут так: −12 ⋅ (−3) = 12 ⋅ 3 = 36.
                  </MathBlock>
                  <div className="bg-emerald-50 p-3 rounded-lg border border-emerald-100 inline-block font-bold text-emerald-700">
                    (+) ⋅ (+) = (+) ; (−) ⋅ (−) = (+)
                  </div>
                </RuleBox>
              </section>

              <section>
                <h2 className="text-3xl font-black mb-8 tracking-tight text-slate-900">Деление чисел</h2>
                
                <RuleBox title="Деление чисел с разными знаками" color="border-red-500">
                  <p className="mb-4">Чтобы разделить два числа с разными знаками, надо:</p>
                  <ol className="list-decimal list-inside space-y-2 mb-4 ml-2">
                    <li>разделить модуль делимого на модуль делителя;</li>
                    <li>перед полученным числом поставить знак «−».</li>
                  </ol>
                  <MathBlock>
                    а) −25 : 5 = −(25 : 5) = −5;<br/>
                    б) 25 : (−5) = −(25 : 5) = −5.
                  </MathBlock>
                  <MathBlock>
                    а) −1,4 : 7 = −(1,4 : 7) = −0,2;<br/>
                    б) 0,15 : (−3) = −(0,15 : 3) = −0,05.
                  </MathBlock>
                  <div className="bg-red-50 p-3 rounded-lg border border-red-100 inline-block font-bold text-red-700">
                    (−) : (+) = (−) ; (+) : (−) = (−)
                  </div>
                </RuleBox>

                <RuleBox title="Деление чисел с одинаковыми знаками" color="border-emerald-500">
                  <p className="mb-4">Чтобы разделить отрицательное число на отрицательное (два отрицательных числа), надо разделить модуль делимого на модуль делителя.</p>
                  <MathBlock>
                    −35 : (−7) = |−35| : |−7| = 5.<br/>
                    Обычно пишут так: −35 : (−7) = 35 : 7 = 5.
                  </MathBlock>
                  <div className="bg-emerald-50 p-3 rounded-lg border border-emerald-100 inline-block font-bold text-emerald-700">
                    (+) : (+) = (+) ; (−) : (−) = (+)
                  </div>
                </RuleBox>
              </section>
            </motion.div>
          ) : (
            <motion.div 
              key="tasks"
              initial={{ opacity: 0, x: 20 }}
              animate={{ opacity: 1, x: 0 }}
              exit={{ opacity: 0, x: -20 }}
              className="max-w-2xl mx-auto"
            >
              <div className="mb-8 flex items-center justify-between">
                <div>
                  <h2 className="text-2xl font-bold">Задачник</h2>
                  <p className="text-slate-500">Вопрос {currentTaskIndex + 1} из {tasks.length}</p>
                </div>
                <div className="flex gap-2">
                  <button 
                    disabled={currentTaskIndex === 0}
                    onClick={() => setCurrentTaskIndex(i => i - 1)}
                    className="p-2 rounded-lg border border-slate-200 hover:bg-white disabled:opacity-30 transition-all"
                  >
                    <ChevronLeft className="w-5 h-5" />
                  </button>
                  <button 
                    disabled={currentTaskIndex === tasks.length - 1}
                    onClick={() => setCurrentTaskIndex(i => i + 1)}
                    className="p-2 rounded-lg border border-slate-200 hover:bg-white disabled:opacity-30 transition-all"
                  >
                    <ChevronRight className="w-5 h-5" />
                  </button>
                </div>
              </div>

              <div className="bg-white rounded-2xl p-8 shadow-xl shadow-slate-200/50 border border-slate-100 min-h-[400px] flex flex-col">
                <div className="flex-grow">
                  <div className="text-xl font-medium mb-8 leading-relaxed">
                    {tasks[currentTaskIndex].question}
                  </div>

                  {tasks[currentTaskIndex].type === 'choice' ? (
                    <div className="space-y-3">
                      {tasks[currentTaskIndex].options?.map((option, idx) => (
                        <button
                          key={idx}
                          onClick={() => setAnswers({ ...answers, [tasks[currentTaskIndex].id]: option })}
                          className={`w-full text-left p-4 rounded-xl border-2 transition-all ${
                            answers[tasks[currentTaskIndex].id] === option 
                              ? 'border-indigo-600 bg-indigo-50 text-indigo-700' 
                              : 'border-slate-100 hover:border-slate-200 hover:bg-slate-50'
                          }`}
                        >
                          {option}
                        </button>
                      ))}
                    </div>
                  ) : (
                    <div className="space-y-4">
                      <input 
                        type="text"
                        placeholder="Твой ответ..."
                        value={answers[tasks[currentTaskIndex].id] || ''}
                        onChange={(e) => setAnswers({ ...answers, [tasks[currentTaskIndex].id]: e.target.value })}
                        onKeyDown={(e) => e.key === 'Enter' && handleCheck()}
                        className="w-full p-4 rounded-xl border-2 border-slate-100 focus:border-indigo-600 outline-none transition-all text-lg font-mono"
                      />
                      <p className="text-xs text-slate-400">
                        * Дроби пиши через слэш (например, 1/2), смешанные числа через пробел (например, -2 3/4).
                      </p>
                    </div>
                  )}
                </div>

                <div className="mt-8 pt-8 border-t border-slate-50 flex items-center justify-between">
                  <div className="flex items-center gap-3">
                    {results[tasks[currentTaskIndex].id] === true && (
                      <div className="flex items-center gap-2 text-emerald-600 font-bold">
                        <CheckCircle2 className="w-6 h-6" />
                        Верно!
                      </div>
                    )}
                    {results[tasks[currentTaskIndex].id] === false && (
                      <div className="flex items-center gap-2 text-red-600 font-bold">
                        <XCircle className="w-6 h-6" />
                        Попробуй еще раз
                      </div>
                    )}
                  </div>

                  <div className="flex gap-3">
                    <button 
                      onClick={() => {
                        setAnswers({ ...answers, [tasks[currentTaskIndex].id]: '' });
                        setResults({ ...results, [tasks[currentTaskIndex].id]: null });
                      }}
                      className="p-3 rounded-xl border border-slate-200 hover:bg-slate-50 transition-all text-slate-500"
                      title="Сбросить"
                    >
                      <RefreshCw className="w-5 h-5" />
                    </button>
                    <button 
                      onClick={handleCheck}
                      className="bg-indigo-600 text-white px-8 py-3 rounded-xl font-bold hover:bg-indigo-700 transition-all shadow-lg shadow-indigo-200"
                    >
                      Проверить
                    </button>
                  </div>
                </div>
              </div>

              {/* Progress Bar */}
              <div className="mt-8 flex gap-1">
                {tasks.map((t, idx) => (
                  <div 
                    key={t.id}
                    className={`h-1.5 flex-grow rounded-full transition-all ${
                      idx === currentTaskIndex ? 'bg-indigo-600 w-8' : 
                      results[t.id] === true ? 'bg-emerald-500' :
                      results[t.id] === false ? 'bg-red-400' :
                      'bg-slate-200'
                    }`}
                  />
                ))}
              </div>
            </motion.div>
          )}
        </AnimatePresence>
      </main>

      {/* Footer */}
      <footer className="py-12 border-t border-slate-200 mt-20">
        <div className="max-w-5xl mx-auto px-4 text-center text-slate-400 text-sm">
          <p>© 2026 Интерактивный учебник по математике. 6 класс.</p>
        </div>
      </footer>
    </div>
  );
}
