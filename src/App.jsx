import React, { useState, useCallback, useRef } from 'react';
import { 
  Upload, FileText, CheckCircle, AlertCircle, ChevronDown, ChevronUp, 
  Trash2, Plus, Download, Copy, Zap, ArrowRight, Loader2, Target, Users, TrendingUp, Briefcase, Glasses, CheckSquare
} from 'lucide-react';
import * as mammoth from 'mammoth';
import * as pdfjs from 'pdfjs-dist';
import pdfWorker from 'pdfjs-dist/build/pdf.worker.mjs?url';
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, ExternalHyperlink } from 'docx';
import { saveAs } from 'file-saver';

// Configuração do Worker do PDF.js usando o arquivo local do pacote
pdfjs.GlobalWorkerOptions.workerSrc = pdfWorker;

// Mock responses to simulate API calls since API was temporarily removed
const MOCK_ANALYSIS_RESULT = {
  score: 72,
  resumo: "Seu currículo apresenta uma boa base de experiências, mas carece de foco em resultados quantificáveis e uso adequado de palavras-chave da área.",
  pontosFortes: [
    "Experiência prévia relevante na área",
    "Formação acadêmica bem descrita",
    "Boa consistência na formatação"
  ],
  pontosFracos: [
    "Falta de métricas de impacto",
    "Resumo profissional muito genérico",
    "Baixa densidade de palavras-chave técnicas"
  ],
  melhorias: [
    { titulo: "Adicionar resultados quantificáveis", descricao: "Suas experiências listam apenas responsabilidades. Adicione métricas de sucesso (ex: 'Aumentou as vendas em 20%').", prioridade: "alta" },
    { titulo: "Melhorar o resumo profissional", descricao: "Seu resumo está muito genérico. Foque em sua proposta de valor única e objetivos claros.", prioridade: "alta" }
  ],
  palavrasChave: ["Agile", "Liderança de Equipe", "Gestão de Projetos"],
  palavrasChaveFaltantes: ["KPIs", "Scrum", "Business Intelligence", "Stakeholder Management"],
  comparacaoVaga: {
    scoreATS: 68,
    skillsFaltando: ["Gestão de KPIs", "Metodologia Ágil Scrum", "Inglês Fluente"],
    sugestoes: ["Inclua certificações em metodologias ágeis", "Destaque projetos com análise de dados"],
    compatibilidadeGeral: "Você possui 60% dos requisitos técnicos, mas sua experiência prática compensa a falta de certificações formais."
  },
  visaoRecrutador: {
    feedbackRapido: "Profissional sólido, mas a primeira impressão é de alguém operacional demais.",
    clareza: "Excelente",
    impacto: "Médio",
    legibilidade: "Alta",
    problemasPossiveis: ["Falta de progressão de carreira clara", "Longo período sem atualizações técnicas"]
  },
  planoMelhoria: {
    habilidadesSugeridas: ["Power BI", "Python para Dados", "Green Belt"],
    projetosSugeridos: ["Implementação de dashboard de KPIs", "Case de redução de custos em logística"],
    posicionamento: "Posicione-se como um Especialista em Processos, não apenas um Analista."
  },
  reescritaSugerida: [
    { secao: "Experiência", original: "Responsável pelas vendas da região.", melhorado: "Gerenciou as vendas da região, superando a meta anual em 15% e expandindo a carteira de clientes." }
  ]
};

const MOCK_GENERATED_SUMMARY = "Profissional dedicado e proativo, com sólida experiência em lidar com desafios complexos e entregar resultados consistentes. Habilidade comprovada em trabalho em equipe e adaptação rápida a novas ferramentas e processos. Focado em contribuir com estratégias inovadoras e impulsionar o crescimento organizacional.";
const MOCK_IMPROVED_EXPERIENCE = "• Liderou equipe de 5 pessoas em projetos críticos\n• Otimizou processos reduzindo custos em 15%\n• Implementou nova metodologia de trabalho ágil";

export default function App() {
  const [activeTab, setActiveTab] = useState('analisar'); // 'analisar' | 'construir'
  
  // Tab 1 States
  const [file, setFile] = useState(null);
  const [fileText, setFileText] = useState('');
  const [jobDescription, setJobDescription] = useState('');
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [analysisResult, setAnalysisResult] = useState(null);
  const [loadingText, setLoadingText] = useState('');

  // Tab 2 States
  const [currentStep, setCurrentStep] = useState(1);
  const [isGenerating, setIsGenerating] = useState(false);
  const [cvData, setCvData] = useState({
    pessoal: { nome: '', email: '', telefone: '', linkedin: '', github: '', cidade: '', cargoDesejado: '' },
    resumo: '',
    experiencias: [],
    formacao: [],
    habilidades: [],
    idiomas: []
  });
  const [cvVersionType, setCvVersionType] = useState('corporativo'); // 'corporativo' | 'tech' | 'criativo' | 'estágio'

  const fileInputRef = useRef(null);

  // === HANDLERS TAB 1 ===
  const handleFileChange = async (e) => {
    const selectedFile = e.target.files[0];
    if (!selectedFile) return;
    
    if (selectedFile.size > 5 * 1024 * 1024) {
      alert("O arquivo não deve ultrapassar 5MB.");
      return;
    }
    
    setFile(selectedFile);
    
    try {
      if (selectedFile.name.endsWith('.docx')) {
        const arrayBuffer = await selectedFile.arrayBuffer();
        const result = await mammoth.extractRawText({ arrayBuffer });
        setFileText(result.value);
      } else if (selectedFile.name.endsWith('.pdf')) {
        const arrayBuffer = await selectedFile.arrayBuffer();
        const loadingTask = pdfjs.getDocument({ data: arrayBuffer });
        const pdf = await loadingTask.promise;
        let fullText = "";
        
        for (let i = 1; i <= pdf.numPages; i++) {
          const page = await pdf.getPage(i);
          const textContent = await page.getTextContent();
          const pageText = textContent.items.map(item => item.str).join(" ");
          fullText += pageText + "\n";
        }
        
        if (!fullText.trim()) {
          throw new Error("Não foi possível extrair texto do PDF. O arquivo pode estar vazio ou ser apenas uma imagem.");
        }
        
        setFileText(fullText);
      } else {
        alert("Formato não suportado. Envie um PDF ou DOCX.");
        setFile(null);
      }
    } catch (err) {
      console.error("Erro no processamento do arquivo:", err);
      alert(`Erro ao ler o arquivo: ${err.message || "Erro desconhecido"}`);
      setFile(null);
    }
  };

  const handleAnalyze = async () => {
    if (!fileText) {
      alert("Selecione um arquivo e aguarde a extração do texto.");
      return;
    }
    
    setIsAnalyzing(true);
    setAnalysisResult(null);
    setLoadingText("Enviando para a IA...");
    
    try {
      setTimeout(() => setLoadingText("A IA está lendo seu currículo..."), 1500);
      setTimeout(() => setLoadingText("Identificando pontos de melhoria..."), 3000);
      setTimeout(() => setLoadingText("Gerando relatório estruturado..."), 5000);

      const API_KEY = import.meta.env.VITE_GEMINI_API_KEY;
      
      if (!API_KEY) {
        throw new Error("Chave da API (VITE_GEMINI_API_KEY) não encontrada no .env. Reinicie seu terminal e o comando 'npm run dev'.");
      }

      const prompt = `Você é um especialista em recrutamento e RH com 15 anos de experiência. Analise o currículo abaixo e retorne um JSON com exatamente esta estrutura (sem formatação markdown como \`\`\`json, apenas o objeto JSON puro):
      {
        "score": número (0-100),
        "resumo": "string (2-3 frases sobre o currículo)",
        "pontosFortes": ["string", "string", "string"],
        "pontosFracos": ["string", "string", "string"],
        "melhorias": [{ "titulo": "string", "descricao": "string", "prioridade": "alta|media|baixa" }],
        "palavrasChave": ["string", "string"],
        "palavrasChaveFaltantes": ["string", "string"],
        "comparacaoVaga": {
          "scoreATS": número,
          "skillsFaltando": ["string"],
          "sugestoes": ["string"],
          "compatibilidadeGeral": "string"
        },
        "visaoRecrutador": {
          "feedbackRapido": "string",
          "clareza": "string",
          "impacto": "string",
          "legibilidade": "string",
          "problemasPossiveis": ["string"]
        },
        "planoMelhoria": {
          "habilidadesSugeridas": ["string"],
          "projetosSugeridos": ["string"],
          "posicionamento": "string"
        },
        "reescritaSugerida": [{ "secao": "string", "original": "string", "melhorado": "string" }]
      }
      
      Conteúdo do currículo:
      ${fileText}
      
      ${jobDescription ? `Atenção, analise o currículo focando nesta vaga e gere a seção comparacaoVaga detalhadamente: ${jobDescription}` : 'Como não foi fornecida uma vaga, gere a seção comparacaoVaga baseada no cargo desejado implícito no currículo.'}`;

      const response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-flash-latest:generateContent?key=${API_KEY}`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contents: [{ parts: [{ text: prompt }] }]
        })
      });

      const data = await response.json();
      
      if (data.error) {
        console.error("Erro detalhado da API:", data.error);
        throw new Error(data.error.message || "Erro desconhecido na API do Gemini");
      }
      
      if (!data.candidates || !data.candidates[0]) {
        throw new Error("A IA não retornou uma resposta válida. Verifique se o conteúdo do arquivo é legível.");
      }

      let jsonString = data.candidates[0].content.parts[0].text;
      jsonString = jsonString.replace(/```json/g, '').replace(/```/g, '').trim();
      
      setAnalysisResult(JSON.parse(jsonString));
    } catch (err) {
      console.error("Erro na análise do currículo:", err);
      alert(`Aviso: ${err.message}. Usando dados simulados para demonstração.`);
      setAnalysisResult(MOCK_ANALYSIS_RESULT);
    } finally {
      setIsAnalyzing(false);
    }
  };

  // === HANDLERS TAB 2 ===
  const handleNextStep = () => setCurrentStep(prev => Math.min(prev + 1, 5));
  const handlePrevStep = () => setCurrentStep(prev => Math.max(prev - 1, 1));
  
  const updatePessoal = (field, value) => {
    setCvData(prev => ({ ...prev, pessoal: { ...prev.pessoal, [field]: value } }));
  };

  const addExperience = () => {
    setCvData(prev => ({
      ...prev,
      experiencias: [...prev.experiencias, { id: Date.now(), cargo: '', empresa: '', dataInicio: '', dataFim: '', atual: false, descricao: '' }]
    }));
  };

  const updateExperience = (id, field, value) => {
    setCvData(prev => ({
      ...prev,
      experiencias: prev.experiencias.map(exp => exp.id === id ? { ...exp, [field]: value } : exp)
    }));
  };

  const removeExperience = (id) => {
    setCvData(prev => ({
      ...prev,
      experiencias: prev.experiencias.filter(exp => exp.id !== id)
    }));
  };

  const improveExperienceAI = async (id) => {
    const exp = cvData.experiencias.find(e => e.id === id);
    if (!exp || !exp.descricao.trim()) return alert("Adicione alguma descrição para a IA melhorar.");
    
    setIsGenerating(true);
    try {
      const API_KEY = import.meta.env.VITE_GEMINI_API_KEY;
      if (!API_KEY) throw new Error("Chave da API não encontrada. Reinicie o servidor.");

      const prompt = `Você é um especialista sênior em RH. Melhore a seguinte descrição de experiência profissional, transformando-a em bullet points extremamente fortes e profissionais. 
      FOCO TOTAL EM: Resultados, impacto e métricas. Use verbos de ação poderosos. 
      Exemplo: de "ajudava clientes" para "Atendimento diário de +30 clientes com foco em retenção e experiência."
      Retorne apenas o texto melhorado, sem introduções.

      Descrição original: ${exp.descricao}
      Cargo: ${exp.cargo}
      Empresa: ${exp.empresa}`;
      
      const response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-flash-latest:generateContent?key=${API_KEY}`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contents: [{ parts: [{ text: prompt }] }]
        })
      });
      
      const data = await response.json();
      if (data.error) throw new Error(data.error.message);
      
      const text = data.candidates[0].content.parts[0].text.trim();
      updateExperience(id, 'descricao', text);
    } catch (err) {
      console.error("Erro na API:", err);
      alert(`Aviso: ${err.message}. Usando dados simulados.`);
      updateExperience(id, 'descricao', MOCK_IMPROVED_EXPERIENCE);
    } finally {
      setIsGenerating(false);
    }
  };

  const generateSummaryAI = async () => {
    if (!cvData.pessoal.cargoDesejado) return alert("Preencha o 'Cargo Desejado' no passo 1 primeiro.");
    
    setIsGenerating(true);
    try {
      const API_KEY = import.meta.env.VITE_GEMINI_API_KEY;
      if (!API_KEY) throw new Error("Chave da API não encontrada. Reinicie o servidor.");

      const expText = cvData.experiencias.map(e => `${e.cargo} na ${e.empresa} (${e.descricao})`).join("; ");
      const prompt = `Crie um resumo profissional de 3 a 4 frases para um currículo, focando no cargo desejado de "${cvData.pessoal.cargoDesejado}". Use um tom profissional, destaque qualidades e evite clichês. Baseie-se nestas experiências (se houver): ${expText}. Retorne apenas o texto do resumo.`;
      
      const response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-flash-latest:generateContent?key=${API_KEY}`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contents: [{ parts: [{ text: prompt }] }]
        })
      });
      
      const data = await response.json();
      if (data.error) throw new Error(data.error.message);
      
      const text = data.candidates[0].content.parts[0].text.trim();
      setCvData(prev => ({ ...prev, resumo: text }));
    } catch (err) {
      console.error("Erro na API:", err);
      alert(`Aviso: ${err.message}. Usando dados simulados.`);
      setCvData(prev => ({ ...prev, resumo: MOCK_GENERATED_SUMMARY }));
    } finally {
      setIsGenerating(false);
    }
  };

  const addEducation = () => {
    setCvData(prev => ({
      ...prev,
      formacao: [...prev.formacao, { id: Date.now(), curso: '', instituicao: '', anoConclusao: '', grau: '' }]
    }));
  };

  const updateEducation = (id, field, value) => {
    setCvData(prev => ({
      ...prev,
      formacao: prev.formacao.map(edu => edu.id === id ? { ...edu, [field]: value } : edu)
    }));
  };

  const removeEducation = (id) => {
    setCvData(prev => ({
      ...prev,
      formacao: prev.formacao.filter(edu => edu.id !== id)
    }));
  };

  const handleSkillKeyDown = (e) => {
    if (e.key === 'Enter' && e.target.value.trim()) {
      e.preventDefault();
      const newSkill = e.target.value.trim();
      if (!cvData.habilidades.includes(newSkill)) {
        setCvData(prev => ({ ...prev, habilidades: [...prev.habilidades, newSkill] }));
      }
      e.target.value = '';
    }
  };

  const removeSkill = (skillToRemove) => {
    setCvData(prev => ({ ...prev, habilidades: prev.habilidades.filter(s => s !== skillToRemove) }));
  };

  const addLanguage = () => {
    setCvData(prev => ({
      ...prev,
      idiomas: [...prev.idiomas, { id: Date.now(), idioma: '', nivel: 'Básico' }]
    }));
  };

  const updateLanguage = (id, field, value) => {
    setCvData(prev => ({
      ...prev,
      idiomas: prev.idiomas.map(lang => lang.id === id ? { ...lang, [field]: value } : lang)
    }));
  };

  const removeLanguage = (id) => {
    setCvData(prev => ({
      ...prev,
      idiomas: prev.idiomas.filter(lang => lang.id !== id)
    }));
  };

  const generateCVVersion = async (type) => {
    setIsGenerating(true);
    try {
      const API_KEY = import.meta.env.VITE_GEMINI_API_KEY;
      if (!API_KEY) throw new Error("Chave da API não encontrada.");

      const prompt = `Você é um redator profissional de currículos. Adapte o conteúdo atual para uma versão do tipo "${type}".
      Tipos: 
      - corporativo: Tom sério, foco em liderança e estabilidade.
      - tech: Foco em tecnologias, ferramentas, metodologias ágeis e projetos técnicos.
      - criativo: Linguagem moderna, foco em inovação e portfólio.
      - estágio: Foco em potencial de aprendizado, projetos acadêmicos e vontade de crescer.

      Conteúdo Atual:
      Resumo: ${cvData.resumo}
      Experiências: ${JSON.stringify(cvData.experiencias)}

      Retorne um JSON (apenas o objeto JSON puro) com:
      {
        "resumo": "string adaptada",
        "experiencias": [
          { "id": original_id, "descricao": "descrição adaptada para o tom" }
        ]
      }`;

      const response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-flash-latest:generateContent?key=${API_KEY}`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contents: [{ parts: [{ text: prompt }] }]
        })
      });
      
      const data = await response.json();
      if (data.error) throw new Error(data.error.message);
      
      let jsonString = data.candidates[0].content.parts[0].text;
      jsonString = jsonString.replace(/```json/g, '').replace(/```/g, '').trim();
      const result = JSON.parse(jsonString);

      setCvData(prev => ({
        ...prev,
        resumo: result.resumo,
        experiencias: prev.experiencias.map(exp => {
          const improved = result.experiencias.find(ie => ie.id === exp.id);
          return improved ? { ...exp, descricao: improved.descricao } : exp;
        })
      }));
      alert(`Currículo adaptado para a versão ${type} com sucesso!`);
    } catch (err) {
      console.error("Erro ao gerar versão:", err);
      alert(`Aviso: ${err.message}. Tente novamente.`);
    } finally {
      setIsGenerating(false);
    }
  };

  const downloadDocx = async () => {
    try {
      const doc = new Document({
        sections: [{
          properties: {},
          children: [
            // Header
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                new TextRun({
                  text: (cvData.pessoal.nome || 'SEU NOME').toUpperCase(),
                  bold: true,
                  size: 32,
                  font: "Arial",
                }),
              ],
            }),
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                new TextRun({
                  text: cvData.pessoal.cargoDesejado || 'Cargo Desejado',
                  bold: true,
                  size: 24,
                  color: "6FB03A",
                  font: "Arial",
                }),
              ],
            }),
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { after: 400 },
              children: [
                new TextRun({
                  text: `${cvData.pessoal.email || ''} | ${cvData.pessoal.telefone || ''} | ${cvData.pessoal.cidade || ''}`,
                  size: 20,
                  font: "Arial",
                }),
                ...(cvData.pessoal.linkedin ? [
                  new TextRun({ text: " | ", size: 20, font: "Arial" }),
                  new ExternalHyperlink({
                    children: [
                      new TextRun({
                        text: "LinkedIn",
                        style: "Hyperlink",
                        size: 20,
                        color: "0000FF",
                        underline: {},
                        font: "Arial",
                      }),
                    ],
                    link: cvData.pessoal.linkedin.startsWith('http') ? cvData.pessoal.linkedin : `https://${cvData.pessoal.linkedin}`,
                  }),
                ] : []),
              ],
            }),

            // Resumo
            ...(cvData.resumo ? [
              new Paragraph({
                heading: HeadingLevel.HEADING_2,
                spacing: { before: 200, after: 100 },
                children: [
                  new TextRun({ text: "RESUMO PROFISSIONAL", bold: true, size: 24, font: "Arial" }),
                ],
              }),
              new Paragraph({
                spacing: { after: 200 },
                children: [
                  new TextRun({ text: cvData.resumo, size: 22, font: "Arial" }),
                ],
              }),
            ] : []),

            // Formação
            ...(cvData.formacao.length > 0 ? [
              new Paragraph({
                heading: HeadingLevel.HEADING_2,
                spacing: { before: 200, after: 100 },
                children: [
                  new TextRun({ text: "FORMAÇÃO ACADÊMICA", bold: true, size: 24, font: "Arial" }),
                ],
              }),
              ...cvData.formacao.map(edu => 
                new Paragraph({
                  spacing: { after: 100 },
                  children: [
                    new TextRun({ text: edu.curso, bold: true, size: 22, font: "Arial" }),
                    new TextRun({ text: ` - ${edu.instituicao} (${edu.anoConclusao})`, size: 20, font: "Arial" }),
                  ],
                })
              )
            ] : []),

            // Experiência
            ...(cvData.experiencias.length > 0 ? [
              new Paragraph({
                heading: HeadingLevel.HEADING_2,
                spacing: { before: 200, after: 100 },
                children: [
                  new TextRun({ text: "EXPERIÊNCIA PROFISSIONAL", bold: true, size: 24, font: "Arial" }),
                ],
              }),
              ...cvData.experiencias.flatMap(exp => [
                new Paragraph({
                  spacing: { before: 150 },
                  children: [
                    new TextRun({ text: exp.cargo, bold: true, size: 22, font: "Arial" }),
                    new TextRun({ text: ` | ${exp.empresa}`, size: 22, font: "Arial" }),
                    new TextRun({ text: ` (${exp.dataInicio} - ${exp.atual ? 'Presente' : exp.dataFim})`, size: 20, font: "Arial" }),
                  ],
                }),
                new Paragraph({
                  spacing: { after: 150 },
                  children: [
                    new TextRun({ text: exp.descricao, size: 20, font: "Arial" }),
                  ],
                }),
              ])
            ] : []),

            // Habilidades e Idiomas
            ...(cvData.habilidades.length > 0 || cvData.idiomas.length > 0 ? [
              new Paragraph({
                heading: HeadingLevel.HEADING_2,
                spacing: { before: 200, after: 100 },
                children: [
                  new TextRun({ text: "COMPETÊNCIAS E IDIOMAS", bold: true, size: 24, font: "Arial" }),
                ],
              }),
              ...(cvData.habilidades.length > 0 ? [
                new Paragraph({
                  children: [
                    new TextRun({ text: "Habilidades: ", bold: true, size: 20, font: "Arial" }),
                    new TextRun({ text: cvData.habilidades.join(", "), size: 20, font: "Arial" }),
                  ],
                }),
              ] : []),
              ...(cvData.idiomas.length > 0 ? [
                new Paragraph({
                  children: [
                    new TextRun({ text: "Idiomas: ", bold: true, size: 20, font: "Arial" }),
                    new TextRun({ text: cvData.idiomas.map(l => `${l.idioma} (${l.nivel})`).join(", "), size: 20, font: "Arial" }),
                  ],
                }),
              ] : []),
            ] : []),
          ],
        }],
      });

      const blob = await Packer.toBlob(doc);
      saveAs(blob, `Curriculo_${cvData.pessoal.nome || 'MasterAI'}.docx`);
    } catch (err) {
      console.error("Erro ao gerar DOCX:", err);
      alert("Erro ao gerar o arquivo. Tente novamente.");
    }
  };

  return (
    <div className="min-h-screen flex flex-col">
      {/* HEADER */}
      <header className="sticky top-0 z-50 glass-card border-b border-white/10 px-6 py-4 flex items-center justify-between">
        <div className="flex items-center gap-2">
          <Zap className="text-primary w-6 h-6" />
          <h1 className="text-xl font-bold font-sans">CV <span className="highlight-box text-white font-bold ml-2">MasterAI</span></h1>
        </div>
        <div className="flex bg-white/5 ambiental-shape p-1">
          <button 
            onClick={() => setActiveTab('analisar')}
            className={`px-4 py-2 ambiental-shape text-sm font-medium transition-all ${activeTab === 'analisar' ? 'bg-ambiental-gradient text-white shadow-lg' : 'text-gray-400 hover:text-white'}`}
          >
            Analisar CV
          </button>
          <button 
            onClick={() => setActiveTab('construir')}
            className={`px-4 py-2 ambiental-shape text-sm font-medium transition-all ${activeTab === 'construir' ? 'bg-ambiental-gradient text-white shadow-lg' : 'text-gray-400 hover:text-white'}`}
          >
            Construir CV
          </button>
        </div>
      </header>

      {/* MAIN CONTENT */}
      <main className="flex-1 w-full max-w-4xl mx-auto p-6 md:p-8">
        {activeTab === 'analisar' && (
          <div className="animate-fade-in space-y-8">
            <div className="text-center space-y-4 mb-8">
              <h2 className="text-4xl font-bold">Descubra o potencial do seu currículo</h2>
              <p className="text-gray-400">Nossa IA analisa seu CV e fornece recomendações precisas para você se destacar nos processos seletivos.</p>
            </div>

            <div className="glass-card ambiental-shape p-8 text-center border-dashed border-2 border-white/20 hover:border-primary/50 transition-colors relative">
              <input 
                type="file" 
                ref={fileInputRef}
                onChange={handleFileChange} 
                accept=".pdf,.docx" 
                className="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
              />
              <div className="flex flex-col items-center justify-center space-y-4">
                <div className="w-16 h-16 rounded-full bg-ambiental-gradient/20 flex items-center justify-center">
                  <Upload className="w-8 h-8 text-primary" />
                </div>
                <div>
                  <p className="text-lg font-medium">{file ? file.name : 'Arraste e solte seu currículo aqui'}</p>
                  <p className="text-sm text-gray-400 mt-1">PDF ou DOCX até 5MB</p>
                </div>
              </div>
            </div>

            {file && (
              <div className="space-y-4 animate-fade-in delay-100">
                <div>
                  <label className="block text-sm font-medium text-gray-300 mb-2">Descrição da vaga (Opcional - para análise direcionada)</label>
                  <textarea 
                    value={jobDescription}
                    onChange={(e) => setJobDescription(e.target.value)}
                    placeholder="Cole aqui os requisitos e descrição da vaga..."
                    className="w-full h-24 bg-white/5 border border-white/10 ambiental-shape p-3 text-white placeholder-gray-500 focus:ring-2 focus:ring-primary focus:border-transparent outline-none transition-all resize-none"
                  ></textarea>
                </div>
                
                <button 
                  onClick={handleAnalyze}
                  disabled={isAnalyzing}
                  className="w-full bg-ambiental-gradient hover:opacity-90 text-white py-3 ambiental-shape font-medium flex items-center justify-center gap-2 transition-all hover:scale-[1.02] active:scale-[0.98] disabled:opacity-70 disabled:hover:scale-100"
                >
                  {isAnalyzing ? (
                    <><Loader2 className="w-5 h-5 animate-spin" /> {loadingText}</>
                  ) : (
                    <><Zap className="w-5 h-5" /> Analisar com IA</>
                  )}
                </button>
              </div>
            )}

            {/* RESULTS */}
            {analysisResult && !isAnalyzing && (
              <div className="animate-fade-in space-y-8 mt-12 pb-20">
                
                {/* Header Score & Summary */}
                <div className="flex flex-col md:flex-row items-center gap-6 glass-card p-8 ambiental-shape border-l-4 border-primary">
                  <div className="relative w-32 h-32 flex items-center justify-center shrink-0">
                    <svg className="w-full h-full transform -rotate-90" viewBox="0 0 100 100">
                      <circle cx="50" cy="50" r="42" fill="none" stroke="rgba(255,255,255,0.05)" strokeWidth="10" />
                      <circle 
                        cx="50" cy="50" r="42" fill="none" 
                        stroke={analysisResult.score > 70 ? "var(--color-primary)" : analysisResult.score > 50 ? "#eab308" : "#ef4444"} 
                        strokeWidth="10" 
                        strokeDasharray="264" 
                        strokeDashoffset={264 - (264 * analysisResult.score) / 100}
                        strokeLinecap="round"
                        className="transition-all duration-1000 ease-out"
                      />
                    </svg>
                    <div className="absolute flex flex-col items-center">
                      <span className="text-3xl font-bold">{analysisResult.score}</span>
                      <span className="text-xs text-gray-400">Score Geral</span>
                    </div>
                  </div>
                  <div className="flex-1 text-center md:text-left">
                    <h3 className="text-2xl font-bold mb-3 flex items-center gap-2 justify-center md:justify-start">
                      <FileText className="w-6 h-6 text-primary" /> Análise Profissional
                    </h3>
                    <p className="text-gray-300 leading-relaxed text-lg italic">"{analysisResult.resumo}"</p>
                  </div>
                </div>

                {/* 1. COMPARAÇÃO VAGA (DASHBOARD) */}
                <div className="space-y-4">
                  <h4 className="text-xl font-bold flex items-center gap-2 px-2">
                    <Target className="w-6 h-6 text-primary" /> Comparação com a Vaga
                  </h4>
                  <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                    <div className="glass-card p-6 ambiental-shape flex flex-col items-center justify-center text-center">
                      <div className="text-4xl font-black text-ambiental-gradient mb-1">{analysisResult.comparacaoVaga.scoreATS}%</div>
                      <div className="text-xs uppercase tracking-widest font-bold text-gray-400">Compatibilidade ATS</div>
                    </div>
                    <div className="md:col-span-2 glass-card p-6 ambiental-shape">
                      <h5 className="text-sm font-bold text-gray-400 uppercase mb-3">Resumo de Compatibilidade</h5>
                      <p className="text-gray-200">{analysisResult.comparacaoVaga.compatibilidadeGeral}</p>
                    </div>
                  </div>
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                    <div className="glass-card p-6 ambiental-shape border-t-2 border-red-500/30">
                      <h5 className="font-bold text-red-400 flex items-center gap-2 mb-4">
                        <AlertCircle className="w-4 h-4" /> Skills Faltando
                      </h5>
                      <div className="flex flex-wrap gap-2">
                        {analysisResult.comparacaoVaga.skillsFaltando.map((skill, idx) => (
                          <span key={idx} className="px-3 py-1 bg-red-500/10 border border-red-500/20 ambiental-shape text-xs text-red-200">
                            {skill}
                          </span>
                        ))}
                      </div>
                    </div>
                    <div className="glass-card p-6 ambiental-shape border-t-2 border-primary/30">
                      <h5 className="font-bold text-primary flex items-center gap-2 mb-4">
                        <Zap className="w-4 h-4" /> Sugestões Estratégicas
                      </h5>
                      <ul className="space-y-2">
                        {analysisResult.comparacaoVaga.sugestoes.map((sug, idx) => (
                          <li key={idx} className="text-sm text-gray-300 flex items-start gap-2">
                            <span className="text-primary mt-1">•</span> {sug}
                          </li>
                        ))}
                      </ul>
                    </div>
                  </div>
                </div>

                {/* 2. VISÃO DO RECRUTADOR */}
                <div className="space-y-4">
                  <h4 className="text-xl font-bold flex items-center gap-2 px-2">
                    <Users className="w-6 h-6 text-primary" /> Como um recrutador te enxerga
                  </h4>
                  <div className="glass-card p-8 ambiental-shape bg-white/5 relative overflow-hidden">
                    <div className="absolute top-0 right-0 p-8 opacity-5">
                      <Users className="w-32 h-32" />
                    </div>
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-8 relative z-10">
                      <div className="space-y-6">
                        <div>
                          <label className="text-xs font-bold text-primary uppercase tracking-tighter">Feedback Instantâneo</label>
                          <p className="text-lg text-white font-medium mt-1 leading-snug">{analysisResult.visaoRecrutador.feedbackRapido}</p>
                        </div>
                        <div className="grid grid-cols-3 gap-4">
                          <div className="text-center">
                            <div className="text-xs text-gray-400">Clareza</div>
                            <div className="font-bold text-primary">{analysisResult.visaoRecrutador.clareza}</div>
                          </div>
                          <div className="text-center">
                            <div className="text-xs text-gray-400">Impacto</div>
                            <div className="font-bold text-primary">{analysisResult.visaoRecrutador.impacto}</div>
                          </div>
                          <div className="text-center">
                            <div className="text-xs text-gray-400">Leitura</div>
                            <div className="font-bold text-primary">{analysisResult.visaoRecrutador.legibilidade}</div>
                          </div>
                        </div>
                      </div>
                      <div className="bg-black/20 p-6 ambiental-shape-reverse border border-white/5">
                        <h5 className="text-sm font-bold text-amber-400 flex items-center gap-2 mb-4">
                          <Glasses className="w-4 h-4" /> Possíveis "Red Flags"
                        </h5>
                        <ul className="space-y-3">
                          {analysisResult.visaoRecrutador.problemasPossiveis.map((prob, idx) => (
                            <li key={idx} className="text-sm text-gray-400 flex items-start gap-3">
                              <div className="w-1.5 h-1.5 rounded-full bg-amber-500 mt-1.5 shrink-0"></div>
                              {prob}
                            </li>
                          ))}
                        </ul>
                      </div>
                    </div>
                  </div>
                </div>

                {/* 3. PLANO DE MELHORIA */}
                <div className="space-y-4">
                  <h4 className="text-xl font-bold flex items-center gap-2 px-2">
                    <TrendingUp className="w-6 h-6 text-primary" /> Plano de Melhoria Profissional
                  </h4>
                  <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                    <div className="glass-card p-6 ambiental-shape bg-ambiental-gradient/5 border-primary/20">
                      <h5 className="font-bold text-white mb-4 flex items-center gap-2">
                        <CheckSquare className="w-4 h-4 text-primary" /> Habilidades a Adquirir
                      </h5>
                      <div className="flex flex-col gap-2">
                        {analysisResult.planoMelhoria.habilidadesSugeridas.map((h, idx) => (
                          <div key={idx} className="flex items-center gap-2 text-sm text-gray-300">
                            <Plus className="w-3 h-3 text-primary" /> {h}
                          </div>
                        ))}
                      </div>
                    </div>
                    <div className="glass-card p-6 ambiental-shape bg-ambiental-gradient/5 border-primary/20">
                      <h5 className="font-bold text-white mb-4 flex items-center gap-2">
                        <Briefcase className="w-4 h-4 text-primary" /> Projetos Recomendados
                      </h5>
                      <ul className="space-y-3">
                        {analysisResult.planoMelhoria.projetosSugeridos.map((p, idx) => (
                          <li key={idx} className="text-sm text-gray-300 leading-tight">
                            • {p}
                          </li>
                        ))}
                      </ul>
                    </div>
                    <div className="glass-card p-6 ambiental-shape bg-ambiental-gradient/10 border-primary/40 relative">
                      <div className="absolute -top-3 -right-3 bg-primary text-black text-[10px] font-black px-2 py-1 rounded-full uppercase">Insight</div>
                      <h5 className="font-bold text-white mb-2">Posicionamento</h5>
                      <p className="text-sm text-gray-200 italic">"{analysisResult.planoMelhoria.posicionamento}"</p>
                    </div>
                  </div>
                </div>

                {/* 4. PONTOS FORTES E FRACOS */}
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div className="glass-card p-6 ambiental-shape border-l-4 border-emerald-500">
                    <h4 className="font-bold text-emerald-400 flex items-center gap-2 mb-4">
                      <CheckCircle className="w-4 h-4" /> O que está excelente
                    </h4>
                    <ul className="space-y-2">
                      {analysisResult.pontosFortes.map((ponto, idx) => (
                        <li key={idx} className="flex items-start gap-2 text-sm text-gray-300">
                          <span className="text-emerald-500 mt-0.5">✓</span> {ponto}
                        </li>
                      ))}
                    </ul>
                  </div>
                  <div className="glass-card p-6 ambiental-shape border-l-4 border-red-500">
                    <h4 className="font-bold text-red-400 flex items-center gap-2 mb-4">
                      <AlertCircle className="w-4 h-4" /> O que te prejudica
                    </h4>
                    <ul className="space-y-2">
                      {analysisResult.pontosFracos.map((ponto, idx) => (
                        <li key={idx} className="flex items-start gap-2 text-sm text-gray-300">
                          <span className="text-red-500 mt-0.5">✗</span> {ponto}
                        </li>
                      ))}
                    </ul>
                  </div>
                </div>

                {/* 5. MELHORIAS DETALHADAS */}
                <div className="glass-card p-8 ambiental-shape">
                  <h4 className="text-xl font-bold flex items-center gap-2 mb-6">
                    <Zap className="w-6 h-6 text-primary" /> Check-list de Otimização
                  </h4>
                  <div className="grid grid-cols-1 gap-4">
                    {analysisResult.melhorias.map((melhoria, idx) => (
                      <div key={idx} className="bg-white/5 border border-white/10 ambiental-shape p-5 hover:bg-white/10 transition-colors group">
                        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
                          <div className="flex items-start gap-4">
                            <div className={`w-10 h-10 rounded-full flex items-center justify-center shrink-0 ${
                              melhoria.prioridade === 'alta' ? 'bg-red-500/20 text-red-400' :
                              melhoria.prioridade === 'media' ? 'bg-amber-500/20 text-amber-400' :
                              'bg-blue-500/20 text-blue-400'
                            }`}>
                              {idx + 1}
                            </div>
                            <div>
                              <div className="flex items-center gap-2 mb-1">
                                <h5 className="font-bold text-white">{melhoria.titulo}</h5>
                                <span className={`text-[10px] uppercase font-bold px-2 py-0.5 rounded-full ${
                                  melhoria.prioridade === 'alta' ? 'bg-red-500/20 text-red-400' :
                                  melhoria.prioridade === 'media' ? 'bg-amber-500/20 text-amber-400' :
                                  'bg-blue-500/20 text-blue-400'
                                }`}>
                                  {melhoria.prioridade}
                                </span>
                              </div>
                              <p className="text-sm text-gray-400">{melhoria.descricao}</p>
                            </div>
                          </div>
                          <ArrowRight className="w-5 h-5 text-gray-600 group-hover:text-primary transition-colors hidden md:block" />
                        </div>
                      </div>
                    ))}
                  </div>
                </div>

                {/* 6. PALAVRAS-CHAVE */}
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div className="glass-card p-6 ambiental-shape">
                    <h5 className="text-xs font-bold text-gray-500 uppercase mb-4 tracking-widest">Encontradas no seu CV</h5>
                    <div className="flex flex-wrap gap-2">
                      {analysisResult.palavrasChave.map((kw, idx) => (
                        <span key={idx} className="px-3 py-1 bg-primary/10 border border-primary/20 ambiental-shape text-xs text-primary font-medium">
                          {kw}
                        </span>
                      ))}
                    </div>
                  </div>
                  <div className="glass-card p-6 ambiental-shape">
                    <h5 className="text-xs font-bold text-gray-500 uppercase mb-4 tracking-widest">Faltando para a Vaga</h5>
                    <div className="flex flex-wrap gap-2">
                      {analysisResult.palavrasChaveFaltantes.map((kw, idx) => (
                        <span key={idx} className="px-3 py-1 bg-white/5 border border-white/20 ambiental-shape text-xs text-gray-400">
                          {kw}
                        </span>
                      ))}
                    </div>
                  </div>
                </div>

                {/* 7. SUGESTÕES DE REESCRITA */}
                <div className="glass-card p-8 ambiental-shape bg-ambiental-gradient/5">
                  <h4 className="text-xl font-bold mb-6">Exemplos de Reescrita Estratégica</h4>
                  <div className="space-y-6">
                    {analysisResult.reescritaSugerida.map((sugestao, idx) => (
                      <div key={idx} className="grid grid-cols-1 md:grid-cols-2 gap-6 relative">
                        <div className="absolute top-1/2 left-1/2 -translate-x-1/2 -translate-y-1/2 z-10 hidden md:block">
                          <div className="w-10 h-10 rounded-full bg-background border border-white/10 flex items-center justify-center">
                            <ArrowRight className="w-5 h-5 text-primary" />
                          </div>
                        </div>
                        <div className="bg-red-500/5 border border-red-500/10 ambiental-shape p-5">
                          <p className="text-[10px] text-red-400 font-black uppercase mb-2 tracking-tighter">Versão Original ({sugestao.secao})</p>
                          <p className="text-sm text-gray-400 italic">"{sugestao.original}"</p>
                        </div>
                        <div className="bg-emerald-500/10 border border-emerald-500/20 ambiental-shape p-5 relative">
                          <Zap className="absolute top-4 right-4 w-5 h-5 text-emerald-400 opacity-30" />
                          <p className="text-[10px] text-emerald-400 font-black uppercase mb-2 tracking-tighter">Upgrade MasterAI</p>
                          <p className="text-sm text-white font-medium">"{sugestao.melhorado}"</p>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>

              </div>
            )}

          </div>
        )}

        {activeTab === 'construir' && (
          <div className="animate-fade-in space-y-8">
            {/* PROGRESS BAR */}
            <div className="mb-8">
              <div className="flex justify-between mb-2">
                {['Dados Pessoais', 'Resumo', 'Experiência', 'Formação', 'Preview'].map((stepName, idx) => (
                  <span key={idx} className={`text-xs font-medium ${currentStep >= idx + 1 ? 'text-primary' : 'text-gray-500'}`}>
                    {stepName}
                  </span>
                ))}
              </div>
              <div className="h-2 bg-white/10 rounded-full overflow-hidden">
                <div 
                  className="h-full bg-ambiental-gradient transition-all duration-300 ease-out"
                  style={{ width: `${((currentStep - 1) / 4) * 100}%` }}
                ></div>
              </div>
            </div>

            {/* STEPS */}
            <div className="glass-card p-6 md:p-8 ambiental-shape min-h-[400px]">
              
              {/* STEP 1: Dados Pessoais */}
              {currentStep === 1 && (
                <div className="space-y-4 animate-fade-in">
                  <h3 className="text-2xl font-semibold mb-6">Dados Pessoais</h3>
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                    <div>
                      <label className="block text-sm text-gray-400 mb-1">Nome Completo</label>
                      <input type="text" value={cvData.pessoal.nome} onChange={e => updatePessoal('nome', e.target.value)} className="w-full bg-white/5 border border-white/10 ambiental-shape p-2.5 text-white outline-none focus:border-primary transition-colors" />
                    </div>
                    <div>
                      <label className="block text-sm text-gray-400 mb-1">Cargo Desejado</label>
                      <input type="text" value={cvData.pessoal.cargoDesejado} onChange={e => updatePessoal('cargoDesejado', e.target.value)} className="w-full bg-white/5 border border-white/10 ambiental-shape p-2.5 text-white outline-none focus:border-primary transition-colors" />
                    </div>
                    <div>
                      <label className="block text-sm text-gray-400 mb-1">E-mail</label>
                      <input type="email" value={cvData.pessoal.email} onChange={e => updatePessoal('email', e.target.value)} className="w-full bg-white/5 border border-white/10 ambiental-shape p-2.5 text-white outline-none focus:border-primary transition-colors" />
                    </div>
                    <div>
                      <label className="block text-sm text-gray-400 mb-1">Telefone</label>
                      <input type="text" value={cvData.pessoal.telefone} onChange={e => updatePessoal('telefone', e.target.value)} className="w-full bg-white/5 border border-white/10 ambiental-shape p-2.5 text-white outline-none focus:border-primary transition-colors" />
                    </div>
                    <div>
                      <label className="block text-sm text-gray-400 mb-1">LinkedIn URL</label>
                      <input type="text" value={cvData.pessoal.linkedin} onChange={e => updatePessoal('linkedin', e.target.value)} className="w-full bg-white/5 border border-white/10 ambiental-shape p-2.5 text-white outline-none focus:border-primary transition-colors" />
                    </div>
                    <div>
                      <label className="block text-sm text-gray-400 mb-1">Cidade / Estado</label>
                      <input type="text" value={cvData.pessoal.cidade} onChange={e => updatePessoal('cidade', e.target.value)} className="w-full bg-white/5 border border-white/10 ambiental-shape p-2.5 text-white outline-none focus:border-primary transition-colors" />
                    </div>
                  </div>
                </div>
              )}

              {/* STEP 2: Resumo */}
              {currentStep === 2 && (
                <div className="space-y-4 animate-fade-in">
                  <div className="flex justify-between items-center mb-6">
                    <h3 className="text-2xl font-semibold">Resumo Profissional</h3>
                    <button 
                      onClick={generateSummaryAI}
                      disabled={isGenerating}
                      className="flex items-center gap-2 text-sm bg-ambiental-gradient/20 text-primary hover:bg-ambiental-gradient/30 px-3 py-1.5 ambiental-shape transition-colors"
                    >
                      {isGenerating ? <Loader2 className="w-4 h-4 animate-spin" /> : <Zap className="w-4 h-4" />}
                      Gerar com IA
                    </button>
                  </div>
                  <textarea 
                    value={cvData.resumo}
                    onChange={e => setCvData(prev => ({ ...prev, resumo: e.target.value }))}
                    placeholder="Descreva sua trajetória e objetivos..."
                    className="w-full h-48 bg-white/5 border border-white/10 ambiental-shape p-4 text-white outline-none focus:border-primary transition-colors resize-none"
                  ></textarea>
                </div>
              )}

              {/* STEP 3: Experiências */}
              {currentStep === 3 && (
                <div className="space-y-6 animate-fade-in">
                  <div className="flex justify-between items-center mb-2">
                    <h3 className="text-2xl font-semibold">Experiência Profissional</h3>
                    <button onClick={addExperience} className="flex items-center gap-1 text-sm bg-white/10 hover:bg-white/20 px-3 py-1.5 ambiental-shape transition-colors">
                      <Plus className="w-4 h-4" /> Adicionar
                    </button>
                  </div>

                  {cvData.experiencias.length === 0 && (
                    <p className="text-center text-gray-500 py-8">Nenhuma experiência adicionada.</p>
                  )}

                  {cvData.experiencias.map((exp, idx) => (
                    <div key={exp.id} className="bg-white/5 border border-white/10 ambiental-shape p-5 relative group">
                      <button onClick={() => removeExperience(exp.id)} className="absolute top-4 right-4 text-red-400/50 hover:text-red-400 transition-colors">
                        <Trash2 className="w-4 h-4" />
                      </button>
                      <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-4 pr-6">
                        <div>
                          <label className="block text-xs text-gray-400 mb-1">Cargo</label>
                          <input type="text" value={exp.cargo} onChange={e => updateExperience(exp.id, 'cargo', e.target.value)} className="w-full bg-white/5 border border-white/10 ambiental-shape p-2 text-sm text-white outline-none focus:border-primary" />
                        </div>
                        <div>
                          <label className="block text-xs text-gray-400 mb-1">Empresa</label>
                          <input type="text" value={exp.empresa} onChange={e => updateExperience(exp.id, 'empresa', e.target.value)} className="w-full bg-white/5 border border-white/10 ambiental-shape p-2 text-sm text-white outline-none focus:border-primary" />
                        </div>
                        <div className="grid grid-cols-2 gap-2">
                          <div>
                            <label className="block text-xs text-gray-400 mb-1">Início</label>
                            <input type="month" value={exp.dataInicio} onChange={e => updateExperience(exp.id, 'dataInicio', e.target.value)} className="w-full bg-white/5 border border-white/10 ambiental-shape p-2 text-sm text-white outline-none focus:border-primary" />
                          </div>
                          <div>
                            <label className="block text-xs text-gray-400 mb-1">Fim</label>
                            <input type="month" value={exp.dataFim} disabled={exp.atual} onChange={e => updateExperience(exp.id, 'dataFim', e.target.value)} className="w-full bg-white/5 border border-white/10 ambiental-shape p-2 text-sm text-white outline-none focus:border-primary disabled:opacity-50" />
                          </div>
                        </div>
                        <div className="flex items-center mt-6">
                          <label className="flex items-center gap-2 cursor-pointer text-sm text-gray-300">
                            <input type="checkbox" checked={exp.atual} onChange={e => updateExperience(exp.id, 'atual', e.target.checked)} className="ambiental-shape text-primary focus:ring-primary bg-white/10 border-white/20" />
                            Emprego Atual
                          </label>
                        </div>
                      </div>
                      <div>
                        <div className="flex justify-between items-center mb-1">
                          <label className="block text-xs text-gray-400">Responsabilidades</label>
                          <button onClick={() => improveExperienceAI(exp.id)} className="text-[10px] flex items-center gap-1 text-primary hover:text-primary-hover">
                            <Zap className="w-3 h-3" /> Melhorar com IA
                          </button>
                        </div>
                        <textarea 
                          value={exp.descricao} 
                          onChange={e => updateExperience(exp.id, 'descricao', e.target.value)} 
                          className="w-full h-24 bg-white/5 border border-white/10 ambiental-shape p-2 text-sm text-white outline-none focus:border-primary resize-none"
                          placeholder="Descreva suas atividades..."
                        ></textarea>
                      </div>
                    </div>
                  ))}
                </div>
              )}

              {/* STEP 4: Formação & Habilidades */}
              {currentStep === 4 && (
                <div className="space-y-8 animate-fade-in">
                  
                  {/* Formação */}
                  <div>
                    <div className="flex justify-between items-center mb-4">
                      <h3 className="text-xl font-semibold">Formação Acadêmica</h3>
                      <button onClick={addEducation} className="flex items-center gap-1 text-xs bg-white/10 hover:bg-white/20 px-2 py-1 ambiental-shape transition-colors">
                        <Plus className="w-3 h-3" /> Adicionar
                      </button>
                    </div>
                    {cvData.formacao.map(edu => (
                      <div key={edu.id} className="bg-white/5 border border-white/10 ambiental-shape p-4 mb-3 relative">
                        <button onClick={() => removeEducation(edu.id)} className="absolute top-2 right-2 text-red-400/50 hover:text-red-400"><Trash2 className="w-4 h-4" /></button>
                        <div className="grid grid-cols-2 gap-3 pr-6">
                          <input type="text" placeholder="Curso" value={edu.curso} onChange={e => updateEducation(edu.id, 'curso', e.target.value)} className="w-full bg-white/5 border border-white/10 ambiental-shape p-2 text-sm text-white outline-none focus:border-primary" />
                          <input type="text" placeholder="Instituição" value={edu.instituicao} onChange={e => updateEducation(edu.id, 'instituicao', e.target.value)} className="w-full bg-white/5 border border-white/10 ambiental-shape p-2 text-sm text-white outline-none focus:border-primary" />
                          <input type="text" placeholder="Conclusão ou previsão de termino" value={edu.anoConclusao} onChange={e => updateEducation(edu.id, 'anoConclusao', e.target.value)} className="w-full bg-white/5 border border-white/10 ambiental-shape p-2 text-sm text-white outline-none focus:border-primary" />
                          <select value={edu.grau} onChange={e => updateEducation(edu.id, 'grau', e.target.value)} className="w-full bg-[#1A1A24] border border-white/10 ambiental-shape p-2 text-sm text-white outline-none focus:border-primary">
                            <option value="">Selecione o Grau</option>
                            <option value="Técnico">Técnico</option>
                            <option value="Graduação">Graduação</option>
                            <option value="Pós-graduação">Pós-graduação</option>
                            <option value="Mestrado">Mestrado</option>
                          </select>
                        </div>
                      </div>
                    ))}
                  </div>

                  {/* Habilidades */}
                  <div>
                    <h3 className="text-xl font-semibold mb-2">Habilidades Técnicas</h3>
                    <p className="text-xs text-gray-400 mb-3">Digite a habilidade e pressione Enter</p>
                    <div className="bg-white/5 border border-white/10 ambiental-shape p-3 min-h-[100px]">
                      <div className="flex flex-wrap gap-2 mb-2">
                        {cvData.habilidades.map((skill, idx) => (
                          <span key={idx} className="bg-ambiental-gradient/20 text-primary-200 px-2 py-1 ambiental-shape text-sm flex items-center gap-1 border border-primary/30">
                            {skill}
                            <button onClick={() => removeSkill(skill)} className="hover:text-white"><Trash2 className="w-3 h-3" /></button>
                          </span>
                        ))}
                      </div>
                      <input 
                        type="text" 
                        onKeyDown={handleSkillKeyDown} 
                        placeholder="Adicionar habilidade..." 
                        className="bg-transparent border-none outline-none text-sm w-full text-white placeholder-gray-500"
                      />
                    </div>
                  </div>

                  {/* Idiomas */}
                  <div>
                    <div className="flex justify-between items-center mb-4">
                      <h3 className="text-xl font-semibold">Idiomas</h3>
                      <button onClick={addLanguage} className="flex items-center gap-1 text-xs bg-white/10 hover:bg-white/20 px-2 py-1 ambiental-shape transition-colors">
                        <Plus className="w-3 h-3" /> Adicionar
                      </button>
                    </div>
                    {cvData.idiomas.map(lang => (
                      <div key={lang.id} className="flex gap-3 mb-3 relative pr-8">
                        <input type="text" placeholder="Idioma (Ex: Inglês)" value={lang.idioma} onChange={e => updateLanguage(lang.id, 'idioma', e.target.value)} className="w-1/2 bg-white/5 border border-white/10 ambiental-shape p-2 text-sm text-white outline-none focus:border-primary" />
                        <select value={lang.nivel} onChange={e => updateLanguage(lang.id, 'nivel', e.target.value)} className="w-1/2 bg-[#1A1A24] border border-white/10 ambiental-shape p-2 text-sm text-white outline-none focus:border-primary">
                          <option value="Básico">Básico</option>
                          <option value="Intermediário">Intermediário</option>
                          <option value="Avançado">Avançado</option>
                          <option value="Fluente">Fluente</option>
                          <option value="Nativo">Nativo</option>
                        </select>
                        <button onClick={() => removeLanguage(lang.id)} className="absolute right-0 top-1/2 -translate-y-1/2 text-red-400/50 hover:text-red-400"><Trash2 className="w-4 h-4" /></button>
                      </div>
                    ))}
                  </div>

                </div>
              )}

              {/* STEP 5: Preview */}
              {currentStep === 5 && (
                <div className="space-y-6 animate-fade-in">
                  <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 bg-white/5 p-6 ambiental-shape border border-white/10">
                    <div>
                      <h3 className="text-xl font-bold flex items-center gap-2 mb-1">
                        <Zap className="w-5 h-5 text-primary" /> Versões MasterAI
                      </h3>
                      <p className="text-sm text-gray-400">Adapte o tom e estrutura para diferentes objetivos.</p>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <select 
                        value={cvVersionType}
                        onChange={(e) => setCvVersionType(e.target.value)}
                        className="bg-[#1A1A24] border border-white/10 ambiental-shape px-4 py-2 text-sm text-white outline-none focus:border-primary"
                      >
                        <option value="corporativo">Corporativo</option>
                        <option value="tech">Tech / Programador</option>
                        <option value="criativo">Criativo / Design</option>
                        <option value="estágio">Estágio / Acadêmico</option>
                      </select>
                      <button 
                        onClick={() => generateCVVersion(cvVersionType)}
                        disabled={isGenerating}
                        className="bg-ambiental-gradient hover:opacity-90 px-6 py-2 ambiental-shape text-sm font-bold flex items-center gap-2 transition-all active:scale-95 disabled:opacity-50"
                      >
                        {isGenerating ? <Loader2 className="w-4 h-4 animate-spin" /> : <Zap className="w-4 h-4" />}
                        Gerar Versão
                      </button>
                    </div>
                  </div>

                  <div className="flex justify-between items-center">
                    <h3 className="text-2xl font-semibold">Preview do Currículo</h3>
                    <div className="flex gap-2">
                      <button className="flex items-center gap-2 text-sm bg-white/10 hover:bg-white/20 px-4 py-2 ambiental-shape transition-colors">
                        <Copy className="w-4 h-4" /> Markdown
                      </button>
                      <button 
                        onClick={downloadDocx}
                        className="flex items-center gap-2 text-sm bg-ambiental-gradient hover:opacity-90 px-4 py-2 ambiental-shape transition-colors font-medium text-white"
                      >
                        <Download className="w-4 h-4" /> Baixar DOCX
                      </button>
                    </div>
                  </div>

                  <div className="bg-white text-black p-8 ambiental-shape shadow-xl font-sans text-sm min-h-[600px]">
                    {/* Preview Content */}
                    <header className="border-b-2 border-gray-200 pb-4 mb-6">
                      <h1 className="text-3xl font-bold uppercase text-gray-800">{cvData.pessoal.nome || 'Seu Nome Completo'}</h1>
                      <h2 className="text-xl text-primary font-medium mt-1">{cvData.pessoal.cargoDesejado || 'Cargo Desejado'}</h2>
                      
                      <div className="flex flex-wrap gap-x-4 gap-y-1 mt-3 text-gray-600 text-xs">
                        {cvData.pessoal.email && <span>{cvData.pessoal.email}</span>}
                        {cvData.pessoal.telefone && <span>• {cvData.pessoal.telefone}</span>}
                        {cvData.pessoal.cidade && <span>• {cvData.pessoal.cidade}</span>}
                        {cvData.pessoal.linkedin && <span>• {cvData.pessoal.linkedin}</span>}
                      </div>
                    </header>

                    {cvData.resumo && (
                      <section className="mb-6">
                        <h3 className="text-sm font-bold uppercase text-gray-800 border-b border-gray-200 mb-2 pb-1">Resumo Profissional</h3>
                        <p className="text-gray-700 leading-relaxed whitespace-pre-line">{cvData.resumo}</p>
                      </section>
                    )}

                    {cvData.formacao.length > 0 && (
                      <section className="mb-6">
                        <h3 className="text-sm font-bold uppercase text-gray-800 border-b border-gray-200 mb-3 pb-1">Formação Acadêmica</h3>
                        <div className="space-y-3">
                          {cvData.formacao.map(edu => (
                            <div key={edu.id} className="flex justify-between items-baseline">
                              <div>
                                <h4 className="font-bold text-gray-800">{edu.curso}</h4>
                                <div className="text-gray-600 text-sm">{edu.instituicao} • {edu.grau}</div>
                              </div>
                              <span className="text-xs text-gray-500 font-medium">{edu.anoConclusao}</span>
                            </div>
                          ))}
                        </div>
                      </section>
                    )}

                    {cvData.experiencias.length > 0 && (
                      <section className="mb-6">
                        <h3 className="text-sm font-bold uppercase text-gray-800 border-b border-gray-200 mb-3 pb-1">Experiência Profissional</h3>
                        <div className="space-y-4">
                          {cvData.experiencias.map(exp => (
                            <div key={exp.id}>
                              <div className="flex justify-between items-baseline mb-1">
                                <h4 className="font-bold text-gray-800">{exp.cargo}</h4>
                                <span className="text-xs text-gray-500 font-medium">
                                  {exp.dataInicio} - {exp.atual ? 'Presente' : exp.dataFim}
                                </span>
                              </div>
                              <div className="text-primary font-medium text-sm mb-2">{exp.empresa}</div>
                              <p className="text-gray-700 whitespace-pre-line text-sm">{exp.descricao}</p>
                            </div>
                          ))}
                        </div>
                      </section>
                    )}

                    {(cvData.habilidades.length > 0 || cvData.idiomas.length > 0) && (
                      <section className="mb-6">
                        <h3 className="text-sm font-bold uppercase text-gray-800 border-b border-gray-200 mb-3 pb-1">Competências</h3>
                        <div className="grid grid-cols-2 gap-4">
                          {cvData.habilidades.length > 0 && (
                            <div>
                              <h4 className="font-bold text-gray-700 text-xs uppercase mb-2">Habilidades Técnicas</h4>
                              <p className="text-gray-700 text-sm">{cvData.habilidades.join(', ')}</p>
                            </div>
                          )}
                          {cvData.idiomas.length > 0 && (
                            <div>
                              <h4 className="font-bold text-gray-700 text-xs uppercase mb-2">Idiomas</h4>
                              <ul className="text-gray-700 text-sm">
                                {cvData.idiomas.map(lang => (
                                  <li key={lang.id}>{lang.idioma} - {lang.nivel}</li>
                                ))}
                              </ul>
                            </div>
                          )}
                        </div>
                      </section>
                    )}
                  </div>
                </div>
              )}
            </div>

            {/* NAVIGATION BUTTONS */}
            <div className="flex justify-between mt-6">
              <button 
                onClick={handlePrevStep}
                disabled={currentStep === 1}
                className="px-6 py-2.5 ambiental-shape text-sm font-medium border border-white/20 text-white hover:bg-white/5 disabled:opacity-50 disabled:cursor-not-allowed transition-colors"
              >
                Voltar
              </button>
              {currentStep < 5 && (
                <button 
                  onClick={handleNextStep}
                  className="px-6 py-2.5 ambiental-shape text-sm font-medium bg-ambiental-gradient hover:opacity-90 text-white flex items-center gap-2 transition-all hover:scale-[1.02]"
                >
                  Próximo <ArrowRight className="w-4 h-4" />
                </button>
              )}
            </div>
          </div>
        )}
      </main>
    </div>
  );
}
