import { useState, useCallback, useRef, useEffect, createContext, useContext } from "react";
import * as XLSX from "xlsx";

const T = {
  pt: {
    appTitle: "Job Application Engine",
    appSubtitle: "Candidaturas sob medida com IA",
    tabs: { resume: "Currículo", jobs: "Vagas", panel: "Painel", documents: "Documentos", market: "Mercado", export: "Exportar" },
    header: { new: "novas", applied: "candidaturas", saved: "análise" },
    resume: {
      title: "Seu Currículo Base", edit: "Editar", save: "Salvar", attach: "Anexar CV", clear: "Limpar",
      name: "Nome", jobTitle: "Título", location: "Localização", linkedin: "LinkedIn", experience: "Experiência", education: "Educação",
      summary: "Resumo Profissional", skills: "Skills", skillsHelp: "Usadas pela IA para calcular o match ATS com cada vaga", addSkill: "Adicionar skill...",
      expLabel: "Experiência Profissional", dropHint: "Arraste ou clique para anexar seu CV", dropSub: "PDF, DOCX, TXT — a IA preenche tudo automaticamente",
      reading: "Lendo", analyzing: "Analisando currículo com IA...", uploadError: "Erro ao processar o arquivo. Tente novamente.",
      linkedinImport: "Importar do LinkedIn", linkedinPlaceholder: "Cole a URL do seu perfil LinkedIn...",
      linkedinBtn: "Importar", linkedinSearching: "Buscando perfil...", linkedinError: "Erro ao importar perfil. Verifique a URL e tente novamente.",
      linkedinRestricted: "Perfil restrito — cole o texto manualmente",
      linkedinPasteInstructions: "O LinkedIn bloqueou o acesso ao perfil. Mas você pode colar o texto diretamente:",
      linkedinStep1: "Abra seu perfil no LinkedIn", linkedinStep2: "Selecione todo o texto (Ctrl+A) e copie (Ctrl+C)", linkedinStep3: "Cole aqui embaixo",
      linkedinPastePlaceholder: "Cole aqui o texto copiado do seu perfil LinkedIn...",
      linkedinPasteBtn: "Processar Texto do LinkedIn",
      orSeparator: "ou",
    },
    jobs: {
      searchTitle: "Buscar Vagas", keywords: "Cargo / Keywords", location: "Localização", period: "Período",
      last24h: "Últimas 24h", last7d: "Últimos 7 dias",
      workAuth: "Work Authorization", sponsorRequired: "Precisa de Visa Sponsor", noSponsor: "Já tenho permissão de trabalho", allAuth: "Todas (não filtrar)",
      workModel: "Modelo de Trabalho", allModels: "Todos", remote: "Remote", hybrid: "Hybrid", onsite: "On-site",
      sources: "Fontes de Busca", allSources: "Todos", selectSource: "Selecione ao menos uma fonte",
      searchIn: "Buscar em", source: "fonte", sources2: "fontes",
      sponsorBanner: "Filtro ativo: apenas vagas com Visa Sponsorship ou empresas BR contratando remote LATAM",
      searching: "Buscando vagas...", analyzingCompat: "Analisando compatibilidade...",
      newJobs: "Novas Vagas", all: "Todas", whyScore: "Por que esse score?",
      matched: "Encaixou", missing: "Faltou",
      apply: "Me Candidatar", saveAnalysis: "Salvar p/ Análise", discard: "Descartar",
    },
    panel: {
      applications: "Candidaturas", inAnalysis: "Em Análise", discarded: "Descartadas",
      noApplied: "Nenhuma candidatura ainda. Busque vagas e clique em '🚀 Me Candidatar'.",
      noSaved: "Nenhuma vaga salva. Use '🔖 Salvar p/ Análise' nas vagas.",
      noDiscarded: "Nenhuma vaga descartada.",
      genDocs: "Gerar Docs", viewJob: "Ver Vaga", withdraw: "Desistir", applyNow: "Candidatar", restore: "Restaurar", delete: "Excluir",
      appliedAt: "Candidatou em",
    },
    docs: {
      selectJob: "Selecione uma vaga no Painel para gerar documentos",
      goPanel: "Ir para Painel", genAll: "Gerar Todos os Documentos",
      tailoredResume: "Currículo Personalizado", coverLetter: "Cover Letter", recruiterMsg: "Mensagem para Recrutador (LinkedIn)",
      copy: "Copiar", regen: "Regen",
      genResume: "Gerando currículo personalizado...", genCover: "Gerando cover letter...", genMsg: "Gerando mensagem para recrutador...",
      regenResume: "Regenerando currículo...", regenCover: "Regenerando cover letter...", regenMsg: "Regenerando mensagem...",
      exportAll: "Exportar Tudo →",
    },
    market: {
      title: "Análise de Mercado", company: "Empresa", role: "Cargo",
      companyName: "Nome da Empresa", roleTitle: "Título do Cargo",
      companyPlaceholder: "Ex: Google, CI&T, iFood...", rolePlaceholder: "Ex: QA Engineer, SDET, DevOps...",
      region: "Região", us: "Estados Unidos (USD)", br: "Brasil (BRL)", global: "Global",
      search: "Pesquisar", searching: "Analisando mercado...",
      salaries: "Faixas Salariais", salariesByLevel: "Faixas Salariais por Nível",
      pros: "Prós", cons: "Contras", benefits: "Benefícios", techStack: "Tech Stack",
      interview: "Processo de Entrevista", positive: "Positiva", neutral: "Neutra", negative: "Negativa",
      recommendFriend: "Recomenda a Amigos", ceoApproval: "Aprovação do CEO",
      demand: "Demanda", trend: "Tendência", remoteLabel: "Remote",
      high: "Alta", medium: "Média", low: "Baixa", growing: "Crescendo", stable: "Estável", declining: "Caindo",
      topCompanies: "Top Empresas Contratando", requiredSkills: "Skills Obrigatórias", niceToHave: "Diferenciais",
      certs: "Certificações Valorizadas", marketInsight: "Visão de Mercado", searchHistory: "Histórico de Pesquisas",
      wlb: "Work-Life Balance", career: "Carreira & Crescimento", compensation: "Compensação", interviewLabel: "Entrevista",
    },
    export: {
      title: "Resumo da Exportação", collected: "Vagas Coletadas", analyzed: "Vagas Analisadas",
      docsGen: "Documentos Gerados", sheets: "Planilhas",
      fileContains: "O arquivo Excel conterá:",
      sh1: "Vagas Overview", sh1d: "Todas as vagas com scores, datas e status",
      sh2: "Análise Detalhada", sh2d: "Keywords, pontos fortes/fracos, recomendações",
      sh3: "Documentos Gerados", sh3d: "Currículo personalizado, cover letter, mensagem recrutador",
      sh4: "Descrições", sh4d: "Texto completo de cada vaga",
      exportBtn: "Exportar Planilha Excel", exported: "Exportado! Clique para exportar novamente",
    },
  },
  en: {
    appTitle: "Job Application Engine",
    appSubtitle: "AI-powered tailored applications",
    tabs: { resume: "Resume", jobs: "Jobs", panel: "Dashboard", documents: "Documents", market: "Market", export: "Export" },
    header: { new: "new", applied: "applied", saved: "saved" },
    resume: {
      title: "Your Base Resume", edit: "Edit", save: "Save", attach: "Upload CV", clear: "Clear",
      name: "Name", jobTitle: "Title", location: "Location", linkedin: "LinkedIn", experience: "Experience", education: "Education",
      summary: "Professional Summary", skills: "Skills", skillsHelp: "Used by AI to calculate ATS match with each job", addSkill: "Add skill...",
      expLabel: "Work Experience", dropHint: "Drag or click to upload your CV", dropSub: "PDF, DOCX, TXT — AI fills everything automatically",
      reading: "Reading", analyzing: "Analyzing resume with AI...", uploadError: "Error processing file. Try again.",
      linkedinImport: "Import from LinkedIn", linkedinPlaceholder: "Paste your LinkedIn profile URL...",
      linkedinBtn: "Import", linkedinSearching: "Searching profile...", linkedinError: "Error importing profile. Check the URL and try again.",
      linkedinRestricted: "Restricted profile — paste text manually",
      linkedinPasteInstructions: "LinkedIn blocked access to this profile. You can paste the text directly:",
      linkedinStep1: "Open your LinkedIn profile", linkedinStep2: "Select all text (Ctrl+A) and copy (Ctrl+C)", linkedinStep3: "Paste it below",
      linkedinPastePlaceholder: "Paste the text copied from your LinkedIn profile here...",
      linkedinPasteBtn: "Process LinkedIn Text",
      orSeparator: "or",
    },
    jobs: {
      searchTitle: "Search Jobs", keywords: "Role / Keywords", location: "Location", period: "Period",
      last24h: "Last 24h", last7d: "Last 7 days",
      workAuth: "Work Authorization", sponsorRequired: "Need Visa Sponsor", noSponsor: "Have work authorization", allAuth: "All (no filter)",
      workModel: "Work Model", allModels: "All", remote: "Remote", hybrid: "Hybrid", onsite: "On-site",
      sources: "Search Sources", allSources: "All", selectSource: "Select at least one source",
      searchIn: "Search in", source: "source", sources2: "sources",
      sponsorBanner: "Active filter: only jobs with Visa Sponsorship or BR companies hiring remote LATAM",
      searching: "Searching jobs...", analyzingCompat: "Analyzing compatibility...",
      newJobs: "New Jobs", all: "All", whyScore: "Why this score?",
      matched: "Matched", missing: "Missing",
      apply: "Apply", saveAnalysis: "Save for Review", discard: "Discard",
    },
    panel: {
      applications: "Applications", inAnalysis: "Under Review", discarded: "Discarded",
      noApplied: "No applications yet. Search jobs and click '🚀 Apply'.",
      noSaved: "No saved jobs. Use '🔖 Save for Review' on jobs.",
      noDiscarded: "No discarded jobs.",
      genDocs: "Gen Docs", viewJob: "View Job", withdraw: "Withdraw", applyNow: "Apply", restore: "Restore", delete: "Delete",
      appliedAt: "Applied on",
    },
    docs: {
      selectJob: "Select a job from the Dashboard to generate documents",
      goPanel: "Go to Dashboard", genAll: "Generate All Documents",
      tailoredResume: "Tailored Resume", coverLetter: "Cover Letter", recruiterMsg: "Recruiter Message (LinkedIn)",
      copy: "Copy", regen: "Regen",
      genResume: "Generating tailored resume...", genCover: "Generating cover letter...", genMsg: "Generating recruiter message...",
      regenResume: "Regenerating resume...", regenCover: "Regenerating cover letter...", regenMsg: "Regenerating message...",
      exportAll: "Export All →",
    },
    market: {
      title: "Market Analysis", company: "Company", role: "Role",
      companyName: "Company Name", roleTitle: "Job Title",
      companyPlaceholder: "e.g. Google, Apple, Meta...", rolePlaceholder: "e.g. QA Engineer, SDET, DevOps...",
      region: "Region", us: "United States (USD)", br: "Brazil (BRL)", global: "Global",
      search: "Search", searching: "Analyzing market...",
      salaries: "Salary Ranges", salariesByLevel: "Salary Ranges by Level",
      pros: "Pros", cons: "Cons", benefits: "Benefits", techStack: "Tech Stack",
      interview: "Interview Process", positive: "Positive", neutral: "Neutral", negative: "Negative",
      recommendFriend: "Recommend to Friend", ceoApproval: "CEO Approval",
      demand: "Demand", trend: "Trend", remoteLabel: "Remote",
      high: "High", medium: "Medium", low: "Low", growing: "Growing", stable: "Stable", declining: "Declining",
      topCompanies: "Top Hiring Companies", requiredSkills: "Required Skills", niceToHave: "Nice to Have",
      certs: "Valued Certifications", marketInsight: "Market Insight", searchHistory: "Search History",
      wlb: "Work-Life Balance", career: "Career & Growth", compensation: "Compensation", interviewLabel: "Interview",
    },
    export: {
      title: "Export Summary", collected: "Jobs Collected", analyzed: "Jobs Analyzed",
      docsGen: "Documents Generated", sheets: "Sheets",
      fileContains: "The Excel file will contain:",
      sh1: "Jobs Overview", sh1d: "All jobs with scores, dates and status",
      sh2: "Detailed Analysis", sh2d: "Keywords, strengths/weaknesses, recommendations",
      sh3: "Generated Documents", sh3d: "Tailored resume, cover letter, recruiter message",
      sh4: "Descriptions", sh4d: "Full text of each job",
      exportBtn: "Export Excel Spreadsheet", exported: "Exported! Click to export again",
    },
  },
};

const LangContext = createContext("pt");

const DEFAULT_RESUME = {
  name: "Wellington Carvalho",
  title: "QA Specialist / Automation Engineer",
  location: "Orlando, Florida, USA",
  linkedin: "linkedin.com/in/WellingtonCarvalhoQa",
  experience: "10+ years",
  education: "Tecnólogo em Computação Gráfica — Universidade Paulista (2009–2010)",
  summary: `Senior QA Specialist and Automation Engineer with 10+ years of experience in mobile test automation, CI/CD pipeline management, and API testing. Deep expertise in React Native monorepo environments, BDD frameworks, and cloud-based testing infrastructure.`,
  skills: [
    "Playwright", "Maestro Cloud", "BrowserStack App Automate", "Detox",
    "K6 (Performance Testing)", "JMeter", "Robot Framework",
    "JavaScript/TypeScript", "GraalJS", "Node.js",
    "React Native", "Expo", "Monorepo Architecture",
    "GitLab CI/CD", "Azure Pipelines", "GitHub Actions",
    "BDD/Gherkin/Cucumber", "API Testing (REST)", "Postman", "Bruno",
    "Selenium", "Appium", "BlazeMeter",
    "Jira Automation", "Zephyr/Xray", "JUnit XML",
    "Shell Scripting", "mise.toml", ".env Management",
    "Biome Lint", "Zod Validation"
  ],
  experience_entries: [
    {
      role: "QA Specialist / Automation Engineer",
      company: "Iterative → KMV (AbasteceAí/Ipiranga)",
      period: "Recent",
      highlights: [
        "Built Maestro mobile automation for onboarding (8-step API script with GraalJS, retry logic)",
        "Integrated BrowserStack App Automate with shell scripts, mise tasks, and CI/CD pipeline",
        "Migrated Postman → Bruno API collections (~9 collections, ~7 environments)",
        "Designed Jira Automation → GitLab CI → BrowserStack pipeline with JUnit XML results",
        "Formalized 'Refinamento técnico com foco em testabilidade' ceremony (BDD/Gherkin, testability checklist, API contract validation)",
        "Built BDD test suites for antifraud (Zaig) and password policy flows",
        "Migrating performance testing from JMeter to K6"
      ]
    }
  ]
};

const TABS = [
  { id: "resume", label: "Currículo", icon: "📄" },
  { id: "jobs", label: "Vagas", icon: "🔍" },
  { id: "panel", label: "Painel", icon: "📋" },
  { id: "documents", label: "Documentos", icon: "📝" },
  { id: "market", label: "Mercado", icon: "💰" },
  { id: "export", label: "Exportar", icon: "📦" },
];

const Spinner = ({ size = 16, color = "#fff" }) => (
  <span style={{
    display: "inline-block", width: size, height: size, border: `2px solid ${color}33`,
    borderTopColor: color, borderRadius: "50%",
    animation: "spin 0.8s linear infinite", verticalAlign: "middle",
  }} />
);

const spinnerCSS = `
@keyframes spin { to { transform: rotate(360deg) } }
@keyframes pulse { 0%,100% { opacity: 1 } 50% { opacity: 0.5 } }
`;

function getJobUrl(job) {
  if (job.url) {
    try {
      const u = new URL(job.url);
      if (u.pathname && u.pathname !== "/" && u.pathname.length > 1) return job.url;
    } catch {}
  }
  return `https://www.google.com/search?q=${encodeURIComponent(`"${job.title}" "${job.company}" ${job.source || ""} vaga`)}`;
}

function callClaude(systemPrompt, userPrompt, maxTokens = 4000) {
  return fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      model: "claude-sonnet-4-6",
      max_tokens: maxTokens,
      system: systemPrompt,
      messages: [{ role: "user", content: userPrompt }],
    }),
  })
    .then((r) => {
      if (!r.ok) throw new Error(`API error: ${r.status}`);
      return r.json();
    })
    .then((d) => {
      if (d.error) throw new Error(d.error.message || "API error");
      const text = d.content?.filter((b) => b.type === "text").map((b) => b.text).join("\n");
      return text || "";
    });
}

function ResumeTab({ resume, setResume }) {
  const t = useContext(LangContext);
  const [editing, setEditing] = useState(false);
  const [skillInput, setSkillInput] = useState("");
  const [uploading, setUploading] = useState(false);
  const [uploadStatus, setUploadStatus] = useState(null);
  const fileRef = useRef(null);

  const addSkill = () => {
    if (skillInput.trim()) {
      setResume((p) => ({ ...p, skills: [...p.skills, skillInput.trim()] }));
      setSkillInput("");
    }
  };

  const removeSkill = (i) => {
    setResume((p) => ({ ...p, skills: p.skills.filter((_, idx) => idx !== i) }));
  };

  const readFileAsText = (file) => {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(new Error("Failed to read file"));
      reader.readAsText(file);
    });
  };

  const readFileAsBase64 = (file) => {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result.split(",")[1]);
      reader.onerror = () => reject(new Error("Failed to read file"));
      reader.readAsDataURL(file);
    });
  };

  const handleFileUpload = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setUploading(true);
    setUploadStatus(`Lendo ${file.name}...`);

    try {
      let messages;
      const ext = file.name.split(".").pop().toLowerCase();

      if (ext === "pdf") {
        const base64 = await readFileAsBase64(file);
        messages = [{
          role: "user",
          content: [
            { type: "document", source: { type: "base64", media_type: "application/pdf", data: base64 } },
            { type: "text", text: PARSE_PROMPT }
          ]
        }];
      } else {
        const text = await readFileAsText(file);
        messages = [{
          role: "user",
          content: `FILE CONTENT (${file.name}):\n\n${text}\n\n${PARSE_PROMPT}`
        }];
      }

      setUploadStatus("Analisando currículo com IA...");

      const response = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-sonnet-4-6",
          max_tokens: 4000,
          system: "You are an expert resume parser. Extract structured data from resumes accurately. Return ONLY valid JSON, no markdown, no backticks, no explanation.",
          messages,
        }),
      });

      const data = await response.json();
      const rawText = data.content?.filter((b) => b.type === "text").map((b) => b.text).join("\n") || "";
      const clean = rawText.replace(/```json|```/g, "").trim();
      const parsed = JSON.parse(clean);
      applyParsed(parsed);

      setUploadStatus(null);
      setUploading(false);
    } catch (err) {
      console.error("Upload error:", err);
      setUploadStatus("Erro ao processar o arquivo. Tente novamente.");
      setUploading(false);
    }

    if (fileRef.current) fileRef.current.value = "";
  };

  const PARSE_PROMPT = `Extract ALL information from this resume into JSON with these exact fields:
{
  "name": "full name",
  "title": "professional title / current role",
  "location": "city, state/country",
  "linkedin": "linkedin URL if present, otherwise empty string",
  "experience": "total years of experience (e.g. '10+ years')",
  "education": "degree — institution (year)",
  "summary": "professional summary paragraph. If none exists, generate one based on the resume content.",
  "skills": ["skill1", "skill2", ...],
  "experience_entries": [
    {
      "role": "job title",
      "company": "company name",
      "period": "start - end",
      "highlights": ["achievement 1", "achievement 2", ...]
    }
  ]
}

IMPORTANT:
- Extract EVERY skill mentioned (tools, languages, frameworks, methodologies, certifications)
- Extract ALL work experience entries, ordered from most recent to oldest
- Each highlight should be a specific achievement or responsibility
- If the resume is in Portuguese, translate the output to English but keep company names as-is
- Return ONLY the JSON object`;

  const [linkedinUrl, setLinkedinUrl] = useState("");
  const [linkedinLoading, setLinkedinLoading] = useState(false);
  const [showLinkedinPaste, setShowLinkedinPaste] = useState(false);
  const [linkedinPasteText, setLinkedinPasteText] = useState("");

  const applyParsed = (parsed) => {
    const clean = (val) => (!val || val === "Unknown" || val.includes("not publicly") || val.includes("could not") || val.includes("Unknown")) ? "" : val;
    setResume((prev) => ({
      name: clean(parsed.name) || prev.name || "",
      title: clean(parsed.title) || prev.title || "",
      location: clean(parsed.location) || prev.location || "",
      linkedin: clean(parsed.linkedin) || prev.linkedin || "",
      experience: clean(parsed.experience) || prev.experience || "",
      education: clean(parsed.education) || prev.education || "",
      summary: clean(parsed.summary) || prev.summary || "",
      skills: parsed.skills?.filter((s) => s && s !== "Unknown")?.length > 0 ? parsed.skills.filter((s) => s && s !== "Unknown") : prev.skills || [],
      experience_entries: parsed.experience_entries?.filter((e) => e.role && e.role !== "Unknown")?.length > 0
        ? parsed.experience_entries.filter((e) => e.role && e.role !== "Unknown").map((entry) => ({
            role: entry.role || "", company: entry.company || "", period: entry.period || "", highlights: entry.highlights || [],
          }))
        : prev.experience_entries || [],
    }));
  };

  const handleLinkedinPasteImport = async () => {
    if (!linkedinPasteText.trim()) return;
    setLinkedinLoading(true);
    setUploadStatus(t.resume.analyzing);
    try {
      const resp = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-sonnet-4-6", max_tokens: 4000,
          system: "You are an expert resume parser. Extract structured data from LinkedIn profile text. Return ONLY valid JSON, no markdown, no backticks.",
          messages: [{ role: "user", content: `LINKEDIN PROFILE TEXT:\n\n${linkedinPasteText}\n\n${PARSE_PROMPT}` }],
        }),
      });
      const data = await resp.json();
      const text = data.content?.filter((b) => b.type === "text").map((b) => b.text).join("\n") || "";
      const clean = text.replace(/```json|```/g, "").trim();
      const jsonMatch = clean.match(/\{[\s\S]*\}/);
      if (!jsonMatch) throw new Error("No JSON");
      applyParsed(JSON.parse(jsonMatch[0]));
      setUploadStatus(null);
      setShowLinkedinPaste(false);
      setLinkedinPasteText("");
    } catch (err) {
      console.error("LinkedIn paste error:", err);
      setUploadStatus(t.resume.uploadError);
    }
    setLinkedinLoading(false);
  };

  const handleLinkedinImport = async () => {
    const url = linkedinUrl.trim();
    if (!url) return;
    setLinkedinLoading(true);
    setUploadStatus(t.resume.linkedinSearching);

    try {
      const resp = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-sonnet-4-6", max_tokens: 4000,
          system: "You are an expert LinkedIn profile analyzer. Search the web for this profile and extract resume data. If the profile is not publicly accessible, search for the person's name and professional info from other sources. Return ONLY valid JSON, no markdown, no backticks. NEVER return 'Unknown' — if you can't find a field, omit it or leave it as empty string.",
          tools: [{ type: "web_search_20250305", name: "web_search" }],
          messages: [{
            role: "user",
            content: `Search for this LinkedIn profile and extract professional data: ${url}

Try multiple searches: the LinkedIn URL directly, then the person's name + professional title, then the person's name + company.

Return JSON:
{
  "name": "full name",
  "title": "current professional title",
  "location": "city, state/country",
  "linkedin": "${url}",
  "experience": "total years of experience",
  "education": "degree — institution (year)",
  "summary": "professional summary",
  "skills": ["skill1", "skill2"],
  "experience_entries": [{ "role": "", "company": "", "period": "", "highlights": [""] }]
}

NEVER use "Unknown" as a value. If data is unavailable, use empty string "".`
          }],
        }),
      });

      const data = await resp.json();
      const texts = data.content?.filter((b) => b.type === "text").map((b) => b.text) || [];
      const fullText = texts.join("\n");
      const clean = fullText.replace(/```json|```/g, "").trim();
      const jsonMatch = clean.match(/\{[\s\S]*\}/);
      if (!jsonMatch) throw new Error("No JSON found");

      const parsed = JSON.parse(jsonMatch[0]);
      const hasData = parsed.skills?.length > 0 || parsed.experience_entries?.filter((e) => e.role)?.length > 0;

      if (hasData) {
        applyParsed(parsed);
        setUploadStatus(null);
      } else {
        setUploadStatus(null);
        setShowLinkedinPaste(true);
      }
    } catch (err) {
      console.error("LinkedIn import error:", err);
      setShowLinkedinPaste(true);
      setUploadStatus(null);
    }
    setLinkedinLoading(false);
  };

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 20 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <h2 style={{ margin: 0, color: "var(--text-primary)", fontSize: 20, fontWeight: 600 }}>{t.resume.title}</h2>
        <div style={{ display: "flex", gap: 8 }}>
          <input ref={fileRef} type="file" accept=".pdf,.doc,.docx,.txt,.rtf,.md" onChange={handleFileUpload} style={{ display: "none" }} />
          <button onClick={() => fileRef.current?.click()} disabled={uploading}
            style={{ ...styles.btnPrimary, display: "flex", alignItems: "center", gap: 6, background: uploading ? "var(--bg-tertiary)" : "linear-gradient(135deg, #58a6ff, #a371f7)" }}>
            {uploading ? "⏳" : "📎"} {uploading ? uploadStatus : t.resume.attach}
          </button>
          <button onClick={() => { setResume({ name: "", title: "", location: "", linkedin: "", experience: "", education: "", summary: "", skills: [], experience_entries: [] }); setUploadStatus(null); }}
            style={{ ...styles.btnSecondary, fontSize: 12, padding: "8px 12px" }} title={t.resume.clear}>🗑️ {t.resume.clear}</button>
          <button onClick={() => setEditing(!editing)} style={styles.btnSecondary}>
            {editing ? `✓ ${t.resume.save}` : `✏️ ${t.resume.edit}`}
          </button>
        </div>
      </div>

      {uploadStatus && !uploading && (
        <div style={{
          padding: "10px 14px", borderRadius: 8, fontSize: 13,
          background: uploadStatus.includes("Erro") ? "var(--error-bg)" : "var(--success-bg)",
          color: uploadStatus.includes("Erro") ? "var(--error)" : "var(--success)",
          border: `1px solid ${uploadStatus.includes("Erro") ? "rgba(248,81,73,0.3)" : "rgba(52,208,88,0.3)"}`,
        }}>
          {uploadStatus}
        </div>
      )}

      {/* Upload hint card - show only when resume is empty/default */}
      {!resume.name && (
        <div style={{ ...styles.card, padding: 0, overflow: "hidden" }}>
          <div style={{ display: "grid", gridTemplateColumns: "1fr auto 1fr" }}>
            {/* LinkedIn import */}
            <div style={{ padding: 28, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 12 }}>
              <div style={{ fontSize: 40 }}>🔗</div>
              <div style={{ fontSize: 15, fontWeight: 600, color: "var(--text-primary)" }}>{t.resume.linkedinImport}</div>
              <div style={{ display: "flex", gap: 8, width: "100%" }}>
                <input style={{ ...styles.input, flex: 1, fontSize: 13 }} placeholder={t.resume.linkedinPlaceholder} value={linkedinUrl} onChange={(e) => setLinkedinUrl(e.target.value)} onKeyDown={(e) => e.key === "Enter" && handleLinkedinImport()} />
                <button onClick={handleLinkedinImport} disabled={linkedinLoading || !linkedinUrl.trim()}
                  style={{ ...styles.btnPrimary, padding: "8px 16px", fontSize: 13, opacity: !linkedinUrl.trim() ? 0.5 : 1 }}>
                  {linkedinLoading ? <Spinner size={14} /> : t.resume.linkedinBtn}
                </button>
              </div>
            </div>

            {/* Divider */}
            <div style={{ display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", padding: "20px 0" }}>
              <div style={{ width: 1, flex: 1, background: "var(--border)" }} />
              <span style={{ padding: "8px 0", fontSize: 12, color: "var(--text-tertiary)", fontWeight: 600 }}>{t.resume.orSeparator}</span>
              <div style={{ width: 1, flex: 1, background: "var(--border)" }} />
            </div>

            {/* File upload */}
            <div style={{ padding: 28, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 8, cursor: "pointer", transition: "background 0.2s" }}
              onClick={() => fileRef.current?.click()}
              onMouseEnter={(e) => e.currentTarget.style.background = "var(--bg-tertiary)"}
              onMouseLeave={(e) => e.currentTarget.style.background = "transparent"}>
              <div style={{ fontSize: 40 }}>📄</div>
              <div style={{ fontSize: 15, fontWeight: 600, color: "var(--text-primary)" }}>{t.resume.dropHint}</div>
              <div style={{ fontSize: 12, color: "var(--text-tertiary)" }}>{t.resume.dropSub}</div>
            </div>
          </div>
        </div>
      )}

      {/* LinkedIn import inline - show when resume already has data */}
      {resume.name && !showLinkedinPaste && (
        <div style={{ ...styles.card, padding: 14 }}>
          <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
            <span style={{ fontSize: 18 }}>🔗</span>
            <input style={{ ...styles.input, flex: 1, fontSize: 13 }} placeholder={t.resume.linkedinPlaceholder} value={linkedinUrl} onChange={(e) => setLinkedinUrl(e.target.value)} onKeyDown={(e) => e.key === "Enter" && handleLinkedinImport()} />
            <button onClick={handleLinkedinImport} disabled={linkedinLoading || !linkedinUrl.trim()}
              style={{ ...styles.btnPrimary, padding: "8px 16px", fontSize: 13, display: "flex", alignItems: "center", gap: 6, opacity: !linkedinUrl.trim() ? 0.5 : 1 }}>
              {linkedinLoading ? <><Spinner size={14} /> {t.resume.linkedinSearching}</> : `🔗 ${t.resume.linkedinImport}`}
            </button>
          </div>
        </div>
      )}

      {/* LinkedIn paste fallback - shown when URL import can't get data */}
      {showLinkedinPaste && (
        <div style={{ ...styles.card, borderColor: "var(--warning)", borderWidth: 1.5 }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
            <h4 style={{ margin: 0, color: "var(--warning)", fontSize: 14 }}>⚠️ {t.resume.linkedinRestricted}</h4>
            <button onClick={() => setShowLinkedinPaste(false)} style={{ background: "none", border: "none", color: "var(--text-tertiary)", cursor: "pointer", fontSize: 16 }}>×</button>
          </div>
          <p style={{ color: "var(--text-secondary)", fontSize: 13, lineHeight: 1.6, margin: "0 0 12px" }}>
            {t.resume.linkedinPasteInstructions}
          </p>
          <ol style={{ color: "var(--text-secondary)", fontSize: 13, lineHeight: 1.8, margin: "0 0 12px", paddingLeft: 20 }}>
            <li>{t.resume.linkedinStep1}</li>
            <li>{t.resume.linkedinStep2}</li>
            <li>{t.resume.linkedinStep3}</li>
          </ol>
          <textarea style={{ ...styles.input, minHeight: 120, resize: "vertical", fontSize: 13 }}
            value={linkedinPasteText} onChange={(e) => setLinkedinPasteText(e.target.value)}
            placeholder={t.resume.linkedinPastePlaceholder} />
          <button onClick={handleLinkedinPasteImport} disabled={linkedinLoading || !linkedinPasteText.trim()}
            style={{ ...styles.btnPrimary, marginTop: 12, width: "100%", display: "flex", alignItems: "center", justifyContent: "center", gap: 8, opacity: !linkedinPasteText.trim() ? 0.5 : 1 }}>
            {linkedinLoading ? <><Spinner size={14} /> {t.resume.analyzing}</> : `📋 ${t.resume.linkedinPasteBtn}`}
          </button>
        </div>
      )}

      <div style={styles.card}>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
          {[
            [t.resume.name, "name"], [t.resume.jobTitle, "title"], [t.resume.location, "location"],
            [t.resume.linkedin, "linkedin"], [t.resume.experience, "experience"], [t.resume.education, "education"],
          ].map(([label, key]) => (
            <div key={key}>
              <label style={styles.label}>{label}</label>
              {editing ? (
                <input style={styles.input} value={resume[key]} onChange={(e) => setResume((p) => ({ ...p, [key]: e.target.value }))} />
              ) : (
                <p style={styles.value}>{resume[key]}</p>
              )}
            </div>
          ))}
        </div>
        <div style={{ marginTop: 16 }}>
          <label style={styles.label}>{t.resume.summary}</label>
          {editing ? (
            <textarea style={{ ...styles.input, minHeight: 80, resize: "vertical" }} value={resume.summary} onChange={(e) => setResume((p) => ({ ...p, summary: e.target.value }))} />
          ) : (
            <p style={styles.value}>{resume.summary}</p>
          )}
        </div>
      </div>

      <div style={styles.card}>
        <label style={styles.label}>{t.resume.skills} ({resume.skills.length}) <span style={{ fontWeight: 400, textTransform: "none", letterSpacing: 0, opacity: 0.7 }}>— {t.resume.skillsHelp}</span></label>
        <div style={{ display: "flex", flexWrap: "wrap", gap: 8, marginTop: 8 }}>
          {resume.skills.map((s, i) => (
            <span key={i} style={{ ...styles.skillTag, cursor: "default" }}>
              {s}
              <span onClick={() => removeSkill(i)} style={{ marginLeft: 6, cursor: "pointer", opacity: 0.4, fontSize: 14, lineHeight: 1 }} onMouseEnter={(e) => e.target.style.opacity = 1} onMouseLeave={(e) => e.target.style.opacity = 0.4}>×</span>
            </span>
          ))}
        </div>
        <div style={{ display: "flex", gap: 8, marginTop: 12 }}>
          <input style={{ ...styles.input, flex: 1 }} placeholder={t.resume.addSkill} value={skillInput} onChange={(e) => setSkillInput(e.target.value)} onKeyDown={(e) => e.key === "Enter" && addSkill()} />
          <button onClick={addSkill} disabled={!skillInput.trim()} style={{ ...styles.btnPrimary, padding: "8px 16px", opacity: !skillInput.trim() ? 0.5 : 1 }}>+ Add</button>
        </div>
      </div>

      <div style={styles.card}>
        <label style={styles.label}>{t.resume.expLabel}</label>
        {resume.experience_entries.map((e, i) => (
          <div key={i} style={{ marginTop: 12, padding: 12, background: "var(--bg-tertiary)", borderRadius: 8 }}>
            <div style={{ fontWeight: 600, color: "var(--text-primary)" }}>{e.role}</div>
            <div style={{ color: "var(--accent)", fontSize: 13 }}>{e.company} · {e.period}</div>
            <ul style={{ margin: "8px 0 0 0", paddingLeft: 18, color: "var(--text-secondary)", fontSize: 13, lineHeight: 1.7 }}>
              {e.highlights.map((h, j) => <li key={j}>{h}</li>)}
            </ul>
          </div>
        ))}
      </div>
    </div>
  );
}

function JobsTab({ jobs, setJobs, setActiveTab, setSelectedJob, resume }) {
  const t = useContext(LangContext);
  const [searchQuery, setSearchQuery] = useState("QA Automation Engineer");
  const [searchLocation, setSearchLocation] = useState("Orlando, FL");
  const [searchPeriod, setSearchPeriod] = useState("24h");
  const [workAuth, setWorkAuth] = useState("sponsor_required");
  const [workModel, setWorkModel] = useState("all");
  const [sources, setSources] = useState(["linkedin", "apinfo"]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState(null);
  const [step, setStep] = useState("");
  const [expandedJob, setExpandedJob] = useState(null);
  const [showInfoId, setShowInfoId] = useState(null);

  const SOURCE_OPTIONS = [
    { id: "linkedin", label: "LinkedIn", icon: "🔗", region: "Global" },
    { id: "apinfo", label: "APInfo", icon: "🇧🇷", region: "Brasil/LATAM" },
    { id: "indeed", label: "Indeed", icon: "🌐", region: "Global" },
    { id: "glassdoor", label: "GeekHunter", icon: "🇧🇷", region: "Brasil/Remote" },
    { id: "programathor", label: "ProgramaThor", icon: "🇧🇷", region: "Brasil" },
    { id: "gupy", label: "Gupy", icon: "🇧🇷", region: "Brasil" },
  ];

  const clearNewJobs = () => {
    setJobs((prev) => prev.filter((j) => j.status && j.status !== "new"));
    setError(null);
  };

  const toggleSource = (id) => {
    clearNewJobs();
    setSources((prev) =>
      prev.includes(id) ? prev.filter((s) => s !== id) : [...prev, id]
    );
  };

  const toggleAllSources = () => {
    clearNewJobs();
    if (sources.length === SOURCE_OPTIONS.length) setSources([]);
    else setSources(SOURCE_OPTIONS.map((s) => s.id));
  };


  const searchJobs = async () => {
    if (sources.length === 0) return;
    setLoading(true);
    setError(null);
    setStep(t === T.pt ? "Buscando vagas reais..." : "Searching real jobs...");

    try {
      const sourceConfigs = sources.map((s) => {
        if (s === "linkedin") return { id: s, label: "LinkedIn", site: "linkedin.com/jobs", domain: "linkedin.com" };
        if (s === "indeed") return { id: s, label: "Indeed", site: "indeed.com", domain: "indeed.com" };
        if (s === "apinfo") return { id: s, label: "APInfo", site: "apinfo.com", domain: "apinfo.com" };
        if (s === "glassdoor") return { id: s, label: "GeekHunter", site: "geekhunter.com.br", domain: "geekhunter.com.br" };
        if (s === "programathor") return { id: s, label: "ProgramaThor", site: "programathor.com.br", domain: "programathor.com.br" };
        if (s === "gupy") return { id: s, label: "Gupy", site: "gupy.io", domain: "gupy.io" };
        return null;
      }).filter(Boolean);

      const allowedDomains = sourceConfigs.map((s) => s.domain);

      const periodFilter = searchPeriod === "24h" ? "past 24 hours" : "past week";
      const sponsorFilter = workAuth === "sponsor_required" ? " visa sponsorship OR remote LATAM" : "";
      const modelFilter = workModel !== "all" ? ` ${workModel}` : "";
      const langInstruction = t === T.pt ? "Portuguese (PT-BR)" : "English";

      // Build multiple search queries per source for better coverage
      const searchInstructions = sourceConfigs.flatMap((sc, i) => {
        const isBR = sc.domain.includes(".com.br") || sc.domain === "gupy.io" || sc.domain === "apinfo.com";
        const brKeywords = searchQuery.replace(/QA/gi, "QA").replace(/automation/gi, "automação").replace(/engineer/gi, "");
        const queries = [];

        if (isBR) {
          queries.push(`${searchQuery} vagas site:${sc.site}`);
          queries.push(`${brKeywords} teste automação vagas site:${sc.site}`);
          queries.push(`${sc.label} ${searchQuery} vagas`); // fallback without site:
        } else {
          queries.push(`${searchQuery} ${searchLocation} jobs site:${sc.site}`);
          if (sponsorFilter) queries.push(`${searchQuery}${sponsorFilter} site:${sc.site}`);
        }
        return queries.map((q, j) => `${i * 3 + j + 1}. Search: ${q}`);
      }).join("\n");

      const resp = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-sonnet-4-6",
          max_tokens: 8000,
          system: `You are a job search agent. Use web_search to find REAL job postings.

PREFERRED DOMAINS: ${allowedDomains.join(", ")}
Prioritize results from these domains. If a site: search returns nothing, try broader searches like "apinfo.com QA" or "geekhunter QA automation" without the site: operator.

Return ONLY a valid JSON array, no markdown, no backticks. Each object:
{
  "title": "exact job title",
  "company": "company name",
  "location": "location",
  "description": "job description/requirements (100-150 words)",
  "source": "platform name: ${sourceConfigs.map((s) => s.label).join(", ")}",
  "date": "DD/MM/YYYY",
  "url": "EXACT full URL to the specific job posting page (e.g. https://www.apinfo.com/vaga/12345 — NOT the homepage). Must be a URL that appeared in search results.",
  "sponsorship": "yes|no|unknown",
  "workModel": "remote|hybrid|onsite|unknown"
}

RULES:
- ONLY real jobs from search results. NEVER fabricate or invent jobs.
- Prefer URLs from: ${allowedDomains.join(", ")}
- If site: searches fail, search for "[platform name] [keywords] vagas" to find the platform's listings
- Write descriptions in ${langInstruction}
- For Brazilian platforms, search in Portuguese: "QA automação testes vagas"
- Include at least the job title, company, and URL from each result
- The URL MUST be the specific job posting page, NOT a homepage or search page. If you only have a generic URL like "apinfo.com" or "indeed.com/jobs", use the most specific URL from the search results. A URL like "/vaga/123" or "/jobs/view/456" is correct. A bare domain is NOT.`,
          tools: [{ type: "web_search_20250305", name: "web_search" }],
          messages: [{
            role: "user",
            content: `Find REAL job postings. Try these searches — if one returns nothing, try the next:

${searchInstructions}

If site: searches return empty, also try:
${sourceConfigs.map((sc) => `- "${sc.label} ${searchQuery} vagas 2026"`).join("\n")}

Extract real job postings found. Return the JSON array.`
          }],
        }),
      });

      const data = await resp.json();
      if (data.error) throw new Error(data.error.message);

      const texts = data.content?.filter((b) => b.type === "text").map((b) => b.text) || [];
      const fullText = texts.join("\n");
      const clean = fullText.replace(/```json|```/g, "").trim();

      let parsed;
      const jsonMatch = clean.match(/\[[\s\S]*\]/);
      if (jsonMatch) {
        try {
          parsed = JSON.parse(jsonMatch[0]);
        } catch {
          const lastBracket = jsonMatch[0].lastIndexOf("}");
          if (lastBracket > 0) parsed = JSON.parse(jsonMatch[0].substring(0, lastBracket + 1) + "]");
        }
      }

      if (!parsed) {
        const objMatch = clean.match(/\{[\s\S]*\}/g);
        if (objMatch) {
          parsed = objMatch.map((m) => { try { return JSON.parse(m); } catch { return null; } }).filter(Boolean);
        }
      }

      if (!Array.isArray(parsed) || parsed.length === 0) {
        throw new Error(t === T.pt ? "Nenhuma vaga real encontrada. Tente outros termos de busca." : "No real jobs found. Try different search terms.");
      }

      // Filter: keep only jobs matching selected sources (by URL domain OR source name)
      const allowedLabels = sourceConfigs.map((s) => s.label.toLowerCase());
      const validJobs = parsed.filter((j) => {
        const src = ((j.source || "").replace(/^Platform name:\s*/i, "").replace(/^Source:\s*/i, "").trim()).toLowerCase();
        const urlOk = j.url && allowedDomains.some((d) => j.url.toLowerCase().includes(d));
        const srcOk = allowedLabels.some((l) => src.includes(l) || l.includes(src));
        return urlOk || srcOk;
      });

      const jobsToUse = validJobs.length > 0 ? validJobs : parsed;

      const newJobs = jobsToUse.map((j, i) => ({
        id: Date.now() + i,
        title: j.title || "—",
        company: j.company || "—",
        location: j.location || "—",
        description: j.description || "",
        source: (j.source || "Web").replace(/^Platform name:\s*/i, "").replace(/^Source:\s*/i, "").trim(),
        date: j.date || new Date().toLocaleDateString("pt-BR"),
        url: j.url || "",
        sponsorship: j.sponsorship || "unknown",
        workModel: j.workModel || "unknown",
        analyzed: false,
      }));

      setJobs((p) => [...p, ...newJobs]);
      setError(null);

      // Batch analysis
      setStep(t === T.pt ? "Analisando compatibilidade..." : "Analyzing compatibility...");
      const resumeText = `${resume.name} | ${resume.title} | ${resume.location} | ${resume.experience} | Skills: ${resume.skills.join(", ")} | ${resume.experience_entries.map((e) => `${e.role} at ${e.company}: ${e.highlights.join("; ")}`).join(" | ")}`;

      const jobSummaries = newJobs.map((j, i) => `[JOB_${i}] ${j.title} @ ${j.company}: ${j.description.substring(0, 300)}`).join("\n\n");

      const analysisResp = await callClaude(
        `You are an ATS analyzer. Analyze a resume against multiple job descriptions. Return ONLY a valid JSON array (no markdown, no backticks). One object per job, in the same order. Write the "summary" field in ${t === T.pt ? "Portuguese (PT-BR)" : "English"}. Each object:
{
  "jobIndex": number,
  "atsScore": number 0-100,
  "compatibilityScore": number 0-100,
  "matchedKeywords": ["kw1","kw2","kw3"],
  "missingKeywords": ["kw1","kw2","kw3"],
  "experienceMatch": "strong|moderate|weak",
  "summary": "1-2 sentence assessment in ${t === T.pt ? "Portuguese" : "English"}"
}`,
        `RESUME:\n${resumeText}\n\nJOBS:\n${jobSummaries}\n\nAnalyze each job. Be specific about keyword matches and gaps.`,
        8000
      );

      try {
        const analysisClean = analysisResp.replace(/```json|```/g, "").trim();
        let analyses;
        try {
          analyses = JSON.parse(analysisClean);
        } catch {
          const lb = analysisClean.lastIndexOf("}");
          if (lb > 0) analyses = JSON.parse(analysisClean.substring(0, lb + 1) + "]");
        }

        if (Array.isArray(analyses)) {
          setJobs((prev) => prev.map((job) => {
            const idx = newJobs.findIndex((nj) => nj.id === job.id);
            const a = analyses.find((an) => an.jobIndex === idx);
            if (a) {
              return { ...job, analyzed: true, atsScore: a.atsScore, compatibilityScore: a.compatibilityScore, analysis: a };
            }
            return job;
          }));
        }
      } catch (analysisErr) {
        console.error("Analysis error:", analysisErr);
      }

    } catch (err) {
      console.error("Search error:", err);
      setError(err.message || (t === T.pt ? "Erro ao buscar vagas. Tente novamente." : "Error searching jobs. Try again."));
    }
    setLoading(false);
    setStep("");
  };

  const selectJob = (job) => {
    setSelectedJob(job);
    setActiveTab("documents");
  };

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 20 }}>
      <div style={styles.card}>
        <h3 style={{ margin: "0 0 16px", color: "var(--text-primary)", fontSize: 16, fontWeight: 600 }}>🔍 {t.jobs.searchTitle}</h3>
        <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr 1fr", gap: 12 }}>
          <div>
            <label style={styles.label}>{t.jobs.keywords}</label>
            <input style={styles.input} value={searchQuery} onChange={(e) => setSearchQuery(e.target.value)} placeholder="QA Engineer, SDET..." />
          </div>
          <div>
            <label style={styles.label}>Localização</label>
            <input style={styles.input} value={searchLocation} onChange={(e) => setSearchLocation(e.target.value)} />
          </div>
          <div>
            <label style={styles.label}>Período</label>
            <select style={styles.input} value={searchPeriod} onChange={(e) => setSearchPeriod(e.target.value)}>
              <option value="24h">Últimas 24h</option>
              <option value="7d">Últimos 7 dias</option>
            </select>
          </div>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12, marginTop: 12 }}>
          <div>
            <label style={styles.label}>🛂 Work Authorization</label>
            <select style={styles.input} value={workAuth} onChange={(e) => setWorkAuth(e.target.value)}>
              <option value="sponsor_required">Precisa de Visa Sponsor</option>
              <option value="no_sponsor">Já tenho permissão de trabalho</option>
              <option value="all">Todas (não filtrar)</option>
            </select>
          </div>
          <div>
            <label style={styles.label}>🏢 Modelo de Trabalho</label>
            <select style={styles.input} value={workModel} onChange={(e) => setWorkModel(e.target.value)}>
              <option value="all">Todos</option>
              <option value="remote">Remote</option>
              <option value="hybrid">Hybrid</option>
              <option value="onsite">On-site</option>
            </select>
          </div>
        </div>
        <div style={{ marginTop: 12 }}>
          <label style={styles.label}>📡 Fontes de Busca</label>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8, marginTop: 6 }}>
            <button
              onClick={() => toggleAllSources()}
              style={{
                padding: "6px 14px",
                borderRadius: 8,
                border: sources.length === SOURCE_OPTIONS.length ? "1.5px solid var(--accent)" : "1px solid var(--border)",
                background: sources.length === SOURCE_OPTIONS.length ? "rgba(88,166,255,0.12)" : "var(--bg-tertiary)",
                color: sources.length === SOURCE_OPTIONS.length ? "var(--accent)" : "var(--text-tertiary)",
                fontSize: 13,
                fontWeight: sources.length === SOURCE_OPTIONS.length ? 600 : 400,
                cursor: "pointer",
                fontFamily: "inherit",
                transition: "all 0.15s",
              }}
            >
              ✦ Todos
            </button>
            {SOURCE_OPTIONS.map((src) => {
              const active = sources.includes(src.id);
              return (
                <button
                  key={src.id}
                  onClick={() => toggleSource(src.id)}
                  style={{
                    padding: "6px 14px",
                    borderRadius: 8,
                    border: active ? "1.5px solid var(--accent)" : "1px solid var(--border)",
                    background: active ? "rgba(88,166,255,0.12)" : "var(--bg-tertiary)",
                    color: active ? "var(--accent)" : "var(--text-tertiary)",
                    fontSize: 13,
                    fontWeight: active ? 600 : 400,
                    cursor: "pointer",
                    fontFamily: "inherit",
                    transition: "all 0.15s",
                    display: "flex",
                    alignItems: "center",
                    gap: 6,
                  }}
                >
                  <span>{src.icon}</span>
                  <span>{src.label}</span>
                  <span style={{ fontSize: 10, opacity: 0.6 }}>{src.region}</span>
                </button>
              );
            })}
          </div>
        </div>
        {workAuth === "sponsor_required" && (
          <div style={{ marginTop: 10, padding: "8px 12px", background: "rgba(227,179,65,0.1)", borderRadius: 8, border: "1px solid rgba(227,179,65,0.25)", fontSize: 12, color: "var(--warning)" }}>
            🛂 Filtro ativo: apenas vagas com Visa Sponsorship ou empresas BR contratando remote LATAM
          </div>
        )}
        <button onClick={searchJobs} disabled={loading || sources.length === 0} style={{ ...styles.btnPrimary, marginTop: 16, width: "100%", opacity: sources.length === 0 ? 0.5 : 1 }}>
          {loading ? <span style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 10, animation: "pulse 1.5s ease-in-out infinite" }}><Spinner /> {step || "Buscando..."}</span> : sources.length === 0 ? "Selecione ao menos uma fonte" : `🔍 Buscar em ${sources.length} fonte${sources.length > 1 ? "s" : ""}`}
        </button>
        {error && jobs.filter((j) => !j.status || j.status === "new").length === 0 && (
          <div style={{ marginTop: 10, padding: "10px 14px", borderRadius: 8, fontSize: 13, background: "var(--error-bg)", color: "var(--error)", border: "1px solid rgba(248,81,73,0.3)", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <span>⚠️ {error}</span>
            <button onClick={() => setError(null)} style={{ background: "none", border: "none", color: "var(--error)", cursor: "pointer", fontSize: 16, fontFamily: "inherit" }}>×</button>
          </div>
        )}
      </div>

      {jobs.filter((j) => !j.status || j.status === "new").length > 0 && (
        <div>
          <h3 style={{ color: "var(--text-primary)", fontSize: 16, fontWeight: 600, margin: "0 0 12px" }}>{t.jobs.newJobs} ({jobs.filter((j) => !j.status || j.status === "new").length})</h3>
          <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
            {jobs.filter((job) => !job.status || job.status === "new").sort((a, b) => (b.compatibilityScore ?? b.atsScore ?? -1) - (a.compatibilityScore ?? a.atsScore ?? -1)).map((job) => (
              <div key={job.id} style={{ ...styles.card, border: expandedJob === job.id ? "1px solid var(--accent)" : "1px solid var(--border)", transition: "border-color 0.2s" }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", cursor: "pointer" }}
                  onClick={() => setExpandedJob(expandedJob === job.id ? null : job.id)}>
                  <div style={{ flex: 1 }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                      <div style={{ fontWeight: 600, color: "var(--text-primary)", fontSize: 15 }}>{job.title}</div>
                      {job.atsScore != null && (
                        <span style={{ ...styles.badge, background: job.atsScore >= 70 ? "var(--success-bg)" : job.atsScore >= 40 ? "var(--warning-bg)" : "var(--error-bg)", color: job.atsScore >= 70 ? "var(--success)" : job.atsScore >= 40 ? "var(--warning)" : "var(--error)" }}>
                          ATS {job.atsScore}
                        </span>
                      )}
                      {job.compatibilityScore != null && (
                        <span style={{ ...styles.badge, background: job.compatibilityScore >= 70 ? "rgba(88,166,255,0.12)" : "var(--bg-tertiary)", color: job.compatibilityScore >= 70 ? "var(--accent)" : "var(--text-tertiary)" }}>
                          Match {job.compatibilityScore}%
                        </span>
                      )}
                    </div>
                    <div style={{ color: "var(--accent)", fontSize: 13, marginTop: 2 }}>{job.company} · {job.location}</div>
                    <div style={{ display: "flex", alignItems: "center", gap: 6, marginTop: 4, flexWrap: "wrap" }}>
                      <span style={{
                        padding: "1px 7px", borderRadius: 4, fontSize: 11, fontWeight: 600,
                        background: job.source === "APInfo" ? "rgba(0,180,80,0.15)" : job.source === "ProgramaThor" ? "rgba(168,85,247,0.15)" : job.source === "Gupy" ? "rgba(236,72,153,0.15)" : job.source === "GeekHunter" ? "rgba(251,146,60,0.15)" : "rgba(88,166,255,0.15)",
                        color: job.source === "APInfo" ? "#00cc66" : job.source === "ProgramaThor" ? "#a855f7" : job.source === "Gupy" ? "#ec4899" : job.source === "GeekHunter" ? "#fb923c" : "var(--accent)",
                      }}>{job.source}</span>
                      <span style={{ color: "var(--text-tertiary)", fontSize: 12 }}>{job.date}</span>
                      {job.sponsorship === "yes" && <span style={{ ...styles.badge, background: "rgba(52,208,88,0.12)", color: "#34d058" }}>🛂 Sponsor</span>}
                      {job.sponsorship === "no" && <span style={{ ...styles.badge, background: "rgba(248,81,73,0.12)", color: "#f85149" }}>No Sponsor</span>}
                      {job.workModel && job.workModel !== "unknown" && (
                        <span style={{ ...styles.badge, background: "rgba(88,166,255,0.12)", color: "var(--accent)" }}>
                          {job.workModel === "remote" ? "🌐 Remote" : job.workModel === "hybrid" ? "🔀 Hybrid" : "🏢 On-site"}
                        </span>
                      )}
                    </div>
                  </div>
                  <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 6, position: "relative" }}>
                    {job.analysis && (
                      <button onClick={(e) => { e.stopPropagation(); setShowInfoId(showInfoId === job.id ? null : job.id); }}
                        style={{ width: 26, height: 26, borderRadius: "50%", border: "1px solid var(--border)", background: showInfoId === job.id ? "var(--accent)" : "var(--bg-tertiary)", color: showInfoId === job.id ? "#fff" : "var(--text-tertiary)", fontSize: 13, fontWeight: 700, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontFamily: "inherit", transition: "all 0.15s" }}
                        title={t.jobs.whyScore}>
                        ?
                      </button>
                    )}
                    <span style={{ color: "var(--text-tertiary)", fontSize: 18, transition: "transform 0.2s", transform: expandedJob === job.id ? "rotate(180deg)" : "rotate(0)" }}>▾</span>

                    {showInfoId === job.id && job.analysis && (
                      <div onClick={(e) => e.stopPropagation()} style={{
                        position: "absolute", top: 32, right: 0, width: 320, zIndex: 50,
                        background: "var(--bg-secondary)", border: "1px solid var(--border)", borderRadius: 12,
                        boxShadow: "0 8px 32px rgba(0,0,0,0.4)", padding: 16,
                      }}>
                        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
                          <span style={{ fontWeight: 700, fontSize: 14, color: "var(--text-primary)" }}>📊 {t.jobs.whyScore}</span>
                          <button onClick={(e) => { e.stopPropagation(); setShowInfoId(null); }}
                            style={{ background: "none", border: "none", color: "var(--text-tertiary)", cursor: "pointer", fontSize: 18, fontFamily: "inherit" }}>×</button>
                        </div>

                        <div style={{ display: "flex", gap: 10, marginBottom: 14 }}>
                          <div style={{ flex: 1, padding: 10, background: "var(--bg-tertiary)", borderRadius: 8, textAlign: "center" }}>
                            <div style={{ fontSize: 22, fontWeight: 700, color: job.atsScore >= 70 ? "var(--success)" : job.atsScore >= 40 ? "var(--warning)" : "var(--error)" }}>{job.atsScore}</div>
                            <div style={{ fontSize: 10, color: "var(--text-tertiary)", marginTop: 2 }}>ATS Score</div>
                          </div>
                          <div style={{ flex: 1, padding: 10, background: "var(--bg-tertiary)", borderRadius: 8, textAlign: "center" }}>
                            <div style={{ fontSize: 22, fontWeight: 700, color: job.compatibilityScore >= 70 ? "var(--success)" : job.compatibilityScore >= 40 ? "var(--warning)" : "var(--error)" }}>{job.compatibilityScore}%</div>
                            <div style={{ fontSize: 10, color: "var(--text-tertiary)", marginTop: 2 }}>Match</div>
                          </div>
                          <div style={{ flex: 1, padding: 10, background: "var(--bg-tertiary)", borderRadius: 8, textAlign: "center" }}>
                            <div style={{ fontSize: 18, marginTop: 2 }}>{job.analysis.experienceMatch === "strong" ? "💪" : job.analysis.experienceMatch === "moderate" ? "👍" : "⚠️"}</div>
                            <div style={{ fontSize: 10, color: "var(--text-tertiary)", marginTop: 2 }}>Experiência</div>
                          </div>
                        </div>

                        <div style={{ marginBottom: 10 }}>
                          <div style={{ fontSize: 11, fontWeight: 600, color: "var(--success)", marginBottom: 4 }}>✅ {t.jobs.matched} ({job.analysis.matchedKeywords?.length || 0})</div>
                          <div style={{ display: "flex", flexWrap: "wrap", gap: 3 }}>
                            {job.analysis.matchedKeywords?.slice(0, 8).map((k, i) => (
                              <span key={i} style={{ padding: "1px 6px", borderRadius: 3, fontSize: 10, background: "var(--success-bg)", color: "var(--success)" }}>{k}</span>
                            ))}
                            {(job.analysis.matchedKeywords?.length || 0) > 8 && <span style={{ fontSize: 10, color: "var(--text-tertiary)" }}>+{job.analysis.matchedKeywords.length - 8}</span>}
                          </div>
                        </div>

                        <div style={{ marginBottom: 10 }}>
                          <div style={{ fontSize: 11, fontWeight: 600, color: "var(--error)", marginBottom: 4 }}>❌ {t.jobs.missing} ({job.analysis.missingKeywords?.length || 0})</div>
                          <div style={{ display: "flex", flexWrap: "wrap", gap: 3 }}>
                            {job.analysis.missingKeywords?.slice(0, 8).map((k, i) => (
                              <span key={i} style={{ padding: "1px 6px", borderRadius: 3, fontSize: 10, background: "var(--error-bg)", color: "var(--error)" }}>{k}</span>
                            ))}
                            {(job.analysis.missingKeywords?.length || 0) > 8 && <span style={{ fontSize: 10, color: "var(--text-tertiary)" }}>+{job.analysis.missingKeywords.length - 8}</span>}
                          </div>
                        </div>

                        <p style={{ margin: 0, fontSize: 12, color: "var(--text-secondary)", lineHeight: 1.5, borderTop: "1px solid var(--border)", paddingTop: 10 }}>
                          {job.analysis.summary}
                        </p>
                      </div>
                    )}
                  </div>
                </div>

                {expandedJob === job.id && (
                  <div style={{ marginTop: 14, borderTop: "1px solid var(--border)", paddingTop: 14 }}>
                    <p style={{ color: "var(--text-secondary)", fontSize: 13, lineHeight: 1.6, margin: "0 0 14px" }}>{job.description}</p>

                    {job.analysis && (
                      <>
                        <div style={{ display: "flex", gap: 12, marginBottom: 14 }}>
                          {[
                            ["ATS Score", job.atsScore, job.atsScore >= 70 ? "var(--success)" : job.atsScore >= 40 ? "var(--warning)" : "var(--error)"],
                            ["Compatibilidade", job.compatibilityScore, job.compatibilityScore >= 70 ? "var(--success)" : job.compatibilityScore >= 40 ? "var(--warning)" : "var(--error)"],
                            ["Experiência", null, job.analysis.experienceMatch === "strong" ? "var(--success)" : job.analysis.experienceMatch === "moderate" ? "var(--warning)" : "var(--error)"],
                          ].map(([label, score, color]) => (
                            <div key={label} style={{ flex: 1, padding: 12, background: "var(--bg-tertiary)", borderRadius: 8, textAlign: "center" }}>
                              <div style={{ fontSize: 11, color: "var(--text-tertiary)", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.04em" }}>{label}</div>
                              <div style={{ fontSize: 22, fontWeight: 700, color, marginTop: 4 }}>
                                {score != null ? score : (job.analysis.experienceMatch === "strong" ? "💪" : job.analysis.experienceMatch === "moderate" ? "👍" : "⚠️")}
                              </div>
                            </div>
                          ))}
                        </div>

                        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, marginBottom: 14 }}>
                          <div>
                            <div style={{ fontSize: 12, fontWeight: 600, color: "var(--success)", marginBottom: 6 }}>✅ Keywords Match</div>
                            <div style={{ display: "flex", flexWrap: "wrap", gap: 4 }}>
                              {job.analysis.matchedKeywords?.map((k, i) => (
                                <span key={i} style={{ padding: "2px 8px", borderRadius: 4, fontSize: 11, background: "var(--success-bg)", color: "var(--success)" }}>{k}</span>
                              ))}
                            </div>
                          </div>
                          <div>
                            <div style={{ fontSize: 12, fontWeight: 600, color: "var(--error)", marginBottom: 6 }}>❌ Keywords Ausentes</div>
                            <div style={{ display: "flex", flexWrap: "wrap", gap: 4 }}>
                              {job.analysis.missingKeywords?.map((k, i) => (
                                <span key={i} style={{ padding: "2px 8px", borderRadius: 4, fontSize: 11, background: "var(--error-bg)", color: "var(--error)" }}>{k}</span>
                              ))}
                            </div>
                          </div>
                        </div>

                        <p style={{ color: "var(--text-secondary)", fontSize: 13, lineHeight: 1.6, margin: "0 0 14px", fontStyle: "italic" }}>{job.analysis.summary}</p>
                      </>
                    )}

                    <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8 }}>
                      <button onClick={(e) => {
                        e.stopPropagation();
                        setJobs((p) => p.map((j) => j.id === job.id ? { ...j, status: "applied", appliedAt: new Date().toLocaleDateString("pt-BR") } : j));
                        window.open(getJobUrl(job), "_blank");
                      }} style={{ ...styles.btnPrimary, background: "var(--success)", display: "flex", alignItems: "center", justifyContent: "center", gap: 6, fontSize: 12, padding: "10px 8px" }}>
                        🚀 {t.jobs.apply}
                      </button>
                      <button onClick={(e) => {
                        e.stopPropagation();
                        setJobs((p) => p.map((j) => j.id === job.id ? { ...j, status: "saved" } : j));
                        setExpandedJob(null);
                      }} style={{ ...styles.btnSecondary, display: "flex", alignItems: "center", justifyContent: "center", gap: 6, fontSize: 12, padding: "10px 8px", borderColor: "var(--accent)", color: "var(--accent)" }}>
                        🔖 {t.jobs.saveAnalysis}
                      </button>
                      <button onClick={(e) => {
                        e.stopPropagation();
                        setJobs((p) => p.map((j) => j.id === job.id ? { ...j, status: "discarded" } : j));
                        setExpandedJob(null);
                      }} style={{ ...styles.btnSecondary, display: "flex", alignItems: "center", justifyContent: "center", gap: 6, fontSize: 12, padding: "10px 8px", borderColor: "var(--error)", color: "var(--error)" }}>
                        ✕ {t.jobs.discard}
                      </button>
                    </div>
                  </div>
                )}
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}


function PanelTab({ jobs, setJobs, setSelectedJob, setActiveTab }) {
  const t = useContext(LangContext);
  const tracked = jobs.filter((j) => j.status && j.status !== "new");
  const applied = jobs.filter((j) => j.status === "applied");
  const saved = jobs.filter((j) => j.status === "saved");
  const discarded = jobs.filter((j) => j.status === "discarded");
  const [filter, setFilter] = useState("all");

  const updateStatus = (id, status) => {
    setJobs((p) => p.map((j) => j.id === id ? { ...j, status, ...(status === "applied" ? { appliedAt: new Date().toLocaleDateString("pt-BR") } : {}) } : j));
  };

  const removeJob = (id) => setJobs((p) => p.filter((j) => j.id !== id));

  const goToDocuments = (job) => { setSelectedJob(job); setActiveTab("documents"); };

  const statusConfig = {
    applied: { label: t.panel.applications, color: "var(--success)", icon: "🚀", bg: "var(--success-bg)" },
    saved: { label: t.panel.inAnalysis, color: "var(--accent)", icon: "🔖", bg: "rgba(88,166,255,0.12)" },
    discarded: { label: t.panel.discarded, color: "var(--text-tertiary)", icon: "✕", bg: "var(--bg-tertiary)" },
  };

  const filteredJobs = filter === "all" ? tracked : tracked.filter((j) => j.status === filter);

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 20 }}>
      {/* Summary cards */}
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 12 }}>
        {[
          ["all", `📋 ${t === T.pt ? "Todas" : "All"}`, "var(--accent)", tracked.length],
          ["applied", `🚀 ${t.panel.applications}`, "var(--success)", applied.length],
          ["saved", `🔖 ${t.panel.inAnalysis}`, "var(--accent)", saved.length],
        ].map(([key, label, color, count]) => (
          <div key={key} onClick={() => setFilter(key)} style={{
            ...styles.card, textAlign: "center", cursor: "pointer", padding: 16,
            border: filter === key ? `2px solid ${color}` : "1px solid var(--border)",
            transition: "border-color 0.2s",
          }}>
            <div style={{ fontSize: 28, fontWeight: 700, color }}>{count}</div>
            <div style={{ fontSize: 12, color: "var(--text-secondary)", marginTop: 2 }}>{label}</div>
          </div>
        ))}
      </div>

      {/* Job list */}
      {filteredJobs.length === 0 ? (
        <div style={{ ...styles.card, textAlign: "center", padding: 40, color: "var(--text-tertiary)" }}>
          <div style={{ fontSize: 40, marginBottom: 12 }}>📋</div>
          <p style={{ fontSize: 14 }}>{t === T.pt ? "Nenhuma vaga aqui ainda. Busque vagas e use os botões de ação." : "No jobs here yet. Search jobs and use the action buttons."}</p>
        </div>
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          {[...filteredJobs].sort((a, b) => (b.compatibilityScore ?? b.atsScore ?? -1) - (a.compatibilityScore ?? a.atsScore ?? -1)).map((job) => {
            const sc = statusConfig[job.status] || statusConfig.saved;
            return (
              <div key={job.id} style={{ ...styles.card, border: "1px solid var(--border)", borderLeft: `3px solid ${sc.color}` }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
                  <div style={{ flex: 1 }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
                      <span style={{ ...styles.badge, background: sc.bg, color: sc.color, padding: "3px 10px", fontSize: 11 }}>{sc.icon} {sc.label}</span>
                      <span style={{ fontWeight: 600, color: "var(--text-primary)", fontSize: 15 }}>{job.title}</span>
                      {job.atsScore != null && (
                        <span style={{ ...styles.badge, background: job.atsScore >= 70 ? "var(--success-bg)" : job.atsScore >= 40 ? "var(--warning-bg)" : "var(--error-bg)", color: job.atsScore >= 70 ? "var(--success)" : job.atsScore >= 40 ? "var(--warning)" : "var(--error)" }}>
                          ATS {job.atsScore}
                        </span>
                      )}
                      {job.compatibilityScore != null && (
                        <span style={{ ...styles.badge, background: "rgba(88,166,255,0.12)", color: "var(--accent)" }}>Match {job.compatibilityScore}%</span>
                      )}
                    </div>
                    <div style={{ color: "var(--accent)", fontSize: 13, marginTop: 2 }}>{job.company} · {job.location}</div>
                    <div style={{ display: "flex", alignItems: "center", gap: 6, marginTop: 4, flexWrap: "wrap" }}>
                      <span style={{
                        padding: "1px 7px", borderRadius: 4, fontSize: 11, fontWeight: 600,
                        background: job.source === "APInfo" ? "rgba(0,180,80,0.15)" : job.source === "GeekHunter" ? "rgba(251,146,60,0.15)" : "rgba(88,166,255,0.15)",
                        color: job.source === "APInfo" ? "#00cc66" : job.source === "GeekHunter" ? "#fb923c" : "var(--accent)",
                      }}>{job.source}</span>
                      {job.workModel && job.workModel !== "unknown" && (
                        <span style={{ ...styles.badge, background: "rgba(88,166,255,0.12)", color: "var(--accent)" }}>
                          {job.workModel === "remote" ? "🌐 Remote" : job.workModel === "hybrid" ? "🔀 Hybrid" : "🏢 On-site"}
                        </span>
                      )}
                      {job.sponsorship === "yes" && <span style={{ ...styles.badge, background: "rgba(52,208,88,0.12)", color: "#34d058" }}>🛂 Sponsor</span>}
                      {job.appliedAt && <span style={{ fontSize: 11, color: "var(--text-tertiary)" }}>{t.panel.appliedAt} {job.appliedAt}</span>}
                    </div>
                  </div>
                </div>

                <div style={{ display: "flex", gap: 8, marginTop: 12, flexWrap: "wrap" }}>
                  <button onClick={() => goToDocuments(job)} style={{ ...styles.btnSmall, borderColor: "var(--accent)", color: "var(--accent)" }}>📝 {t.panel.genDocs}</button>
                  <button onClick={() => window.open(getJobUrl(job), "_blank")} style={styles.btnSmall}>🔗 {t.panel.viewJob}</button>

                  {job.status === "saved" && (
                    <button onClick={() => { updateStatus(job.id, "applied"); window.open(getJobUrl(job), "_blank"); }}
                      style={{ ...styles.btnSmall, borderColor: "var(--success)", color: "var(--success)" }}>🚀 {t.panel.applyNow}</button>
                  )}
                  {job.status === "applied" && (
                    <button onClick={() => updateStatus(job.id, "discarded")}
                      style={{ ...styles.btnSmall, borderColor: "var(--error)", color: "var(--error)" }}>✕ {t.panel.withdraw}</button>
                  )}
                  {job.status === "saved" && (
                    <button onClick={() => updateStatus(job.id, "discarded")}
                      style={{ ...styles.btnSmall, borderColor: "var(--error)", color: "var(--error)" }}>✕ {t.panel.discard}</button>
                  )}
                  {job.status === "discarded" && (
                    <>
                      <button onClick={() => updateStatus(job.id, "saved")} style={{ ...styles.btnSmall, borderColor: "var(--accent)", color: "var(--accent)" }}>↩ {t.panel.restore}</button>
                      <button onClick={() => removeJob(job.id)} style={{ ...styles.btnSmall, borderColor: "var(--error)", color: "var(--error)" }}>🗑️ {t.panel.delete}</button>
                    </>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

function DocumentsTab({ selectedJob, resume, generatedDocs, setGeneratedDocs, setActiveTab }) {
  const t = useContext(LangContext);
  const [loading, setLoading] = useState(false);
  const [step, setStep] = useState("");

  const resumeText = `Name: ${resume.name}\nTitle: ${resume.title}\nLocation: ${resume.location}\nExperience: ${resume.experience}\nEducation: ${resume.education}\nSummary: ${resume.summary}\nSkills: ${resume.skills.join(", ")}\nExperience: ${resume.experience_entries.map((e) => `${e.role} at ${e.company} (${e.period}): ${e.highlights.join("; ")}`).join(" | ")}`;

  const generateAll = async () => {
    if (!selectedJob) return;
    setLoading(true);
    const docs = {};
    const analysisContext = selectedJob.analysis ? `\nATS Score: ${selectedJob.analysis.atsScore}\nMissing Keywords: ${selectedJob.analysis.missingKeywords?.join(", ")}\nRecommendations: ${selectedJob.analysis.recommendations?.join("; ")}` : "";

    try {
      setStep("Gerando currículo personalizado...");
      docs.tailoredResume = await callClaude(
        `You are an expert resume writer. Create a tailored version of this resume optimized for the specific job. Incorporate missing keywords naturally. Rewrite the summary, reorder and rephrase skills and experience to match the job requirements. Format as a clean, professional resume in plain text with clear sections. Write in English (professional/corporate). Make it ATS-friendly with relevant keywords naturally woven in.`,
        `ORIGINAL RESUME:\n${resumeText}${analysisContext}\n\nJOB DESCRIPTION:\n${selectedJob.description}\n\nCreate the tailored resume. Prioritize matching keywords and requirements while keeping the content truthful. Add a "Key Qualifications" section at the top highlighting the most relevant matches.`
      );

      setStep("Gerando cover letter...");
      docs.coverLetter = await callClaude(
        `You are an expert cover letter writer. Write a compelling, personalized cover letter for this job application. The letter should be professional, concise (3-4 paragraphs), and directly address the job requirements. Write in English. Include specific examples from the candidate's experience that match the job requirements. Avoid generic phrases. Show genuine interest and knowledge about the company.`,
        `RESUME:\n${resumeText}\n\nJOB:\nTitle: ${selectedJob.title}\nCompany: ${selectedJob.company}\nDescription: ${selectedJob.description}${analysisContext}\n\nWrite the cover letter. Be specific, avoid clichés, and make a compelling case.`
      );

      setStep("Gerando mensagem para recrutador...");
      docs.recruiterMessage = await callClaude(
        `You are a networking expert. Write a short, professional LinkedIn message to a recruiter about this job posting. Keep it under 300 characters if possible, max 500. Be direct, mention a specific relevant qualification, and express genuine interest. Write in English. Do NOT be generic or overly formal. Make it personal and memorable.`,
        `RESUME:\n${resumeText}\n\nJOB:\nTitle: ${selectedJob.title}\nCompany: ${selectedJob.company}\nDescription: ${selectedJob.description}\n\nWrite a concise, compelling LinkedIn recruiter message. Be specific about what makes this candidate a strong fit.`
      );

      setGeneratedDocs(docs);
    } catch (err) {
      console.error("Generation error:", err);
    }
    setLoading(false);
    setStep("");
  };

  const generateSingle = async (type) => {
    if (!selectedJob) return;
    setLoading(true);
    const analysisContext = selectedJob.analysis ? `\nATS Score: ${selectedJob.analysis.atsScore}\nMissing Keywords: ${selectedJob.analysis.missingKeywords?.join(", ")}\nRecommendations: ${selectedJob.analysis.recommendations?.join("; ")}` : "";

    try {
      let result;
      if (type === "tailoredResume") {
        setStep("Regenerando currículo...");
        result = await callClaude(
          `You are an expert resume writer. Create a tailored version optimized for this specific job. Incorporate missing keywords naturally. Format as clean professional resume in plain text with clear sections. Write in English. Make it ATS-friendly.`,
          `RESUME:\n${resumeText}${analysisContext}\n\nJOB:\n${selectedJob.description}\n\nCreate the tailored resume.`
        );
      } else if (type === "coverLetter") {
        setStep("Regenerando cover letter...");
        result = await callClaude(
          `You are an expert cover letter writer. Write a compelling personalized cover letter. Professional, concise (3-4 paragraphs). Write in English. Avoid generic phrases.`,
          `RESUME:\n${resumeText}\n\nJOB:\nTitle: ${selectedJob.title}\nCompany: ${selectedJob.company}\nDescription: ${selectedJob.description}${analysisContext}\n\nWrite the cover letter.`
        );
      } else {
        setStep("Regenerando mensagem...");
        result = await callClaude(
          `You are a networking expert. Write a short professional LinkedIn message to a recruiter. Under 300 chars if possible. Write in English. Be specific and compelling.`,
          `RESUME:\n${resumeText}\n\nJOB:\nTitle: ${selectedJob.title}\nCompany: ${selectedJob.company}\nDescription: ${selectedJob.description}\n\nWrite the recruiter message.`
        );
      }
      setGeneratedDocs((prev) => ({ ...prev, [type]: result }));
    } catch (err) {
      console.error("Regen error:", err);
    }
    setLoading(false);
    setStep("");
  };

  if (!selectedJob) {
    return (
      <div style={{ ...styles.card, textAlign: "center", padding: 60, color: "var(--text-tertiary)" }}>
        <div style={{ fontSize: 48, marginBottom: 16 }}>📝</div>
        <p style={{ fontSize: 16 }}>Analise uma vaga primeiro</p>
        <button onClick={() => setActiveTab("jobs")} style={{ ...styles.btnPrimary, marginTop: 16 }}>Ir para Vagas</button>
      </div>
    );
  }

  const DocSection = ({ title, icon, docKey, content }) => (
    <div style={styles.card}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
        <h4 style={{ margin: 0, color: "var(--text-primary)", fontSize: 15 }}>{icon} {title}</h4>
        <div style={{ display: "flex", gap: 8 }}>
          <button onClick={() => navigator.clipboard.writeText(content)} style={styles.btnSmall}>📋 Copiar</button>
          <button onClick={() => generateSingle(docKey)} disabled={loading} style={styles.btnSmall}>🔄 Regen</button>
        </div>
      </div>
      <pre style={{ margin: 0, fontFamily: "'Inter', system-ui, sans-serif", fontSize: 13, color: "var(--text-secondary)", lineHeight: 1.7, whiteSpace: "pre-wrap", wordBreak: "break-word", background: "var(--bg-tertiary)", padding: 16, borderRadius: 8, maxHeight: 400, overflow: "auto" }}>
        {content}
      </pre>
    </div>
  );

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 20 }}>
      <div style={{ ...styles.card, borderLeft: "3px solid var(--accent)" }}>
        <div style={{ fontWeight: 600, color: "var(--text-primary)" }}>{selectedJob.title}</div>
        <div style={{ color: "var(--accent)", fontSize: 13 }}>{selectedJob.company}</div>
      </div>

      {!generatedDocs.tailoredResume && (
        <button onClick={generateAll} disabled={loading} style={{ ...styles.btnPrimary, padding: "14px 24px", fontSize: 15 }}>
          {loading ? `⏳ ${step}` : "🚀 Gerar Todos os Documentos"}
        </button>
      )}

      {generatedDocs.tailoredResume && <DocSection title="Currículo Personalizado" icon="📄" docKey="tailoredResume" content={generatedDocs.tailoredResume} />}
      {generatedDocs.coverLetter && <DocSection title="Cover Letter" icon="✉️" docKey="coverLetter" content={generatedDocs.coverLetter} />}
      {generatedDocs.recruiterMessage && <DocSection title="Mensagem para Recrutador (LinkedIn)" icon="💬" docKey="recruiterMessage" content={generatedDocs.recruiterMessage} />}

      {generatedDocs.tailoredResume && (
        <button onClick={() => setActiveTab("export")} style={{ ...styles.btnPrimary, padding: "14px 24px", fontSize: 15 }}>
          📦 Exportar Tudo →
        </button>
      )}
    </div>
  );
}

function MarketTab() {
  const t = useContext(LangContext);
  const [searchType, setSearchType] = useState("company");
  const [query, setQuery] = useState("");
  const [region, setRegion] = useState("us");
  const [loading, setLoading] = useState(false);
  const [results, setResults] = useState(null);
  const [history, setHistory] = useState([]);

  const search = async () => {
    if (!query.trim()) return;
    setLoading(true);
    setResults(null);
    try {
      const regionCtx = region === "us" ? "United States (salaries in USD)" : region === "br" ? "Brazil (salaries in BRL, mention PJ vs CLT differences)" : "Global (salaries in USD with regional notes)";
      const prompt = searchType === "company"
        ? `Research this company for a job seeker: "${query}"
Region focus: ${regionCtx}

Return JSON with:
{
  "company": "company name",
  "industry": "industry",
  "size": "employee count range",
  "founded": "year",
  "headquarters": "city, country",
  "rating": number 1.0-5.0,
  "recommendToFriend": "percentage",
  "ceoApproval": "percentage",
  "salaries": [
    { "role": "job title", "min": number, "max": number, "median": number, "currency": "USD or BRL" }
  ],
  "pros": ["pro1", "pro2", "pro3"],
  "cons": ["con1", "con2", "con3"],
  "benefits": ["benefit1", "benefit2", "benefit3"],
  "interviewDifficulty": number 1.0-5.0,
  "interviewExperience": { "positive": "percentage", "neutral": "percentage", "negative": "percentage" },
  "techStack": ["tech1", "tech2"],
  "culture": "brief culture description",
  "workLifeBalance": number 1.0-5.0,
  "careerGrowth": number 1.0-5.0,
  "compensation": number 1.0-5.0
}`
        : `Research salary data for this role: "${query}"
Region focus: ${regionCtx}

Return JSON with:
{
  "role": "job title",
  "region": "region analyzed",
  "salaryRange": { "entry": { "min": number, "max": number }, "mid": { "min": number, "max": number }, "senior": { "min": number, "max": number }, "currency": "USD or BRL" },
  "demandLevel": "high|medium|low",
  "demandTrend": "growing|stable|declining",
  "topCompanies": [
    { "name": "company", "avgSalary": number, "rating": number }
  ],
  "requiredSkills": ["skill1", "skill2"],
  "niceToHaveSkills": ["skill1", "skill2"],
  "certifications": ["cert1", "cert2"],
  "remoteAvailability": "percentage of roles offering remote",
  "contractTypes": ["type1 with percentage"],
  "marketInsight": "brief paragraph about current market for this role"
}`;

      const resp = await callClaude(
        `You are a job market analyst with access to Glassdoor, Levels.fyi, PayScale, and LinkedIn Salary data. Generate realistic, data-driven market intelligence. Return ONLY valid JSON, no markdown, no backticks.`,
        prompt
      );
      const clean = resp.replace(/```json|```/g, "").trim();
      const parsed = JSON.parse(clean);
      setResults({ type: searchType, data: parsed });
      setHistory((prev) => [{ query, type: searchType, region, timestamp: new Date().toLocaleTimeString("pt-BR"), data: parsed }, ...prev.slice(0, 9)]);
    } catch (err) {
      console.error("Market search error:", err);
    }
    setLoading(false);
  };

  const StarRating = ({ value, max = 5 }) => {
    const pct = (value / max) * 100;
    const color = value >= 4 ? "var(--success)" : value >= 3 ? "var(--warning)" : "var(--error)";
    return (
      <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
        <div style={{ width: 80, height: 6, borderRadius: 3, background: "var(--bg-tertiary)", overflow: "hidden" }}>
          <div style={{ width: `${pct}%`, height: "100%", borderRadius: 3, background: color, transition: "width 0.6s ease" }} />
        </div>
        <span style={{ fontSize: 13, fontWeight: 600, color }}>{value.toFixed(1)}</span>
      </div>
    );
  };

  const SalaryBar = ({ label, min, max, median, currency }) => {
    const fmt = (v) => currency === "BRL" ? `R$ ${(v / 1000).toFixed(0)}k` : `$${(v / 1000).toFixed(0)}k`;
    const maxVal = max * 1.2;
    return (
      <div style={{ marginBottom: 12 }}>
        <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}>
          <span style={{ fontSize: 13, color: "var(--text-primary)", fontWeight: 500 }}>{label}</span>
          <span style={{ fontSize: 12, color: "var(--text-tertiary)" }}>{fmt(min)} – {fmt(max)}{median ? ` (med: ${fmt(median)})` : ""}</span>
        </div>
        <div style={{ position: "relative", height: 8, borderRadius: 4, background: "var(--bg-tertiary)" }}>
          <div style={{ position: "absolute", left: `${(min / maxVal) * 100}%`, width: `${((max - min) / maxVal) * 100}%`, height: "100%", borderRadius: 4, background: "linear-gradient(90deg, var(--accent), #a371f7)", transition: "all 0.6s ease" }} />
          {median && <div style={{ position: "absolute", left: `${(median / maxVal) * 100}%`, top: -2, width: 3, height: 12, borderRadius: 2, background: "var(--text-primary)" }} />}
        </div>
      </div>
    );
  };

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 20 }}>
      <div style={styles.card}>
        <h3 style={{ margin: "0 0 16px", color: "var(--text-primary)", fontSize: 16, fontWeight: 600 }}>💰 {t.market.title}</h3>
        <div style={{ display: "flex", gap: 8, marginBottom: 16 }}>
          {[["company", `🏢 ${t.market.company}`], ["role", `👤 ${t.market.role}`]].map(([val, label]) => (
            <button key={val} onClick={() => setSearchType(val)} style={{
              padding: "8px 20px", borderRadius: 8, fontSize: 13, fontWeight: 500, cursor: "pointer", fontFamily: "inherit",
              border: searchType === val ? "1.5px solid var(--accent)" : "1px solid var(--border)",
              background: searchType === val ? "rgba(88,166,255,0.12)" : "var(--bg-tertiary)",
              color: searchType === val ? "var(--accent)" : "var(--text-tertiary)",
            }}>{label}</button>
          ))}
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr", gap: 12 }}>
          <div>
            <label style={styles.label}>{searchType === "company" ? "Nome da Empresa" : "Título do Cargo"}</label>
            <input style={styles.input} value={query} onChange={(e) => setQuery(e.target.value)} placeholder={searchType === "company" ? "Ex: Google, CI&T, iFood..." : "Ex: QA Engineer, SDET, DevOps..."} onKeyDown={(e) => e.key === "Enter" && search()} />
          </div>
          <div>
            <label style={styles.label}>Região</label>
            <select style={styles.input} value={region} onChange={(e) => setRegion(e.target.value)}>
              <option value="us">🇺🇸 Estados Unidos (USD)</option>
              <option value="br">🇧🇷 Brasil (BRL)</option>
              <option value="global">🌐 Global</option>
            </select>
          </div>
        </div>
        <button onClick={search} disabled={loading || !query.trim()} style={{ ...styles.btnPrimary, marginTop: 16, width: "100%", opacity: !query.trim() ? 0.5 : 1 }}>
          {loading ? "⏳ Analisando mercado..." : "🔍 Pesquisar"}
        </button>
      </div>

      {results?.type === "company" && results.data && (() => {
        const d = results.data;
        return (
          <>
            <div style={styles.card}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
                <div>
                  <h3 style={{ margin: 0, fontSize: 20, color: "var(--text-primary)", fontWeight: 700 }}>{d.company}</h3>
                  <div style={{ color: "var(--text-secondary)", fontSize: 13, marginTop: 4 }}>{d.industry} · {d.size} · {d.headquarters} · Fundada em {d.founded}</div>
                </div>
                <div style={{ textAlign: "center", padding: "8px 16px", background: d.rating >= 4 ? "var(--success-bg)" : d.rating >= 3 ? "var(--warning-bg)" : "var(--error-bg)", borderRadius: 10 }}>
                  <div style={{ fontSize: 28, fontWeight: 700, color: d.rating >= 4 ? "var(--success)" : d.rating >= 3 ? "var(--warning)" : "var(--error)" }}>{d.rating?.toFixed(1)}</div>
                  <div style={{ fontSize: 10, color: "var(--text-tertiary)" }}>/ 5.0</div>
                </div>
              </div>
            </div>

            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr 1fr", gap: 12 }}>
              {[
                ["Work-Life Balance", d.workLifeBalance],
                ["Carreira & Crescimento", d.careerGrowth],
                ["Compensação", d.compensation],
                ["Entrevista", d.interviewDifficulty],
              ].map(([label, val]) => (
                <div key={label} style={{ ...styles.card, padding: 16 }}>
                  <div style={{ fontSize: 11, color: "var(--text-tertiary)", marginBottom: 8, fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.04em" }}>{label}</div>
                  <StarRating value={val || 0} />
                </div>
              ))}
            </div>

            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
              <div style={{ ...styles.card, padding: 16, textAlign: "center" }}>
                <div style={{ fontSize: 11, color: "var(--text-tertiary)", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.04em" }}>Recomenda a Amigos</div>
                <div style={{ fontSize: 28, fontWeight: 700, color: "var(--accent)", marginTop: 6 }}>{d.recommendToFriend}</div>
              </div>
              <div style={{ ...styles.card, padding: 16, textAlign: "center" }}>
                <div style={{ fontSize: 11, color: "var(--text-tertiary)", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.04em" }}>Aprovação do CEO</div>
                <div style={{ fontSize: 28, fontWeight: 700, color: "var(--accent)", marginTop: 6 }}>{d.ceoApproval}</div>
              </div>
            </div>

            <div style={styles.card}>
              <h4 style={{ margin: "0 0 16px", color: "var(--text-primary)", fontSize: 15, fontWeight: 600 }}>💵 Faixas Salariais</h4>
              {d.salaries?.map((s, i) => <SalaryBar key={i} label={s.role} min={s.min} max={s.max} median={s.median} currency={s.currency} />)}
            </div>

            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
              <div style={styles.card}>
                <h4 style={{ margin: "0 0 10px", color: "var(--success)", fontSize: 14 }}>👍 Prós</h4>
                <ul style={{ margin: 0, paddingLeft: 18, color: "var(--text-secondary)", fontSize: 13, lineHeight: 1.8 }}>
                  {d.pros?.map((p, i) => <li key={i}>{p}</li>)}
                </ul>
              </div>
              <div style={styles.card}>
                <h4 style={{ margin: "0 0 10px", color: "var(--error)", fontSize: 14 }}>👎 Contras</h4>
                <ul style={{ margin: 0, paddingLeft: 18, color: "var(--text-secondary)", fontSize: 13, lineHeight: 1.8 }}>
                  {d.cons?.map((c, i) => <li key={i}>{c}</li>)}
                </ul>
              </div>
            </div>

            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
              <div style={styles.card}>
                <h4 style={{ margin: "0 0 10px", color: "var(--accent)", fontSize: 14 }}>🎁 Benefícios</h4>
                <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
                  {d.benefits?.map((b, i) => <span key={i} style={{ ...styles.skillTag, background: "rgba(88,166,255,0.1)", color: "var(--accent)", border: "1px solid rgba(88,166,255,0.25)" }}>{b}</span>)}
                </div>
              </div>
              <div style={styles.card}>
                <h4 style={{ margin: "0 0 10px", color: "var(--accent)", fontSize: 14 }}>🛠️ Tech Stack</h4>
                <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
                  {d.techStack?.map((t, i) => <span key={i} style={styles.skillTag}>{t}</span>)}
                </div>
              </div>
            </div>

            <div style={styles.card}>
              <h4 style={{ margin: "0 0 10px", color: "var(--text-primary)", fontSize: 14 }}>🎯 Processo de Entrevista</h4>
              <div style={{ display: "flex", gap: 16 }}>
                {[["Positiva", d.interviewExperience?.positive, "var(--success)"], ["Neutra", d.interviewExperience?.neutral, "var(--warning)"], ["Negativa", d.interviewExperience?.negative, "var(--error)"]].map(([label, val, color]) => (
                  <div key={label} style={{ flex: 1, textAlign: "center", padding: 12, background: "var(--bg-tertiary)", borderRadius: 8 }}>
                    <div style={{ fontSize: 20, fontWeight: 700, color }}>{val}</div>
                    <div style={{ fontSize: 11, color: "var(--text-tertiary)", marginTop: 2 }}>{label}</div>
                  </div>
                ))}
              </div>
              <p style={{ color: "var(--text-secondary)", fontSize: 13, marginTop: 12, lineHeight: 1.6 }}>{d.culture}</p>
            </div>
          </>
        );
      })()}

      {results?.type === "role" && results.data && (() => {
        const d = results.data;
        return (
          <>
            <div style={styles.card}>
              <h3 style={{ margin: 0, fontSize: 20, color: "var(--text-primary)", fontWeight: 700 }}>{d.role}</h3>
              <div style={{ color: "var(--text-secondary)", fontSize: 13, marginTop: 4 }}>{d.region}</div>
              <div style={{ display: "flex", gap: 12, marginTop: 16 }}>
                <div style={{ flex: 1, padding: 16, background: "var(--bg-tertiary)", borderRadius: 10, textAlign: "center" }}>
                  <div style={{ fontSize: 11, color: "var(--text-tertiary)", fontWeight: 600, textTransform: "uppercase" }}>Demanda</div>
                  <div style={{ fontSize: 22, fontWeight: 700, marginTop: 4, color: d.demandLevel === "high" ? "var(--success)" : d.demandLevel === "medium" ? "var(--warning)" : "var(--error)" }}>
                    {d.demandLevel === "high" ? "🔥 Alta" : d.demandLevel === "medium" ? "📊 Média" : "📉 Baixa"}
                  </div>
                </div>
                <div style={{ flex: 1, padding: 16, background: "var(--bg-tertiary)", borderRadius: 10, textAlign: "center" }}>
                  <div style={{ fontSize: 11, color: "var(--text-tertiary)", fontWeight: 600, textTransform: "uppercase" }}>Tendência</div>
                  <div style={{ fontSize: 22, fontWeight: 700, marginTop: 4, color: d.demandTrend === "growing" ? "var(--success)" : d.demandTrend === "stable" ? "var(--warning)" : "var(--error)" }}>
                    {d.demandTrend === "growing" ? "📈 Crescendo" : d.demandTrend === "stable" ? "➡️ Estável" : "📉 Caindo"}
                  </div>
                </div>
                <div style={{ flex: 1, padding: 16, background: "var(--bg-tertiary)", borderRadius: 10, textAlign: "center" }}>
                  <div style={{ fontSize: 11, color: "var(--text-tertiary)", fontWeight: 600, textTransform: "uppercase" }}>Remote</div>
                  <div style={{ fontSize: 22, fontWeight: 700, marginTop: 4, color: "var(--accent)" }}>{d.remoteAvailability}</div>
                </div>
              </div>
            </div>

            <div style={styles.card}>
              <h4 style={{ margin: "0 0 16px", color: "var(--text-primary)", fontSize: 15, fontWeight: 600 }}>💵 Faixas Salariais por Nível</h4>
              {d.salaryRange && <>
                <SalaryBar label="🟢 Entry-Level" min={d.salaryRange.entry.min} max={d.salaryRange.entry.max} currency={d.salaryRange.currency} />
                <SalaryBar label="🟡 Mid-Level" min={d.salaryRange.mid.min} max={d.salaryRange.mid.max} currency={d.salaryRange.currency} />
                <SalaryBar label="🔴 Senior" min={d.salaryRange.senior.min} max={d.salaryRange.senior.max} currency={d.salaryRange.currency} />
              </>}
            </div>

            <div style={styles.card}>
              <h4 style={{ margin: "0 0 12px", color: "var(--text-primary)", fontSize: 15, fontWeight: 600 }}>🏢 Top Empresas Contratando</h4>
              <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                {d.topCompanies?.map((c, i) => (
                  <div key={i} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "10px 14px", background: "var(--bg-tertiary)", borderRadius: 8 }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                      <span style={{ fontSize: 14, fontWeight: 700, color: "var(--text-tertiary)", width: 20 }}>{i + 1}</span>
                      <span style={{ fontWeight: 600, color: "var(--text-primary)", fontSize: 14 }}>{c.name}</span>
                    </div>
                    <div style={{ display: "flex", alignItems: "center", gap: 16 }}>
                      <span style={{ fontSize: 13, color: "var(--accent)" }}>{d.salaryRange?.currency === "BRL" ? `R$ ${(c.avgSalary / 1000).toFixed(0)}k` : `$${(c.avgSalary / 1000).toFixed(0)}k`}</span>
                      <StarRating value={c.rating} />
                    </div>
                  </div>
                ))}
              </div>
            </div>

            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
              <div style={styles.card}>
                <h4 style={{ margin: "0 0 10px", color: "var(--error)", fontSize: 14 }}>🔴 Skills Obrigatórias</h4>
                <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
                  {d.requiredSkills?.map((s, i) => <span key={i} style={{ ...styles.skillTag, background: "var(--error-bg)", color: "var(--error)", border: "1px solid rgba(248,81,73,0.3)" }}>{s}</span>)}
                </div>
              </div>
              <div style={styles.card}>
                <h4 style={{ margin: "0 0 10px", color: "var(--success)", fontSize: 14 }}>🟢 Diferenciais</h4>
                <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
                  {d.niceToHaveSkills?.map((s, i) => <span key={i} style={{ ...styles.skillTag, background: "var(--success-bg)", color: "var(--success)", border: "1px solid rgba(52,208,88,0.3)" }}>{s}</span>)}
                </div>
              </div>
            </div>

            {d.certifications?.length > 0 && (
              <div style={styles.card}>
                <h4 style={{ margin: "0 0 10px", color: "var(--accent)", fontSize: 14 }}>📜 Certificações Valorizadas</h4>
                <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
                  {d.certifications.map((c, i) => <span key={i} style={{ ...styles.skillTag, background: "rgba(88,166,255,0.1)", color: "var(--accent)", border: "1px solid rgba(88,166,255,0.25)" }}>{c}</span>)}
                </div>
              </div>
            )}

            <div style={styles.card}>
              <h4 style={{ margin: "0 0 10px", color: "var(--text-primary)", fontSize: 14 }}>📊 Visão de Mercado</h4>
              <p style={{ color: "var(--text-secondary)", fontSize: 14, lineHeight: 1.7, margin: 0 }}>{d.marketInsight}</p>
              {d.contractTypes?.length > 0 && (
                <div style={{ marginTop: 12, display: "flex", gap: 8, flexWrap: "wrap" }}>
                  {d.contractTypes.map((ct, i) => <span key={i} style={{ ...styles.badge, background: "var(--bg-tertiary)", color: "var(--text-secondary)", padding: "4px 10px" }}>{ct}</span>)}
                </div>
              )}
            </div>
          </>
        );
      })()}

      {history.length > 0 && (
        <div style={styles.card}>
          <h4 style={{ margin: "0 0 12px", color: "var(--text-tertiary)", fontSize: 13, fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.04em" }}>Histórico de Pesquisas</h4>
          <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
            {history.map((h, i) => (
              <div key={i} onClick={() => { setQuery(h.query); setSearchType(h.type); setRegion(h.region); setResults({ type: h.type, data: h.data }); }}
                style={{ display: "flex", justifyContent: "space-between", padding: "8px 12px", background: "var(--bg-tertiary)", borderRadius: 6, cursor: "pointer", fontSize: 13, transition: "border-color 0.15s", border: "1px solid transparent" }}
                onMouseEnter={(e) => e.currentTarget.style.borderColor = "var(--border)"}
                onMouseLeave={(e) => e.currentTarget.style.borderColor = "transparent"}>
                <span style={{ color: "var(--text-primary)" }}>{h.type === "company" ? "🏢" : "👤"} {h.query}</span>
                <span style={{ color: "var(--text-tertiary)", fontSize: 11 }}>{h.timestamp}</span>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

function ExportTab({ jobs, generatedDocs, selectedJob }) {
  const t = useContext(LangContext);
  const [exported, setExported] = useState(false);

  const exportToExcel = () => {
    const wb = XLSX.utils.book_new();

    // Sheet 1: Overview
    const overviewData = jobs.map((j) => ({
      "Vaga": j.title,
      "Empresa": j.company,
      "Localização": j.location,
      "Fonte": j.source,
      "Data": j.date,
      "Visa Sponsor": j.sponsorship === "yes" ? "Sim" : j.sponsorship === "no" ? "Não" : "N/I",
      "Modelo": j.workModel && j.workModel !== "unknown" ? j.workModel : "N/I",
      "Score ATS": j.atsScore ?? "—",
      "Compatibilidade": j.compatibilityScore ?? "—",
      "Match Experiência": j.analysis?.experienceMatch ?? "—",
      "Keywords Match": j.analysis?.matchedKeywords?.length ?? "—",
      "Keywords Ausentes": j.analysis?.missingKeywords?.length ?? "—",
      "Status": j.analyzed ? "Analisada" : "Pendente",
    }));
    const ws1 = XLSX.utils.json_to_sheet(overviewData);
    ws1["!cols"] = [{ wch: 30 }, { wch: 20 }, { wch: 20 }, { wch: 10 }, { wch: 12 }, { wch: 12 }, { wch: 10 }, { wch: 10 }, { wch: 14 }, { wch: 16 }, { wch: 14 }, { wch: 16 }, { wch: 12 }];
    XLSX.utils.book_append_sheet(wb, ws1, "Vagas Overview");

    // Sheet 2: Detailed Analysis
    const analysisData = jobs.filter((j) => j.analyzed).map((j) => ({
      "Vaga": j.title,
      "Empresa": j.company,
      "Score ATS": j.atsScore,
      "Compatibilidade": j.compatibilityScore,
      "Keywords Encontradas": j.analysis?.matchedKeywords?.join(", ") ?? "",
      "Keywords Ausentes": j.analysis?.missingKeywords?.join(", ") ?? "",
      "Pontos Fortes": j.analysis?.strengthPoints?.join(" | ") ?? "",
      "Pontos Fracos": j.analysis?.weakPoints?.join(" | ") ?? "",
      "Recomendações": j.analysis?.recommendations?.join(" | ") ?? "",
      "Avaliação Geral": j.analysis?.overallAssessment ?? "",
    }));
    if (analysisData.length) {
      const ws2 = XLSX.utils.json_to_sheet(analysisData);
      ws2["!cols"] = [{ wch: 30 }, { wch: 20 }, { wch: 10 }, { wch: 14 }, { wch: 40 }, { wch: 40 }, { wch: 50 }, { wch: 50 }, { wch: 50 }, { wch: 60 }];
      XLSX.utils.book_append_sheet(wb, ws2, "Análise Detalhada");
    }

    // Sheet 3: Generated Documents
    if (selectedJob && generatedDocs.tailoredResume) {
      const docsData = [
        { "Tipo": "Currículo Personalizado", "Vaga": selectedJob.title, "Empresa": selectedJob.company, "Conteúdo": generatedDocs.tailoredResume },
        { "Tipo": "Cover Letter", "Vaga": selectedJob.title, "Empresa": selectedJob.company, "Conteúdo": generatedDocs.coverLetter ?? "" },
        { "Tipo": "Mensagem Recrutador", "Vaga": selectedJob.title, "Empresa": selectedJob.company, "Conteúdo": generatedDocs.recruiterMessage ?? "" },
      ];
      const ws3 = XLSX.utils.json_to_sheet(docsData);
      ws3["!cols"] = [{ wch: 22 }, { wch: 30 }, { wch: 20 }, { wch: 80 }];
      XLSX.utils.book_append_sheet(wb, ws3, "Documentos Gerados");
    }

    // Sheet 4: Job Descriptions
    const descData = jobs.map((j) => ({
      "Vaga": j.title,
      "Empresa": j.company,
      "Descrição Completa": j.description,
    }));
    const ws4 = XLSX.utils.json_to_sheet(descData);
    ws4["!cols"] = [{ wch: 30 }, { wch: 20 }, { wch: 100 }];
    XLSX.utils.book_append_sheet(wb, ws4, "Descrições");

    XLSX.writeFile(wb, `candidaturas_${new Date().toISOString().slice(0, 10)}.xlsx`);
    setExported(true);
  };

  const analyzed = jobs.filter((j) => j.analyzed).length;

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 20 }}>
      <div style={styles.card}>
        <h3 style={{ margin: "0 0 20px", color: "var(--text-primary)", fontSize: 18, fontWeight: 600 }}>📦 Resumo da Exportação</h3>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr 1fr", gap: 16 }}>
          {[
            ["Vagas Coletadas", jobs.length, "🔍"],
            ["Vagas Analisadas", analyzed, "📊"],
            ["Documentos Gerados", generatedDocs.tailoredResume ? 3 : 0, "📝"],
            ["Planilhas", generatedDocs.tailoredResume ? 4 : analyzed ? 2 : 1, "📑"],
          ].map(([label, value, icon]) => (
            <div key={label} style={{ textAlign: "center", padding: 20, background: "var(--bg-tertiary)", borderRadius: 10 }}>
              <div style={{ fontSize: 28 }}>{icon}</div>
              <div style={{ fontSize: 28, fontWeight: 700, color: "var(--accent)", marginTop: 4 }}>{value}</div>
              <div style={{ fontSize: 12, color: "var(--text-tertiary)", marginTop: 4 }}>{label}</div>
            </div>
          ))}
        </div>
      </div>

      <div style={styles.card}>
        <h4 style={{ margin: "0 0 12px", color: "var(--text-primary)", fontSize: 15 }}>O arquivo Excel conterá:</h4>
        <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
          {[
            ["Vagas Overview", "Todas as vagas com scores, datas e status"],
            ["Análise Detalhada", "Keywords, pontos fortes/fracos, recomendações"],
            ["Documentos Gerados", "Currículo personalizado, cover letter, mensagem recrutador"],
            ["Descrições", "Texto completo de cada vaga"],
          ].map(([sheet, desc]) => (
            <div key={sheet} style={{ display: "flex", gap: 12, padding: 10, background: "var(--bg-tertiary)", borderRadius: 8 }}>
              <span style={{ color: "var(--accent)", fontWeight: 600, fontSize: 13, minWidth: 160 }}>📑 {sheet}</span>
              <span style={{ color: "var(--text-secondary)", fontSize: 13 }}>{desc}</span>
            </div>
          ))}
        </div>
      </div>

      <button onClick={exportToExcel} style={{ ...styles.btnPrimary, padding: "16px 24px", fontSize: 16 }}>
        {exported ? "✅ Exportado! Clique para exportar novamente" : "⬇️ Exportar Planilha Excel"}
      </button>
    </div>
  );
}

const styles = {
  card: {
    background: "var(--bg-secondary)",
    borderRadius: 12,
    padding: 20,
    border: "1px solid var(--border)",
  },
  label: {
    display: "block",
    fontSize: 12,
    fontWeight: 600,
    color: "var(--text-tertiary)",
    textTransform: "uppercase",
    letterSpacing: "0.05em",
    marginBottom: 6,
  },
  value: {
    margin: 0,
    color: "var(--text-primary)",
    fontSize: 14,
  },
  input: {
    width: "100%",
    padding: "10px 12px",
    borderRadius: 8,
    border: "1px solid var(--border)",
    background: "var(--bg-tertiary)",
    color: "var(--text-primary)",
    fontSize: 14,
    fontFamily: "inherit",
    boxSizing: "border-box",
    outline: "none",
  },
  btnPrimary: {
    padding: "10px 20px",
    borderRadius: 10,
    border: "none",
    background: "var(--accent)",
    color: "#fff",
    fontSize: 14,
    fontWeight: 600,
    cursor: "pointer",
    fontFamily: "inherit",
  },
  btnSecondary: {
    padding: "8px 16px",
    borderRadius: 8,
    border: "1px solid var(--border)",
    background: "var(--bg-tertiary)",
    color: "var(--text-primary)",
    fontSize: 13,
    fontWeight: 500,
    cursor: "pointer",
    fontFamily: "inherit",
  },
  btnSmall: {
    padding: "4px 10px",
    borderRadius: 6,
    border: "1px solid var(--border)",
    background: "var(--bg-tertiary)",
    color: "var(--text-secondary)",
    fontSize: 12,
    cursor: "pointer",
    fontFamily: "inherit",
  },
  skillTag: {
    display: "inline-flex",
    alignItems: "center",
    padding: "4px 10px",
    borderRadius: 6,
    background: "var(--bg-tertiary)",
    color: "var(--text-secondary)",
    fontSize: 12,
    border: "1px solid var(--border)",
  },
  badge: {
    padding: "3px 8px",
    borderRadius: 6,
    fontSize: 11,
    fontWeight: 600,
  },
};

export default function App() {
  const [activeTab, setActiveTab] = useState("resume");
  const [lang, setLang] = useState("pt");
  const [resume, setResume] = useState(DEFAULT_RESUME);
  const [jobs, setJobs] = useState([]);
  const [selectedJob, setSelectedJob] = useState(null);
  const [generatedDocs, setGeneratedDocs] = useState({});

  const t = T[lang];

  const cssVars = {
    "--bg-primary": "#0d1117",
    "--bg-secondary": "#161b22",
    "--bg-tertiary": "#21262d",
    "--border": "#30363d",
    "--text-primary": "#e6edf3",
    "--text-secondary": "#8b949e",
    "--text-tertiary": "#6e7681",
    "--accent": "#58a6ff",
    "--success": "#34d058",
    "--success-bg": "rgba(52,208,88,0.12)",
    "--warning": "#e3b341",
    "--warning-bg": "rgba(227,179,65,0.12)",
    "--error": "#f85149",
    "--error-bg": "rgba(248,81,73,0.12)",
  };

  return (
    <LangContext.Provider value={t}>
    <div style={{ ...cssVars, fontFamily: "'Inter', system-ui, -apple-system, sans-serif", background: "var(--bg-primary)", color: "var(--text-primary)", minHeight: "100vh", padding: 0 }}>
      <style>{spinnerCSS}</style>
      {/* Header */}
      <div style={{ padding: "20px 24px 0", borderBottom: "1px solid var(--border)" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 16 }}>
          <div style={{ width: 36, height: 36, borderRadius: 8, background: "linear-gradient(135deg, var(--accent), #a371f7)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>🎯</div>
          <div>
            <h1 style={{ margin: 0, fontSize: 18, fontWeight: 700 }}>{t.appTitle}</h1>
            <p style={{ margin: 0, fontSize: 12, color: "var(--text-tertiary)" }}>{t.appSubtitle}</p>
          </div>
          <div style={{ marginLeft: "auto", display: "flex", gap: 8, alignItems: "center" }}>
            <span style={{ padding: "2px 8px", borderRadius: 5, fontSize: 11, background: "var(--bg-tertiary)", color: "var(--text-secondary)" }}>{jobs.filter((j) => !j.status || j.status === "new").length} {t.header.new}</span>
            <span style={{ padding: "2px 8px", borderRadius: 5, fontSize: 11, background: "var(--success-bg)", color: "var(--success)" }}>{jobs.filter((j) => j.status === "applied").length} {t.header.applied}</span>
            <span style={{ padding: "2px 8px", borderRadius: 5, fontSize: 11, background: "rgba(88,166,255,0.12)", color: "var(--accent)" }}>{jobs.filter((j) => j.status === "saved").length} {t.header.saved}</span>
            <div style={{ width: 1, height: 20, background: "var(--border)", margin: "0 4px" }} />
            <div style={{ display: "flex", borderRadius: 6, overflow: "hidden", border: "1px solid var(--border)" }}>
              {[["pt", "🇧🇷"], ["en", "🇺🇸"]].map(([l, flag]) => (
                <button key={l} onClick={() => setLang(l)} style={{
                  padding: "4px 10px", border: "none", fontSize: 14, cursor: "pointer", fontFamily: "inherit",
                  background: lang === l ? "var(--accent)" : "var(--bg-tertiary)",
                  color: lang === l ? "#fff" : "var(--text-tertiary)",
                  transition: "all 0.15s",
                }}>{flag}</button>
              ))}
            </div>
          </div>
        </div>

        {/* Tabs */}
        <div style={{ display: "flex", gap: 0 }}>
          {TABS.map((tab) => (
            <button
              key={tab.id}
              onClick={() => setActiveTab(tab.id)}
              style={{
                padding: "10px 20px",
                border: "none",
                borderBottom: activeTab === tab.id ? "2px solid var(--accent)" : "2px solid transparent",
                background: "transparent",
                color: activeTab === tab.id ? "var(--text-primary)" : "var(--text-tertiary)",
                fontSize: 13,
                fontWeight: activeTab === tab.id ? 600 : 400,
                cursor: "pointer",
                fontFamily: "inherit",
                transition: "all 0.2s",
              }}
            >
              {tab.icon} {t.tabs[tab.id]}
            </button>
          ))}
        </div>
      </div>

      {/* Content */}
      <div style={{ padding: 24, maxWidth: 960, margin: "0 auto" }}>
        {activeTab === "resume" && <ResumeTab resume={resume} setResume={setResume} />}
        {activeTab === "jobs" && <JobsTab jobs={jobs} setJobs={setJobs} setActiveTab={setActiveTab} setSelectedJob={setSelectedJob} resume={resume} />}
        {activeTab === "panel" && <PanelTab jobs={jobs} setJobs={setJobs} setSelectedJob={setSelectedJob} setActiveTab={setActiveTab} />}
        {activeTab === "documents" && <DocumentsTab selectedJob={selectedJob} resume={resume} generatedDocs={generatedDocs} setGeneratedDocs={setGeneratedDocs} setActiveTab={setActiveTab} />}
        {activeTab === "market" && <MarketTab />}
        {activeTab === "export" && <ExportTab jobs={jobs} generatedDocs={generatedDocs} selectedJob={selectedJob} />}
      </div>
    </div>
    </LangContext.Provider>
  );
}
