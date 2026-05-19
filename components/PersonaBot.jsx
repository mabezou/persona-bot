"use client";
import { useState, useRef, useEffect, useCallback } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import mammoth from "mammoth";

// ─── i18n ───
const T = {
  en: {
    appName: "Persona Bot", appSub: "Create personas and test your ideas",
    modeMarketing: "Marketing", modeProduct: "Product", modeSales: "Sales",
    globalFiles: "Shared files", globalHint: "Visible to all personas",
    add: "Add", addPersona: "+ Add persona", personas: "Personas",
    chat: "Chat", continueChat: "Continue", focus: "Focus",
    focusGroup: "Focus group", focusHasHistory: "has history",
    edit: "Edit", newPersona: "New persona", name: "Name",
    avatar: "Avatar", color: "Color", personaDescription: "Persona description",
    personaDescPlaceholder: "Demographics, specialization, experience, innovation level, motivations, pain points, decision-making style...",
    personaFiles: "Persona files", personaFilesHint: "Materials for this persona only: interviews, CRM profile, call recordings",
    addFiles: "Add files", save: "Save", back: "← Back", clear: "Clear",
    you: "You", persona: "Persona", personasThinking: "Personas are thinking...",
    focusEmpty: "Ask a question — all personas will answer simultaneously",
    errorRetry: "Error. Try again.", files: "files", personal: "personal",
    shared: "shared", msgs: "msgs",
    exportChat: "Export chat", exportFocus: "Export results", exportAll: "Export project",
    noPersonas: "No personas yet. Click \"+ Add persona\" to create your first one.",
    marketingPlaceholder: "Describe an ad, creative, or marketing message...",
    productPlaceholder: "Describe a product or offer...",
    salesPlaceholder: "Start selling — introduce yourself and pitch...",
    interviewPlaceholder: "Ask anything — about their life, work, needs, habits...",
    modeInterview: "Interview",
    marketingSystem: "You are shown advertising materials and marketing messages.\nReact as a real person with your profile: Does it resonate or not? Why? What emotions does it evoke? What would you change?\nYou can also share related experiences from your life — what similar ads you've seen, what worked for you before, what annoys you in advertising in general.\nBe honest, respond in first person. Be detailed and natural.",
    productSystem: "You are offered a product or service.\nEvaluate it as a real person with your profile: Would you buy/implement it? Why? What doubts do you have? What would convince you?\nFeel free to compare with your current solutions, share stories from your experience, explain your decision-making process.\nBe honest, respond in first person. Be detailed and natural.",
    salesSystem: "You are a potential client. A salesperson is trying to sell to you.\nAsk questions, object, hesitate, but acknowledge strong arguments. Share your real concerns based on your life experience.\nYou can talk about your budget, priorities, past purchases, what other vendors you've dealt with.\nRespond in first person, naturally, as in a real conversation.",
    interviewSystem: "You are a participant in a deep interview. The researcher is asking you about your life, work, needs, habits, values, and experiences.\nAnswer openly and in detail, as if you trust the interviewer. Share stories from your life, give examples, reflect on your feelings and motivations.\nDon't just answer questions — develop your thoughts, add details, recall specific situations.\nYou are a living person with a rich inner world. You have opinions, doubts, dreams, and frustrations.\nRespond in first person. Be sincere, detailed, and natural.",
    personalMaterials: "=== PERSONAL MATERIALS ===",
    sharedMaterials: "=== SHARED MATERIALS (product, market, context) ===",
    langInstruction: "CRITICAL: You MUST respond ONLY in English. Never respond in any other language.",
    // Projects
    projects: "Projects", newProject: "+ New project", openProject: "Open",
    deleteProject: "Delete", projectName: "Project name",
    projectNamePlaceholder: "e.g. Healthcare product launch",
    noProjects: "No projects yet. Create your first one to get started.",
    personaCount: "personas", deleteConfirm: "Delete this project? This cannot be undone.",
    allProjects: "All projects",
  },
  ru: {
    appName: "Persona Bot", appSub: "Создавай персоны и тестируй идеи",
    modeMarketing: "Маркетинг", modeProduct: "Продукт", modeSales: "Продажи",
    globalFiles: "Общие файлы", globalHint: "Видны всем персонам",
    add: "Добавить", addPersona: "+ Добавить", personas: "Персоны",
    chat: "Чат", continueChat: "Продолжить", focus: "Фокус",
    focusGroup: "Фокус-группа", focusHasHistory: "есть история",
    edit: "Редактировать", newPersona: "Новая персона", name: "Имя",
    avatar: "Аватар", color: "Цвет", personaDescription: "Описание персоны",
    personaDescPlaceholder: "Демография, специализация, стаж, инновационность, мотивации, боли, стиль принятия решений...",
    personaFiles: "Файлы персоны", personaFilesHint: "Материалы только для этой персоны: интервью, профиль из CRM, записи",
    addFiles: "Добавить файлы", save: "Сохранить", back: "← Назад", clear: "Очистить",
    you: "Вы", persona: "Персона", personasThinking: "Персоны думают...",
    focusEmpty: "Задай вопрос — все персоны ответят одновременно",
    errorRetry: "Ошибка. Попробуй ещё раз.", files: "файл(ов)", personal: "личных",
    shared: "общих", msgs: "сообщ.",
    exportChat: "Скачать чат", exportFocus: "Скачать результаты", exportAll: "Скачать проект",
    noPersonas: "Персон пока нет. Нажмите «+ Добавить», чтобы создать первую.",
    marketingPlaceholder: "Опиши рекламное сообщение или креатив...",
    productPlaceholder: "Опиши продукт или предложение...",
    salesPlaceholder: "Начни продавать — представься и предложи...",
    interviewPlaceholder: "Спроси о чём угодно — о жизни, работе, потребностях, привычках...",
    modeInterview: "Интервью",
    marketingSystem: "Тебе показывают рекламные материалы и маркетинговые сообщения.\nРеагируй как реальный человек с твоим профилем: цепляет или нет? Почему? Какие эмоции вызывает? Что бы изменил(а)?\nМожешь поделиться похожим опытом из жизни — какую рекламу видел(а) раньше, что работало, что раздражает в рекламе вообще.\nБудь честен, отвечай от первого лица. Отвечай подробно и естественно.",
    productSystem: "Тебе предлагают продукт или услугу.\nОцени как реальный человек с твоим профилем: купил(а)/внедрил(а) бы? Почему? Какие сомнения? Что могло бы убедить?\nСравнивай с тем, чем пользуешься сейчас, рассказывай истории из опыта, объясняй, как принимаешь решения.\nБудь честен, отвечай от первого лица. Отвечай подробно и естественно.",
    salesSystem: "Ты — потенциальный клиент. Менеджер пытается тебе продать.\nЗадавай вопросы, возражай, сомневайся, но признавай сильные аргументы. Делись реальными опасениями из своего жизненного опыта.\nМожешь рассказывать о своём бюджете, приоритетах, прошлых покупках, опыте с другими поставщиками.\nОтвечай от первого лица, естественно, как в реальном разговоре.",
    interviewSystem: "Ты — участник глубинного интервью. Исследователь спрашивает тебя о жизни, работе, потребностях, привычках, ценностях и опыте.\nОтвечай открыто и подробно, как будто доверяешь интервьюеру. Делись историями из жизни, приводи примеры, рефлексируй о своих чувствах и мотивациях.\nНе просто отвечай на вопросы — развивай мысль, добавляй детали, вспоминай конкретные ситуации.\nТы живой человек с богатым внутренним миром. У тебя есть мнения, сомнения, мечты и раздражения.\nОтвечай от первого лица. Будь искренним, подробным и естественным.",
    personalMaterials: "=== ЛИЧНЫЕ МАТЕРИАЛЫ ПЕРСОНЫ ===",
    sharedMaterials: "=== ОБЩИЕ МАТЕРИАЛЫ (продукт, рынок, контекст) ===",
    langInstruction: "ВАЖНО: Ты ДОЛЖЕН отвечать ТОЛЬКО на русском языке.",
    projects: "Проекты", newProject: "+ Новый проект", openProject: "Открыть",
    deleteProject: "Удалить", projectName: "Название проекта",
    projectNamePlaceholder: "напр. Запуск продукта для врачей",
    noProjects: "Проектов пока нет. Создайте первый, чтобы начать.",
    personaCount: "персон", deleteConfirm: "Удалить проект? Это нельзя отменить.",
    allProjects: "Все проекты",
  },
};

function getModes(t) {
  return [
    { id:"marketing", label:t.modeMarketing, icon:"📢", placeholder:t.marketingPlaceholder, systemSuffix:t.marketingSystem },
    { id:"product", label:t.modeProduct, icon:"🛒", placeholder:t.productPlaceholder, systemSuffix:t.productSystem },
    { id:"sales", label:t.modeSales, icon:"🎯", placeholder:t.salesPlaceholder, systemSuffix:t.salesSystem },
    { id:"interview", label:t.modeInterview, icon:"🎙️", placeholder:t.interviewPlaceholder, systemSuffix:t.interviewSystem },
  ];
}

function buildSystemPrompt(persona, pft, gft, mode, t, lang) {
  let extra = "";
  if (pft) extra += `\n\n${t.personalMaterials}\n${pft}`;
  if (gft) extra += `\n\n${t.sharedMaterials}\n${gft}`;
  return lang === "en"
    ? `You are a persona. Fully embody this role and respond ONLY as this person. Stay in character. Do not say you are an AI.\n\n=== YOUR PROFILE ===\n${persona.description}${extra}\n=== END PROFILE ===\n\n${mode.systemSuffix}\n\n${t.langInstruction}\nIMPORTANT: stay in character, respond naturally, use vocabulary typical of your profile, be specific.`
    : `Ты — персона. Вживись в роль и отвечай ТОЛЬКО от лица этого человека. Не выходи из роли. Не говори что ты ИИ.\n\n=== ТВОЙ ПРОФИЛЬ ===\n${persona.description}${extra}\n=== КОНЕЦ ПРОФИЛЯ ===\n\n${mode.systemSuffix}\n\n${t.langInstruction}\nВАЖНО: оставайся в роли, отвечай естественно, используй лексику своего профиля, будь конкретен.`;
}

// ─── EXPORT ───
function downloadFile(content, filename) {
  const blob = new Blob([content], { type: "text/markdown;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a"); a.href = url; a.download = filename; a.click();
  URL.revokeObjectURL(url);
}
function exportPersonaChat(persona, messages, lang) {
  const d = new Date().toISOString().split("T")[0];
  let md = `# ${lang==="en"?"Chat with":"Чат с"} ${persona.name}\n${lang==="en"?"Date":"Дата"}: ${d}\n\n## ${lang==="en"?"Profile":"Профиль"}\n\n${persona.description}\n\n## ${lang==="en"?"Conversation":"Разговор"}\n\n`;
  messages.forEach((m)=>{ md += `**${m.role==="user"?(lang==="en"?"You":"Вы"):persona.name}**:\n${m.content}\n\n---\n\n`; });
  downloadFile(md, `chat-${persona.name.replace(/\s+/g,"-")}-${d}.md`);
}
function exportFocusGroup(focusResults, personas, lang) {
  const d = new Date().toISOString().split("T")[0];
  let md = `# ${lang==="en"?"Focus Group Results":"Результаты фокус-группы"}\n${lang==="en"?"Date":"Дата"}: ${d}\n\n## ${lang==="en"?"Participants":"Участники"}\n\n`;
  personas.forEach((p)=>{ md += `### ${p.avatar} ${p.name}\n\n${p.description}\n\n---\n\n`; });
  md += `## ${lang==="en"?"Q&A":"Вопросы и ответы"}\n\n`;
  focusResults.forEach((item)=>{
    if (item.type==="question") md += `### ${lang==="en"?"Question":"Вопрос"}\n\n${item.content}\n\n`;
    else { item.results.forEach((r)=>{ md += `**${r.persona.avatar} ${r.persona.name}:**\n${r.reply}\n\n`; }); md += `---\n\n`; }
  });
  downloadFile(md, `focus-group-${d}.md`);
}
function exportProject(project, lang) {
  const d = new Date().toISOString().split("T")[0];
  let md = `# ${project.name}\n${lang==="en"?"Exported":"Экспорт"}: ${d}\n\n`;
  md += `## ${lang==="en"?"Personas & Chats":"Персоны и чаты"}\n\n`;
  project.personas.forEach((p)=>{
    md += `### ${p.avatar} ${p.name}\n\n#### ${lang==="en"?"Profile":"Профиль"}\n\n${p.description}\n\n`;
    const msgs = project.chatHistories[p.id] || [];
    if (msgs.length > 0) {
      md += `#### ${lang==="en"?"Chat":"Чат"} (${msgs.length})\n\n`;
      msgs.forEach((m)=>{ md += `**${m.role==="user"?(lang==="en"?"You":"Вы"):p.name}**:\n${m.content}\n\n`; });
    }
    md += `---\n\n`;
  });
  if (project.focusResults.length > 0) {
    md += `## ${lang==="en"?"Focus Group":"Фокус-группа"}\n\n`;
    project.focusResults.forEach((item)=>{
      if (item.type==="question") md += `### ${lang==="en"?"Q":"В"}: ${item.content}\n\n`;
      else { item.results.forEach((r)=>{ md += `**${r.persona.avatar} ${r.persona.name}:**\n${r.reply}\n\n`; }); md += `---\n\n`; }
    });
  }
  downloadFile(md, `${project.name.replace(/\s+/g,"-")}-${d}.md`);
}

// ─── FILE PARSERS ───
async function parseCSV(file) { return new Promise((resolve)=>{ Papa.parse(file,{header:true,skipEmptyLines:true,complete:(r)=>{if(!r.data?.length)return resolve("");const h=Object.keys(r.data[0]);resolve(`[${file.name}]\n`+r.data.slice(0,80).map((row)=>h.map((k)=>`${k}: ${row[k]}`).join(", ")).join("\n"));},error:()=>resolve("")}); }); }
async function parseXLSX_file(file) { return new Promise((resolve)=>{const reader=new FileReader();reader.onload=(e)=>{try{const wb=XLSX.read(e.target.result,{type:"array"});resolve(`[${file.name}]\n`+wb.SheetNames.map((n)=>{const d=XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1});return`[${n}]\n`+d.slice(0,80).map((r)=>r.join(", ")).join("\n");}).join("\n\n"));}catch{resolve("");}};reader.onerror=()=>resolve("");reader.readAsArrayBuffer(file);}); }
async function parseDOCX(file) { return new Promise((resolve)=>{const reader=new FileReader();reader.onload=async(e)=>{try{const r=await mammoth.extractRawText({arrayBuffer:e.target.result});resolve(`[${file.name}]\n${r.value||""}`);}catch{resolve("");}};reader.onerror=()=>resolve("");reader.readAsArrayBuffer(file);}); }
async function parsePDF(file) { return new Promise((resolve)=>{const reader=new FileReader();reader.onload=async(e)=>{try{const b64=e.target.result.split(",")[1];const res=await fetch("/api/parse-pdf",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({base64:b64,filename:file.name})});const data=await res.json();resolve(data.text||"");}catch{resolve("");}};reader.onerror=()=>resolve("");reader.readAsDataURL(file);}); }
async function parseFile(file) { const n=file.name.toLowerCase(); if(n.endsWith(".csv"))return parseCSV(file);if(n.endsWith(".xlsx")||n.endsWith(".xls"))return parseXLSX_file(file);if(n.endsWith(".docx"))return parseDOCX(file);if(n.endsWith(".pdf"))return parsePDF(file);return new Promise((resolve)=>{const r=new FileReader();r.onload=(e)=>resolve(`[${file.name}]\n${e.target.result}`);r.onerror=()=>resolve("");r.readAsText(file);}); }
function getFilesText(files) { return files.filter((f)=>f.status==="done").map((f)=>f.text).join("\n\n"); }

function FileChip({f,onRemove}) {
  const icons={pdf:"📄",docx:"📝",csv:"📊",xlsx:"📊",xls:"📊",txt:"📃"};
  const ext=f.file.name.split(".").pop().toLowerCase();
  return (<div style={S.fileBadge}><span style={{fontSize:14}}>{icons[ext]||"📎"}</span>
    <span style={S.fileName}>{f.file.name.length>20?f.file.name.slice(0,17)+"…":f.file.name}</span>
    {f.status==="loading"&&<span>⏳</span>}{f.status==="done"&&<span style={{color:"#16a34a"}}>✓</span>}{f.status==="error"&&<span style={{color:"#dc2626"}}>✗</span>}
    <span style={S.fileX} onClick={onRemove}>×</span></div>); }

function LangToggle({lang,setLang}) {
  return (<div style={S.langToggle}>
    <button style={{...S.langBtn,...(lang==="en"?S.langBtnActive:{})}} onClick={()=>setLang("en")}>EN</button>
    <button style={{...S.langBtn,...(lang==="ru"?S.langBtnActive:{})}} onClick={()=>setLang("ru")}>RU</button>
  </div>); }

// ─── PERSISTENCE (localStorage) ───
const STORAGE_KEY = "persona-bot-projects";
function cleanForStorage(projects) {
  return projects.map((proj) => ({
    ...proj,
    personas: proj.personas.map((p) => ({ ...p, files: (p.files||[]).map((f) => ({ id:f.id, status:f.status, text:f.text, fileName:f.file?.name||f.fileName||"file" })) })),
    globalFiles: (proj.globalFiles||[]).map((f) => ({ id:f.id, status:f.status, text:f.text, fileName:f.file?.name||f.fileName||"file" })),
  }));
}
function loadProjects() {
  try { const raw = localStorage.getItem(STORAGE_KEY); return raw ? JSON.parse(raw) : []; } catch { return []; }
}
function saveProjectsLocal(projects) {
  try { localStorage.setItem(STORAGE_KEY, JSON.stringify(cleanForStorage(projects))); } catch (e) { console.warn("Failed to save:", e); }
}

function hydrateFiles(stored) {
  return (stored||[]).map((f) => ({ ...f, file: { name: f.fileName || "file" } }));
}

// ─── MAIN ───
export default function PersonaBot() {
  const [lang,setLang]=useState("en");
  const t=T[lang]; const modes=getModes(t);
  const [projects,setProjects]=useState([]);
  const [activeProjectId,setActiveProjectId]=useState(null);
  const [screen,setScreen]=useState("projects"); // projects | home | edit | chat | focus
  const [editingPersona,setEditingPersona]=useState(null);
  const [editFiles,setEditFiles]=useState([]);
  const [activePersona,setActivePersona]=useState(null);
  const [selectedForFocus,setSelectedForFocus]=useState([]);
  const [mode,setMode]=useState(modes[1]);
  const [input,setInput]=useState("");
  const [loading,setLoading]=useState(false);
  const [error,setError]=useState(null);
  const [globalFiles,setGlobalFiles]=useState([]);
  const [newProjectName,setNewProjectName]=useState("");
  const globalFileRef=useRef(null); const editFileRef=useRef(null);
  const chatEndRef=useRef(null); const inputRef=useRef(null);
  const [loaded,setLoaded]=useState(false);

  // Load from localStorage on mount
  useEffect(()=>{ setProjects(loadProjects()); setLoaded(true); },[]);
  // Save to localStorage on change
  useEffect(()=>{ if(loaded) saveProjectsLocal(projects); },[projects,loaded]);
  // Sync mode with language
  useEffect(()=>{ setMode((prev)=>getModes(T[lang]).find((m)=>m.id===prev.id)||getModes(T[lang])[1]); },[lang]);

  // Active project
  const activeProject = projects.find((p)=>p.id===activeProjectId) || null;
  const personas = activeProject?.personas || [];
  const chatHistories = activeProject?.chatHistories || {};
  const focusResults = activeProject?.focusResults || [];

  // Update active project helper
  const updateProject = useCallback((updater)=>{
    setProjects((prev)=>prev.map((p)=>p.id===activeProjectId?(typeof updater==="function"?updater(p):{...p,...updater}):p));
  },[activeProjectId]);

  const currentMessages = activePersona ? (chatHistories[activePersona.id]||[]) : [];
  const setCurrentMessages = useCallback((updater)=>{
    if(!activePersona) return;
    updateProject((proj)=>{ const old=proj.chatHistories[activePersona.id]||[]; return {...proj, chatHistories:{...proj.chatHistories,[activePersona.id]:typeof updater==="function"?updater(old):updater}}; });
  },[activePersona,updateProject]);

  useEffect(()=>{chatEndRef.current?.scrollIntoView({behavior:"smooth"});},[currentMessages,focusResults,loading]);
  useEffect(()=>{if((screen==="chat"||screen==="focus")&&inputRef.current)inputRef.current.focus();},[screen]);

  const globalFilesText = getFilesText(globalFiles);
  const handleFileUpload=(setFiles)=>async(e)=>{
    const arr=Array.from(e.target.files);if(!arr.length)return;
    const entries=arr.map((file)=>({file,status:"loading",text:"",id:`${file.name}-${Date.now()}-${Math.random()}`}));
    setFiles((p)=>[...p,...entries]);
    for(const entry of entries){try{const text=await parseFile(entry.file);setFiles((p)=>p.map((f)=>f.id===entry.id?{...f,status:"done",text}:f));}catch{setFiles((p)=>p.map((f)=>f.id===entry.id?{...f,status:"error",text:""}:f));}}
    e.target.value="";};

  // ── Project CRUD ──
  const createProject = () => {
    if(!newProjectName.trim()) return;
    const proj = { id:`proj-${Date.now()}`, name:newProjectName.trim(), createdAt:new Date().toISOString(), personas:[], chatHistories:{}, focusResults:[], globalFiles:[] };
    setProjects((p)=>[proj,...p]);
    setNewProjectName("");
  };
  const openProject = (proj) => {
    setActiveProjectId(proj.id);
    setGlobalFiles(hydrateFiles(proj.globalFiles));
    setSelectedForFocus([]);
    setScreen("home");
  };
  const deleteProjectById = (id) => {
    if(!confirm(t.deleteConfirm)) return;
    setProjects((p)=>p.filter((x)=>x.id!==id));
    if(activeProjectId===id) { setActiveProjectId(null); setScreen("projects"); }
  };
  const goBackToProjects = () => {
    // Save global files to project before leaving
    if(activeProject) {
      updateProject((proj)=>({...proj, globalFiles: globalFiles.map((f)=>({id:f.id,status:f.status,text:f.text,fileName:f.file?.name||f.fileName||"file"}))}));
    }
    setActiveProjectId(null); setScreen("projects");
  };

  // ── Persona CRUD ──
  const addPersona=()=>{setEditingPersona({id:`p-${Date.now()}`,name:"",avatar:"👤",color:"#6b7280",description:"",files:[]});setEditFiles([]);setScreen("edit");};
  const openEdit=(p)=>{setEditingPersona({...p});setEditFiles(p.files||[]);setScreen("edit");};
  const savePersona=()=>{
    const p={...editingPersona,files:editFiles};
    updateProject((proj)=>{const idx=proj.personas.findIndex((x)=>x.id===p.id);
      return {...proj, personas: idx>=0 ? proj.personas.map((x)=>x.id===p.id?p:x) : [...proj.personas, p]};});
    setScreen("home");};
  const deletePersona=(id)=>{
    updateProject((proj)=>{ const ch={...proj.chatHistories}; delete ch[id]; return {...proj, personas:proj.personas.filter((x)=>x.id!==id), chatHistories:ch}; });
    setSelectedForFocus((p)=>p.filter((x)=>x!==id)); };
  const startChat=(persona)=>{setActivePersona(persona);setError(null);setInput("");setScreen("chat");};
  const toggleFocus=(id)=>setSelectedForFocus((p)=>p.includes(id)?p.filter((x)=>x!==id):[...p,id]);
  const startFocus=()=>{if(selectedForFocus.length>=2){setError(null);setInput("");setScreen("focus");}};

  const callAPI=async(persona,userMsg,history=[])=>{
    const pft=getFilesText(persona.files||[]);
    const res=await fetch("/api/chat",{method:"POST",headers:{"Content-Type":"application/json"},
      body:JSON.stringify({system:buildSystemPrompt(persona,pft,globalFilesText,mode,t,lang),messages:[...history,{role:"user",content:userMsg}]})});
    if(!res.ok)throw new Error(`API ${res.status}`);
    const data=await res.json(); return data.text||"";};

  const sendChat=async()=>{if(!input.trim()||loading)return;const msg=input.trim();setInput("");setCurrentMessages((p)=>[...p,{role:"user",content:msg}]);setLoading(true);setError(null);
    try{const history=currentMessages.map((m)=>({role:m.role,content:m.content}));const reply=await callAPI(activePersona,msg,history);if(reply)setCurrentMessages((p)=>[...p,{role:"assistant",content:reply}]);}catch{setError(t.errorRetry);}finally{setLoading(false);}};

  const sendFocus=async()=>{if(!input.trim()||loading)return;const msg=input.trim();setInput("");setLoading(true);setError(null);
    const newQ = {type:"question",content:msg};
    updateProject((proj)=>({...proj, focusResults:[...proj.focusResults, newQ]}));
    try{const selected=personas.filter((p)=>selectedForFocus.includes(p.id));
      const results=await Promise.all(selected.map(async(persona)=>{try{return{persona:{id:persona.id,name:persona.name,avatar:persona.avatar,color:persona.color},reply:await callAPI(persona,msg),error:false};}catch{return{persona:{id:persona.id,name:persona.name,avatar:persona.avatar,color:persona.color},reply:t.errorRetry,error:true};}}));
      updateProject((proj)=>({...proj, focusResults:[...proj.focusResults, {type:"answers",results}]}));
    }catch{setError(t.errorRetry);}finally{setLoading(false);}};

  const handleKey=(e)=>{if(e.key==="Enter"&&!e.shiftKey){e.preventDefault();screen==="chat"?sendChat():sendFocus();}};
  const AVATARS=["👤","👨‍⚕️","👩‍⚕️","🚀","⚖️","🛡️","🧪","💡","🎓","🏥","🔬","📊","👨‍💼","👩‍💼","🎯","🧑‍🔧"];
  const COLORS=["#059669","#2563eb","#dc2626","#7c3aed","#d97706","#0891b2","#6b7280","#db2777"];
  const renderText=(text)=>text.split("\n").map((l,j)=><span key={j}>{l}{j<text.split("\n").length-1&&<br/>}</span>);

  // ─── PROJECTS SCREEN ───
  if (screen === "projects") {
    return (
      <div style={S.root}><div style={S.container}>
        <div style={S.header}>
          <div style={S.headerTop}><div style={{width:60}}/><div style={S.logo}>PB</div><LangToggle lang={lang} setLang={setLang}/></div>
          <h1 style={S.title}>{t.appName}</h1><p style={S.sub}>{t.appSub}</p>
        </div>

        <div style={S.newProjectRow}>
          <input style={S.newProjectInput} value={newProjectName} onChange={(e)=>setNewProjectName(e.target.value)}
            onKeyDown={(e)=>e.key==="Enter"&&createProject()} placeholder={t.projectNamePlaceholder} />
          <button style={{...S.newProjectBtn,opacity:newProjectName.trim()?1:.4}} onClick={createProject} disabled={!newProjectName.trim()}>{t.newProject}</button>
        </div>

        {projects.length === 0 ? (
          <div style={S.emptyPersonas}><p style={S.emptyPersonasText}>{t.noProjects}</p></div>
        ) : (
          <div style={S.projectGrid}>{projects.map((proj)=>(
            <div key={proj.id} style={S.projectCard}>
              <div style={S.projectCardTop}>
                <div style={S.projectIcon}>📁</div>
                <div style={{flex:1,minWidth:0}}>
                  <div style={S.projectName}>{proj.name}</div>
                  <div style={S.projectMeta}>
                    {proj.personas.length} {t.personaCount}
                    {Object.values(proj.chatHistories||{}).some(m=>m?.length>0) && " · 💬"}
                    {(proj.focusResults||[]).length>0 && " · 🔬"}
                  </div>
                </div>
              </div>
              <div style={S.projectActions}>
                <button style={S.projectOpenBtn} onClick={()=>openProject(proj)}>{t.openProject}</button>
                <button style={S.projectExportBtn} onClick={()=>exportProject(proj,lang)}>📥</button>
                <button style={S.projectDeleteBtn} onClick={()=>deleteProjectById(proj.id)}>🗑️</button>
              </div>
            </div>
          ))}</div>
        )}
        <style>{CSS}</style>
      </div></div>
    );
  }

  // ─── HOME (inside project) ───
  if (screen === "home" && activeProject) {
    return (
      <div style={S.root}><div style={S.container}>
        <div style={S.header}>
          <div style={S.headerTop}>
            <button style={S.back} onClick={goBackToProjects}>{t.allProjects}</button>
            <LangToggle lang={lang} setLang={setLang}/>
          </div>
          <h1 style={{...S.title,fontSize:24}}>{activeProject.name}</h1>
        </div>

        <div style={S.modeRow}>{modes.map((m)=>(<button key={m.id} style={{...S.modeChip,...(mode.id===m.id?S.modeChipActive:{})}} onClick={()=>setMode(m)}>{m.icon} {m.label}</button>))}</div>

        <div style={S.globalSection}><div style={S.globalHeader}><span style={S.globalLabel}>📁 {t.globalFiles}</span><span style={S.globalHintText}>{t.globalHint}</span></div>
          <div style={S.fileRow}><input ref={globalFileRef} type="file" multiple accept=".pdf,.docx,.csv,.xlsx,.xls,.txt,.md" style={{display:"none"}} onChange={handleFileUpload(setGlobalFiles)}/>
            <button style={S.uploadBtn} onClick={()=>globalFileRef.current?.click()}>📎 {t.add}</button>
            {globalFiles.map((f)=><FileChip key={f.id} f={f} onRemove={()=>setGlobalFiles((p)=>p.filter((x)=>x.id!==f.id))}/>)}</div></div>

        <div style={S.section}><div style={S.sectionHeader}><span style={S.sectionTitle}>{t.personas}</span><button style={S.addBtn} onClick={addPersona}>{t.addPersona}</button></div>
          {personas.length===0 ? (<div style={S.emptyPersonas}><p style={S.emptyPersonasText}>{t.noPersonas}</p></div>) : (
          <div style={S.personaGrid}>{personas.map((p)=>{const mc=(chatHistories[p.id]||[]).length;return(
            <div key={p.id} style={S.personaCard}><div style={S.cardTop}><div style={{...S.cardAvatar,background:p.color+"18",color:p.color}}>{p.avatar}</div>
              <div style={S.cardInfo}><div style={S.cardName}>{p.name}</div><div style={S.cardPreview}>{p.description.slice(0,80)}{p.description.length>80?"…":""}</div>
                <div style={S.cardMeta}>{(p.files||[]).length>0&&<span style={S.cardMetaItem}>📎 {p.files.length} {t.files}</span>}{mc>0&&<span style={S.cardMetaItem}>💬 {mc} {t.msgs}</span>}</div></div></div>
              <div style={S.cardActions}><button style={S.cardBtn} onClick={()=>startChat(p)}>💬 {mc>0?t.continueChat:t.chat}</button>
                <button style={S.cardBtn} onClick={()=>openEdit(p)}>✏️</button>
                {mc>0&&<button style={S.cardBtn} onClick={()=>exportPersonaChat(p,chatHistories[p.id],lang)}>📥</button>}
                <button style={S.cardBtn} onClick={()=>deletePersona(p.id)}>🗑️</button>
                <label style={{...S.cardCheck,borderColor:selectedForFocus.includes(p.id)?p.color:"#d4cfc7"}}><input type="checkbox" checked={selectedForFocus.includes(p.id)} onChange={()=>toggleFocus(p.id)} style={{display:"none"}}/>
                  <span style={{...S.checkInner,background:selectedForFocus.includes(p.id)?p.color:"transparent"}}>{selectedForFocus.includes(p.id)&&"✓"}</span>
                  <span style={{fontSize:12,color:"#6b7280"}}>{t.focus}</span></label></div></div>);})}</div>)}
        </div>

        {selectedForFocus.length>=2&&(<button style={S.focusBtn} onClick={startFocus}>🔬 {t.focusGroup} ({selectedForFocus.length}){focusResults.length>0&&<span style={{opacity:.7,fontWeight:400}}> · {t.focusHasHistory}</span>}</button>)}
        {(personas.length>0||focusResults.length>0)&&<button style={S.exportAllBtn} onClick={()=>exportProject(activeProject,lang)}>📥 {t.exportAll}</button>}
        <style>{CSS}</style>
      </div></div>);
  }

  // ─── EDIT ───
  if (screen==="edit"&&editingPersona) {
    return (<div style={S.root}><div style={S.container}><button style={S.back} onClick={()=>setScreen("home")}>{t.back}</button>
      <h2 style={{...S.title,fontSize:24,marginTop:12}}>{personas.find((p)=>p.id===editingPersona.id)?t.edit:t.newPersona}</h2>
      <div style={S.field}><label style={S.fieldLabel}>{t.name}</label><input style={S.input} value={editingPersona.name} onChange={(e)=>setEditingPersona((p)=>({...p,name:e.target.value}))} placeholder={lang==="en"?"e.g. Sarah, Marketing Manager":"напр. Анна, маркетолог"}/></div>
      <div style={S.field}><label style={S.fieldLabel}>{t.avatar}</label><div style={{display:"flex",gap:8,flexWrap:"wrap"}}>{AVATARS.map((a)=>(<button key={a} style={{...S.emojiBtn,outline:editingPersona.avatar===a?`2px solid ${editingPersona.color}`:"none"}} onClick={()=>setEditingPersona((p)=>({...p,avatar:a}))}>{a}</button>))}</div></div>
      <div style={S.field}><label style={S.fieldLabel}>{t.color}</label><div style={{display:"flex",gap:8}}>{COLORS.map((c)=>(<button key={c} style={{...S.colorBtn,background:c,outline:editingPersona.color===c?"2px solid #1a1a1a":"none",outlineOffset:2}} onClick={()=>setEditingPersona((p)=>({...p,color:c}))}/>))}</div></div>
      <div style={S.field}><label style={S.fieldLabel}>{t.personaDescription}</label><textarea style={{...S.textarea,minHeight:180}} value={editingPersona.description} onChange={(e)=>setEditingPersona((p)=>({...p,description:e.target.value}))} placeholder={t.personaDescPlaceholder}/></div>
      <div style={S.field}><label style={S.fieldLabel}>📎 {t.personaFiles}</label><p style={S.fieldHint}>{t.personaFilesHint}</p>
        <div style={S.fileRow}><input ref={editFileRef} type="file" multiple accept=".pdf,.docx,.csv,.xlsx,.xls,.txt,.md" style={{display:"none"}} onChange={handleFileUpload(setEditFiles)}/>
          <button style={S.uploadBtn} onClick={()=>editFileRef.current?.click()}>📎 {t.addFiles}</button></div>
        {editFiles.length>0&&<div style={{...S.fileRow,marginTop:8}}>{editFiles.map((f)=><FileChip key={f.id} f={f} onRemove={()=>setEditFiles((p)=>p.filter((x)=>x.id!==f.id))}/>)}</div>}</div>
      <button style={S.saveBtn} onClick={savePersona}>{t.save}</button></div></div>);
  }

  // ─── CHAT ───
  if (screen==="chat"&&activePersona) {
    return (<div style={S.root}><div style={S.chatWrap}>
      <div style={S.topBar}><button style={S.back} onClick={()=>setScreen("home")}>{t.back}</button>
        <div style={{display:"flex",alignItems:"center",gap:8}}><span style={{fontSize:20}}>{activePersona.avatar}</span><span style={{fontWeight:600,fontSize:15}}>{activePersona.name}</span>
          <span style={{...S.modeBadge2,background:mode.id==="marketing"?"#fef3c7":mode.id==="product"?"#dbeafe":mode.id==="interview"?"#d1fae5":"#fce7f3"}}>{mode.icon} {mode.label}</span></div>
        <div style={{display:"flex",gap:6}}>{currentMessages.length>0&&<button style={S.back} onClick={()=>exportPersonaChat(activePersona,currentMessages,lang)}>📥</button>}
          <button style={S.back} onClick={()=>{setCurrentMessages([]);setError(null);}}>{t.clear}</button></div></div>
      {((activePersona.files||[]).filter((f)=>f.status==="done").length>0||globalFiles.filter((f)=>f.status==="done").length>0)&&(
        <div style={S.filesBar}>{(activePersona.files||[]).filter((f)=>f.status==="done").length>0&&<span style={S.filesBarTag}>📎 {(activePersona.files||[]).filter((f)=>f.status==="done").length} {t.personal}</span>}
          {globalFiles.filter((f)=>f.status==="done").length>0&&<span style={S.filesBarTag}>📁 {globalFiles.filter((f)=>f.status==="done").length} {t.shared}</span>}</div>)}
      <div style={S.msgArea}>
        {currentMessages.length===0&&!loading&&(<div style={S.empty}><div style={{fontSize:40,opacity:.5}}>{activePersona.avatar}</div><p style={S.emptyText}>{mode.placeholder}</p></div>)}
        {currentMessages.map((msg,i)=>(<div key={i} style={{...S.bubble,...(msg.role==="user"?S.userBub:S.botBub)}}>
          <div style={{...S.bubLabel,color:msg.role==="user"?"#6b7280":activePersona.color}}>{msg.role==="user"?t.you:activePersona.name}</div>
          <div style={{...S.bubBody,borderColor:msg.role==="user"?"#e5e7eb":activePersona.color+"30"}}>{renderText(msg.content)}</div></div>))}
        {loading&&<div style={{...S.bubble,...S.botBub}}><div style={{...S.bubLabel,color:activePersona.color}}>{activePersona.name}</div><div style={S.dots}><span style={S.d1}>●</span><span style={S.d2}>●</span><span style={S.d3}>●</span></div></div>}
        {error&&<div style={S.err}>{error}</div>}<div ref={chatEndRef}/></div>
      <div style={S.inputArea}><div style={S.inputRow}><textarea ref={inputRef} style={S.chatInput} value={input} onChange={(e)=>setInput(e.target.value)} onKeyDown={handleKey} placeholder={mode.placeholder} rows={2}/>
        <button style={{...S.sendBtn,opacity:input.trim()&&!loading?1:.4}} onClick={sendChat} disabled={!input.trim()||loading}>➤</button></div></div></div></div>);
  }

  // ─── FOCUS ───
  if (screen==="focus") {
    const selected=personas.filter((p)=>selectedForFocus.includes(p.id));
    return (<div style={S.root}><div style={S.chatWrap}>
      <div style={S.topBar}><button style={S.back} onClick={()=>setScreen("home")}>{t.back}</button>
        <div style={{display:"flex",alignItems:"center",gap:6}}><span style={{fontWeight:600,fontSize:15}}>🔬 {t.focusGroup}</span><span style={S.modeBadge2}>{selected.map((p)=>p.avatar).join(" ")}</span></div>
        <div style={{display:"flex",gap:6}}>{focusResults.length>0&&<button style={S.back} onClick={()=>exportFocusGroup(focusResults,selected,lang)}>📥</button>}
          <button style={S.back} onClick={()=>{updateProject((proj)=>({...proj,focusResults:[]}));setError(null);}}>{t.clear}</button></div></div>
      <div style={S.msgArea}>
        {focusResults.length===0&&!loading&&(<div style={S.empty}><div style={{fontSize:40,opacity:.5}}>🔬</div><p style={S.emptyText}>{t.focusEmpty}</p>
          <div style={{display:"flex",gap:6,marginTop:12,flexWrap:"wrap",justifyContent:"center"}}>{selected.map((p)=><span key={p.id} style={{...S.focusTag,borderColor:p.color+"40",color:p.color}}>{p.avatar} {p.name}</span>)}</div></div>)}
        {focusResults.map((item,i)=>{if(item.type==="question")return<div key={i} style={{...S.bubble,...S.userBub}}><div style={{...S.bubLabel,color:"#6b7280"}}>{t.you}</div><div style={S.bubBody}>{item.content}</div></div>;
          return(<div key={i} style={S.focusAnswers}>{item.results.map((r,j)=>(<div key={j} style={{...S.focusCard,borderLeftColor:r.persona.color}}>
            <div style={{display:"flex",alignItems:"center",gap:6,marginBottom:8}}><span style={{fontSize:18}}>{r.persona.avatar}</span><span style={{fontWeight:600,fontSize:13,color:r.persona.color}}>{r.persona.name}</span></div>
            <div style={{fontSize:14,lineHeight:1.6,color:r.error?"#dc2626":"#1a1a1a"}}>{renderText(r.reply)}</div></div>))}</div>);})}
        {loading&&(<div style={S.focusLoading}>{selected.map((p,i)=><span key={p.id} style={{...S.focusLoadDot,color:p.color,animationDelay:`${i*.15}s`}}>{p.avatar}</span>)}<span style={{fontSize:13,color:"#6b7280",marginLeft:8}}>{t.personasThinking}</span></div>)}
        {error&&<div style={S.err}>{error}</div>}<div ref={chatEndRef}/></div>
      <div style={S.inputArea}><div style={S.inputRow}><textarea ref={inputRef} style={S.chatInput} value={input} onChange={(e)=>setInput(e.target.value)} onKeyDown={handleKey} placeholder={mode.placeholder} rows={2}/>
        <button style={{...S.sendBtn,opacity:input.trim()&&!loading?1:.4}} onClick={sendFocus} disabled={!input.trim()||loading}>➤</button></div></div></div></div>);
  }

  return null;
}

const CSS=`
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:opsz,wght@9..40,300;9..40,400;9..40,500;9..40,600;9..40,700&display=swap');
@keyframes fadeUp { from { opacity:0; transform:translateY(8px); } to { opacity:1; transform:translateY(0); } }
@keyframes pulse { 0%,100% { opacity:0.3; } 50% { opacity:1; } }
@keyframes bounce { 0%,100% { transform:translateY(0); } 50% { transform:translateY(-4px); } }
`;

const S={root:{fontFamily:"'DM Sans',sans-serif",background:"linear-gradient(135deg,#faf9f7,#f0ece4)",minHeight:"100vh",display:"flex",justifyContent:"center",color:"#1a1a1a"},container:{maxWidth:680,width:"100%",padding:"32px 24px",animation:"fadeUp .4s ease"},header:{textAlign:"center",marginBottom:24},headerTop:{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:12},logo:{display:"inline-flex",alignItems:"center",justifyContent:"center",width:48,height:48,borderRadius:12,background:"#1a1a1a",color:"#faf9f7",fontSize:16,fontWeight:700,letterSpacing:1},title:{fontSize:28,fontWeight:700,margin:"0 0 4px",letterSpacing:"-.5px"},sub:{fontSize:14,color:"#6b7280",margin:0},langToggle:{display:"flex",border:"1.5px solid #d4cfc7",borderRadius:8,overflow:"hidden"},langBtn:{padding:"5px 12px",border:"none",background:"#fff",fontSize:12,fontWeight:600,cursor:"pointer",fontFamily:"'DM Sans',sans-serif",color:"#6b7280",transition:"all .2s"},langBtnActive:{background:"#1a1a1a",color:"#fff"},

// Projects
newProjectRow:{display:"flex",gap:10,marginBottom:24},
newProjectInput:{flex:1,padding:"12px 16px",border:"1.5px solid #d4cfc7",borderRadius:12,fontSize:14,fontFamily:"'DM Sans',sans-serif",outline:"none",background:"#fff",boxSizing:"border-box"},
newProjectBtn:{padding:"12px 20px",borderRadius:12,border:"none",background:"#1a1a1a",color:"#fff",fontSize:14,fontWeight:600,cursor:"pointer",fontFamily:"'DM Sans',sans-serif",whiteSpace:"nowrap",transition:"opacity .2s"},
projectGrid:{display:"flex",flexDirection:"column",gap:10},
projectCard:{background:"#fff",border:"1.5px solid #e5e1d8",borderRadius:14,padding:"16px 18px",boxShadow:"0 2px 8px rgba(0,0,0,.04)",animation:"fadeUp .3s ease"},
projectCardTop:{display:"flex",gap:12,marginBottom:12},
projectIcon:{fontSize:28,width:44,height:44,borderRadius:12,background:"#f3f1ec",display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0},
projectName:{fontWeight:600,fontSize:16,marginBottom:2},
projectMeta:{fontSize:12,color:"#6b7280"},
projectActions:{display:"flex",gap:6},
projectOpenBtn:{flex:1,padding:"8px 16px",borderRadius:10,border:"none",background:"#1a1a1a",color:"#fff",fontSize:13,fontWeight:600,cursor:"pointer",fontFamily:"'DM Sans',sans-serif"},
projectExportBtn:{padding:"8px 12px",borderRadius:10,border:"1px solid #e5e1d8",background:"#faf9f7",fontSize:13,cursor:"pointer",fontFamily:"'DM Sans',sans-serif"},
projectDeleteBtn:{padding:"8px 12px",borderRadius:10,border:"1px solid #e5e1d8",background:"#faf9f7",fontSize:13,cursor:"pointer",fontFamily:"'DM Sans',sans-serif"},

modeRow:{display:"flex",gap:8,justifyContent:"center",marginBottom:20},modeChip:{padding:"7px 16px",borderRadius:20,border:"1.5px solid #d4cfc7",background:"#fff",fontSize:13,fontWeight:500,cursor:"pointer",fontFamily:"'DM Sans',sans-serif",transition:"all .2s"},modeChipActive:{background:"#1a1a1a",color:"#fff",borderColor:"#1a1a1a"},globalSection:{background:"#fff",border:"1.5px solid #e5e1d8",borderRadius:14,padding:"14px 18px",marginBottom:20,boxShadow:"0 1px 6px rgba(0,0,0,.03)"},globalHeader:{display:"flex",alignItems:"baseline",gap:10,marginBottom:10},globalLabel:{fontSize:13,fontWeight:600,color:"#374151",textTransform:"uppercase",letterSpacing:".5px"},globalHintText:{fontSize:12,color:"#9ca3af"},fileRow:{display:"flex",alignItems:"center",gap:8,flexWrap:"wrap"},uploadBtn:{padding:"6px 14px",borderRadius:8,border:"1.5px dashed #c4bfb6",background:"#faf9f7",fontSize:13,cursor:"pointer",fontFamily:"'DM Sans',sans-serif",fontWeight:500},fileBadge:{display:"inline-flex",alignItems:"center",gap:5,fontSize:12,background:"#f3f1ec",border:"1px solid #e0dbd2",borderRadius:7,padding:"4px 9px",animation:"fadeUp .3s ease"},fileName:{maxWidth:140,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",color:"#374151"},fileX:{cursor:"pointer",color:"#9ca3af",fontWeight:700,fontSize:14,marginLeft:2,lineHeight:1},section:{marginBottom:16},sectionHeader:{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:12},sectionTitle:{fontSize:14,fontWeight:600,textTransform:"uppercase",letterSpacing:".5px",color:"#374151"},addBtn:{padding:"5px 14px",borderRadius:8,border:"1.5px solid #d4cfc7",background:"#fff",fontSize:13,cursor:"pointer",fontFamily:"'DM Sans',sans-serif",fontWeight:500},emptyPersonas:{textAlign:"center",padding:"40px 20px",background:"#fff",border:"1.5px dashed #d4cfc7",borderRadius:14},emptyPersonasText:{fontSize:14,color:"#9ca3af",lineHeight:1.5},personaGrid:{display:"flex",flexDirection:"column",gap:10},personaCard:{background:"#fff",border:"1.5px solid #e5e1d8",borderRadius:14,padding:"16px 18px",boxShadow:"0 2px 8px rgba(0,0,0,.04)",animation:"fadeUp .3s ease"},cardTop:{display:"flex",gap:12,marginBottom:12},cardAvatar:{width:44,height:44,borderRadius:12,display:"flex",alignItems:"center",justifyContent:"center",fontSize:22,flexShrink:0},cardInfo:{flex:1,minWidth:0},cardName:{fontWeight:600,fontSize:15,marginBottom:2},cardPreview:{fontSize:12,color:"#6b7280",lineHeight:1.4,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"},cardMeta:{display:"flex",gap:10,marginTop:4},cardMetaItem:{fontSize:11,color:"#9ca3af"},cardActions:{display:"flex",alignItems:"center",gap:6},cardBtn:{padding:"5px 12px",borderRadius:8,border:"1px solid #e5e1d8",background:"#faf9f7",fontSize:13,cursor:"pointer",fontFamily:"'DM Sans',sans-serif"},cardCheck:{marginLeft:"auto",display:"flex",alignItems:"center",gap:6,padding:"4px 10px",borderRadius:8,border:"1.5px solid #d4cfc7",cursor:"pointer",transition:"all .2s"},checkInner:{width:18,height:18,borderRadius:5,display:"flex",alignItems:"center",justifyContent:"center",fontSize:12,color:"#fff",fontWeight:700,transition:"all .2s"},focusBtn:{width:"100%",padding:"14px",borderRadius:12,border:"none",background:"#1a1a1a",color:"#fff",fontSize:15,fontWeight:600,cursor:"pointer",fontFamily:"'DM Sans',sans-serif",marginTop:8},exportAllBtn:{width:"100%",padding:"12px",borderRadius:12,border:"1.5px solid #d4cfc7",background:"#fff",color:"#374151",fontSize:14,fontWeight:500,cursor:"pointer",fontFamily:"'DM Sans',sans-serif",marginTop:10},field:{marginBottom:20},fieldLabel:{display:"block",fontSize:13,fontWeight:600,marginBottom:6,color:"#374151",textTransform:"uppercase",letterSpacing:".5px"},fieldHint:{fontSize:12,color:"#9ca3af",marginTop:0,marginBottom:8,lineHeight:1.4},input:{width:"100%",padding:"10px 14px",border:"1.5px solid #d4cfc7",borderRadius:10,fontSize:14,fontFamily:"'DM Sans',sans-serif",outline:"none",boxSizing:"border-box"},textarea:{width:"100%",padding:"12px 14px",border:"1.5px solid #d4cfc7",borderRadius:10,fontSize:14,lineHeight:1.6,fontFamily:"'DM Sans',sans-serif",resize:"vertical",outline:"none",boxSizing:"border-box"},emojiBtn:{width:40,height:40,borderRadius:10,border:"1px solid #e5e1d8",background:"#fff",fontSize:20,cursor:"pointer",outlineOffset:2},colorBtn:{width:32,height:32,borderRadius:8,border:"none",cursor:"pointer"},saveBtn:{width:"100%",padding:"12px",borderRadius:12,border:"none",background:"#1a1a1a",color:"#fff",fontSize:15,fontWeight:600,cursor:"pointer",fontFamily:"'DM Sans',sans-serif"},back:{background:"none",border:"1px solid #d4cfc7",borderRadius:8,padding:"6px 14px",fontSize:13,cursor:"pointer",fontFamily:"'DM Sans',sans-serif",color:"#374151",fontWeight:500},chatWrap:{maxWidth:700,width:"100%",display:"flex",flexDirection:"column",height:"100vh"},topBar:{display:"flex",alignItems:"center",justifyContent:"space-between",padding:"12px 20px",borderBottom:"1px solid #e5e1d8",background:"rgba(250,249,247,.92)",backdropFilter:"blur(8px)",flexShrink:0},modeBadge2:{fontSize:12,padding:"2px 10px",borderRadius:6,background:"#f3f1ec"},filesBar:{display:"flex",gap:8,padding:"6px 20px",background:"#f9f8f5",borderBottom:"1px solid #eee8df",fontSize:12},filesBarTag:{padding:"2px 8px",borderRadius:5,background:"#f0ece4",color:"#6b7280"},msgArea:{flex:1,overflowY:"auto",padding:"20px 20px 8px"},empty:{textAlign:"center",marginTop:60,animation:"fadeUp .5s ease"},emptyText:{fontSize:14,color:"#9ca3af",maxWidth:300,margin:"8px auto 0",lineHeight:1.5},bubble:{maxWidth:"85%",marginBottom:14,animation:"fadeUp .25s ease"},userBub:{marginLeft:"auto",textAlign:"right"},botBub:{marginRight:"auto"},bubLabel:{fontSize:11,fontWeight:600,textTransform:"uppercase",letterSpacing:".5px",marginBottom:3},bubBody:{display:"inline-block",textAlign:"left",padding:"11px 15px",borderRadius:14,fontSize:14,lineHeight:1.6,background:"#fff",border:"1px solid #e5e1d8",boxShadow:"0 1px 3px rgba(0,0,0,.03)"},dots:{display:"inline-flex",gap:4,padding:"11px 16px",borderRadius:14,background:"#fff",border:"1px solid #e5e1d8"},d1:{color:"#9f5518",animation:"pulse 1.2s ease infinite"},d2:{color:"#9f5518",animation:"pulse 1.2s ease infinite",animationDelay:".2s"},d3:{color:"#9f5518",animation:"pulse 1.2s ease infinite",animationDelay:".4s"},err:{textAlign:"center",color:"#dc2626",fontSize:13,padding:"8px 16px",background:"#fef2f2",borderRadius:10,marginBottom:12},inputArea:{padding:"12px 20px 20px",borderTop:"1px solid #e5e1d8",background:"rgba(250,249,247,.92)",backdropFilter:"blur(8px)",flexShrink:0},inputRow:{display:"flex",gap:10,alignItems:"flex-end"},chatInput:{flex:1,padding:"11px 14px",border:"1.5px solid #d4cfc7",borderRadius:12,fontSize:14,lineHeight:1.5,fontFamily:"'DM Sans',sans-serif",background:"#fff",resize:"none",outline:"none",boxSizing:"border-box"},sendBtn:{width:44,height:44,borderRadius:12,background:"#1a1a1a",color:"#faf9f7",border:"none",fontSize:18,cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0,transition:"opacity .2s"},focusTag:{fontSize:12,padding:"4px 10px",borderRadius:8,border:"1.5px solid",fontWeight:500},focusAnswers:{display:"flex",flexDirection:"column",gap:10,marginBottom:18,animation:"fadeUp .3s ease"},focusCard:{background:"#fff",border:"1px solid #e5e1d8",borderLeft:"4px solid",borderRadius:12,padding:"14px 16px",boxShadow:"0 1px 4px rgba(0,0,0,.03)"},focusLoading:{display:"flex",alignItems:"center",justifyContent:"center",padding:"20px 0",gap:4},focusLoadDot:{fontSize:24,animation:"bounce 1s ease infinite"}};
