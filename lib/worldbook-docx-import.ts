import JSZip from "jszip";
import { createWorldBook } from "./settings-storage";
import type { WorldBookConfig, WorldBookEntry } from "./settings-types";

// ======================= 类型定义 =======================
interface DocxParagraph {
    text: string;
    headingLevel: number;
}

interface ParsedSection {
    title: string;
    content: string;
}

// ======================= DOCX 读取 =======================
function extractParagraphText(pNode: Element): string {
    const parts: string[] = [];
    const walk = (node: Node) => {
        if (node.nodeType !== Node.ELEMENT_NODE) return;
        const el = node as Element;
        const localName = el.localName || el.nodeName.split(":").pop() || "";
        if (localName === "t") { parts.push(el.textContent || ""); return; }
        if (localName === "tab") { parts.push("\t"); return; }
        if (localName === "br" || localName === "cr") { parts.push("\n"); return; }
        for (let i = 0; i < el.childNodes.length; i++) walk(el.childNodes[i]);
    };
    walk(pNode);
    return parts.join("");
}

function readHeadingLevel(pNode: Element): number {
    const pStyleEls = pNode.getElementsByTagNameNS("*", "pStyle");
    if (pStyleEls.length === 0) return 0;
    const val = (pStyleEls[0].getAttribute("w:val") || pStyleEls[0].getAttribute("val") || "").trim().toLowerCase();
    if (!val) return 0;
    const match = val.match(/^(?:heading|标题)\s*([1-9])$/);
    if (match) return parseInt(match[1], 10);
    if (/^[1-9]$/.test(val)) return parseInt(val, 10);
    return 0;
}

async function extractDocxParagraphs(file: File): Promise<DocxParagraph[]> {
    const buffer = await file.arrayBuffer();
    const zip = await JSZip.loadAsync(buffer);
    const documentXmlFile = zip.file("word/document.xml");
    if (!documentXmlFile) throw new Error("DOCX_MISSING_DOCUMENT_XML");

    const xmlText = await documentXmlFile.async("string");
    const xmlDoc = new DOMParser().parseFromString(xmlText, "application/xml");
    if (xmlDoc.getElementsByTagName("parsererror").length > 0) throw new Error("DOCX_INVALID_XML");

    const paragraphs: DocxParagraph[] = [];
    const pNodes = xmlDoc.getElementsByTagNameNS("*", "p");
    for (let i = 0; i < pNodes.length; i++) {
        const pNode = pNodes[i];
        const headingLevel = readHeadingLevel(pNode);
        const rawText = extractParagraphText(pNode).replace(/\r\n?/g, "\n");
        for (const line of rawText.split("\n")) {
            paragraphs.push({ text: line.replace(/\s+$/g, ""), headingLevel });
        }
    }
    return paragraphs;
}

// ======================= 数据提取与清洗 =======================
function cleanTitle(raw: string): string {
    return raw.replace(/^#{1,6}\s*/, "").replace(/^【\s*/, "").replace(/\s*】$/, "")
        .replace(/^[\[（(]\s*/, "").replace(/\s*[\]）)]$/, "")
        .replace(/^[<\[【]\s*/, "").replace(/\s*[>\]】]$/, "")
        .replace(/^[·•\-*]+\s*/, "").replace(/[:：]\s*$/, "").trim();
}

function extractKeywords(contentLines: string[]): string {
    const KEY_RE = /^\s*(?:关键词|关键字|触发词|触发关键字|key|keys|keyword|keywords)\s*[:：]\s*(.+)$/i;
    for (const line of contentLines) {
        const m = line.match(KEY_RE);
        if (!m) continue;
        const raw = m[1].trim();
        if (/^(?:无|none|null|n\/a|-{1,}|—+)$/i.test(raw)) continue;
        const parts = raw.split(/[,，、;；|\/]+/).map(s => s.trim()).filter(s => s && s.length <= 30 && !/[。！？!?]/.test(s));
        if (parts.length > 0) return parts.join(",");
    }
    return "";
}

function extractEntryName(contentLines: string[]): string {
    const NAME_RE = /^\s*(?:条目名称|名称|名字|标题|name|title)\s*[:：]\s*(.+)$/i;
    for (const line of contentLines) {
        const m = line.match(NAME_RE);
        if (m && m[1].trim()) return cleanTitle(m[1].trim()).slice(0, 60);
    }
    return "";
}

function isPureStartEndMarker(line: string): boolean {
    const t = cleanTitle(line).toLowerCase();
    return /^(词条开始|词条结束|世界书开始|世界书结束|条目开始|条目结束|start|end)$/.test(t);
}

// ======================= 策略1：成对标记切分 =======================
function splitByStartEndMarkers(lines: string[]): ParsedSection[] | null {
    let hasStart = false, hasEnd = false;
    for (const l of lines) {
        const t = cleanTitle(l).toLowerCase();
        if (t.includes("词条开始") || t === "start") hasStart = true;
        if (t.includes("词条结束") || t === "end") hasEnd = true;
    }
    if (!hasStart || !hasEnd) return null; // 没这规则，走别的

    const sections: ParsedSection[] = [];
    let isInside = false;
    let currentLines: string[] = [];

    for (const line of lines) {
        const t = cleanTitle(line).toLowerCase();
        if (t.includes("词条开始") || t === "start") {
            isInside = true;
            currentLines = [];
            continue;
        }
        if (t.includes("词条结束") || t === "end") {
            isInside = false;
            const content = currentLines.filter(l => !isPureStartEndMarker(l)).join("\n").trim();
            if (content) {
                const name = extractEntryName(currentLines) || "未命名条目";
                sections.push({ title: name, content });
            }
            currentLines = [];
            continue;
        }
        if (isInside) currentLines.push(line);
    }
    return sections.length > 0 ? sections : null;
}

// ======================= 策略2：显式「条目名称」切分 =======================
function splitByNameField(lines: string[]): ParsedSection[] | null {
    const NAME_RE = /^\s*(?:条目名称|名称|名字|标题|name|title)\s*[:：]\s*(.+)$/i;
    let matchCount = 0;
    for (const l of lines) { if (NAME_RE.test(l)) matchCount++; }
    if (matchCount < 2) return null; // 次数太少不当成主结构

    const sections: ParsedSection[] = [];
    let currentTitle: string | null = null;
    let currentLines: string[] = [];

    const flush = () => {
        if (!currentTitle) return;
        const cleaned = currentLines.filter(l => !isPureStartEndMarker(l));
        const content = cleaned.join("\n").trim();
        if (content) sections.push({ title: currentTitle, content });
    };

    for (const line of lines) {
        const match = line.match(NAME_RE);
        if (match) {
            flush();
            currentTitle = cleanTitle(match[1]);
            currentLines = []; // 不要把名称这行放进正文里了
        } else {
            if (currentTitle) currentLines.push(line);
        }
    }
    flush();
    return sections.length > 0 ? sections : null;
}

// ======================= 策略3：通用多层标题切分 (兜底) =======================
function splitByGenericHeadings(paragraphs: DocxParagraph[]): ParsedSection[] {
    const lines = paragraphs.map(p => p.text);
    // 简化的层级判断：找能把整文合理切开的标题特征
    const bracketRe = /^【([^】]{1,80})】\s*$/;
    const mdRe = /^#{1,4}\s+(.+?)\s*$/;
    let candidateLines: string[] = [];
    let splitBy = "none";

    let bracketCount = 0;
    let mdCount = 0;
    let wordStyleCount = 0;

    for (let i = 0; i < paragraphs.length; i++) {
        if (paragraphs[i].headingLevel === 1) wordStyleCount++;
        if (bracketRe.test(paragraphs[i].text.trim())) bracketCount++;
        if (mdRe.test(paragraphs[i].text.trim())) mdCount++;
    }

    if (bracketCount >= 2) splitBy = "bracket";
    else if (wordStyleCount >= 2) splitBy = "wordStyle";
    else if (mdCount >= 2) splitBy = "markdown";

    if (splitBy === "none") return [{ title: "全部内容", content: lines.join("\n").trim() }];

    const sections: ParsedSection[] = [];
    let currentTitle: string | null = null;
    let currentLines: string[] = [];

    const flush = () => {
        const cleaned = currentLines.filter(l => !isPureStartEndMarker(l));
        const content = cleaned.join("\n").trim();
        if (content && currentTitle) sections.push({ title: currentTitle, content });
    };

    for (let i = 0; i < paragraphs.length; i++) {
        const p = paragraphs[i];
        const trimmed = p.text.trim();
        let isHeading = false;
        let titleName = "";

        if (splitBy === "wordStyle" && p.headingLevel === 1) { isHeading = true; titleName = cleanTitle(trimmed); }
        else if (splitBy === "bracket" && bracketRe.test(trimmed)) { isHeading = true; titleName = cleanTitle(trimmed); }
        else if (splitBy === "markdown" && mdRe.test(trimmed)) { isHeading = true; titleName = cleanTitle(trimmed); }

        if (isHeading) {
            flush();
            currentTitle = titleName;
            currentLines = [];
        } else {
            if (currentTitle) currentLines.push(p.text);
        }
    }
    flush();
    return sections;
}

//
=======================主入口=======================(WB)：Promise<WorldBookConfig|null>async函数parseWorldBookFromDocx(file：文件)：Promise<WorldBookConfig|null>{
Const paragraphs=等待提取DocxParagraphs(文件)；const paragraphs = await extractDocxParagraphs(file);
返回WB；返回
Const fullText=lines.join("\n").Trim()；const fullText=lines.join("\n").Trim()；
if(！fullText)return null；if (!fullText) return null;

常量基本名称=文件。姓名。取代(/\。docx$/i，"").trin()||"导入的Word世界书"；const basename=file.name.replace(/\.docx$/i，"").Trim()||"导入的Word世界书"；
常量WB=createWorldBook(baseName)；常量wb=createWorldBook(baseName)；

    // 优先级 1：找成对的 词条开始/结束 标记 -> 完美切分并剔除前言// 优先级 1：找成对的 词条开始/结束 标记 -> 完美切分并剔除前言
let sections=splitByStartEndMarkers(行)；let sections = splitByStartEndMarkers(lines);
    
如果(！sections)section=splitByNameField(行)；if(！sections)section=splitByNameField(行)；
if(！sections)section=splitByNameField(行)；if (!sections) sections = splitByNameField(lines);

    // 优先级 3：寻找通用特征兜底（Word标题、#标题、【】方括号）// 优先级 3：寻找通用特征兜底（Word标题、#标题、【】方括号）
如果(！section)section=splitByGenericHeadings(段落)；if(！section)section=splitByGenericHeadings(段落)；

    // 兜底中的兜底：什么都没找到// 兜底中的兜底：什么都没找到
if(！section||section.长度<2){if(！sections||sections.长度<2){
节=[{title:baseName，content:fullText}]；节=[{title:baseName，content:fullText}]；
    }

    // 将分解好的内容组装为世界书条目// 将分解好的内容组装为世界书条目
wb.entries=sections.map((sec，i)=>{wb.entries=sections.map{wb.entries = sections.map((sec, i) => {
Const关键字=extractKeywords(秒内容。split("\n"))；const关键字=extractKeywords(sec.content.split("\n"))；
返回{return{
UID：'wb-entry-${Date.now()}-${i}'，uid: `wb-entry-${Date.now()}-${i}`,
key:keyword，key:keyword，
内容：sec.content，content:sec.content，
注释：sec.title，注释：sec.title，
use_regex:false，use_regex: false,
禁用：false，禁用：false，
常量：真，//无触发词时常驻激活，保证生效constant: true, // 无触发词时常驻激活，保证生效
位置：4，位置：4，
深度：4，深度：4，
概率：100，概率：100，
使用概率：false，使用Probability:false，
角色：0，角色：0，
插入顺序：(i+1)*10，insertion_order: (i + 1) * 10,
        };
    });

返回WB；返回WB；
                                     
