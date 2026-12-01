import JSZip from "jszip";
import { createWorldBook } from "./settings-storage";
import type { WorldBookConfig, WorldBookEntry } from "./settings-types";

/**
 * 通用 DOCX 世界书解析
 *
 * 目标：不管主播用什么排版，都自动找出「条目级」的那一层，只在那一层切分。
 * 不针对某几种固定写法，而是按「层级关系」判断：
 *   1. 收集所有候选标题行（Markdown 标题 / 【】/ 编号 / 第X卷 / Word 标题样式 / 分隔线 / 键值行）
 *   2. 给每个候选算层级分（出现次数少、编号更粗、样式级别更高的更外层）
 *   3. 只取最外层那一组当切点，其下所有内容（含更小的标题）都归它管
 *   4. 找不到结构就整篇作为一个条目，保证不丢内容
 *
 * 关键词默认留空并常驻激活，保证一定生效。
 */

interface DocxParagraph {
    text: string;
    /** Word 标题样式级别：0=非标题，1=标题1，2=标题2，以此类推 */
    headingLevel: number;
}

interface ParsedSection {
    title: string;
    content: string;
}

interface HeadingCandidate {
    /** 在 lines 数组里的行号 */
    lineIndex: number;
    /** 用于展示的标题文字（已清理装饰符号） */
    title: string;
    /** 层级分，越小越外层 */
    rank: number;
    /** 结构族标识：同一族的候选才互相比较层级 */
    family: string;
}

// ─────────────────────────── DOCX 读取 ───────────────────────────

function extractParagraphText(pNode: Element): string {
    const parts: string[] = [];

    const walk = (node: Node) => {
        if (node.nodeType !== Node.ELEMENT_NODE) return;
        const el = node as Element;
        const localName = el.localName || el.nodeName.split(":").pop() || "";

        if (localName === "t") {
            parts.push(el.textContent || "");
            return;
        }
        if (localName === "tab") {
            parts.push("\t");
            return;
        }
        if (localName === "br" || localName === "cr") {
            parts.push("\n");
            return;
        }

        for (let i = 0; i < el.childNodes.length; i++) {
            walk(el.childNodes[i]);
        }
    };

    walk(pNode);
    return parts.join("");
}

function readHeadingLevel(pNode: Element): number {
    const pStyleEls = pNode.getElementsByTagNameNS("*", "pStyle");
    if (pStyleEls.length === 0) return 0;
    const styleEl = pStyleEls[0];
    const val = (
        styleEl.getAttribute("w:val") ||
        styleEl.getAttribute("val") ||
        ""
    ).trim().toLowerCase();
    if (!val) return 0;

    // heading1 / heading 1 / 标题1 / 标题 1
    const headingMatch = val.match(/^(?:heading|标题)\s*([1-9])$/);
    if (headingMatch) return parseInt(headingMatch[1], 10);

    // 纯数字样式（部分导出工具会写成 "1" / "2"）
    if (/^[1-9]$/.test(val)) return parseInt(val, 10);

    return 0;
}

async function extractDocxParagraphs(file: File): Promise<DocxParagraph[]> {
    const buffer = await file.arrayBuffer();
    const zip = await JSZip.loadAsync(buffer);
    const documentXmlFile = zip.file("word/document.xml");
    if (!documentXmlFile) {
        throw new Error("DOCX_MISSING_DOCUMENT_XML");
    }

    const xmlText = await documentXmlFile.async("string");
    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(xmlText, "application/xml");

    if (xmlDoc.getElementsByTagName("parsererror").length > 0) {
        throw new Error("DOCX_INVALID_XML");
    }

    const pNodes = xmlDoc.getElementsByTagNameNS("*", "p");
    const paragraphs: DocxParagraph[] = [];

    for (let i = 0; i < pNodes.length; i++) {
        const pNode = pNodes[i];
        const headingLevel = readHeadingLevel(pNode);
        const rawText = extractParagraphText(pNode).replace(/\r\n?/g, "\n");
        const lines = rawText.split("\n");
        for (const line of lines) {
            paragraphs.push({
                text: line.replace(/\s+$/g, ""),
                headingLevel,
            });
        }
    }

    return paragraphs;
}

// ─────────────────────────── 标题识别 ───────────────────────────

function cleanTitle(raw: string): string {
    return raw
        .replace(/^#{1,6}\s*/, "")
        .replace(/^【\s*/, "")
        .replace(/\s*】$/, "")
        .replace(/^[\[（(]\s*/, "")
        .replace(/\s*[\]）)]$/, "")
        .replace(/^[<\[【]\s*/, "")
        .replace(/\s*[>\]】]$/, "")
        .replace(/^[·•\-*]+\s*/, "")
        .replace(/[:：]\s*$/, "")
        .trim();
}

/** 分隔线：=== / --- / *** / ___ 等 */
const DIVIDER_RE = /^[=\-*_~#]{3,}\s*$/;
/** 纯装饰标签行，如 <Volume_1_xxx>、[SECTION] */
const TAG_LINE_RE = /^<\/?[A-Za-z_][\w\-.:]*\s*\/?>$/;
/** 中文数字编号开头：一、/ 二、/ 十二、 */
const CN_NUM_RE = /^[（(]?[一二三四五六七八九十百零两]+[）)、.．:：]\s*/;
/** 阿拉伯数字编号开头：1. / 1、/ 1.1 / 1.1.2 */
const AR_NUM_RE = /^[（(]?(\d+(?:\.\d+)*)[）)、.．:：]\s*/;
/** 卷/章/节/篇 */
const CHAPTER_RE = /^第\s*[一二三四五六七八九十百零两\d]+\s*[卷章节篇部回]\s*[:：、.．]?\s*/;
/** 英文 chapter/section/part */
const EN_CHAPTER_RE = /^(?:chapter|section|part|module|volume)\s*[\dIVXivx]+\s*[:：.\-]?\s*/i;
/** 键值行：key: 或 key： */
const KEY_LINE_RE = /^([A-Za-z_][\w\-]*|[\u4e00-\u9fa5]{2,12})\s*[:：]\s*(.*)$/;

function isMarkdownHeading(line: string): { level: number; title: string } | null {
    const m = line.match(/^(#{1,6})\s+(.+?)\s*$/);
    if (!m) return null;
    return { level: m[1].length, title: cleanTitle(m[2]) };
}

function isBracketHeading(line: string): string | null {
    const m = line.match(/^【([^】]{1,80})】\s*$/);
    if (!m) return null;
    return cleanTitle(m[1]);
}

/** 收集所有候选标题行 */
function collectHeadingCandidates(paragraphs: DocxParagraph[]): HeadingCandidate[] {
    const candidates: HeadingCandidate[] = [];
    const lines = paragraphs.map(p => p.text);

    for (let i = 0; i < lines.length; i++) {
        const raw = lines[i];
        const trimmed = raw.trim();
        if (!trimmed) continue;

        // 1) Word 标题样式（最可信）
        const headingLevel = paragraphs[i].headingLevel;
        if (headingLevel > 0) {
            candidates.push({
                lineIndex: i,
                title: cleanTitle(trimmed),
                rank: headingLevel,          // 标题1 最外层
                family: "word-style",
            });
            continue;
        }

        // 2) Markdown 标题
        const md = isMarkdownHeading(trimmed);
        if (md) {
            candidates.push({
                lineIndex: i,
                title: md.title,
                rank: md.level,
                family: "markdown",
            });
            continue;
        }

        // 3) 【xxx】独占一行
        const bracket = isBracketHeading(trimmed);
        if (bracket) {
            candidates.push({
                lineIndex: i,
                title: bracket,
                rank: 1,
                family: "bracket",
            });
            continue;
        }

        // 4) 分隔线
        if (DIVIDER_RE.test(trimmed)) {
            candidates.push({
                lineIndex: i,
                title: "",
                rank: 2,
                family: "divider",
            });
            continue;
        }

        // 5) 纯标签行 <Volume_1_x> / [SECTION]
        if (TAG_LINE_RE.test(trimmed) && trimmed.length <= 60) {
            candidates.push({
                lineIndex: i,
                title: cleanTitle(trimmed),
                rank: 1,
                family: "tag",
            });
            continue;
        }

        // 6) 编号行（需顶格或仅少量缩进，且整行较短）
        const indent = raw.length - raw.replace(/^[\s\u3000]+/, "").length;
        const isShortLine = trimmed.length <= 60;

        if (indent <= 2 && isShortLine) {
            // 卷/章
            if (CHAPTER_RE.test(trimmed) || EN_CHAPTER_RE.test(trimmed)) {
                candidates.push({
                    lineIndex: i,
                    title: cleanTitle(trimmed),
                    rank: 1,
                    family: "chapter",
                });
                continue;
            }

            // 阿拉伯数字编号：层级 = 点分段数（1.1 比 1. 深一层）
            const arMatch = trimmed.match(AR_NUM_RE);
            if (arMatch) {
                const depth = arMatch[1].split(".").length;
                candidates.push({
                    lineIndex: i,
                    title: cleanTitle(trimmed),
                    rank: depth,
                    family: "arabic-number",
                });
                continue;
            }

            // 中文数字编号
            if (CN_NUM_RE.test(trimmed)) {
                candidates.push({
                    lineIndex: i,
                    title: cleanTitle(trimmed),
                    rank: 1,
                    family: "cn-number",
                });
                continue;
            }

            // 7) 键值行（YAML 风格顶层键）：整行只有 key: 或 key: 短值
            const kv = trimmed.match(KEY_LINE_RE);
            if (kv) {
                const key = kv[1];
                const value = (kv[2] || "").trim();
                // 只把「无值」或「短值」的键当标题，避免把正文里的 "关键词：a,b,c" 误判
                if (!value && key.length <= 30) {
                    candidates.push({
                        lineIndex: i,
                        title: cleanTitle(key),
                        rank: 1,
                        family: "key-line",
                    });
                }
            }
        }
    }

    return candidates;
}

/**
 * 从候选里挑出「最外层」的那一族，返回该族的行号集合。
 * 判断方式：按 family 分组，取「候选数量最少」的族作为最外层
 * （外层标题天然比内层少），数量相同则取 rank 更小的。
 */
function pickOutermostFamily(candidates: HeadingCandidate[]): Set<number> | null {
    if (candidates.length === 0) return null;

    const byFamily = new Map<string, HeadingCandidate[]>();
    for (const c of candidates) {
        const list = byFamily.get(c.family);
        if (list) list.push(c);
        else byFamily.set(c.family, [c]);
    }

    let bestFamily: HeadingCandidate[] | null = null;
    let bestCount = Number.POSITIVE_INFINITY;
    let bestAvgRank = Number.POSITIVE_INFINITY;

    for (const list of byFamily.values()) {
        // 只有 1 个候选的族通常是误判（比如正文里偶然出现一行编号），跳过
        if (list.length < 2) continue;

        const avgRank = list.reduce((sum, c) => sum + c.rank, 0) / list.length;
        if (
            list.length < bestCount ||
            (list.length === bestCount && avgRank < bestAvgRank)
        ) {
            bestFamily = list;
            bestCount = list.length;
            bestAvgRank = avgRank;
        }
    }

    if (!bestFamily) return null;

    // 同一族内部，只保留 rank 最小的那一档（例如 markdown 里只取 # 不取 ##）
    const minRank = Math.min(...bestFamily.map(c => c.rank));
    const kept = bestFamily.filter(c => c.rank === minRank);
    if (kept.length < 2) {
        // 只剩一个切点，切出来只有一段，不如不切
        return null;
    }

    return new Set(kept.map(c => c.lineIndex));
}

/** 从条目内容里提取触发关键词 */
function extractKeywords(contentLines: string[]): string {
    const KEY_FIELD_RE =
        /^\s*(?:关键词|关键字|触发词|触发关键字|key|keys|keyword|keywords)\s*[:：]\s*(.+)$/i;

    for (const line of contentLines) {
        const m = line.match(KEY_FIELD_RE);
        if (!m) continue;
        const raw = m[1].trim();
        if (!raw) continue;

        // 去掉 "无" / "无触发词" / "-" 之类的占位
        if (/^(?:无|none|null|n\/a|-{1,}|—+)$/i.test(raw)) continue;

        // 用常见分隔符拆词，过滤掉「按角色需求启用」这类说明性文字
        const parts = raw
            .split(/[,，、;；|/]+/)
            .map(s => s.trim())
            .filter(s => s && s.length <= 30 && !/[。！？!?]/.test(s));

        if (parts.length > 0) return parts.join(",");
    }

    return "";
}

/** 从条目内容里提取「条目名称」（优先于标题行） */
function extractEntryName(contentLines: string[]): string {
    const NAME_FIELD_RE =
        /^\s*(?:条目名称|名称|名字|标题|name|title)\s*[:：]\s*(.+)$/i;
    for (const line of contentLines) {
        const m = line.match(NAME_FIELD_RE);
        if (!m) continue;
        const value = m[1].trim();
        if (value) return cleanTitle(value).slice(0, 60);
    }
    return "";
}

/** 判断一行是否只是「词条开始 / 词条结束」这类纯标记 */
function isPureMarkerLine(line: string): boolean {
    const t = cleanTitle(line);
    return /^(?:词条开始|词条结束|世界书开始|世界书结束|条目开始|条目结束|start|end)$/i.test(t);
}

// ─────────────────────────── 切分与组装 ───────────────────────────

function splitByHeadingLines(
    paragraphs: DocxParagraph[],
    headingLineIndexes: Set<number>,
): ParsedSection[] {
    const sections: ParsedSection[] = [];
    let currentTitle: string | null = null;
    let currentLines: string[] = [];

    const flush = () => {
        if (currentTitle === null) return;
        // 去掉内容里混入的纯标记行
        const cleaned = currentLines.filter(l => !isPureMarkerLine(l));
        const content = cleaned.join("\n").trim();
        if (!content) return;

        // 条目名优先用内容里的「条目名称：xxx」，其次用标题行
        const nameFromContent = extractEntryName(cleaned);
        sections.push({
            title: nameFromContent || currentTitle,
            content,
        });
    };

    for (let i = 0; i < paragraphs.length; i++) {
        const text = paragraphs[i].text;

        if (headingLineIndexes.has(i)) {
            // 遇到新标题：先结算上一段
            flush();
            currentTitle = cleanTitle(text) || "未命名条目";
            currentLines = [];
            continue;
        }

        currentLines.push(text);
    }

    flush();

    return sections;
}

function buildEntriesFromSections(sections: ParsedSection[]): WorldBookEntry[] {
    const base = Date.now();
    return sections.map((sec, index) => {
        const contentLines = sec.content.split("\n");
        const keyword = extractKeywords(contentLines);

        return {
            uid: `wb-entry-${base}-${index}`,
            key: keyword,
            content: sec.content,
            comment: sec.title,
            use_regex: false,
            disable: false,
            // 用户要求：没关键词也要常驻生效
            constant: true,
            position: 4,
            depth: 4,
            probability: 100,
            useProbability: false,
            role: 0,
            insertion_order: (index + 1) * 10,
        };
    });
}

// ─────────────────────────── 对外入口 ───────────────────────────

export async function parseWorldBookFromDocx(file: File): Promise<WorldBookConfig | null> {
    const paragraphs = await extractDocxParagraphs(file);
    const lines = paragraphs.map(p => p.text);
    const fullText = lines.join("\n").trim();

    if (!fullText) return null;

    const baseName = file.name.replace(/\.docx$/i, "").trim() || "导入的Word世界书";
    const wb = createWorldBook(baseName);

    // 1) 去掉开头的标题/前言块（在第一个「词条开始」或第一个标题之前的内容）
    const candidates = collectHeadingCandidates(paragraphs);
    const headingIndexes = pickOutermostFamily(candidates);

    let sections: ParsedSection[];

    if (headingIndexes && headingIndexes.size >= 2) {
        sections = splitByHeadingLines(paragraphs, headingIndexes);
    } else {
        // 2) 找不到标题结构：整篇作为一个条目
        sections = [{ title: baseName, content: fullText }];
    }

    // 3) 如果切出来的段落太少（<2），退化成整篇一条
    if (sections.length < 2) {
        sections = [{ title: baseName, content: fullText }];
    }

    wb.entries = buildEntriesFromSections(sections);
    return wb;
}
