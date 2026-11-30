import JSZip from "jszip";
import { createWorldBook } from "./settings-storage";
import type { WorldBookConfig, WorldBookEntry } from "./settings-types";

interface DocxParagraph {
    text: string;
    isHeading1: boolean;
}

interface ParsedSection {
    title: string;
    content: string;
}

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

function isHeading1Paragraph(pNode: Element): boolean {
    const pStyleEls = pNode.getElementsByTagNameNS("*", "pStyle");
    if (pStyleEls.length === 0) return false;
    const styleEl = pStyleEls[0];
    const val =
        styleEl.getAttribute("w:val") ||
        styleEl.getAttribute("val") ||
        "";
    const normalized = val.trim().toLowerCase();
    return (
        normalized === "heading1" ||
        normalized === "heading 1" ||
        normalized === "1" ||
        normalized === "标题1" ||
        normalized === "标题 1"
    );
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
        const rawText = extractParagraphText(pNode).replace(/\r\n?/g, "\n");
        // Keep empty lines as paragraph separators, but normalize trailing spaces
        const lines = rawText.split("\n");
        for (const line of lines) {
            paragraphs.push({
                text: line.replace(/\s+$/g, ""),
                isHeading1: isHeading1Paragraph(pNode),
            });
        }
    }

    return paragraphs;
}

function cleanTitle(raw: string): string {
    return raw
        .replace(/^#+\s*/, "")
        .replace(/^【\s*/, "")
        .replace(/\s*】$/, "")
        .replace(/:$/, "")
        .trim();
}

function splitByYamlTopKeys(lines: string[]): ParsedSection[] {
    const sections: ParsedSection[] = [];
    let currentTitle: string | null = null;
    let currentLines: string[] = [];

    const topKeyRe = /^([A-Za-z0-9_\-\u4e00-\u9fa5]+):\s*(?:>-|\|)?\s*$/;

    const flush = () => {
        if (currentTitle !== null) {
            const content = currentLines.join("\n").trim();
            if (content) {
                sections.push({
                    title: currentTitle.replace(/_/g, " ").trim(),
                    content,
                });
            }
        }
    };

    for (const line of lines) {
        const match = line.match(topKeyRe);
        if (match && !line.startsWith(" ") && !line.startsWith("\t")) {
            flush();
            currentTitle = match[1];
            currentLines = [line];
        } else if (currentTitle !== null) {
            currentLines.push(line);
        }
    }
    flush();

    return sections;
}

function splitByCommentBannerOrVolume(lines: string[]): ParsedSection[] {
    const sections: ParsedSection[] = [];
    const dividerRe = /^#\s*[-=]{6,}\s*$/;
    const commentTitleRe = /^#\s+(.+?)\s*$/;

    let currentTitle: string | null = null;
    let currentLines: string[] = [];

    const flush = () => {
        if (currentTitle !== null) {
            const content = currentLines.join("\n").trim();
            if (content) {
                sections.push({ title: currentTitle, content });
            }
        }
    };

    for (let i = 0; i < lines.length; i++) {
        const line = lines[i];
        const trimmed = line.trim();

        // Detect `# ----` / `# title` / `# ----` banner
        if (
            dividerRe.test(trimmed) &&
            i + 2 < lines.length &&
            commentTitleRe.test(lines[i + 1].trim()) &&
            dividerRe.test(lines[i + 2].trim())
        ) {
            const titleMatch = lines[i + 1].trim().match(commentTitleRe);
            if (titleMatch) {
                flush();
                currentTitle = cleanTitle(titleMatch[1]);
                currentLines = [];
                i += 2;
                continue;
            }
        }

        if (currentTitle !== null) {
            currentLines.push(line);
        }
    }
    flush();

    if (sections.length >= 2) return sections;

    // Fallback: split by <Volume_...> ... </Volume_...> or <Module_...>
    const fullText = lines.join("\n");
    const volumeRe = /<(Volume_[^>\s]+)>([\s\S]*?)<\/\1>/g;
    const volumeSections: ParsedSection[] = [];
    let match: RegExpExecArray | null;
    while ((match = volumeRe.exec(fullText)) !== null) {
        const tagName = match[1].replace(/_/g, " ").trim();
        const body = match[2].trim();
        if (body) {
            volumeSections.push({ title: tagName, content: body });
        }
    }

    return volumeSections;
}

function splitByBracketOrMarkdownHeadings(lines: string[]): ParsedSection[] {
    const sections: ParsedSection[] = [];
    const bracketRe = /^(?:#{1,4}\s*)?【([^】]+)】\s*$/;
    const mdHeadingRe = /^#{1,2}\s+(.+?)\s*$/;

    let currentTitle: string | null = null;
    let currentLines: string[] = [];

    const flush = () => {
        const content = currentLines.join("\n").trim();
        if (currentTitle !== null && content) {
            sections.push({ title: currentTitle, content });
        }
    };

    for (const line of lines) {
        const trimmed = line.trim();
        const bracketMatch = trimmed.match(bracketRe);
        const mdMatch = !bracketMatch ? trimmed.match(mdHeadingRe) : null;

        if (bracketMatch) {
            flush();
            currentTitle = cleanTitle(bracketMatch[1]);
            currentLines = [trimmed];
        } else if (mdMatch) {
            flush();
            currentTitle = cleanTitle(mdMatch[1]);
            currentLines = [trimmed];
        } else {
            if (currentTitle === null && trimmed) {
                currentTitle = "前置说明";
            }
            if (currentTitle !== null) {
                currentLines.push(line);
            }
        }
    }
    flush();

    return sections;
}

function splitByDocxHeading1(paragraphs: DocxParagraph[]): ParsedSection[] {
    const sections: ParsedSection[] = [];
    let currentTitle: string | null = null;
    let currentLines: string[] = [];

    const flush = () => {
        const content = currentLines.join("\n").trim();
        if (currentTitle !== null && content) {
            sections.push({ title: currentTitle, content });
        }
    };

    for (const p of paragraphs) {
        const trimmed = p.text.trim();
        if (p.isHeading1 && trimmed) {
            flush();
            currentTitle = cleanTitle(trimmed);
            currentLines = [];
        } else {
            if (currentTitle === null && trimmed) {
                currentTitle = "前置说明";
            }
            if (currentTitle !== null) {
                currentLines.push(p.text);
            }
        }
    }
    flush();

    return sections;
}

function splitByDividers(lines: string[]): ParsedSection[] {
    const dividerRe = /^[-=*]{5,}\s*$/;
    const sections: ParsedSection[] = [];
    let currentLines: string[] = [];

    const flush = () => {
        const content = currentLines.join("\n").trim();
        if (!content) return;
        const firstLine = content.split("\n")[0]?.trim() || "未命名条目";
        const title = cleanTitle(firstLine).slice(0, 40) || "未命名条目";
        sections.push({ title, content });
    };

    for (const line of lines) {
        if (dividerRe.test(line.trim())) {
            flush();
            currentLines = [];
        } else {
            currentLines.push(line);
        }
    }
    flush();

    return sections;
}

function buildWorldBookEntries(sections: ParsedSection[]): WorldBookEntry[] {
    const base = Date.now();
    return sections.map((sec, index) => ({
        uid: `wb-entry-${base}-${index}`,
        key: "",
        content: sec.content,
        comment: sec.title,
        use_regex: false,
        disable: false,
        constant: true,
        position: 4,
        depth: 4,
        probability: 100,
        useProbability: false,
        role: 0,
        insertion_order: (index + 1) * 10,
    }));
}

export async function parseWorldBookFromDocx(file: File): Promise<WorldBookConfig | null> {
    const paragraphs = await extractDocxParagraphs(file);
    const lines = paragraphs.map((p) => p.text);
    const fullText = lines.join("\n").trim();

    if (!fullText) {
        return null;
    }

    const baseName = file.name.replace(/\.docx$/i, "").trim() || "导入的Word世界书";
    const wb = createWorldBook(baseName);

    const candidates: ParsedSection[][] = [
        splitByCommentBannerOrVolume(lines),
        splitByBracketOrMarkdownHeadings(lines),
        splitByYamlTopKeys(lines),
        splitByDocxHeading1(paragraphs),
        splitByDividers(lines),
    ];

    // Pick the strategy that cleanly splits into the most sections (>= 2)
    let bestSections: ParsedSection[] = [];
    for (const candidate of candidates) {
        if (candidate.length >= 2 && candidate.length > bestSections.length) {
            bestSections = candidate;
        }
    }

    if (bestSections.length < 2) {
        bestSections = [{ title: baseName, content: fullText }];
    }

    wb.entries = buildWorldBookEntries(bestSections);
    return wb;
}
