// lib/user-persona-generator.ts
// 「按角色生成用户人设」：在 设置 → 用户身份 → 添加身份 里，先挑一个已有角色，
// 让模型读 TA 的人设/性格/世界观关系，反推出一份与之配套的「我」（用户）的人设，
// 直接回填到身份卡表单（名字、性别、年龄、职业、简介、自定义设定；头像不动）。
//
// 与生成配角、简量人设同理，刻意不走预设系统组装（simpleLLMCall + 代码手动组提示词）：
// 这是结构化的工具任务，用户聊天预设里的角色扮演指令、文风要求、正则后处理都会污染标签格式。
// API 配置沿用该角色的聊天绑定（只取 config，不取预设/正则），没有绑定则回落到全局默认。

import { simpleLLMCall } from "./api-helpers";
import { loadApiConfigs, loadBindingConfig, resolveBinding } from "./settings-storage";
import { loadCharacters } from "./character-storage";
import { getCharacterWorldGroup } from "./character-world-storage";
import type { Character } from "./character-types";
import type { UserIdentity } from "./user-identity-types";

/** 生成结果：只含可回填的表单字段（id / avatarUrl 由调用方保留）。 */
export type GeneratedUserPersona = Pick<UserIdentity, "name" | "gender" | "age" | "occupation" | "bio" | "customSettings">;

const GENDER_OPTIONS = ["男", "女", "其他", "保密"] as const;

function extractTag(text: string, tag: string): string {
    const match = text.match(new RegExp(`\\[${tag}\\]\\s*([\\s\\S]*?)\\s*\\[/${tag}\\]`));
    return match?.[1]?.trim() ?? "";
}

function stripWrappingQuotes(text: string): string {
    return text.trim().replace(/^["'“”‘’《「『]+/, "").replace(/["'“”‘’》」』]+$/, "").trim();
}

/** 世界观上下文：世界名/描述 + 同世界其他角色名，帮助模型给「我」安排合理的社会位置。 */
function buildWorldContext(character: Character): string {
    try {
        const group = getCharacterWorldGroup(character.id);
        if (!group) return "";
        const nameById = new Map(loadCharacters().map(item => [item.id, item.name || "未命名"]));
        const lines: string[] = [];
        if (group.name.trim()) lines.push(`世界观：${group.name}`);
        if (group.description.trim()) lines.push(`世界观描述：${group.description.trim()}`);
        const others = group.memberIds
            .filter(id => id !== character.id)
            .map(id => nameById.get(id))
            .filter((name): name is string => Boolean(name));
        if (others.length > 0) lines.push(`同世界已有角色：${others.join("、")}`);
        return lines.join("\n");
    } catch {
        return "";
    }
}

/** 角色已有的人设 + 性格 + 世界观，拼成给模型的资料块。 */
function buildCharacterMaterial(character: Character): string {
    const sections: string[] = [];
    const name = character.name?.trim() || "该角色";
    sections.push(`角色名：${name}`);
    sections.push(`【角色人设】\n${character.persona?.trim() || "（暂无）"}`);
    if (character.personality?.trim()) sections.push(`【性格】\n${character.personality.trim()}`);
    if (character.briefPersona?.trim()) sections.push(`【一句话简介】\n${character.briefPersona.trim()}`);
    const world = buildWorldContext(character);
    if (world) sections.push(`【世界观与人际】\n${world}`);
    return sections.join("\n\n");
}

function buildSystemPrompt(character: Character, hint: string): string {
    const name = character.name?.trim() || "该角色";
    const sections: string[] = [];
    sections.push(`你是角色扮演档案助手。下面是 AI 角色「${name}」的设定，请为与 TA 互动的「用户」写一份配套的人设。`);
    sections.push(buildCharacterMaterial(character));
    sections.push([
        "生成要求：",
        `- 这个「用户」是「${name}」生活里真实存在的人，要和 TA 的身份、处境、性格、说话方式自然咬合：能形成关系张力（互补、对照、旧识、工作搭档等都可以），而不是毫无交集的陌生人`,
        "- 用户是独立的个体，有自己的生活与职业，不要写成角色的附属品、粉丝或工具人；也不要抢角色的戏",
        "- 与角色人设里已明确的事实（时代、地域、世界观、身份关系）必须自洽，不得冲突",
        "- 名字用自然的中文姓名（符合世界观；西幻/现代/古代各自适配），不要用「用户」「我」「Player」这类占位名",
        "- 年龄给具体数字（若世界观无法用数字年龄表达，写「未知」）；职业给具体的身份称谓，不要写「普通人」",
        "- 简介 60~120 字，第三人称，写身份背景、与角色的关系与相处方式",
        "- 自定义设定 100~220 字，写性格内核、说话风格、习惯癖好、在意的事；不要泄露只有用户自己知道的秘密，也不要写剧情伏笔",
    ].join("\n"));
    if (hint.trim()) {
        sections.push(`【用户补充要求（优先满足）】\n${hint.trim()}`);
    }
    sections.push([
        `严格按以下标签输出，每个标签都必填，标签外不要输出任何其他内容：`,
        "[名字]用户的姓名[/名字]",
        "[性别]男 或 女 或 其他 或 保密[/性别]",
        "[年龄]具体年龄数字，或「未知」[/年龄]",
        "[职业]具体职业/身份，6~14 字[/职业]",
        "[简介]60~120 字第三人称简介[/简介]",
        "[自定义设定]100~220 字性格与相处细节[/自定义设定]",
    ].join("\n"));
    return sections.join("\n\n");
}

function normalizeGender(raw: string): string {
    const value = stripWrappingQuotes(raw);
    const matched = GENDER_OPTIONS.find(option => value.includes(option));
    return matched ?? "保密";
}

function parsePersona(text: string): GeneratedUserPersona | null {
    const name = stripWrappingQuotes(extractTag(text, "名字"));
    if (!name) return null;
    return {
        name,
        gender: normalizeGender(extractTag(text, "性别")),
        age: stripWrappingQuotes(extractTag(text, "年龄")),
        occupation: stripWrappingQuotes(extractTag(text, "职业")),
        bio: extractTag(text, "简介"),
        customSettings: extractTag(text, "自定义设定"),
    };
}

/**
 * 依据角色的设定，生成一份配套的用户人设。
 * hint 为用户的补充要求（可为空）。失败抛错（含用户可读信息）。
 */
export async function generateUserPersonaForCharacter(
    characterId: string,
    hint = "",
): Promise<GeneratedUserPersona> {
    const character = loadCharacters().find(item => item.id === characterId);
    if (!character) throw new Error("选中的角色不存在，可能已被删除。");
    if (!character.persona?.trim() && !character.personality?.trim()) {
        throw new Error(`角色「${character.name || "未命名"}」还没有人设内容，先给 TA 写点设定再来生成。`);
    }

    // API 配置沿用该角色的聊天绑定；没有绑定角色时回落到全局默认
    const bindings = loadBindingConfig();
    const slot = resolveBinding(bindings, characterId, "chat");
    const apiConfigs = loadApiConfigs();
    const apiConfig = slot.apiConfigId
        ? apiConfigs.find(config => config.id === slot.apiConfigId)
        : (bindings.globalDefaults.apiConfigId
            ? apiConfigs.find(config => config.id === bindings.globalDefaults.apiConfigId)
            : apiConfigs[0]);
    if (!apiConfig) throw new Error("还没有可用的 API 配置，请先到「设置 → API 设置」添加。");

    const result = await simpleLLMCall(
        apiConfig,
        [
            { role: "system", content: buildSystemPrompt(character, hint) },
            { role: "user", content: `请为与「${character.name?.trim() || "该角色"}」互动的用户生成一份配套人设。` },
        ],
        // 思考模型会先烧掉隐藏思考 token 再写正文，给足余量避免 finishReason=length 且正文为空
        { temperature: 0.9, max_tokens: 8192 },
    );

    if (result.error || !result.content) {
        throw new Error(result.error || "模型返回了空内容，请重试。");
    }

    const parsed = parsePersona(result.content);
    if (!parsed) {
        if (result.wasTruncated) throw new Error("模型输出被截断（max_tokens 不足），请重试。");
        throw new Error("模型输出缺少必要字段（名字），请重试。");
    }
    return parsed;
}
