const { assert, load, tick } = require("./helpers/component-test-env.cjs");

async function main() {
    const kv = load("lib/kv-db.ts");
    await kv.hydrateKvDb();
    await load("lib/settings-db.ts").hydrateSettingsDb();
    const chat = load("lib/chat-storage.ts");
    await chat.hydrateChatStorage();

    const settings = load("lib/settings-storage.ts");
    settings.saveApiConfigs([{ id: "text", provider: "openai", name: "test", defaultModel: "test" }]);
    const binding = settings.loadBindingConfig();
    binding.globalDefaults.apiConfigId = "text";
    settings.saveBindingConfig(binding);

    const heroes = [{ id: "a", name: "安然" }, { id: "b", name: "明萱" }];
    const now = new Date().toISOString();
    load("lib/character-storage.ts").saveCharacters(heroes.map(hero => ({ ...hero, createdAt: now, updatedAt: now, avatar: "" })));
    const world = load("lib/character-world-storage.ts");
    const group = world.createCharacterWorldGroup("河岸");
    for (const hero of heroes) world.moveCharacterToWorld(hero.id, group.id);
    world.addCharacterWorldRelation(group.id, "a", "b", "一起做陶的师姐");

    const memory = load("lib/memory-storage.ts");
    const saveMemory = (id, type, content, metadata = {}) => memory.saveMemoryEntry({
        id, type, content, metadata, characterId: "a", sourceApp: "diary", importance: 0.8, createdAt: now, updatedAt: now,
    });
    await saveMemory("shared-core", "core", "曾约定每年一起看海");
    await saveMemory("shared-long", "long_term", "一起把蓝杯修好了");
    const session = chat.createOrGetSession("a", null);
    chat.pushChatMessage({ sessionId: session.id, role: "user", content: "我们刚在桥头吃了糖糕。" });

    const notes = load("lib/personal-notes-storage.ts");
    await notes.savePersonalNote({ id: "note", identityId: null, kind: "diary", title: "昨天", date: now.slice(0, 10),
        body: "明萱来了。我和安然把刻了银杏的小盒子埋在石阶下。" });
    await notes.savePersonalNote({ id: "next", identityId: null, kind: "diary", title: "今天", date: now.slice(0, 10),
        body: "今天一直下雨。" });
    await load("lib/personal-note-peek-preferences.ts").savePersonalNotePeekPreferences({
        mode: "online", prompt: "分三段写心声", font: "diary",
    });
    const diary = load("lib/personal-note-reactions.ts");
    const sources = load("lib/memory-source-deletions.ts");
    const storage = load("lib/personal-note-reaction-storage.ts");
    const recent = load("lib/short-term-assembler.ts");
    const short = load("lib/short-term-memory-records.ts");
    const nativeKey = load("lib/native-timeline-key.ts").getNativeTimelineEntryKey;
    let input;
    load("lib/chat-engine.ts").sendLLMStreamRequest = async (_api, _preset, messages) => {
        input = messages;
        return { content: "这让我很心疼。" };
    };
    const generate = (id, mode) => diary.generatePersonalNoteReaction(null, [id], "a", "", new AbortController().signal, () => {}, undefined, mode);
    const first = await generate("note");
    assert.equal(first.mode, "online");
    assert.match(input[0].content, /分三段写心声/);
    assert.match(input[1].content, /曾约定每年一起看海/);
    assert.match(input[1].content, /一起把蓝杯修好了/);
    assert.match(input[1].content, /桥头吃了糖糕/);
    assert.match(input[1].content, /一起做陶的师姐/);
    assert.deepEqual(JSON.parse(input[1].content).手记中提到的同世界角色, ["明萱"]);
    await diary.savePersonalNoteReaction(first, true);
    const saved = diary.loadPersonalNoteReactions(null)[0];
    assert.ok(diary.hasNoteReactionMemory(saved));
    assert.ok(!("memoryExcerpt" in saved));
    const memoryId = storage.noteReactionMemoryId(saved.id);
    const event = recent.loadNativeTimeline("a").find(entry => entry.id === memoryId);
    assert.match(event.content, /刻了银杏的小盒子埋在石阶下/);
    assert.ok(!recent.loadNativeTimeline("b").some(entry => entry.id === memoryId));
    const second = await generate("next", "offline");
    assert.equal(second.mode, "offline");
    assert.match(input[1].content, /刻了银杏的小盒子埋在石阶下/);
    await diary.savePersonalNoteReaction(second, false);
    assert.ok(!diary.hasNoteReactionMemory(diary.loadPersonalNoteReactions(null).find(item => item.id === second.id)));

    const proactive = chat.pushChatMessage({ sessionId: session.id, role: "assistant", content: "主动提到了银杏盒子。",
        mediaData: { personalNoteReactionId: first.id } });
    await tick();
    await saveMemory("derived-long", "long_term", "日记衍生长期记忆", { sourceEntryKeys: [nativeKey(event)] });
    await saveMemory("derived-core", "core", "日记衍生核心记忆", { sourceMemoryIds: ["derived-long"] });
    await saveMemory("derived-chat", "long_term", "跟进私聊衍生记忆", {
        sourceEventKeys: [sources.memorySourceEventKey({ sourceApp: "chat", id: proactive.id })],
    });
    await diary.deletePersonalNoteReaction(saved, null);
    assert.ok(!diary.loadPersonalNoteReactions(null).some(item => item.id === first.id));
    assert.ok(!recent.loadNativeTimeline("a").some(entry => [memoryId, proactive.id].includes(entry.id)));
    assert.ok(!short.applyShortMemoryToChatHistory("a", chat.loadChatMessages(session.id), "chat").some(message => message.id === proactive.id));
    assert.ok(chat.loadChatMessages(session.id).some(message => message.id === proactive.id));
    assert.deepEqual((await memory.loadMemoryEntries("a")).map(entry => entry.id).sort(), ["shared-core", "shared-long"]);
    await assert.rejects(diary.savePersonalNoteReaction(first, true), /记录已删除/);
    await generate("next");
    assert.doesNotMatch(input[1].content, /银杏|衍生记忆/);
    assert.match(input[1].content, /桥头吃了糖糕/);

    // Older versions wrote a separate short-memory supplement.
    const legacy = { ...second, id: "legacy" };
    await diary.savePersonalNoteReaction(legacy, false);
    const legacyMemoryId = storage.noteReactionMemoryId(legacy.id);
    short.importShortMemories("a", [{ ...event, id: legacyMemoryId, content: "旧版短期记忆" }]);
    await short.persistShortMemoryChanges("a");
    assert.ok(diary.hasNoteReactionMemory(legacy));
    await diary.deletePersonalNoteReaction(legacy, null);
    assert.ok(!short.loadManualShortMemories("a").some(entry => entry.id === legacyMemoryId));
    console.log("PASS diary peek context, persisted actual diary facts, subsequent prompts and linked memory deletion.");
}

main().then(() => process.exit(0)).catch(error => { console.error(error); process.exit(1); });
