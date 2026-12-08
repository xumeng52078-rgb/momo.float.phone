// lib/user-identity-types.ts
// 用户身份（User Identity）的共享类型。
// 单独成文件是为了避免 lib 层反向依赖 components 里的弹层组件
//（例如 lib/user-persona-generator.ts 也要用到这个类型）。

export type UserIdentity = {
    id: string;
    name: string;
    avatarUrl?: string;
    bio: string;
    gender: string;
    age: string;
    occupation: string;
    customSettings: string;
};
