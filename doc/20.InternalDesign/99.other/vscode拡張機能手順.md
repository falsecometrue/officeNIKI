# VS Code拡張機能 開発・公開前手順

## 1. 前提

- 対象ディレクトリ: `office-to-mdrow/`
- package manager: `pnpm@10.5.2`
- runtime dependencies: なし
- devDependencies: TypeScript、VS Code型定義、VS Code test、VSCEなど開発時ツールのみ

配布するVSIXでは、npm registry由来のruntime packageを同梱しない。
Office packageのZIP/XML解析は `src/converters/shared.ts` の共通実装で行う。

## 2. 通常開発

```sh
cd office-to-mdrow
pnpm install
pnpm compile
pnpm test
```

VS Code拡張ホストでの確認が必要な場合は、以下を実行する。

```sh
cd office-to-mdrow
pnpm test:vscode
```

## 3. 公開前チェック

公開前は以下を必ず実行する。

```sh
cd office-to-mdrow
pnpm release:check
```

`release:check` は以下を実行する。

1. `pnpm install --frozen-lockfile`
2. `pnpm compile`
3. `pnpm test`
4. `pnpm audit:runtime`
5. `pnpm audit:all`
6. `pnpm package`
7. `pnpm exec vsce ls --tree`

## 4. VSIX同梱物確認

`pnpm exec vsce ls --tree` の出力で、以下だけが含まれることを確認する。

- `LICENSE`
- `README.md`
- `package.json`
- `image/`
- `out/`

以下はVSIXに含めない。

- `node_modules/`
- `src/`
- `test/`
- `scripts/`
- `.vscode/`
- `.vscode-test/`
- `package-lock.json`
- `pnpm-lock.yaml`
- source map
- `.vsix`
- Python cache

## 5. 依存関係運用

- `dependencies` は空を維持する。
- runtimeで必要な処理は、Node.js標準APIまたは拡張機能内の自前実装で行う。
- devDependencies更新時は `pnpm-lock.yaml` の差分を確認する。
- `package-lock.json` は使用しない。
