# 脆弱性の報告 / Security policy

## 報告のしかた

**公開の Issue には書かないでください。** 直す前に、悪用のしかたが広まってしまいます。

[このページ](https://github.com/sukun-inu/RakuPrints/security/advisories/new) から、非公開で送れます（GitHub のアカウントが
要ります）。日本語でも英語でもかまいません。次のことが分かると、早く直せます。

- 使っている版（アプリの「ヘルプ」→「このアプリについて」）と、Windows の版
- 何をすると、何が起きるか
- 誰が、どこから、できてしまうか

個人で作っているので、すぐには返事ができないことがあります。届いたら、直す見込みを返します。直した版を出してから、内容を公開
します。

## 直す版

**いちばん新しい版だけ** です。古い版に見つかったものも、次の版で直します。

## 更新が本物かどうか

アプリは、更新の情報の署名と、インストーラーの SHA-256 を確かめてから入れます（v0.4.0 から）。落としたファイルを自分で確かめる
方法と、守れること・守れないことは、[docs/RELEASE.ja.md の 8.](docs/RELEASE.ja.md#8-守れるもの守れないもの) にあります。

---

## Reporting (English)

**Please do not open a public issue.** Report it privately through
[this form](https://github.com/sukun-inu/RakuPrints/security/advisories/new) (a GitHub account is needed). Tell me the
version of the app, the version of Windows, what you did, what happened, and who could do it from where.

This is a one-person project, so an answer can take a while. Only the newest version gets fixes.

From v0.4.0 on, the app installs an update only if the signature of the update information and the SHA-256 of the
installer are right. To check a downloaded installer yourself:

```powershell
gh attestation verify RakuPrint_Setup_0.4.1.exe --repo sukun-inu/RakuPrints
```
