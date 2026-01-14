# Utils scripts
Features

- Read outlook mail with script

## Usage

- Generate the tokens， run the first time.

  1. Run get_token script.

     `python get_token.py`

  2. Choose Client ID, Thunderbird is the default.

  3. Open following URL in browser.

     [https://microsoft.com/devicelogin](https://microsoft.com/devicelogin)

  4. Input the code displayed on the screen (egg: ABCD1234).

  5. Sign in to your Outlook account and authorize.

  6. The tokens will be saved in outlook_tokens.json file under current folder.

- Read mails (default setting: 3 emails)

  - Run script `python read_mail.py`
  - The mail contents will be saved in content.html under current folder.

- ## Output example


------------------------------------------------------------
```

  python read_mail.py
  🔄 正在刷新 access_token...
  💾 Token 已更新保存
  ✅ Token 刷新成功

  ============================================================

    📧 邮件 1:
       主题: New app(s) connected to your Microsoft account
       发件人: account-security-noreply@accountprotection.microsoft.com
       时间: 2026-01-14T11:59:13Z
       内容: 参见 content.html 文件

  ------------------------------------------------------------

    📧 邮件 2:
       主题: New app(s) connected to your Microsoft account
       发件人: account-security-noreply@accountprotection.microsoft.com
       时间: 2026-01-14T11:19:45Z
       内容: 参见 content.html 文件

  ------------------------------------------------------------

    📧 邮件 3:
       主题: New sign-in detected for your Microsoft account
       发件人: account-security-noreply@accountprotection.microsoft.com
       时间: 2026-01-13T10:44:17Z
       内容: 参见 content.html 文件

  ------------------------------------------------------------

```

