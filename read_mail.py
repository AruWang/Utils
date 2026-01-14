#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
自动管理 Token 的邮件读取工具
- 自动刷新 access_token
- 自动保存新的 refresh_token
"""

import requests
import json
import os
from datetime import datetime

# ==================== 配置 ====================
CLIENT_ID = "9e5f94bc-e8a4-4e73-b8be-63364c29d753"
TOKEN_URL = "https://login.microsoftonline.com/consumers/oauth2/v2.0/token"
GRAPH_API = "https://graph.microsoft.com/v1.0"
TOKEN_FILE = "outlook_tokens.json"
CONTENT_FILE = "content.html"
SCOPES = "offline_access Mail.Read Mail.ReadWrite"
# ==============================================


def load_tokens():
    """加载保存的 tokens"""
    if not os.path.exists(TOKEN_FILE):
        return None
    with open(TOKEN_FILE, "r") as f:
        return json.load(f)


def save_tokens(tokens):
    """保存 tokens"""
    tokens["updated_at"] = datetime.now().isoformat()
    with open(TOKEN_FILE, "w") as f:
        json.dump(tokens, f, indent=2)
    print(f"💾 Token 已更新保存")


def refresh_access_token(refresh_token):
    """
    刷新 access_token
    返回: (access_token, new_refresh_token) 或 (None, None)
    """
    response = requests.post(
        TOKEN_URL,
        data={
            "client_id": CLIENT_ID,
            "grant_type": "refresh_token",
            "refresh_token": refresh_token,
            "scope": SCOPES
        },
        timeout=30
    )
    
    if response.status_code != 200:
        error = response.json()
        error_code = error.get("error", "")
        error_desc = error.get("error_description", "")
        
        print(f"❌ 刷新失败: {error_code}")
        print(f"   {error_desc}")
        
        # 判断是否是 refresh_token 过期
        if "expired" in error_desc.lower() or "invalid_grant" in error_code:
            print("\n⚠️  Refresh Token 已过期，需要重新授权!")
            print("   请运行: python get_token_personal.py")
        
        return None, None
    
    result = response.json()
    
    access_token = result.get("access_token")
    new_refresh_token = result.get("refresh_token")  # 新的 refresh_token
    
    return access_token, new_refresh_token


def get_valid_access_token():
    """获取有效的 access_token，自动处理刷新"""
    tokens = load_tokens()
    
    if not tokens or "refresh_token" not in tokens:
        print("❌ 未找到 tokens.json 或 refresh_token")
        print("   请先运行: python get_token_personal.py")
        return None
    
    print("🔄 正在刷新 access_token...")
    
    access_token, new_refresh_token = refresh_access_token(tokens["refresh_token"])
    
    if not access_token:
        return None
    
    # ⭐ 关键：保存新的 refresh_token
    if new_refresh_token:
        tokens["access_token"] = access_token
        tokens["refresh_token"] = new_refresh_token
        save_tokens(tokens)
    
    print("✅ Token 刷新成功")
    return access_token


def get_emails(access_token, count=3):
    """获取邮件"""
    headers = {"Authorization": f"Bearer {access_token}"}
    params = {
        "$top": count,
        "$orderby": "receivedDateTime desc",
        "$select": "subject,from,receivedDateTime,body"
    }
    
    response = requests.get(
        f"{GRAPH_API}/me/messages",
        headers=headers,
        params=params,
        timeout=30
    )
    
    if response.status_code == 401:
        print("❌ Token 无效，请重新授权")
        return None
    
    if response.status_code != 200:
        print(f"❌ 获取邮件失败: {response.text}")
        return None
    
    return response.json().get("value", [])


def display_emails(emails):
    """按格式显示邮件"""
    if not emails:
        print("📭 没有邮件")
        return
    
    if os.path.exists(CONTENT_FILE):
        os.remove(CONTENT_FILE)

    print("\n" + "=" * 60)
    
    for i, email in enumerate(emails, 1):
        subject = email.get("subject", "(无主题)")
        sender = email.get("from", {}).get("emailAddress", {}).get("address", "未知")
        time = email.get("receivedDateTime", "未知")
        
        # ⬅️ 获取完整邮件正文
        body = email.get("body", {})
        content = body.get("content", "")
        content_type = body.get("contentType", "text")
        
        # ⬅️ 处理显示内容
        if content_type == "html":
            # 保存HTML到文件
            with open(CONTENT_FILE, "a", encoding="utf-8") as f:
                f.write(content)
            display_content = f"参见 {CONTENT_FILE} 文件"
        else:
            # 纯文本直接显示
            display_content = content
        
        print(f"""
  📧 邮件 {i}:
     主题: {subject}
     发件人: {sender}
     时间: {time}
     内容: {display_content}
""")
        print("-" * 60)


def main():
    # 获取有效的 access_token（自动刷新并保存新的 refresh_token）
    access_token = get_valid_access_token()
    
    if not access_token:
        return
    
    # 获取并显示邮件
    emails = get_emails(access_token, count=3)
    
    if emails:
        display_emails(emails)


if __name__ == "__main__":
    main()
