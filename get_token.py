#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Outlook Refresh Token 获取工具
使用设备代码流程 (Device Code Flow)
"""

import time
import requests
import json

# ==================== 配置 ====================
# 常用的公开 Client ID（微软官方应用）
CLIENT_IDS = {
    "office": "00b41c95-dab0-4487-9791-b9d2c32c80f2",      # Office 365 Management
    "apple": "f8d98a96-0999-43f5-8af3-69971c7bb423",       #Apple Mail
    "thbird": "9e5f94bc-e8a4-4e73-b8be-63364c29d7530",     # Thunderbird
    "azure_cli": "04b07795-8ddb-461a-bbee-02f9e1bf7b46",   # Azure CLI
    "teams": "1fec8e78-bce4-4aaf-ab1b-5451cc387264",       # Microsoft Teams
    "graph": "14d82eec-204b-4c2f-b7e8-296a70dab67e",       # Graph Explorer
}

# 默认使用 Office Client ID
CLIENT_ID = CLIENT_IDS["thbird"]

# Token 端点
DEVICE_CODE_URL = "https://login.microsoftonline.com/common/oauth2/v2.0/devicecode"
TOKEN_URL = "https://login.microsoftonline.com/common/oauth2/v2.0/token"

# 权限范围
SCOPES = "offline_access Mail.Read Mail.Send Mail.ReadWrite"
# =============================================


def get_device_code(client_id: str, scope: str) -> dict:
    """获取设备代码"""
    print("📱 正在获取设备代码...")
    
    response = requests.post(
        DEVICE_CODE_URL,
        data={
            "client_id": client_id,
            "scope": scope
        },
        timeout=30
    )
    
    if response.status_code != 200:
        print(f"❌ 获取设备代码失败: {response.status_code}")
        print(response.text)
        return None
    
    return response.json()


def poll_for_token(client_id: str, device_code: str, interval: int = 5, timeout: int = 300) -> dict:
    """轮询获取 Token"""
    print("\n⏳ 等待用户授权...")
    
    start_time = time.time()
    
    while time.time() - start_time < timeout:
        response = requests.post(
            TOKEN_URL,
            data={
                "client_id": client_id,
                "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                "device_code": device_code
            },
            timeout=30
        )
        
        result = response.json()
        
        if "access_token" in result:
            return result
        
        error = result.get("error")
        if error == "authorization_pending":
            # 用户还未完成授权，继续等待
            print(".", end="", flush=True)
            time.sleep(interval)
        elif error == "authorization_declined":
            print("\n❌ 用户拒绝了授权")
            return None
        elif error == "expired_token":
            print("\n❌ 设备代码已过期，请重新运行")
            return None
        else:
            print(f"\n❌ 错误: {error}")
            print(result.get("error_description", ""))
            return None
    
    print("\n❌ 授权超时")
    return None


def get_refresh_token_device_flow(client_id: str = None):
    """
    使用设备代码流程获取 refresh_token
    """
    if client_id is None:
        client_id = CLIENT_ID
    
    print("\n" + "=" * 60)
    print("🔐 Outlook Refresh Token 获取工具")
    print("=" * 60)
    print(f"Client ID: {client_id}")
    print("=" * 60)
    
    # 1. 获取设备代码
    device_info = get_device_code(client_id, SCOPES)
    if not device_info:
        return None
    
    user_code = device_info.get("user_code")
    verification_uri = device_info.get("verification_uri")
    device_code = device_info.get("device_code")
    expires_in = device_info.get("expires_in", 900)
    interval = device_info.get("interval", 5)
    
    # 2. 显示授权信息
    print("\n" + "=" * 60)
    print("📋 请按以下步骤操作:")
    print("=" * 60)
    print(f"\n  1️⃣  打开浏览器访问: {verification_uri}")
    print(f"\n  2️⃣  输入代码: {user_code}")
    print(f"\n  3️⃣  使用你的 Outlook 账号登录并授权")
    print(f"\n  ⏰  代码有效期: {expires_in // 60} 分钟")
    print("\n" + "=" * 60)
    
    # 3. 轮询等待授权
    token_result = poll_for_token(client_id, device_code, interval, expires_in)
    
    if token_result:
        print("\n\n" + "=" * 60)
        print("✅ 授权成功!")
        print("=" * 60)
        
        access_token = token_result.get("access_token", "")
        refresh_token = token_result.get("refresh_token", "")
        expires_in = token_result.get("expires_in", 0)
        
        print(f"\n📊 Token 信息:")
        print(f"  Access Token 长度: {len(access_token)}")
        print(f"  Refresh Token 长度: {len(refresh_token)}")
        print(f"  Access Token 有效期: {expires_in} 秒")
        
        print(f"\n🔑 Refresh Token:")
        print("-" * 60)
        print(refresh_token)
        print("-" * 60)
        
        # 保存到文件
        save_tokens(client_id, token_result)
        
        return token_result
    
    return None


def save_tokens(client_id: str, token_result: dict):
    """保存 Token 到文件"""
    config = {
        "client_id": client_id,
        "refresh_token": token_result.get("refresh_token", ""),
        "access_token": token_result.get("access_token", ""),
        "scope": token_result.get("scope", ""),
        "token_type": token_result.get("token_type", ""),
        "expires_in": token_result.get("expires_in", 0)
    }
    
    filename = "outlook_tokens.json"
    with open(filename, 'w', encoding='utf-8') as f:
        json.dump(config, f, indent=2, ensure_ascii=False)
    
    print(f"\n💾 Token 已保存到: {filename}")


def select_client_id() -> str:
    """选择 Client ID"""
    print("\n选择 Client ID:")
    print("-" * 40)
    for i, (name, cid) in enumerate(CLIENT_IDS.items(), 1):
        print(f"  {i}. {name}: {cid[:20]}...")
    print(f"  0. 自定义输入")
    print("-" * 40)
    
    choice = input("请选择 [1-5, 0=自定义]: ").strip()
    
    if choice == "0":
        return input("请输入 Client ID: ").strip()
    
    try:
        idx = int(choice) - 1
        if 0 <= idx < len(CLIENT_IDS):
            return list(CLIENT_IDS.values())[idx]
    except ValueError:
        pass
    
    print("使用默认 Client ID")
    return CLIENT_ID


# ==================== 主函数 ====================

def main():
    """主函数"""
    print("\n🚀 Outlook Refresh Token 获取工具")
    print("=" * 60)
    print("此工具使用设备代码流程获取 refresh_token")
    print("无需输入密码，只需在浏览器中登录授权")
    print("=" * 60)
    
    # 选择 Client ID
    client_id = select_client_id()
    
    # 获取 Token
    result = get_refresh_token_device_flow(client_id)
    
    if result:
        print("\n✅ 完成! 你可以使用获取的 refresh_token 配置邮件读取工具")
    else:
        print("\n❌ 获取失败，请重试")


if __name__ == "__main__":
    main()
