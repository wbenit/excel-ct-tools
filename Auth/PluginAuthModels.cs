using System;
using System.Text.Json.Serialization;

namespace ExcelAddInDemo.Auth
{
    /// <summary>
    /// 客户端认证与授权配置模型（对应 Resources/config/auth_config.json）
    /// </summary>
    public class AuthConfigModel
    {
        // 统一账号登录服务基地址
        [JsonPropertyName("loginBaseUrl")]
        public string LoginBaseUrl { get; set; } = string.Empty;

        // 手机号登录接口相对路径
        [JsonPropertyName("loginByPhonePath")]
        public string LoginByPhonePath { get; set; } = string.Empty;

        // 密码 AES-ECB 加密密钥
        [JsonPropertyName("passwordAesKey")]
        public string PasswordAesKey { get; set; } = string.Empty;

        // draw-mall 插件授权服务基地址
        [JsonPropertyName("mallBaseUrl")]
        public string MallBaseUrl { get; set; } = string.Empty;

        // 登录设备校验与绑定接口路径
        [JsonPropertyName("verifyLoginPath")]
        public string VerifyLoginPath { get; set; } = string.Empty;

        // 后台心跳续期接口路径
        [JsonPropertyName("heartbeatPath")]
        public string HeartbeatPath { get; set; } = string.Empty;

        // 我的授权查询接口路径
        [JsonPropertyName("myLicensesPath")]
        public string MyLicensesPath { get; set; } = string.Empty;

        // 获取 ECDSA 验签公钥接口路径
        [JsonPropertyName("getPublicKeyPath")]
        public string GetPublicKeyPath { get; set; } = string.Empty;

        // 当前桌面插件唯一编码（鑫壬报价固定配置为 EXCEL_CT）
        [JsonPropertyName("pluginCode")]
        public string PluginCode { get; set; } = string.Empty;

        // 心跳检测周期（分钟）
        [JsonPropertyName("heartbeatIntervalMinutes")]
        public int HeartbeatIntervalMinutes { get; set; } = 10;

        // 服务端下发的 ECDSA P-256 公钥 PEM
        [JsonPropertyName("signingPublicKeyPem")]
        public string SigningPublicKeyPem { get; set; } = string.Empty;
    }

    /// <summary>
    /// 服务端下发的离线租约载荷模型（与服务端 PluginOfflineLeasePayload 对齐）
    /// </summary>
    public class OfflineLeasePayload
    {
        // 关联用户 ID
        public string UserId { get; set; } = string.Empty;

        // 插件唯一编码
        public string PluginCode { get; set; } = string.Empty;

        // 绑定的设备硬件指纹
        public string DeviceHwid { get; set; } = string.Empty;

        // 当前活动会话 ID
        public string SessionId { get; set; } = string.Empty;

        // 授权总到期时间（UTC）
        public DateTime ExpireAtUtc { get; set; }

        // 离线宽限租约到期时间（UTC）
        public DateTime LeaseExpireAtUtc { get; set; }

        // 细粒度功能权限配置 JSON
        public string FeaturesJson { get; set; } = string.Empty;

        // 租约签发时间戳（UTC）
        public DateTime IssuedAtUtc { get; set; }
    }

    /// <summary>
    /// 服务端 VerifyLogin / Heartbeat 统一返回模型
    /// </summary>
    public class PluginAuthVerifyResponse
    {
        // 是否授权有效
        [JsonPropertyName("authorized")]
        public bool Authorized { get; set; }

        // 状态说明文本
        [JsonPropertyName("message")]
        public string Message { get; set; } = string.Empty;

        // 会话唯一标识
        [JsonPropertyName("sessionId")]
        public string SessionId { get; set; } = string.Empty;

        // 授权到期时间
        [JsonPropertyName("expireAt")]
        public DateTime ExpireAt { get; set; }

        // 离线租约明文 JSON 的 Base64 编码
        [JsonPropertyName("leasePayloadBase64")]
        public string LeasePayloadBase64 { get; set; } = string.Empty;

        // 服务端 ECDSA P-256 签名 Base64
        [JsonPropertyName("leaseSignatureBase64")]
        public string LeaseSignatureBase64 { get; set; } = string.Empty;
    }

    /// <summary>
    /// 本地 DPAPI 加密持久化保存的认证会话状态
    /// </summary>
    public class LocalAuthSessionCache
    {
        // 登录账号（手机号）
        public string Account { get; set; } = string.Empty;

        // 统一身份中心签发的 JWT Token
        public string JwtToken { get; set; } = string.Empty;

        // 绑定的硬件指纹
        public string DeviceHwid { get; set; } = string.Empty;

        // 当前会话 ID
        public string SessionId { get; set; } = string.Empty;

        // 服务端公钥 PEM（随租约缓存，支持离线验签）
        public string PublicKeyPem { get; set; } = string.Empty;

        // 离线租约载荷 Base64
        public string LeasePayloadBase64 { get; set; } = string.Empty;

        // 离线租约签名 Base64
        public string LeaseSignatureBase64 { get; set; } = string.Empty;

        // 单调递增防时间回拨校验锚点（UTC Ticks）
        public long LastVerifiedUtcTicks { get; set; }
    }
}
