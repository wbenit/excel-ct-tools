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

        // 心跳检测周期（分钟，默认 3 分钟配合 5 分钟在线判定窗口）
        [JsonPropertyName("heartbeatIntervalMinutes")]
        public int HeartbeatIntervalMinutes { get; set; } = 3;

        // 正常退出主动下线接口路径
        [JsonPropertyName("logoutPath")]
        public string LogoutPath { get; set; } = "/api/api/PluginAuth/Logout";

        // 客户端本地功能频率与崩溃异常批量上报接口路径
        [JsonPropertyName("telemetryBatchPath")]
        public string TelemetryBatchPath { get; set; } = "/api/api/PluginMonitor/TelemetryBatch";

        // 服务端下发的 ECDSA P-256 公钥 PEM
        [JsonPropertyName("signingPublicKeyPem")]
        public string SigningPublicKeyPem { get; set; } = string.Empty;

        // 通用功能模块试用额度状态查询路径
        [JsonPropertyName("moduleQuotaStatusPath")]
        public string ModuleQuotaStatusPath { get; set; } = "/api/api/PluginQuota/Status";

        // 通用功能模块试用额度扣减路径
        [JsonPropertyName("moduleQuotaConsumePath")]
        public string ModuleQuotaConsumePath { get; set; } = "/api/api/PluginQuota/Consume";

        // 鑫壬官方网站首页地址
        [JsonPropertyName("portalUrl")]
        public string PortalUrl { get; set; } = string.Empty;

        // 官网下载中心地址
        [JsonPropertyName("downloadsPageUrl")]
        public string DownloadsPageUrl { get; set; } = string.Empty;

        // 生态版本与平台单一真源 JSON 地址
        [JsonPropertyName("releasesManifestUrl")]
        public string ReleasesManifestUrl { get; set; } = string.Empty;

        // 鑫壬服务（无代码平台）默认地址
        [JsonPropertyName("platformServiceUrl")]
        public string PlatformServiceUrl { get; set; } = string.Empty;

        // 鑫壬商城默认地址
        [JsonPropertyName("platformMallUrl")]
        public string PlatformMallUrl { get; set; } = string.Empty;

        // 电气共享平台默认地址
        [JsonPropertyName("platformFlatUrl")]
        public string PlatformFlatUrl { get; set; } = string.Empty;

        // 鑫壬服务（无代码平台）扫码地址
        [JsonPropertyName("platformServiceQrUrl")]
        public string PlatformServiceQrUrl { get; set; } = string.Empty;

        // 鑫壬商城扫码地址
        [JsonPropertyName("platformMallQrUrl")]
        public string PlatformMallQrUrl { get; set; } = string.Empty;

        // 电气共享平台扫码地址
        [JsonPropertyName("platformFlatQrUrl")]
        public string PlatformFlatQrUrl { get; set; } = string.Empty;

        // 官方账号注册/登录页面地址
        [JsonPropertyName("registerUrl")]
        public string RegisterUrl { get; set; } = string.Empty;

        // 官方忘记密码/修改密码页面地址
        [JsonPropertyName("forgotPasswordUrl")]
        public string ForgotPasswordUrl { get; set; } = string.Empty;

        // 官方客服电话
        [JsonPropertyName("supportPhone")]
        public string SupportPhone { get; set; } = string.Empty;

        // 官方客服微信
        [JsonPropertyName("supportWechat")]
        public string SupportWechat { get; set; } = string.Empty;

        // 官方客服邮箱
        [JsonPropertyName("supportEmail")]
        public string SupportEmail { get; set; } = string.Empty;

        // 官方客服工作时间
        [JsonPropertyName("supportWorkHours")]
        public string SupportWorkHours { get; set; } = string.Empty;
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

    /// <summary>
    /// 通用功能模块权限与每日试用额度状态模型（对接 draw-mall /api/api/PluginQuota/*）
    /// </summary>
    public class PluginModuleQuotaDto
    {
        // 功能模块唯一编码（如 excel_auto_aux_box）
        [JsonPropertyName("moduleCode")]
        public string ModuleCode { get; set; } = string.Empty;

        // 是否已正式开通该功能模块（true 表示无限次使用）
        [JsonPropertyName("isAuthorized")]
        public bool IsAuthorized { get; set; }

        // 当前是否处于未开通模块的试用模式
        [JsonPropertyName("isTrial")]
        public bool IsTrial { get; set; }

        // 是否被管理员明确禁用试用（个人限额设为 0）
        [JsonPropertyName("trialDisabled")]
        public bool TrialDisabled { get; set; }

        // 当日总试用次数上限
        [JsonPropertyName("dailyLimit")]
        public int DailyLimit { get; set; }

        // 今日已消耗的次数
        [JsonPropertyName("usedToday")]
        public int UsedToday { get; set; }

        // 今日剩余可用试用次数
        [JsonPropertyName("remainingToday")]
        public int RemainingToday { get; set; }

        // 下次额度重置时间文本
        [JsonPropertyName("resetAt")]
        public string ResetAt { get; set; } = string.Empty;

        // 服务端下发的开通正式版引导文案
        [JsonPropertyName("upgradeTip")]
        public string UpgradeTip { get; set; } = string.Empty;
    }

    /// <summary>
    /// 通用功能模块试用额度扣减请求体
    /// </summary>
    public class PluginModuleQuotaConsumeRequest
    {
        // 目标功能模块编码
        [JsonPropertyName("moduleCode")]
        public string ModuleCode { get; set; } = string.Empty;

        // 具体操作名称（用于服务端审计流水）
        [JsonPropertyName("actionName")]
        public string ActionName { get; set; } = string.Empty;

        // 本次申请扣减的数量
        [JsonPropertyName("count")]
        public int Count { get; set; } = 1;

        // 客户端生成的幂等键，防止弱网重试导致重复扣减
        [JsonPropertyName("idempotencyKey")]
        public string IdempotencyKey { get; set; } = string.Empty;
    }

    /// <summary>
    /// 通用功能模块试用额度扣减成功响应体
    /// </summary>
    public class PluginModuleQuotaConsumeResponse
    {
        // 业务是否成功
        [JsonPropertyName("success")]
        public bool Success { get; set; } = true;

        // 提示消息
        [JsonPropertyName("message")]
        public string Message { get; set; } = string.Empty;

        // 扣减后的最新额度状态快照
        [JsonPropertyName("quota")]
        public PluginModuleQuotaDto? Quota { get; set; }
    }

    /// <summary>
    /// 通用功能模块 402 试用超限或禁用响应体
    /// </summary>
    public class PluginModuleQuotaErrorResponse
    {
        // 业务错误码（如 MODULE_TRIAL_EXHAUSTED / MODULE_TRIAL_DISABLED）
        [JsonPropertyName("code")]
        public string Code { get; set; } = string.Empty;

        // 中文错误提示消息
        [JsonPropertyName("message")]
        public string Message { get; set; } = string.Empty;

        // 当前最新的试用额度快照
        [JsonPropertyName("quota")]
        public PluginModuleQuotaDto? Quota { get; set; }
    }

    /// <summary>
    /// 通用模块试用额度耗尽或禁用专用异常（不吊销本地登录态）
    /// </summary>
    public class PluginModuleQuotaExceededException : Exception
    {
        // 触发超限的功能模块编码
        public string ModuleCode { get; }

        // 服务端返回的业务错误码
        public string ErrorCode { get; }

        // 最新额度状态快照（可能为空）
        public PluginModuleQuotaDto? Quota { get; }

        /// <summary>
        /// 初始化通用模块额度超限异常
        /// </summary>
        public PluginModuleQuotaExceededException(
            string moduleCode,
            string message,
            string errorCode = "",
            PluginModuleQuotaDto? quota = null)
            : base(message)
        {
            // 保存模块编码、错误码与最新额度快照供引导窗展示
            ModuleCode = moduleCode ?? string.Empty;
            ErrorCode = errorCode ?? string.Empty;
            Quota = quota;
        }
    }
}
