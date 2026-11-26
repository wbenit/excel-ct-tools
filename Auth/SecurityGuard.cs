using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace ExcelAddInDemo.Auth
{
    /// <summary>
    /// 鑫壬报价防破解安全守卫
    /// 集成：反调试检测、ECDSA P-256 离线租约验签、DPAPI 本地加密存储与防时间回拨校验
    /// </summary>
    internal static class SecurityGuard
    {
        // 引入 Windows 原生反调试检测 API
        [DllImport("kernel32.dll", SetLastError = true, ExactSpelling = true)]
        private static extern bool IsDebuggerPresent();

        // 引入远程调试器检测 API
        [DllImport("kernel32.dll", SetLastError = true, ExactSpelling = true)]
        private static extern bool CheckRemoteDebuggerPresent(IntPtr hProcess, ref bool isDebuggerPresent);

        // DPAPI 附加熵值（防跨程序直接解密本地缓存文件）--硬编码: DPAPI附加熵--
        private static readonly byte[] DpapiEntropy = Encoding.UTF8.GetBytes("XingRenQuote_AuthGuard_Entropy_v1");

        // JSON 不区分大小写反序列化选项
        private static readonly JsonSerializerOptions JsonOpts = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true
        };

        /// <summary>
        /// 检测当前进程是否正被调试器附加（Release 防逆向动态调试）
        /// </summary>
        public static bool IsUnderDebugger()
        {
            try
            {
#if DEBUG
                // Debug 开发模式放行调试器，Release 生产模式严格拦截
                return false;
#else
                // 检测托管调试器与原生调试器
                if (Debugger.IsAttached || IsDebuggerPresent()) return true;
                bool remotePresent = false;
                CheckRemoteDebuggerPresent(Process.GetCurrentProcess().Handle, ref remotePresent);
                return remotePresent;
#endif
            }
            catch
            {
                // 异常时保守放行避免误伤正常环境
                return false;
            }
        }

        /// <summary>
        /// 使用服务端 ECDSA P-256 公钥验证离线租约签名并解析载荷
        /// </summary>
        public static bool TryVerifyOfflineLease(
            string publicKeyPem,
            string payloadBase64,
            string signatureBase64,
            string expectedHwid,
            string expectedPluginCode,
            long lastVerifiedUtcTicks,
            out OfflineLeasePayload? payload,
            out string failReason)
        {
            payload = null;
            failReason = string.Empty;

            // 校验必要凭据参数非空
            if (string.IsNullOrWhiteSpace(publicKeyPem) ||
                string.IsNullOrWhiteSpace(payloadBase64) ||
                string.IsNullOrWhiteSpace(signatureBase64))
            {
                failReason = "本地授权凭证不完整，请联网登录";
                return false;
            }

            try
            {
                // 解码载荷与签名二进制数据
                byte[] payloadBytes = Convert.FromBase64String(payloadBase64);
                byte[] sigBytes = Convert.FromBase64String(signatureBase64);

                // 从 SPKI PEM 公钥解析出 ECDSA P-256 公钥并验证签名
                using (var ecdsa = CreateEcdsaFromSpkiPem(publicKeyPem))
                {
                    bool sigValid = ecdsa.VerifyData(payloadBytes, sigBytes, HashAlgorithmName.SHA256);
                    if (!sigValid)
                    {
                        failReason = "授权签名校验失败，凭证可能已被篡改";
                        return false;
                    }
                }

                // 反序列化租约载荷
                string json = Encoding.UTF8.GetString(payloadBytes);
                payload = JsonSerializer.Deserialize<OfflineLeasePayload>(json, JsonOpts);
                if (payload == null)
                {
                    failReason = "授权载荷解析失败";
                    return false;
                }

                // 校验插件编码与设备硬件指纹绑定
                if (!string.Equals(payload.PluginCode, expectedPluginCode, StringComparison.OrdinalIgnoreCase))
                {
                    failReason = "授权插件编码不匹配";
                    return false;
                }
                if (!string.Equals(payload.DeviceHwid, expectedHwid, StringComparison.OrdinalIgnoreCase))
                {
                    failReason = "当前设备硬件指纹与授权绑定不一致";
                    return false;
                }

                // 防系统时间回拨检测（系统当前 UTC 时间不得早于上次已验证的单调锚点，允许 5 分钟误差）
                DateTime nowUtc = DateTime.UtcNow;
                if (lastVerifiedUtcTicks > 0 && nowUtc.Ticks < lastVerifiedUtcTicks - TimeSpan.FromMinutes(5).Ticks)
                {
                    failReason = "检测到系统时间异常回拨，请联网校准授权";
                    return false;
                }

                // 校验会员总到期时间与离线宽限租约时间
                if (nowUtc >= payload.ExpireAtUtc)
                {
                    failReason = "插件授权已到期，请续费后重新登录";
                    return false;
                }
                if (nowUtc >= payload.LeaseExpireAtUtc)
                {
                    failReason = "离线使用宽限期已过，请联网验证授权";
                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                failReason = $"授权验签异常：{ex.Message}";
                return false;
            }
        }

        /// <summary>
        /// 在 .NET Framework 4.8 下从 SPKI PEM 字符串构造 ECDsa P-256 公钥实例
        /// </summary>
        private static ECDsa CreateEcdsaFromSpkiPem(string spkiPem)
        {
            // 剥离 PEM 头尾与换行空白，提取 DER Base64 字符串
            string cleanBase64 = spkiPem
                .Replace("-----BEGIN PUBLIC KEY-----", string.Empty)
                .Replace("-----END PUBLIC KEY-----", string.Empty)
                .Replace("\r", string.Empty)
                .Replace("\n", string.Empty)
                .Trim();

            byte[] spkiBytes = Convert.FromBase64String(cleanBase64);
            // 标准 NIST P-256 SPKI DER 固定包含末尾 65 字节未压缩点
            if (spkiBytes.Length < 65)
            {
                throw new InvalidDataException("无效的 ECDSA P-256 公钥格式");
            }

            // 定位末尾 65 字节未压缩点（0x04 + X[32] + Y[32]）
            int offset = spkiBytes.Length - 65;
            if (spkiBytes[offset] != 0x04)
            {
                throw new InvalidDataException("不支持的非标准 ECDSA 公钥点格式");
            }

            // 拷贝 X 与 Y 坐标分量
            byte[] x = new byte[32];
            byte[] y = new byte[32];
            Buffer.BlockCopy(spkiBytes, offset + 1, x, 0, 32);
            Buffer.BlockCopy(spkiBytes, offset + 33, y, 0, 32);

            // 构造 CngKey ECC_PUBLIC_BLOB（BCRYPT_ECCPUBLIC_BLOB: Magic="ECK1" + cbKey=32 + X + Y）
            byte[] cngBlob = new byte[8 + 64];
            cngBlob[0] = 0x45; cngBlob[1] = 0x43; cngBlob[2] = 0x4B; cngBlob[3] = 0x31;
            cngBlob[4] = 32; cngBlob[5] = 0; cngBlob[6] = 0; cngBlob[7] = 0;
            Buffer.BlockCopy(x, 0, cngBlob, 8, 32);
            Buffer.BlockCopy(y, 0, cngBlob, 40, 32);

            // 导入公钥 Blob 并生成 ECDsaCng 实例
            CngKey key = CngKey.Import(cngBlob, CngKeyBlobFormat.EccPublicBlob);
            return new ECDsaCng(key);
        }

        /// <summary>
        /// 使用 Windows DPAPI 将认证会话缓存加密保存至本地磁盘
        /// </summary>
        public static void SaveEncryptedSessionCache(string filePath, LocalAuthSessionCache cache)
        {
            // 确保父级文件夹存在
            string? dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

            // 序列化后通过 CurrentUser DPAPI 加密落盘
            string json = JsonSerializer.Serialize(cache, JsonOpts);
            byte[] plainBytes = Encoding.UTF8.GetBytes(json);
            byte[] protectedBytes = ProtectedData.Protect(plainBytes, DpapiEntropy, DataProtectionScope.CurrentUser);
            File.WriteAllBytes(filePath, protectedBytes);
        }

        /// <summary>
        /// 从本地磁盘读取并解密 DPAPI 认证会话缓存
        /// </summary>
        public static LocalAuthSessionCache? LoadEncryptedSessionCache(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath)) return null;
            try
            {
                // 读取密文并调用 DPAPI 解密还原模型
                byte[] protectedBytes = File.ReadAllBytes(filePath);
                byte[] plainBytes = ProtectedData.Unprotect(protectedBytes, DpapiEntropy, DataProtectionScope.CurrentUser);
                string json = Encoding.UTF8.GetString(plainBytes);
                return JsonSerializer.Deserialize<LocalAuthSessionCache>(json, JsonOpts);
            }
            catch
            {
                // 解密失败或文件损坏时返回空，强制重新登录
                return null;
            }
        }
    }
}
