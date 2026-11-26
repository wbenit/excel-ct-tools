using System;
using System.Management;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32;

namespace ExcelAddInDemo.Auth
{
    /// <summary>
    /// 硬件设备指纹（HWID）采集器
    /// 组合主板、CPU、物理硬盘与系统 MachineGuid 计算唯一 SHA-256 摘要
    /// </summary>
    internal static class HardwareFingerprint
    {
        // 缓存当前进程生命周期内的硬件指纹，避免重复 WMI 查询开销
        private static string _cachedHwid = string.Empty;

        /// <summary>
        /// 获取当前电脑的稳定硬件指纹（64 位十六进制 SHA-256 字符串）
        /// </summary>
        public static string GetDeviceHwid()
        {
            // 若已计算过直接返回缓存
            if (!string.IsNullOrEmpty(_cachedHwid)) return _cachedHwid;

            // 依次采集主板、CPU、物理硬盘与系统唯一标识
            string boardSerial = QueryWmiProperty("Win32_BaseBoard", "SerialNumber");
            string cpuId = QueryWmiProperty("Win32_Processor", "ProcessorId");
            string diskSerial = QueryWmiProperty("Win32_DiskDrive", "SerialNumber");
            string machineGuid = ReadRegistryMachineGuid();

            // 拼接原始指纹特征串
            string rawFingerprint = $"MB={boardSerial}|CPU={cpuId}|DISK={diskSerial}|GUID={machineGuid}";
            using (var sha = SHA256.Create())
            {
                // 计算 SHA-256 哈希摘要并转为大写十六进制
                byte[] hashBytes = sha.ComputeHash(Encoding.UTF8.GetBytes(rawFingerprint));
                var sb = new StringBuilder(hashBytes.Length * 2);
                foreach (byte b in hashBytes)
                {
                    sb.Append(b.ToString("X2"));
                }
                _cachedHwid = sb.ToString();
            }

            // 返回最终设备指纹
            return _cachedHwid;
        }

        /// <summary>
        /// 获取脱敏展示用的设备指纹（前 6 位 + **** + 后 4 位）
        /// </summary>
        public static string GetMaskedHwid()
        {
            string hwid = GetDeviceHwid();
            if (string.IsNullOrEmpty(hwid) || hwid.Length <= 10) return hwid;
            return $"{hwid.Substring(0, 6)}****{hwid.Substring(hwid.Length - 4)}";
        }

        /// <summary>
        /// 获取当前计算机主机名
        /// </summary>
        public static string GetDeviceName()
        {
            // 返回机器名（如 DESKTOP-XXXX）
            return Environment.MachineName ?? "UNKNOWN-PC";
        }

        /// <summary>
        /// 安全查询 WMI 硬件属性
        /// </summary>
        private static string QueryWmiProperty(string wmiClass, string propName)
        {
            try
            {
                // 执行 WMI 属性检索
                using (var searcher = new ManagementObjectSearcher($"SELECT {propName} FROM {wmiClass}"))
                {
                    foreach (ManagementObject obj in searcher.Get())
                    {
                        string? val = obj[propName]?.ToString()?.Trim();
                        if (!string.IsNullOrWhiteSpace(val))
                        {
                            // 返回首个非空硬件序列号
                            return val;
                        }
                    }
                }
            }
            catch
            {
                // WMI 异常时返回占位标记而不崩溃
            }
            return "NA";
        }

        /// <summary>
        /// 读取 Windows 注册表 Cryptography MachineGuid
        /// </summary>
        private static string ReadRegistryMachineGuid()
        {
            try
            {
                // 从 64 位注册表视图读取系统安装唯一 GUID
                using (var key = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
                using (var subKey = key.OpenSubKey(@"SOFTWARE\Microsoft\Cryptography"))
                {
                    return subKey?.GetValue("MachineGuid")?.ToString()?.Trim() ?? "NA";
                }
            }
            catch
            {
                // 读取异常时返回占位值
                return "NA";
            }
        }
    }
}
