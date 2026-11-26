using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.Json.Serialization;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo.Services
{
    /// <summary>
    /// DWG 文件基本信息实体模型
    /// 遵循规范：每 3 行代码至少包含 1 行中文注释，配置与硬编码显式标明
    /// </summary>
    public class DwgFileInfo
    {
        // DWG 文件名 (包含 .dwg 后缀)
        [JsonPropertyName("fileName")]
        public string FileName { get; set; } = string.Empty;

        // 不含扩展名的纯图纸名称 (如 "BDY" 或 "风机2DY")
        [JsonPropertyName("nameWithoutExt")]
        public string NameWithoutExt { get; set; } = string.Empty;

        // 物理全路径
        [JsonPropertyName("fullPath")]
        public string FullPath { get; set; } = string.Empty;

        // 文件大小 (字节数)
        [JsonPropertyName("fileSize")]
        public long FileSize { get; set; } = 0;

        // 格式化后的友好文件大小 (如 "1.25 MB")
        [JsonPropertyName("fileSizeFormatted")]
        public string FileSizeFormatted { get; set; } = string.Empty;

        // 最后修改时间字符串
        [JsonPropertyName("lastModified")]
        public string LastModified { get; set; } = string.Empty;

        // 图纸外形宽度 W (mm)
        [JsonPropertyName("width")]
        public double Width { get; set; } = 0.0;

        // 图纸外形高度 H (mm)
        [JsonPropertyName("height")]
        public double Height { get; set; } = 0.0;

        // 图纸安装进深/厚度 Depth (mm)
        [JsonPropertyName("depth")]
        public double Depth { get; set; } = 0.0;

        // 标记是否已在数据库中录入三维物理尺寸
        [JsonPropertyName("hasDimension")]
        public bool HasDimension { get; set; } = false;

        // 标记进深是否来自图纸文字正则提取
        [JsonPropertyName("hasTextDepth")]
        public bool HasTextDepth { get; set; } = false;
    }

    /// <summary>
    /// DWG 缩略图预览结果响应实体
    /// </summary>
    public class DwgPreviewResult
    {
        // 是否提取成功
        [JsonPropertyName("success")]
        public bool Success { get; set; } = false;

        // Base64 图片 Data URL 字符串 (如 "data:image/png;base64,...")
        [JsonPropertyName("base64Image")]
        public string Base64Image { get; set; } = string.Empty;

        // 异常或错误提示消息
        [JsonPropertyName("errorMessage")]
        public string ErrorMessage { get; set; } = string.Empty;

        // 预览的图纸名称
        [JsonPropertyName("fileName")]
        public string FileName { get; set; } = string.Empty;

        // 物理路径
        [JsonPropertyName("fullPath")]
        public string FullPath { get; set; } = string.Empty;

        // 格式化文件大小
        [JsonPropertyName("fileSizeFormatted")]
        public string FileSizeFormatted { get; set; } = string.Empty;

        // 最后修改时间
        [JsonPropertyName("lastModifiedFormatted")]
        public string LastModifiedFormatted { get; set; } = string.Empty;

        // 是否为系统内置的占位图 (当图纸内未包含内嵌缩略图时为 true)
        [JsonPropertyName("isPlaceholder")]
        public bool IsPlaceholder { get; set; } = false;
    }

    /// <summary>
    /// 子文件夹描述实体模型 (支持下钻展开)
    /// </summary>
    public class DwgDirectoryItem
    {
        // 文件夹名称
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        // 文件夹完整物理路径
        [JsonPropertyName("fullPath")]
        public string FullPath { get; set; } = string.Empty;

        // 是否包含子项 (子文件夹或图纸)
        [JsonPropertyName("hasChildren")]
        public bool HasChildren { get; set; } = false;
    }

    /// <summary>
    /// 目录层级扫描综合结果模型
    /// </summary>
    public class DirectoryHierarchyResult
    {
        // 当前扫描目录的物理路径
        [JsonPropertyName("currentPath")]
        public string CurrentPath { get; set; } = string.Empty;

        // 父级目录物理路径 (便于前端一键返回上层)
        [JsonPropertyName("parentPath")]
        public string? ParentPath { get; set; } = null;

        // 当前目录下的子文件夹列表
        [JsonPropertyName("subDirectories")]
        public List<DwgDirectoryItem> SubDirectories { get; set; } = new List<DwgDirectoryItem>();

        // 当前目录下的 DWG 图纸文件列表
        [JsonPropertyName("dwgFiles")]
        public List<DwgFileInfo> DwgFiles { get; set; } = new List<DwgFileInfo>();
    }

    /// <summary>
    /// DWG 图纸扫描、缩略图提取与外部 CAD 调起专属服务类
    /// 核心特色：采用 Windows Shell 原生高清缩略图 + DWG 二进制 Header 提取双通道架构
    /// </summary>
    public static class DwgPreviewService
    {
        // ----------------- Windows Shell 原生 COM 互操作定义 -----------------
        // 导入 Windows 原生 SHCreateItemFromParsingName 接口函数
        [DllImport("shell32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern int SHCreateItemFromParsingName(
            [MarshalAs(UnmanagedType.LPWStr)] string pszPath,
            IntPtr pbc,
            ref Guid riid,
            [MarshalAs(UnmanagedType.Interface)] out IShellItemImageFactory ppv);

        // 定义 Windows 经典尺寸结构体
        [StructLayout(LayoutKind.Sequential)]
        private struct NativeSize
        {
            public int Width;
            public int Height;
            public NativeSize(int width, int height)
            {
                Width = width;
                Height = height;
            }
        }

        // IShellItemImageFactory 获取图像标志位枚举
        [Flags]
        private enum SIIGBF
        {
            SIIGBF_RESIZETOFIT = 0x00,
            SIIGBF_BIGGERSIZEOK = 0x01,
            SIIGBF_MEMORYONLY = 0x02,
            SIIGBF_ICONONLY = 0x04,
            SIIGBF_THUMBNAILONLY = 0x08,
            SIIGBF_INCACHEONLY = 0x10
        }

        // IShellItemImageFactory 接口 COM 契约声明 (GUID: bcc18b79-ba16-442f-80c4-8a59c30c463b)
        [ComImport]
        [Guid("bcc18b79-ba16-442f-80c4-8a59c30c463b")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IShellItemImageFactory
        {
            [PreserveSig]
            int GetImage(
                [In, MarshalAs(UnmanagedType.Struct)] NativeSize size,
                [In] SIIGBF flags,
                [Out] out IntPtr phbm);
        }

        // 导入 GDI 释放 HBITMAP 句柄原生函数
        [DllImport("gdi32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DeleteObject(IntPtr hObject);

        /// <summary>
        /// 扫描指定本地目录下的所有 DWG 图纸文件
        /// </summary>
        /// <param name="directoryPath">本地文件夹绝对路径</param>
        /// <returns>DWG 文件信息列表</returns>
        public static List<DwgFileInfo> ScanDwgFiles(string directoryPath)
        {
            var resultList = new List<DwgFileInfo>();
            // 路径有效性与存在性校验
            if (string.IsNullOrWhiteSpace(directoryPath) || !Directory.Exists(directoryPath))
            {
                return resultList;
            }

            try
            {
                // 获取当前目录及一级子目录下的所有 .dwg 文件 (仅扫描顶级目录以确保响应极速)
                var filePaths = Directory.GetFiles(directoryPath, "*.dwg", SearchOption.TopDirectoryOnly);
                // 遍历每一个 DWG 文件实体
                foreach (var path in filePaths)
                {
                    try
                    {
                        var fileInfo = new FileInfo(path);
                        // 忽略隐藏或系统临时文件 (如以 ~$ 开头的临时锁文件)
                        if (fileInfo.Name.StartsWith("~$") || (fileInfo.Attributes & FileAttributes.Hidden) != 0)
                        {
                            continue;
                        }

                        // 组装 DWG 文件描述实体
                        var item = new DwgFileInfo
                        {
                            FileName = fileInfo.Name,
                            NameWithoutExt = Path.GetFileNameWithoutExtension(fileInfo.Name),
                            FullPath = fileInfo.FullName,
                            FileSize = fileInfo.Length,
                            FileSizeFormatted = FormatFileSize(fileInfo.Length),
                            LastModified = fileInfo.LastWriteTime.ToString("yyyy-MM-dd HH:mm")
                        };
                        resultList.Add(item);
                    }
                    catch (Exception ex)
                    {
                        // 记录单项读取异常但不中断整个扫描循环
                        LogHelper.WriteLog($"[DwgPreviewService] 读取文件信息异常 {path}: {ex.Message}");
                    }
                }

                // 按照文件名称自然拼音升序排列
                resultList.Sort((a, b) => string.Compare(a.FileName, b.FileName, StringComparison.OrdinalIgnoreCase));

                // 批量向 SQLite 检索当前图纸的三维外形与进深尺寸并回填实体
                if (resultList.Count > 0)
                {
                    try
                    {
                        // 提取当前物理文件夹名称以组装相对路径
                        string currentDirName = Path.GetFileName(directoryPath.TrimEnd('\\', '/'));
                        // 收集待查询的组合相对路径与纯文件名键列表
                        var queryKeys = new List<string>();
                        foreach (var dwg in resultList)
                        {
                            // 加入纯图纸文件名
                            queryKeys.Add(dwg.FileName);
                            if (!string.IsNullOrWhiteSpace(currentDirName))
                            {
                                // 加入 目录名/图纸名 相对组合键
                                queryKeys.Add($"{currentDirName}/{dwg.FileName}");
                            }
                        }

                        // 从本地 SQLite 批量检索尺寸字典
                        var dimDict = PersonalComponentDbService.BatchGetDwgDimensions(queryKeys);
                        if (dimDict != null && dimDict.Count > 0)
                        {
                            // 遍历扫描到的每个图纸实体回填尺寸
                            foreach (var dwg in resultList)
                            {
                                // 规范化 Key 进行匹配
                                string keyCombined = PersonalComponentDbService.NormalizeDwgKey($"{currentDirName}/{dwg.FileName}");
                                string keyPure = PersonalComponentDbService.NormalizeDwgKey(dwg.FileName);

                                // 优先匹配目录组合键，次选纯文件名键
                                DwgDimensionItem? matchedDim = null;
                                if (dimDict.TryGetValue(keyCombined, out var d1)) matchedDim = d1;
                                else if (dimDict.TryGetValue(keyPure, out var d2)) matchedDim = d2;

                                if (matchedDim != null)
                                {
                                    // 回填宽、高、深度与标志
                                    dwg.Width = matchedDim.Width;
                                    dwg.Height = matchedDim.Height;
                                    dwg.Depth = matchedDim.Depth;
                                    dwg.HasDimension = true;
                                    dwg.HasTextDepth = matchedDim.HasTextDepth;
                                }
                            }
                        }
                    }
                    catch (Exception exDim)
                    {
                        // 记录尺寸回填异常但不影响文件扫描主流程
                        LogHelper.WriteLog($"[DwgPreviewService] 匹配 DWG 尺寸异常: {exDim.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录目录扫描整体异常
                LogHelper.WriteLog($"[DwgPreviewService] ScanDwgFiles 异常: {ex.Message}");
            }

            return resultList;
        }

        /// <summary>
        /// 扫描指定目录下的子文件夹与 DWG 图纸文件，支持层级下钻与面包屑溯源
        /// </summary>
        /// <param name="dirPath">目标物理路径</param>
        /// <returns>包含子文件夹与图纸文件的综合数据模型</returns>
        public static DirectoryHierarchyResult ScanDirectoryHierarchy(string dirPath)
        {
            // 初始化返回实体并记录当前扫描路径
            var result = new DirectoryHierarchyResult { CurrentPath = dirPath };
            if (string.IsNullOrWhiteSpace(dirPath) || !Directory.Exists(dirPath))
            {
                // 路径无效直接返回空结构
                return result;
            }

            try
            {
                // 获取父级目录路径以支持返回上一级
                var parentDir = Directory.GetParent(dirPath);
                result.ParentPath = parentDir?.FullName;

                // 枚举当前目录下的所有直接子文件夹
                var subDirs = Directory.GetDirectories(dirPath);
                // 按文件夹名称字母顺序排序
                Array.Sort(subDirs, StringComparer.OrdinalIgnoreCase);

                foreach (var sub in subDirs)
                {
                    try
                    {
                        // 实例化当前子目录信息对象
                        var di = new DirectoryInfo(sub);
                        // 过滤操作系统隐藏文件夹
                        if ((di.Attributes & FileAttributes.Hidden) != 0) continue;

                        // 浅层收集子目录描述项 (依据用户规范：不再往下深入探测内容，消灭多余磁盘IO)
                        result.SubDirectories.Add(new DwgDirectoryItem
                        {
                            // 记录子目录名称
                            Name = di.Name,
                            // 记录子目录物理绝对路径
                            FullPath = di.FullName,
                            // 浅层模式默认标记无需深入探测
                            HasChildren = true
                        });
                    }
                    catch (Exception exSub)
                    {
                        // 记录单个子目录读取异常
                        LogHelper.WriteLog($"[DwgPreviewService] 枚举子目录异常 {sub}: {exSub.Message}");
                    }
                }

                // 浅层读取当前目录下的 DWG 图纸文件 (不递归)
                result.DwgFiles = ScanDwgFiles(dirPath);
            }
            catch (Exception ex)
            {
                // 记录层级枚举整体异常
                LogHelper.WriteLog($"[DwgPreviewService] ScanDirectoryHierarchy 异常: {ex.Message}");
            }

            return result;
        }

        /// <summary>
        /// 全局递归定位指定回路图号或文件名的具体物理路径及其所在父文件夹
        /// 用于前端点击已绑定元件组时跨目录穿透反显图纸
        /// </summary>
        /// <param name="rootDir">搜索根目录 (通常为回路图纸根目录)</param>
        /// <param name="codeOrName">图号或文件名 (如 接触器变频器 或 接触器变频器.dwg)</param>
        /// <returns>(success, parentDir, fileInfo, message)</returns>
        public static (bool success, string parentDir, DwgFileInfo? fileInfo, string message) LocateDwgInDirectory(string rootDir, string codeOrName)
        {
            // 校验根目录有效性与搜索关键词非空
            if (string.IsNullOrWhiteSpace(rootDir) || !Directory.Exists(rootDir) || string.IsNullOrWhiteSpace(codeOrName))
            {
                return (false, string.Empty, null, "搜索根目录不存在或目标图号为空");
            }

            try
            {
                // 清理目标图号两端空白
                string targetClean = codeOrName.Trim();
                // 提取不带扩展名的纯图号
                string targetNoExt = Path.GetFileNameWithoutExtension(targetClean);

                // 全局枚举搜索所有 .dwg 文件 (支持所有层级递归遍历)
                var allDwgFiles = Directory.EnumerateFiles(rootDir, "*.dwg", SearchOption.AllDirectories);
                foreach (var file in allDwgFiles)
                {
                    // 提取当前物理文件的文件名
                    string fName = Path.GetFileName(file);
                    // 提取当前物理文件不带扩展名名称
                    string fNoExt = Path.GetFileNameWithoutExtension(file);

                    // 忽略隐藏或临时锁定的 dwg 文件
                    if (fName.StartsWith("~$")) continue;

                    // 匹配文件名或不带扩展名的名称 (忽略大小写)
                    if (string.Equals(fNoExt, targetNoExt, StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(fName, targetClean, StringComparison.OrdinalIgnoreCase))
                    {
                        // 组装文件描述实体
                        var fi = new FileInfo(file);
                        var item = new DwgFileInfo
                        {
                            FileName = fi.Name,
                            NameWithoutExt = fNoExt,
                            FullPath = fi.FullName,
                            FileSize = fi.Length,
                            FileSizeFormatted = FormatFileSize(fi.Length),
                            LastModified = fi.LastWriteTime.ToString("yyyy-MM-dd HH:mm")
                        };
                        // 获取父目录绝对路径
                        string parentPath = fi.DirectoryName ?? rootDir;
                        // 成功返回定位结果与实体
                        return (true, parentPath, item, "定位成功");
                    }
                }

                // 未匹配到图纸实体
                return (false, string.Empty, null, $"在图纸库目录中未检索到图纸: {codeOrName}");
            }
            catch (Exception ex)
            {
                // 记录检索异常日志
                LogHelper.WriteLog($"[DwgPreviewService] LocateDwgInDirectory 异常: {ex.Message}");
                return (false, string.Empty, null, $"检索异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 读取目标 DWG 文件的原始二进制数据并转换为 Base64 字符串
        /// 供前端 WebGL 矢量渲染器直接实例化 File/Blob 展开渲染
        /// </summary>
        /// <param name="filePath">DWG 文件物理全路径</param>
        /// <returns>(success: 是否成功, base64: 数据内容, error: 错误提示)</returns>
        public static (bool success, string base64, string error) ReadDwgBinaryBase64(string filePath)
        {
            // 校验文件路径有效性
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                return (false, string.Empty, "图纸物理文件不存在或路径无效");
            }

            try
            {
                // 读取二进制字节数组 (大文件安全读取)
                byte[] bytes = File.ReadAllBytes(filePath);
                // 转换为 Base64 数据串
                string base64 = Convert.ToBase64String(bytes);
                return (true, base64, string.Empty);
            }
            catch (Exception ex)
            {
                // 记录读取异常
                LogHelper.WriteLog($"[DwgPreviewService] ReadDwgBinaryBase64 异常 {filePath}: {ex.Message}");
                return (false, string.Empty, ex.Message);
            }
        }

        // ----------------- DWG 缩略图本地持久化磁盘缓存机制 -----------------
        // 缩略图本地缓存专属子文件夹名称
        private const string ThumbCacheFolderName = "dwg_thumbs"; // --硬编码: 缩略图缓存子目录名--

        /// <summary>
        /// 获取或初始化 DWG 缩略图本地持久化存储目录 (存储于 LocalApplicationData 下，避免污染共享配置与网盘同步)
        /// </summary>
        public static string GetThumbCacheDirectory()
        {
            // 1. 获取系统本地 LocalApplicationData 目录，杜绝将大量图纸缓存写入网盘同步盘
            string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            // 2. 拼接专用的 dwg_thumbs 本地缓存子目录 --硬编码: 应用缓存目录--
            string cacheDir = Path.Combine(localAppData, "XingRen", "XingRenQuote", ThumbCacheFolderName);
            // 3. 保证物理文件夹存在
            if (!Directory.Exists(cacheDir))
            {
                // 创建缓存子目录
                Directory.CreateDirectory(cacheDir);
            }
            // 4. 返回本地安全缓存路径
            return cacheDir;
        }

        /// <summary>
        /// 计算指定文件绝对物理路径的唯一定位散列值 (16位十六进制MD5)
        /// </summary>
        private static string GetPathHash(string filePath)
        {
            try
            {
                // 将绝对路径规范化并统一转换为小写，排除盘符大小写差异
                string normalizedPath = Path.GetFullPath(filePath).ToLowerInvariant();
                // 使用 MD5 散列算法生成路径摘要
                using (var md5 = System.Security.Cryptography.MD5.Create())
                {
                    byte[] inputBytes = System.Text.Encoding.UTF8.GetBytes(normalizedPath);
                    byte[] hashBytes = md5.ComputeHash(inputBytes);
                    // 取前 8 字节 (16 个十六进制字符) 作为短哈希标识
                    return BitConverter.ToString(hashBytes, 0, 8).Replace("-", "").ToLowerInvariant();
                }
            }
            catch
            {
                // 异常兜底，采用安全的哈希代码转换
                return Math.Abs(filePath.GetHashCode()).ToString("X8").ToLowerInvariant();
            }
        }

        /// <summary>
        /// 构造当前文件理论上唯一的有效缓存文件绝对路径
        /// </summary>
        private static string GetValidCacheFilePath(string filePath, FileInfo fi)
        {
            string cacheDir = GetThumbCacheDirectory();
            string pathHash = GetPathHash(filePath);
            // 结合路径哈希、最后修改时间Ticks与文件字节大小作为指纹
            string fileName = $"{pathHash}_{fi.LastWriteTimeUtc.Ticks}_{fi.Length}.thumb";
            return Path.Combine(cacheDir, fileName);
        }

        /// <summary>
        /// 尝试从本地磁盘读取与当前 DWG 完全匹配且未过期的有效缩略图缓存
        /// </summary>
        private static bool TryGetValidDiskCache(string filePath, FileInfo fi, out string base64Data)
        {
            base64Data = string.Empty;
            try
            {
                string targetCacheFile = GetValidCacheFilePath(filePath, fi);
                // 检查对应版本的缓存文件是否存在
                if (File.Exists(targetCacheFile))
                {
                    // 极速读取 Base64 文本并校验完整性
                    string content = File.ReadAllText(targetCacheFile);
                    if (!string.IsNullOrWhiteSpace(content) && content.StartsWith("data:image/"))
                    {
                        base64Data = content;
                        return true;
                    }
                }
            }
            catch (Exception ex)
            {
                // 忽略缓存读取异常，平滑降级走实时计算
                LogHelper.WriteLog($"[DwgPreviewService] 读取缩略图缓存异常: {ex.Message}");
            }
            return false;
        }

        /// <summary>
        /// 原图被修改或缓存过期时：主动搜索并物理彻底删除该 DWG 文件的所有历史旧缓存
        /// </summary>
        public static void InvalidateAndCleanOldCache(string filePath)
        {
            try
            {
                string cacheDir = GetThumbCacheDirectory();
                string pathHash = GetPathHash(filePath);
                // 匹配该路径哈希的所有历史缓存文件
                string searchPattern = $"{pathHash}_*.thumb";
                var oldCacheFiles = Directory.GetFiles(cacheDir, searchPattern);
                // 遍历并物理删除所有陈旧缓存文件
                foreach (var oldFile in oldCacheFiles)
                {
                    try
                    {
                        File.Delete(oldFile);
                    }
                    catch
                    {
                        // 忽略正在被读取等单文件删除异常
                    }
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[DwgPreviewService] 清理旧缓存异常 {filePath}: {ex.Message}");
            }
        }

        /// <summary>
        /// 将最新生成的缩略图 Base64 安全写入本地持久化缓存文件
        /// </summary>
        private static void SaveDiskCache(string filePath, FileInfo fi, string base64Image)
        {
            // 数据有效性校验
            if (string.IsNullOrWhiteSpace(base64Image) || !base64Image.StartsWith("data:image/"))
            {
                return;
            }

            try
            {
                string targetCacheFile = GetValidCacheFilePath(filePath, fi);
                // 安全写入文本
                File.WriteAllText(targetCacheFile, base64Image);
            }
            catch (Exception ex)
            {
                // 记录写入异常但不阻断主业务流程
                LogHelper.WriteLog($"[DwgPreviewService] 写入缩略图缓存异常 {filePath}: {ex.Message}");
            }
        }

        /// <summary>
        /// 一键清空全量 DWG 缩略图本地磁盘缓存
        /// </summary>
        public static bool ClearAllThumbCache()
        {
            try
            {
                string cacheDir = GetThumbCacheDirectory();
                if (Directory.Exists(cacheDir))
                {
                    var files = Directory.GetFiles(cacheDir, "*.thumb");
                    foreach (var file in files)
                    {
                        try { File.Delete(file); } catch { }
                    }
                }
                return true;
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[DwgPreviewService] 清空全量缩略图缓存异常: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 获取指定 DWG 文件的缩略图与详情预览 (带本地持久化磁盘缓存与自动失效重构机制)
        /// </summary>
        /// <param name="filePath">DWG 物理文件绝对路径</param>
        /// <param name="forceRefresh">是否强制绕过缓存重新生成</param>
        /// <returns>预览结果实体</returns>
        public static DwgPreviewResult GetDwgPreview(string filePath, bool forceRefresh = false)
        {
            var result = new DwgPreviewResult
            {
                FullPath = filePath,
                FileName = Path.GetFileName(filePath)
            };

            // 检查文件物理存在性
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                result.ErrorMessage = "指定的 DWG 文件不存在或已被移动！";
                return result;
            }

            try
            {
                var fi = new FileInfo(filePath);
                result.FileSizeFormatted = FormatFileSize(fi.Length);
                result.LastModifiedFormatted = fi.LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss");

                // 【核心优化】：非强制刷新时，优先检测本地磁盘持久化缓存
                if (!forceRefresh && TryGetValidDiskCache(filePath, fi, out string cachedBase64))
                {
                    result.Base64Image = cachedBase64;
                    result.Success = true;
                    result.IsPlaceholder = false;
                    return result;
                }

                // 【修改感知机制】：若未命中有效缓存 (原图被 AutoCAD 保存修改)，首先彻底删除所有旧缓存文件
                InvalidateAndCleanOldCache(filePath);

                // 通道 1：尝试通过 Windows 原生 Shell 提取系统缓存的高清 CAD 缩略图
                Bitmap? shellBitmap = TryExtractShellThumbnail(filePath, 640, 480);
                if (shellBitmap != null)
                {
                    // 释放原始句柄前进行智能 Auto-Zoom 裁剪放大
                    using (shellBitmap)
                    // 自动识别图形实体外包围框，像 AutoCAD ZOOM Extents 一样居中最大化
                    using (var zoomedBmp = AutoZoomContent(shellBitmap))
                    {
                        // 转换放大后的高清位图为 Data URL
                        result.Base64Image = BitmapToBase64DataUrl(zoomedBmp);
                        // 标记提取成功状态
                        result.Success = true;
                        // 标明不是缺省占位图
                        result.IsPlaceholder = false;
                        // 将生成的高清位图写入本地磁盘缓存
                        SaveDiskCache(filePath, fi, result.Base64Image);
                        return result;
                    }
                }

                // 通道 2：若 Shell 提取失败，尝试直接从 DWG 头部二进制流解析内嵌 BMP
                Bitmap? headerBitmap = TryExtractDwgHeaderBitmap(filePath);
                if (headerBitmap != null)
                {
                    // 释放原始流前进行智能 Auto-Zoom 裁剪放大
                    using (headerBitmap)
                    // 自动聚焦核心图元并消除周围冗余白纸与空隙
                    using (var zoomedBmp = AutoZoomContent(headerBitmap))
                    {
                        // 转换为前端可直接呈现的 Base64 格式
                        result.Base64Image = BitmapToBase64DataUrl(zoomedBmp);
                        // 标记成功
                        result.Success = true;
                        // 标明真实图纸位图
                        result.IsPlaceholder = false;
                        // 将提取并重绘的高清位图写入本地磁盘缓存
                        SaveDiskCache(filePath, fi, result.Base64Image);
                        return result;
                    }
                }

                // 通道 3：兜底机制，生成专业的 CAD 占位图
                using (var placeholderBitmap = GenerateCadPlaceholderBitmap(result.FileName, result.FileSizeFormatted))
                {
                    result.Base64Image = BitmapToBase64DataUrl(placeholderBitmap);
                    result.Success = true;
                    result.IsPlaceholder = true;
                    result.ErrorMessage = "该 DWG 文件未内嵌缩略图，可直接点击【在 CAD 中打开】查看详细图纸。";
                    // 占位图同样写入缓存，避免重复触发无缩略图的错误探测
                    SaveDiskCache(filePath, fi, result.Base64Image);
                }
            }
            catch (Exception ex)
            {
                // 记录提取异常
                LogHelper.WriteLog($"[DwgPreviewService] GetDwgPreview 异常: {ex.Message}");
                result.ErrorMessage = $"提取图纸预览失败: {ex.Message}";
            }

            return result;
        }

        /// <summary>
        /// 通道 1：调用 Windows 原生 IShellItemImageFactory 接口提取高清缩略图
        /// </summary>
        private static Bitmap? TryExtractShellThumbnail(string filePath, int width, int height)
        {
            try
            {
                // IShellItemImageFactory 接口 GUID
                Guid shellItemImageFactoryGuid = new Guid("bcc18b79-ba16-442f-80c4-8a59c30c463b");
                // 调用 Windows API 创建 ShellItem
                int hr = SHCreateItemFromParsingName(filePath, IntPtr.Zero, ref shellItemImageFactoryGuid, out var factory);
                if (hr != 0 || factory == null)
                {
                    return null;
                }

                // 目标请求位图几何尺寸 (如 320x240) --硬编码-- 请求缩略图分辨率
                var nativeSize = new NativeSize(width, height);
                // 优先请求高清缩略图模式
                hr = factory.GetImage(nativeSize, SIIGBF.SIIGBF_BIGGERSIZEOK | SIIGBF.SIIGBF_THUMBNAILONLY, out IntPtr hBitmap);
                if (hr != 0 || hBitmap == IntPtr.Zero)
                {
                    // 若无严格缩略图，尝试允许缩放到适应尺寸
                    hr = factory.GetImage(nativeSize, SIIGBF.SIIGBF_RESIZETOFIT, out hBitmap);
                }

                if (hr == 0 && hBitmap != IntPtr.Zero)
                {
                    try
                    {
                        // 从 GDI HBITMAP 句柄创建托管 Bitmap 实例
                        using (var tempBmp = Image.FromHbitmap(hBitmap))
                        {
                            // 深度克隆脱离对原始 GDI 句柄的依赖
                            return new Bitmap(tempBmp);
                        }
                    }
                    finally
                    {
                        // 及时释放 GDI 非托管位图句柄以防内存泄露
                        DeleteObject(hBitmap);
                    }
                }
            }
            catch
            {
                // Shell 提取异常直接降级
            }

            return null;
        }

        /// <summary>
        /// 智能自动识别 DWG 缩略图中的图形实体外包围盒，执行类似 AutoCAD ZOOM Extents 的居中最大化裁剪
        /// </summary>
        /// <param name="srcBmp">原始输入的缩略图位图</param>
        /// <returns>自适应居中放大裁剪后的高质量位图</returns>
        private static Bitmap AutoZoomContent(Bitmap srcBmp)
        {
            // 基础空值或微型位图保护性校验
            if (srcBmp == null || srcBmp.Width < 20 || srcBmp.Height < 20)
            {
                // 异常或过小位图直接返回安全副本
                return srcBmp != null ? new Bitmap(srcBmp) : new Bitmap(100, 100);
            }

            try
            {
                // 缓存位图尺寸变量
                int width = srcBmp.Width;
                int height = srcBmp.Height;

                // 采样左上角像素作为基准暗背景颜色
                Color cTopLeft = srcBmp.GetPixel(Math.Min(5, width - 1), Math.Min(5, height - 1));

                // 初始化图形实体包围盒边界
                int minX = width;
                int minY = height;
                int maxX = 0;
                int maxY = 0;
                // 统计有效前景像素命中数量
                int hitCount = 0;

                // 步长为 2 采样扫描全图，毫秒级快速定位 CAD 图元
                for (int y = 0; y < height; y += 2)
                {
                    // 横向像素迭代扫描
                    for (int x = 0; x < width; x += 2)
                    {
                        // 提取当前坐标像素色彩
                        Color p = srcBmp.GetPixel(x, y);

                        // 计算当前像素与基准深色背景的色差距离
                        int diffDark = Math.Abs(p.R - cTopLeft.R) + Math.Abs(p.G - cTopLeft.G) + Math.Abs(p.B - cTopLeft.B);
                        // 计算当前像素与纯白色纸张背景的色差距离
                        int diffWhite = Math.Abs(p.R - 255) + Math.Abs(p.G - 255) + Math.Abs(p.B - 255);

                        // 既不是深色底衬也不是纯白纸张，判定为有效图形要素
                        if (diffDark > 35 && diffWhite > 35)
                        {
                            // 累加图元有效像素数
                            hitCount++;
                            // 动态收缩最小 X 边界
                            if (x < minX) minX = x;
                            // 动态扩张最大 X 边界
                            if (x > maxX) maxX = x;
                            // 动态收缩最小 Y 边界
                            if (y < minY) minY = y;
                            // 动态扩张最大 Y 边界
                            if (y > maxY) maxY = y;
                        }
                    }
                }

                // 存在足够图形特征时执行智能自动缩放居中裁切
                if (hitCount > 30 && maxX > minX && maxY > minY)
                {
                    // 计算实际图形宽度跨度
                    int contentW = maxX - minX;
                    // 计算实际图形高度跨度
                    int contentH = maxY - minY;

                    // 预留 8% 呼吸边距，杜绝尺寸标注与文字贴边
                    int padX = Math.Max(12, (int)(contentW * 0.08));
                    // 预留纵向呼吸边距
                    int padY = Math.Max(12, (int)(contentH * 0.08));

                    // 换算源图裁剪起始坐标与尺寸 (严格限定在有效绘图区域内，防止吸入底部白纸)
                    int srcX = Math.Max(0, minX - padX);
                    int srcY = Math.Max(0, minY - padY);
                    int srcW = Math.Min(width - srcX, contentW + padX * 2);
                    int srcH = Math.Min(height - srcY, contentH + padY * 2);

                    // 目标黄金视口比例 16:9 --硬编码-- 视口标准宽高比
                    double targetRatio = 16.0 / 9.0;
                    int canvasW, canvasH;

                    // 计算当前裁剪块宽高比
                    double curRatio = (double)srcW / srcH;
                    if (curRatio < targetRatio)
                    {
                        // 偏窄/正方形：以高度为基准，向两侧拓宽画布至 16:9
                        canvasH = srcH;
                        canvasW = (int)Math.Round(srcH * targetRatio);
                    }
                    else
                    {
                        // 偏宽：以宽度为基准，向上下拓高画布至 16:9
                        canvasW = srcW;
                        canvasH = (int)Math.Round(srcW / targetRatio);
                    }

                    // 规范化输出分辨率 (至少 480 像素宽度以保障清晰度)
                    int finalW = Math.Max(480, canvasW);
                    int finalH = (int)Math.Round(finalW / targetRatio);

                    // 创建最终最大化居中的位图对象
                    var zoomedBmp = new Bitmap(finalW, finalH);
                    // 启用高质量图形绘制管道
                    using (var g = Graphics.FromImage(zoomedBmp))
                    {
                        // 开启三次双线性高平滑插值
                        g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                        // 开启抗锯齿绘制模式
                        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;
                        // 开启高质量像素偏移对齐
                        g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;

                        // 统一使用背景色平涂整图底色，消除留白
                        g.Clear(cTopLeft);

                        // 计算图元在最终画布中的居中渲染矩形 (缩放至 92% 充满画布)
                        double scale = Math.Min((double)(finalW * 0.92) / srcW, (double)(finalH * 0.92) / srcH);
                        int drawW = (int)(srcW * scale);
                        int drawH = (int)(srcH * scale);
                        int drawX = (finalW - drawW) / 2;
                        int drawY = (finalH - drawH) / 2;

                        // 构造源图裁剪截取矩形
                        var srcRect = new Rectangle(srcX, srcY, srcW, srcH);
                        // 构造目标视口贴合居中矩形
                        var destRect = new Rectangle(drawX, drawY, drawW, drawH);
                        // 将主体图元绘制至目标缩放画布
                        g.DrawImage(srcBmp, destRect, srcRect, GraphicsUnit.Pixel);
                    }

                    // 返回已放大居中的高质量缩略图
                    return zoomedBmp;
                }
            }
            catch (Exception ex)
            {
                // 记录裁剪异常日志并优雅降级
                LogHelper.WriteLog($"[DwgPreviewService] AutoZoomContent 发生异常: {ex.Message}");
            }

            // 图元特征不明显或异常时返回原图完整副本
            return new Bitmap(srcBmp);
        }

        /// <summary>
        /// 通道 2：纯二进制解析 DWG 文件头提取内嵌 BMP 缩略图
        /// 支持从 AutoCAD R13 (AC1012) 到 2018 (AC1030) 标准 DWG 头部
        /// </summary>
        private static Bitmap? TryExtractDwgHeaderBitmap(string filePath)
        {
            try
            {
                using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                using var br = new BinaryReader(fs);

                // 读取 DWG 前 6 字节版本签名 (如 "AC1027")
                byte[] versionBytes = br.ReadBytes(6);
                string version = System.Text.Encoding.ASCII.GetString(versionBytes);
                // 校验是否为合法的 AutoCAD DWG 签名
                if (!version.StartsWith("AC")) return null;

                // 定位到偏移量 0x0D (13) 处读取 4 字节的图像定位指针 (IMAGE_SEEK)
                fs.Seek(0x0D, SeekOrigin.Begin);
                int imageSeek = br.ReadInt32();
                if (imageSeek <= 0 || imageSeek >= fs.Length) return null;

                // 跳转至缩略图数据块起始位置
                fs.Seek(imageSeek, SeekOrigin.Begin);
                // 读取图像格式类型标记
                byte imageType = br.ReadByte();
                // 常见 1 或 2 表示内嵌 BMP
                if (imageType != 1 && imageType != 2 && imageType != 3)
                {
                    // 尝试向下探测 BMP 头部特征 "BM" (0x42 0x4D)
                    byte[] searchBuf = br.ReadBytes(256);
                    for (int i = 0; i < searchBuf.Length - 1; i++)
                    {
                        if (searchBuf[i] == 0x42 && searchBuf[i + 1] == 0x4D)
                        {
                            fs.Seek(imageSeek + 1 + i, SeekOrigin.Begin);
                            return new Bitmap(fs);
                        }
                    }
                    return null;
                }

                // 读取图像数据字节总长度
                int imageLen = br.ReadInt32();
                if (imageLen <= 14 || imageLen > 10 * 1024 * 1024) return null;

                // 读取完整的 BMP 二进制流
                byte[] bmpBytes = br.ReadBytes(imageLen);
                using var ms = new MemoryStream(bmpBytes);
                return new Bitmap(ms);
            }
            catch
            {
                // 二进制解析异常安全返回 null
                return null;
            }
        }

        /// <summary>
        /// 通道 3：动态生成优雅的 CAD 图纸占位图 (黑绿经典工业风格)
        /// </summary>
        private static Bitmap GenerateCadPlaceholderBitmap(string fileName, string fileSize)
        {
            // 创建 360x240 分辨率的标准预览底图 --硬编码-- 占位图基础规格
            var bmp = new Bitmap(360, 240);
            using (var g = Graphics.FromImage(bmp))
            {
                // 启用高质量抗锯齿排版渲染
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

                // 填充经典 CAD 黑色深沉背景色 (#1e293b)
                g.Clear(Color.FromArgb(30, 41, 59));

                // 绘制 CAD 网格坐标参考浅线
                using (var gridPen = new Pen(Color.FromArgb(45, 58, 80), 1))
                {
                    for (int x = 20; x < 360; x += 30) g.DrawLine(gridPen, x, 0, x, 240);
                    for (int y = 20; y < 240; y += 30) g.DrawLine(gridPen, 0, y, 360, y);
                }

                // 绘制中心 CAD 风格矩形与十字交叉定位光标
                using (var borderPen = new Pen(Color.FromArgb(0, 150, 136), 2)) // #009688 蓝绿色
                {
                    g.DrawRectangle(borderPen, 40, 30, 280, 180);
                    // 绘制四角定位折角标
                    g.DrawLine(borderPen, 35, 30, 45, 30);
                    g.DrawLine(borderPen, 315, 30, 325, 30);
                    g.DrawLine(borderPen, 35, 210, 45, 210);
                    g.DrawLine(borderPen, 315, 210, 325, 210);
                }

                // 绘制图纸大标文字 "AutoCAD DWG"
                using (var fontTitle = new Font("Segoe UI", 16, FontStyle.Bold))
                using (var brushTitle = new SolidBrush(Color.FromArgb(241, 245, 249)))
                {
                    var sf = new StringFormat { Alignment = StringAlignment.Center };
                    g.DrawString("📐 AutoCAD 图纸", fontTitle, brushTitle, new PointF(180, 55), sf);
                }

                // 绘制文件名 (超长自动截断)
                using (var fontFile = new Font("Microsoft YaHei UI", 11, FontStyle.Regular))
                using (var brushFile = new SolidBrush(Color.FromArgb(0, 188, 212))) // 青色
                {
                    var sf = new StringFormat { Alignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter };
                    var rect = new RectangleF(50, 95, 260, 40);
                    g.DrawString(fileName, fontFile, brushFile, rect, sf);
                }

                // 绘制文件大小提示
                using (var fontMeta = new Font("Segoe UI", 9, FontStyle.Regular))
                using (var brushMeta = new SolidBrush(Color.FromArgb(148, 163, 184)))
                {
                    var sf = new StringFormat { Alignment = StringAlignment.Center };
                    g.DrawString($"大小: {fileSize} | 未内嵌位图", fontMeta, brushMeta, new PointF(180, 140), sf);
                    g.DrawString("点击下方【在 CAD 中打开】即可查看完整图纸", fontMeta, brushMeta, new PointF(180, 160), sf);
                }
            }

            return bmp;
        }

        /// <summary>
        /// 将 Bitmap 位图编码转换为 base64 data url 字符串
        /// </summary>
        private static string BitmapToBase64DataUrl(Bitmap bitmap)
        {
            using var ms = new MemoryStream();
            // 保存为高保真 PNG 格式
            bitmap.Save(ms, ImageFormat.Png);
            byte[] bytes = ms.ToArray();
            return "data:image/png;base64," + Convert.ToBase64String(bytes);
        }

        /// <summary>
        /// 格式化文件字节数为友好字符串 (KB / MB)
        /// </summary>
        private static string FormatFileSize(long bytes)
        {
            if (bytes < 1024) return $"{bytes} B";
            if (bytes < 1024 * 1024) return $"{(bytes / 1024.0):F1} KB";
            return $"{(bytes / (1024.0 * 1024.0)):F2} MB";
        }

        /// <summary>
        /// 调用 Windows 默认程序直接打开 DWG 文件 (优先调起 AutoCAD 等关联软件)
        /// </summary>
        /// <param name="filePath">DWG 物理全路径</param>
        /// <returns>操作成功与否及提示信息</returns>
        public static (bool Success, string Message) OpenInDefaultCad(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                return (false, "指定的 DWG 文件路径不存在，无法打开！");
            }

            try
            {
                // 配置启动信息以调起 Windows 关联程序
                var psi = new ProcessStartInfo
                {
                    FileName = filePath,
                    UseShellExecute = true
                };
                Process.Start(psi);
                return (true, $"已调用系统默认程序打开: {Path.GetFileName(filePath)}");
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[DwgPreviewService] OpenInDefaultCad 失败: {ex.Message}");
                return (false, $"调起外部 CAD 失败: {ex.Message}");
            }
        }

        /// <summary>
        /// 在 Windows 资源管理器中高亮定位并选中该文件
        /// </summary>
        /// <param name="filePath">文件全路径</param>
        public static (bool Success, string Message) OpenInExplorer(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                return (false, "文件不存在，无法在文件夹中定位！");
            }

            try
            {
                // 调用 explorer.exe 附带 /select 参数
                string args = $"/select,\"{filePath}\"";
                Process.Start("explorer.exe", args);
                return (true, "已在资源管理器中定位图纸！");
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[DwgPreviewService] OpenInExplorer 异常: {ex.Message}");
                return (false, $"打开资源管理器失败: {ex.Message}");
            }
        }

        // Win32 API：将指定窗口拉到前台并激活
        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        // Win32 API：设置窗口显示状态（如还原最小化窗口）
        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        // 还原并激活窗口的命令常量 --硬编码: Win32 SW_RESTORE 常量--
        private const int SW_RESTORE = 9;

        /// <summary>
        /// 激活当前已打开的 AutoCAD 窗口，并交互提示用户在视口中点击位置以 1:1 比例插入该 DWG 整体图块
        /// </summary>
        /// <param name="filePath">DWG 物理图纸全路径</param>
        /// <returns>执行成功与否及提示信息</returns>
        public static (bool Success, string Message) InsertDwgToActiveCad(string filePath)
        {
            // 校验待插入图纸路径是否有效
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                // 若文件不存在，直接返回警告信息
                return (false, "指定的 DWG 文件路径不存在，无法执行插入！");
            }

            dynamic acadApp = null;
            try
            {
                // 优先通过标准 COM ProgID 获取当前已打开的 AutoCAD 实例
                acadApp = Marshal.GetActiveObject("AutoCAD.Application");
            }
            catch
            {
                // 若标准 ProgID 未命中，降级尝试多版本号 ProgID 探测 (兼容 2016~2026 各版本)
                // 常见各版本 ProgID 清单 --硬编码: AutoCAD 各版本探测 ProgID--
                string[] progIds = new string[]
                {
                    "AutoCAD.Application.25",   // AutoCAD 2025
                    "AutoCAD.Application.24.3", // AutoCAD 2024
                    "AutoCAD.Application.24.2", // AutoCAD 2023
                    "AutoCAD.Application.24.1", // AutoCAD 2022
                    "AutoCAD.Application.24",   // AutoCAD 2021
                    "AutoCAD.Application.23.1", // AutoCAD 2020
                    "AutoCAD.Application.23",   // AutoCAD 2019
                    "AutoCAD.Application.22",   // AutoCAD 2018
                    "AutoCAD.Application.21",   // AutoCAD 2017
                    "AutoCAD.Application.20"    // AutoCAD 2016
                };

                // 循环探测已打开的对应版本 AutoCAD 实例
                foreach (string pid in progIds)
                {
                    try
                    {
                        // 尝试以指定版本 ProgID 获取正在运行的实例
                        acadApp = Marshal.GetActiveObject(pid);
                        if (acadApp != null) break;
                    }
                    catch
                    {
                        // 单个版本探测失败继续尝试下一个
                    }
                }
            }

            // 若仍未能获取到任何正在运行的 AutoCAD 进程
            if (acadApp == null)
            {
                // 提示用户必须先启动 CAD
                return (false, "未检测到正在运行的 AutoCAD！请先启动 AutoCAD 并打开目标工程图纸。");
            }

            dynamic activeDoc = null;
            try
            {
                // 获取 AutoCAD 当前处于活动编辑状态的文档
                activeDoc = acadApp.ActiveDocument;
            }
            catch (Exception exDoc)
            {
                // 记录读取活动文档异常日志
                LogHelper.WriteLog($"[DwgPreviewService] 获取 AutoCAD 活动文档异常: {exDoc.Message}");
            }

            // 检查活动文档是否存在
            if (activeDoc == null)
            {
                // 若无活动图纸，提示用户先打开图纸
                return (false, "AutoCAD 中当前暂无打开的活动图纸文档！请在 AutoCAD 中打开或新建图纸。");
            }

            try
            {
                // 确保 AutoCAD 窗口处于可见状态
                acadApp.Visible = true;
                // 读取 AutoCAD 主窗口的 Win32 句柄
                IntPtr cadHwnd = (IntPtr)acadApp.HWND;
                if (cadHwnd != IntPtr.Zero)
                {
                    // 若处于最小化状态，还原窗口
                    ShowWindow(cadHwnd, SW_RESTORE);
                    // 强制将 AutoCAD 窗口拉到最前端并赋予输入焦点
                    SetForegroundWindow(cadHwnd);
                }
            }
            catch (Exception exWin)
            {
                // 激活窗口轻微异常不阻断后续发送命令
                LogHelper.WriteLog($"[DwgPreviewService] 激活 AutoCAD 主窗口提示: {exWin.Message}");
            }

            try
            {
                // 将 Windows 反斜杠转换为正斜杠，防止 AutoCAD 命令行转义异常
                string safePath = filePath.Replace("\\", "/");
                // 提取纯文件名作为块名称
                string blockName = Path.GetFileNameWithoutExtension(filePath);

                // 通道 A：尝试通过标准 SendCommand 发送纯净 AutoLISP 交互插入流 (带鼠标轮廓跟随拖拽预览)
                // 彻底移除 \x1B 等非打印控制字符，使用 (command) 取消旧命令，使用 \r 作为标准回车确认符
                bool commandSucceeded = false;
                try
                {
                    // 构造纯净标准的 AutoLISP 交互命令流：
                    // 1. (command) 安全退出可能卡住的上一命令；
                    // 2. 判断块表中是否已存在同名块：若存在以块名插入，若不存在以外部 DWG 物理全路径插入；
                    // 3. pause 触发 CAD 原生点拾取交互（附带十字光标图块轮廓虚线拖拽跟随）；
                    // 4. 1.0 1.0 0.0 分别指定 X比例1、Y比例1、旋转角度0度 --硬编码: 1:1比例与0度角--
                    string lispCommand = $"(progn (command) (if (tblsearch \"BLOCK\" \"{blockName}\") (command \"._-insert\" \"{blockName}\" pause 1.0 1.0 0.0) (command \"._-insert\" \"{safePath}\" pause 1.0 1.0 0.0)) (princ))\r";

                    // 向活动图纸发送交互命令流
                    activeDoc.SendCommand(lispCommand);
                    commandSucceeded = true;
                }
                catch (Exception exCmd)
                {
                    // 若 SendCommand 遇到 COM 拦截或输入拒绝，记录日志并安全切换至通道 B
                    LogHelper.WriteLog($"[DwgPreviewService] SendCommand 交互通道异常: {exCmd.Message}，启动 COM 原生兜底通道");
                }

                // 若通道 A 发送成功，立即返回友好提示
                if (commandSucceeded)
                {
                    return (true, $"已成功激活 AutoCAD！请在 CAD 视口中鼠标点击指定插入位置（1:1 整体图块）。");
                }

                // 通道 B (COM 原生强力兜底)：调用 AutoCAD COM API 原生 Utility.GetPoint 与 ModelSpace.InsertBlock
                // 放在后台异步线程执行，杜绝阻塞主 UI 线程与 WebView2 事件循环
                Task.Run(() =>
                {
                    try
                    {
                        // 尝试调用 (command) 清空 CAD 命令行状态
                        try { activeDoc.SendCommand("(command)\r"); } catch { }

                        // 在 CAD 视口中提示用户点击拾取插入点 (阻塞等待鼠标点选)
                        object ptObj = activeDoc.Utility.GetPoint(Type.Missing, "\n请在 AutoCAD 视口中鼠标点击指定图纸插入位置: ");

                        // 将外部 DWG 图纸作为整体图块以 1:1 比例插入到模型空间
                        activeDoc.ModelSpace.InsertBlock(ptObj, safePath, 1.0, 1.0, 1.0, 0.0);

                        // 在 CAD 命令行回显插入成功信息
                        try { activeDoc.Utility.Prompt($"\n[云方案中心] 方案图纸 [{blockName}] 已成功插入当前图纸！\n"); } catch { }
                    }
                    catch (Exception exPt)
                    {
                        // 用户在 CAD 视口中按 ESC 取消点选或窗口切换
                        LogHelper.WriteLog($"[DwgPreviewService] COM 原生插入通道取消或异常: {exPt.Message}");
                    }
                });

                // 返回成功激活提示
                return (true, $"已成功激活 AutoCAD！请在 CAD 视口中鼠标点击指定插入位置（1:1 整体图块）。");
            }
            catch (Exception exSend)
            {
                // 记录发送命令异常
                LogHelper.WriteLog($"[DwgPreviewService] 向 AutoCAD 发送插入命令失败: {exSend.Message}");
                return (false, $"向 AutoCAD 发送插入指令失败: {exSend.Message}");
            }
        }

        /// <summary>
        /// 根据元器件名称智能计算并查找图纸库根物理目录下最匹配的分类子目录
        /// </summary>
        /// <param name="baseDirectory">图纸库根物理目录</param>
        /// <param name="componentName">元器件名称 (如“交流接触器”、“微型断路器”、“浪涌保护器”等)</param>
        /// <returns>最匹配的目录对象，若无匹配项则返回 null</returns>
        public static DwgDirectoryItem? FindBestMatchingDirectory(string baseDirectory, string componentName)
        {
            // 基础入参有效性与目录存在性校验
            if (string.IsNullOrWhiteSpace(baseDirectory) || !Directory.Exists(baseDirectory) || string.IsNullOrWhiteSpace(componentName))
            {
                return null;
            }

            try
            {
                // 获取根目录下的一级物理子文件夹
                var subDirs = Directory.GetDirectories(baseDirectory);
                if (subDirs == null || subDirs.Length == 0) return null;

                // 收集所有有效的直接子目录列表
                var candidateDirs = new List<DwgDirectoryItem>();
                foreach (var dir in subDirs)
                {
                    try
                    {
                        var di = new DirectoryInfo(dir);
                        // 排除隐藏属性的系统目录
                        if ((di.Attributes & FileAttributes.Hidden) != 0) continue;
                        candidateDirs.Add(new DwgDirectoryItem
                        {
                            Name = di.Name,
                            FullPath = di.FullName,
                            HasChildren = true
                        });
                    }
                    catch { }
                }

                if (candidateDirs.Count == 0) return null;

                // 规范化元器件名称 (小写并去除空格)
                string rawComp = componentName.Trim();
                string cleanComp = rawComp.ToLowerInvariant();

                // 常见电气元器件术语别名向标准分类映射表
                var aliasMap = new (string[] Aliases, string TargetCategory)[]
                {
                    (new[] { "微断", "小型断路器", "微型断路器", "空开", "mcb", "1p", "2p", "3p", "4p" }, "微型断路器"),
                    (new[] { "塑壳", "塑壳断路器", "mccb" }, "塑壳断路器"),
                    (new[] { "框架", "万能式", "框架断路器", "acb" }, "框架断路器"),
                    (new[] { "浪涌", "浪涌保护器", "防雷器", "避雷器", "电涌", "电涌保护器", "spd" }, "电涌保护器"),
                    (new[] { "交流接触器", "接触器" }, "接触器"),
                    (new[] { "热继", "热继电器", "过载继电器", "热过载" }, "热继电器"),
                    (new[] { "熔断器", "熔丝", "保险丝", "rt18", "rt14", "rt16", "ro15" }, "熔断器"),
                    (new[] { "刀开关", "负荷开关", "隔离开关" }, "刀开关"),
                    (new[] { "刀熔", "刀熔开关", "熔断器式隔离开关" }, "刀熔开关"),
                    (new[] { "双电源", "双电源转换开关", "切换开关", "ats" }, "双电源"),
                    (new[] { "变频器", "变频调速" }, "变频器"),
                    (new[] { "变压器", "控制变压器", "bk" }, "变压器"),
                    (new[] { "软启", "软启动", "启动器", "电机启动器" }, "电机启动器"),
                    (new[] { "互感器", "电流互感器", "ct" }, "互感器"),
                    (new[] { "一体互感器" }, "一体互感器"),
                    (new[] { "电度表", "电能表", "电表", "多功能电能表" }, "电能表"),
                    (new[] { "多功能", "多功能表", "网络仪表" }, "多功能表"),
                    (new[] { "直接式表", "直接式电能表" }, "直接式表"),
                    (new[] { "时控", "时控开关", "微电脑时控" }, "时控开关"),
                    (new[] { "控制保护", "控制保护开关", "cps", "kb0" }, "控制保护开关"),
                    (new[] { "消防电源", "消防电源监控" }, "消防电源监控"),
                    (new[] { "火灾探测", "火灾监控", "电气火灾" }, "火灾探测器"),
                    (new[] { "智能照明" }, "智能照明"),
                    (new[] { "插座" }, "插座"),
                    (new[] { "双层门" }, "双层门")
                };

                DwgDirectoryItem? bestDir = null;
                int maxScore = 0;

                // 遍历每一个候选子目录进行加权评分
                foreach (var dir in candidateDirs)
                {
                    string dirName = dir.Name.Trim();
                    string cleanDir = dirName.ToLowerInvariant();
                    int score = 0;

                    // 1. 完全一致匹配：100 分
                    if (string.Equals(cleanComp, cleanDir, StringComparison.OrdinalIgnoreCase))
                    {
                        score = 100;
                    }
                    else
                    {
                        // 2. 检查电气别名词典匹配：95 分
                        foreach (var mapping in aliasMap)
                        {
                            // 检查目录名称是否匹配目标分类
                            if (string.Equals(cleanDir, mapping.TargetCategory, StringComparison.OrdinalIgnoreCase) || cleanDir.Contains(mapping.TargetCategory.ToLowerInvariant()))
                            {
                                // 检查元器件名称是否命中该分类的任意别名
                                foreach (var alias in mapping.Aliases)
                                {
                                    if (cleanComp.Contains(alias.ToLowerInvariant()))
                                    {
                                        score = Math.Max(score, 95);
                                        break;
                                    }
                                }
                            }
                        }

                        // 3. 目录名被包含在元件名称中：90 分 + 长度权重 (匹配越具体分值越高)
                        if (cleanComp.Contains(cleanDir))
                        {
                            score = Math.Max(score, 90 + Math.Min(dirName.Length, 8));
                        }
                        // 4. 元件名称被包含在目录名中：85 分
                        else if (cleanDir.Contains(cleanComp))
                        {
                            score = Math.Max(score, 85);
                        }
                        // 5. 字符交集相似度评分
                        else
                        {
                            int matchCharCount = 0;
                            foreach (char c in cleanDir)
                            {
                                if (cleanComp.Contains(c)) matchCharCount++;
                            }
                            if (cleanDir.Length > 0 && matchCharCount >= 2)
                            {
                                double ratio = (double)matchCharCount / cleanDir.Length;
                                if (ratio >= 0.5)
                                {
                                    score = Math.Max(score, (int)(60 + ratio * 20));
                                }
                            }
                        }
                    }

                    // 记录最高评分与最佳目录
                    if (score > maxScore)
                    {
                        maxScore = score;
                        bestDir = dir;
                    }
                }

                // 设定有效匹配的阈值分数 (>= 60 视为合理命中)
                if (maxScore >= 60 && bestDir != null)
                {
                    return bestDir;
                }

                // 未达到阈值判定为未匹配到
                return null;
            }
            catch (Exception ex)
            {
                // 记录匹配计算异常日志
                LogHelper.WriteLog($"[DwgPreviewService] FindBestMatchingDirectory 异常: {ex.Message}");
                return null;
            }
        }
    }
}
