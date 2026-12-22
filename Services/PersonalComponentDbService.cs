using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SQLite;
using System.IO;
using System.Linq;
using System.Text;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo.Services
{
    /// <summary>
    /// 本地个人物料库 SQLite 数据库访问服务 (结构与云端 components 表 1:1 镜像)
    /// 遵循规范：每 3 行代码至少包含 1 行中文注释，配置与硬编码显式标明
    /// </summary>
    public static partial class PersonalComponentDbService
    {
        // 线程安全互斥锁，保障多线程与并发访问 SQLite 安全
        private static readonly object _dbLock = new object();

        // 默认数据库文件名称 (底线安全保障)
        private const string DefaultDbFileName = "personal_components.db";

        // 缓存当前生效的 SQLite 连接字符串
        private static string? _connectionString;

        /// <summary>
        /// 获取本地个人物料库运行时配置模型 (多级自愈读取)
        /// </summary>
        public static PersonalComponentDbSettings GetSettings()
        {
            // 优先从全局配置管理器提取物料库配置
            var settings = ConfigManager.Instance.Current?.PersonalComponentDb;
            // 若配置为空则回退到当前单例实例中的配置
            if (settings == null)
            {
                // 从 AppConfig 默认实例或新建实体保障底线可用
                settings = AppConfig.Instance?.PersonalComponentDb ?? new PersonalComponentDbSettings();
            }
            // 返回有效配置对象
            return settings;
        }

        /// <summary>
        /// 获取或初始化本地个人物料库 SQLite 数据库文件的绝对物理路径
        /// </summary>
        /// <returns>数据库文件全路径</returns>
        public static string GetDatabaseFilePath()
        {
            // 提取当前生效的物料库配置对象
            var settings = GetSettings();
            // 若用户显式配置了自定义物理绝对路径且该路径有效
            if (!string.IsNullOrWhiteSpace(settings.CustomDbFilePath))
            {
                // 规范化自定义路径
                string customPath = settings.CustomDbFilePath.Trim();
                // 提取父级目录路径
                string? customDir = Path.GetDirectoryName(customPath);
                // 若指定的物理文件存在，或者其所在父目录有效可写，则优先采纳用户自定义路径
                if (File.Exists(customPath) || (!string.IsNullOrEmpty(customDir) && Directory.Exists(customDir)))
                {
                    // 确保父目录存在以防创建文件失败
                    if (!string.IsNullOrEmpty(customDir) && !Directory.Exists(customDir))
                    {
                        // 递归创建所需父级目录
                        Directory.CreateDirectory(customDir);
                    }
                    // 返回用户显式指定的数据库全路径
                    return customPath;
                }
            }

            // 获取配置的数据库文件名，若未配置或为空则优雅回退标准默认文件名
            string dbFileName = string.IsNullOrWhiteSpace(settings.DbFileName) 
                                ? DefaultDbFileName 
                                : settings.DbFileName.Trim();

            // 优先检查标准数据目录路径 (Tool.GetAppDataDirectory)
            string appDataDir = Tool.GetAppDataDirectory();
            // 拼接标准物理路径
            string standardPath = Path.Combine(appDataDir, dbFileName);
            // 若标准路径已存在物理文件直接命中返回
            if (File.Exists(standardPath)) return standardPath;

            // 备选路径：避免在调试、发布或 IDE 开发环境中因相对路径差异找不到已有数据库
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            // 提取应用程序根目录
            string appDir = Tool.GetAppDirectory();
            // 构建多级备选探测路径数组
            string[] candidatePaths = new string[]
            {
                // 策略 1：插件运行根目录下的 data 文件夹
                Path.Combine(appDir, "data", dbFileName),
                // 策略 2：当前 AppDomain 基准目录下的 data 文件夹
                Path.Combine(baseDir, "data", dbFileName),
                // 策略 3：开发源码相对目录
                Path.Combine(baseDir, "..", "..", "data", dbFileName),
                // 策略 4：publish 发布包相对目录
                Path.Combine(baseDir, "publish", "data", dbFileName),
                // 策略 5：当前工作目录
                Path.Combine(Directory.GetCurrentDirectory(), "data", dbFileName)
            };

            // 循环遍历首个真实存在的目标文件
            foreach (string candidate in candidatePaths)
            {
                // 检查候选路径文件是否存在
                if (File.Exists(candidate))
                {
                    // 命中已有数据库文件，立即返回
                    return candidate;
                }
            }

            // 备选路径均未命中时，默认返回标准 AppData 路径用于新建数据库
            return standardPath;
        }

        /// <summary>
        /// 获取 SQLite 标准连接字符串并执行数据库自愈建表
        /// </summary>
        /// <returns>可用的 SQLite 连接字符串</returns>
        public static string GetConnectionString()
        {
            // 如果连接字符串已初始化则快速返回
            if (!string.IsNullOrEmpty(_connectionString))
            {
                return _connectionString!;
            }

            // 加锁保障多线程安全初始化
            lock (_dbLock)
            {
                // 双重校验锁
                if (!string.IsNullOrEmpty(_connectionString))
                {
                    return _connectionString!;
                }

                // 获取数据库文件的物理全路径
                string dbPath = GetDatabaseFilePath();
                // 获取当前生效的物料库存储与连接池配置
                var settings = GetSettings();
                // 提取连接池最大连接数，限制最小为 1
                int maxPoolSize = Math.Max(1, settings.MaxPoolSize);
                // 提取默认连接或执行超时时间 (秒)
                int timeoutSec = Math.Max(1, settings.DefaultTimeoutSeconds);
                // 动态构建包含连接池参数与超时控制的标准 SQLite 连接字符串
                _connectionString = $"Data Source={dbPath};Version=3;Pooling={(settings.EnablePooling ? "True" : "False")};Max Pool Size={maxPoolSize};Default Timeout={timeoutSec};";

                // 确保数据库文件及数据表、索引已初始化
                EnsureDatabaseCreated(dbPath);

                // 返回构建好的连接字符串
                return _connectionString;
            }
        }

        /// <summary>
        /// 重置数据库连接缓存 (当用户热更新配置时调用以触发自愈重建连接)
        /// </summary>
        public static void ResetConnectionCache()
        {
            // 加锁安全清空连接字符串缓存
            lock (_dbLock)
            {
                // 清空缓存以便下次重新提取最新配置路径与参数
                _connectionString = null;
            }
        }

        /// <summary>
        /// 确保数据库文件和 1:1 镜像的 components 表结构与索引自愈创建
        /// </summary>
        /// <param name="dbPath">数据库物理路径</param>
        public static void EnsureDatabaseCreated(string? dbPath = null)
        {
            // 路径为空时自动获取默认路径
            string targetPath = dbPath ?? GetDatabaseFilePath();

            // 进入互斥锁，避免多并发同时执行 DDL 建表
            lock (_dbLock)
            {
                try
                {
                    // 若数据库文件不存在，创建新 SQLite 数据库
                    if (!File.Exists(targetPath))
                    {
                        // 创建空白数据库文件
                        SQLiteConnection.CreateFile(targetPath);
                    }

                    // 创建并打开数据库连接
                    using var conn = new SQLiteConnection($"Data Source={targetPath};Version=3;");
                    // 打开底层物理连接
                    conn.Open();

                    // 构建建表 DDL 语句 (包含 components 物料表与 secondary_circuit_schemes 二次方案表)
                    string ddl = @"
                        CREATE TABLE IF NOT EXISTS components (
                            id          INTEGER PRIMARY KEY AUTOINCREMENT,
                            brand       TEXT NOT NULL,
                            original_id INTEGER,
                            name        TEXT,
                            series      TEXT,
                            model       TEXT NOT NULL,
                            price       REAL NOT NULL DEFAULT 0.0,
                            remark      TEXT,
                            param1      TEXT,
                            param2      TEXT,
                            order_number TEXT,
                            current     INTEGER,
                            frame_current INTEGER,
                            poles       TEXT,
                            tripping    TEXT,
                            ics         TEXT,
                            created_at  TEXT,
                            updated_at  TEXT
                        );
                        CREATE INDEX IF NOT EXISTS idx_comp_brand_name ON components(brand, name);
                        CREATE INDEX IF NOT EXISTS idx_comp_model ON components(model);
                        CREATE INDEX IF NOT EXISTS idx_comp_brand ON components(brand);

                        CREATE TABLE IF NOT EXISTS secondary_circuit_schemes (
                            id                  INTEGER PRIMARY KEY AUTOINCREMENT,
                            group_name          TEXT DEFAULT '',
                            scheme_name         TEXT NOT NULL,
                            applicable_codes    TEXT NOT NULL DEFAULT '',
                            cad_drawing_name    TEXT DEFAULT '',
                            cross_door_count    REAL DEFAULT 0.0,
                            hole_spec           TEXT DEFAULT '',
                            labor_cost          REAL DEFAULT 0.0,
                            bom_json            TEXT NOT NULL DEFAULT '[]',
                            brand               TEXT DEFAULT '',
                            description         TEXT DEFAULT '',
                            only_once           INTEGER DEFAULT 0,
                            door_grid_json      TEXT DEFAULT '',
                            created_at          TEXT,
                            updated_at          TEXT
                        );
                        CREATE INDEX IF NOT EXISTS idx_sec_scheme_name ON secondary_circuit_schemes(scheme_name);
                        CREATE INDEX IF NOT EXISTS idx_sec_group ON secondary_circuit_schemes(group_name);
                        CREATE INDEX IF NOT EXISTS idx_sec_cad_drawing ON secondary_circuit_schemes(cad_drawing_name);

                        CREATE TABLE IF NOT EXISTS primary_circuit_schemes (
                            id                  INTEGER PRIMARY KEY AUTOINCREMENT,
                            group_name          TEXT DEFAULT '',
                            scheme_name         TEXT NOT NULL,
                            applicable_codes    TEXT NOT NULL DEFAULT '',
                            cad_drawing_name    TEXT DEFAULT '',
                            cabinet_model       TEXT DEFAULT '',
                            dimensions          TEXT DEFAULT '',
                            rated_current       REAL DEFAULT 0.0,
                            busbar_spec         TEXT DEFAULT '',
                            labor_cost          REAL DEFAULT 0.0,
                            copper_cost         REAL DEFAULT 0.0,
                            brand               TEXT DEFAULT '',
                            description         TEXT DEFAULT '',
                            bom_json            TEXT NOT NULL DEFAULT '[]',
                            created_at          TEXT,
                            updated_at          TEXT
                        );
                        CREATE INDEX IF NOT EXISTS idx_prim_scheme_name ON primary_circuit_schemes(scheme_name);
                        CREATE INDEX IF NOT EXISTS idx_prim_group ON primary_circuit_schemes(group_name);
                        CREATE INDEX IF NOT EXISTS idx_prim_cabinet_model ON primary_circuit_schemes(cabinet_model);
                        CREATE INDEX IF NOT EXISTS idx_prim_cad_drawing ON primary_circuit_schemes(cad_drawing_name);

                        CREATE TABLE IF NOT EXISTS dwg_component_dimensions (
                            id                  INTEGER PRIMARY KEY AUTOINCREMENT,
                            dir_name            TEXT NOT NULL DEFAULT '',
                            dwg_name            TEXT NOT NULL,
                            rel_path            TEXT NOT NULL UNIQUE,
                            width               REAL NOT NULL DEFAULT 0.0,
                            height              REAL NOT NULL DEFAULT 0.0,
                            depth               REAL NOT NULL DEFAULT 0.0,
                            has_text_depth      INTEGER NOT NULL DEFAULT 0,
                            matched_text        TEXT DEFAULT '',
                            last_modified_ticks INTEGER NOT NULL DEFAULT 0,
                            file_size_bytes     INTEGER NOT NULL DEFAULT 0,
                            updated_at          TEXT
                        );
                        CREATE INDEX IF NOT EXISTS idx_dwg_dims_rel_path ON dwg_component_dimensions(rel_path);
                        CREATE INDEX IF NOT EXISTS idx_dwg_dims_name ON dwg_component_dimensions(dwg_name);
                    "; // --硬编码-- SQLite 建表与索引 DDL 脚本

                    // 执行 DDL 创建数据表和索引
                    using var cmd = new SQLiteCommand(ddl, conn);
                    // 执行非查询 SQL
                    cmd.ExecuteNonQuery();

                    // 执行二次回路方案表的增量列热迁移升级与冗余列清理
                    MigrateSecondarySchemeColumns(conn);
                    // 执行一次成套方案表的增量列热迁移升级
                    MigratePrimarySchemeColumns(conn);
                    // 执行元器件基础物料表的增量订货号列热迁移升级
                    MigrateComponentColumns(conn);
                }
                catch (Exception ex)
                {
                    // 记录数据库初始化异常日志
                    LogHelper.WriteLog($"[PersonalDb] EnsureDatabaseCreated 异常: {ex.Message}");
                }
            }
        }

        /// <summary>
        /// 自动检测并平滑升级 secondary_circuit_schemes 表结构，保障旧数据零丢失
        /// 遵循规范：每 3 行代码至少包含 1 行中文注释
        /// </summary>
        private static void MigrateSecondarySchemeColumns(SQLiteConnection conn)
        {
            try
            {
                // 维护已有列名集合
                var existingCols = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                // 查询表元数据信息
                using (var infoCmd = new SQLiteCommand("PRAGMA table_info(secondary_circuit_schemes);", conn)) // --硬编码: PRAGMA 嗅探--
                using (var reader = infoCmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        // 提取当前列名称
                        string colName = reader.GetString(1);
                        existingCols.Add(colName);
                    }
                }

                // 若缺少 brand 列，执行热迁移追加
                if (!existingCols.Contains("brand"))
                {
                    // 执行追加品牌列指令
                    using var alterCmd = new SQLiteCommand("ALTER TABLE secondary_circuit_schemes ADD COLUMN brand TEXT DEFAULT '';", conn); // --硬编码: 迁移DDL--
                    alterCmd.ExecuteNonQuery();
                    LogHelper.WriteLog("[PersonalDb] 成功为 secondary_circuit_schemes 表追加 brand 列");
                }

                // 若缺少 description 列，执行热迁移追加
                if (!existingCols.Contains("description"))
                {
                    // 执行追加描述列指令
                    using var alterCmd = new SQLiteCommand("ALTER TABLE secondary_circuit_schemes ADD COLUMN description TEXT DEFAULT '';", conn); // --硬编码: 迁移DDL--
                    alterCmd.ExecuteNonQuery();
                    LogHelper.WriteLog("[PersonalDb] 成功为 secondary_circuit_schemes 表追加 description 列");
                }

                // 若缺少 only_once 列，执行热迁移追加
                if (!existingCols.Contains("only_once"))
                {
                    // 执行追加只调一次开关列指令
                    using var alterCmd = new SQLiteCommand("ALTER TABLE secondary_circuit_schemes ADD COLUMN only_once INTEGER DEFAULT 0;", conn); // --硬编码: 迁移DDL--
                    alterCmd.ExecuteNonQuery();
                    LogHelper.WriteLog("[PersonalDb] 成功为 secondary_circuit_schemes 表追加 only_once 列");
                }

                // 若缺少 door_grid_json 列，执行热迁移追加
                if (!existingCols.Contains("door_grid_json"))
                {
                    // 执行追加门板二维网格配置 JSON 列指令
                    using var alterGridCmd = new SQLiteCommand("ALTER TABLE secondary_circuit_schemes ADD COLUMN door_grid_json TEXT DEFAULT '';", conn); // --硬编码: 迁移DDL--
                    alterGridCmd.ExecuteNonQuery();
                    LogHelper.WriteLog("[PersonalDb] 成功为 secondary_circuit_schemes 表追加 door_grid_json 列");
                }
            }
            catch (Exception ex)
            {
                // 记录迁移异常日志
                LogHelper.WriteLog($"[PersonalDb] MigrateSecondarySchemeColumns 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 自动检测并平滑升级 primary_circuit_schemes 表结构，保障旧数据零丢失
        /// 遵循规范：每 3 行代码至少包含 1 行中文注释
        /// </summary>
        private static void MigratePrimarySchemeColumns(SQLiteConnection conn)
        {
            try
            {
                // 维护已有列名集合
                var existingCols = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                // 查询表元数据信息
                using (var infoCmd = new SQLiteCommand("PRAGMA table_info(primary_circuit_schemes);", conn)) // --硬编码: PRAGMA 嗅探--
                using (var reader = infoCmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        // 提取当前列名称
                        string colName = reader.GetString(1);
                        existingCols.Add(colName);
                    }
                }

                // 校验基础列是否存在，若缺少则热迁移追加
                if (!existingCols.Contains("copper_cost"))
                {
                    using var alterCmd = new SQLiteCommand("ALTER TABLE primary_circuit_schemes ADD COLUMN copper_cost REAL DEFAULT 0.0;", conn); // --硬编码: 迁移DDL--
                    alterCmd.ExecuteNonQuery();
                    LogHelper.WriteLog("[PersonalDb] 成功为 primary_circuit_schemes 表追加 copper_cost 列");
                }
            }
            catch (Exception ex)
            {
                // 记录迁移异常日志
                LogHelper.WriteLog($"[PersonalDb] MigratePrimarySchemeColumns 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 自动检测并平滑升级 components 元器件表结构，增加 order_number 订货号列
        /// 遵循规范：每 3 行代码至少包含 1 行中文注释
        /// </summary>
        private static void MigrateComponentColumns(SQLiteConnection conn)
        {
            try
            {
                // 维护 components 已有列名集合
                var existingCols = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                // 查询 components 表元数据信息
                using (var infoCmd = new SQLiteCommand("PRAGMA table_info(components);", conn)) // --硬编码: PRAGMA 嗅探--
                using (var reader = infoCmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        // 提取当前列名称 (第 2 列是列名)
                        string colName = reader.GetString(1);
                        existingCols.Add(colName);
                    }
                }

                // 若缺少 order_number 订货号列，执行热迁移追加
                if (!existingCols.Contains("order_number"))
                {
                    // 执行追加订货号列指令
                    using var alterCmd = new SQLiteCommand("ALTER TABLE components ADD COLUMN order_number TEXT DEFAULT '';", conn); // --硬编码: 迁移DDL--
                    alterCmd.ExecuteNonQuery();
                    LogHelper.WriteLog("[PersonalDb] 成功为 components 表追加 order_number 订货号列");
                }

                // 若缺少 ics 分断能力列，执行热迁移追加
                if (!existingCols.Contains("ics"))
                {
                    // 执行追加 ics 列指令
                    using var alterIcsCmd = new SQLiteCommand("ALTER TABLE components ADD COLUMN ics TEXT DEFAULT '';", conn); // --硬编码: 迁移DDL--
                    alterIcsCmd.ExecuteNonQuery();
                    LogHelper.WriteLog("[PersonalDb] 成功为 components 表追加 ics 分断能力列");
                }

                // 若缺少 frame_current 壳架电流列，执行热迁移追加
                if (!existingCols.Contains("frame_current"))
                {
                    // 执行追加壳架电流整型列指令
                    using var alterFrameCmd = new SQLiteCommand("ALTER TABLE components ADD COLUMN frame_current INTEGER;", conn); // --硬编码: 迁移DDL--
                    alterFrameCmd.ExecuteNonQuery();
                    LogHelper.WriteLog("[PersonalDb] 成功为 components 表追加 frame_current 壳架电流列");
                }

                // 若缺少 series 产品系列列，执行热迁移追加
                if (!existingCols.Contains("series"))
                {
                    // 执行追加产品系列文本列指令
                    using var alterSeriesCmd = new SQLiteCommand("ALTER TABLE components ADD COLUMN series TEXT DEFAULT '';", conn); // --硬编码: 迁移DDL--
                    alterSeriesCmd.ExecuteNonQuery();
                    LogHelper.WriteLog("[PersonalDb] 成功为 components 表追加 series 产品系列列");
                }
            }
            catch (Exception ex)
            {
                // 记录迁移异常日志
                LogHelper.WriteLog($"[PersonalDb] MigrateComponentColumns 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 从本地个人物料库中统计所有品牌及其物料数量 (与云端 GetBrandStats 结构对齐)
        /// </summary>
        /// <returns>品牌及其数量统计列表</returns>
        public static List<BrandStatItemDto> GetBrandStats()
        {
            // 初始化返回集合
            var result = new List<BrandStatItemDto>();

            try
            {
                // 获取有效连接字符串
                string connStr = GetConnectionString();

                // 加锁执行只读查询
                lock (_dbLock)
                {
                    // 创建数据库连接
                    using var conn = new SQLiteConnection(connStr);
                    // 打开连接
                    conn.Open();

                    // 构建品牌聚合统计 SQL 语句 (按数量降序、品牌名升序排列)
                    string sql = @"
                        SELECT brand, COUNT(*) AS cnt 
                        FROM components 
                        WHERE brand IS NOT NULL AND TRIM(brand) != '' 
                        GROUP BY brand 
                        ORDER BY cnt DESC, brand ASC;
                    "; // --硬编码-- 品牌统计 SQL

                    // 创建执行命令
                    using var cmd = new SQLiteCommand(sql, conn);
                    // 执行数据读取
                    using var reader = cmd.ExecuteReader();

                    // 遍历数据行
                    while (reader.Read())
                    {
                        // 提取品牌名称
                        string brandName = reader.IsDBNull(0) ? string.Empty : reader.GetString(0);
                        // 提取元器件数量
                        int count = reader.IsDBNull(1) ? 0 : Convert.ToInt32(reader.GetInt64(1));

                        // 添加到返回结果集
                        result.Add(new BrandStatItemDto
                        {
                            Brand = brandName,
                            Count = count
                        });
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录统计查询异常
                LogHelper.WriteLog($"[PersonalDb] GetBrandStats 异常: {ex.Message}");
            }

            // 返回统计结果集合
            return result;
        }

        /// <summary>
        /// 根据品牌获取该品牌在个人库中的所有去重元器件名称列表
        /// </summary>
        /// <param name="brand">指定品牌 (为空表示不限品牌)</param>
        /// <returns>元器件名称列表</returns>
        public static List<string> GetNamesByBrand(string? brand)
        {
            // 初始化名称集合
            var list = new List<string>();

            try
            {
                // 获取连接字符串
                string connStr = GetConnectionString();

                // 加锁执行查询
                lock (_dbLock)
                {
                    // 创建连接
                    using var conn = new SQLiteConnection(connStr);
                    // 打开连接
                    conn.Open();

                    // 动态构建 SQL 语句
                    var sb = new StringBuilder("SELECT DISTINCT name FROM components WHERE name IS NOT NULL AND TRIM(name) != '' ");
                    // 若指定了品牌则添加品牌过滤条件
                    if (!string.IsNullOrWhiteSpace(brand))
                    {
                        // 拼接品牌相等条件
                        sb.Append("AND brand = @brand ");
                    }
                    // 按名称正序排序
                    sb.Append("ORDER BY name ASC;");

                    // 创建命令
                    using var cmd = new SQLiteCommand(sb.ToString(), conn);
                    // 若指定了品牌则绑定参数
                    if (!string.IsNullOrWhiteSpace(brand))
                    {
                        // 添加品牌参数
                        cmd.Parameters.AddWithValue("@brand", brand!.Trim());
                    }

                    // 执行读取
                    using var reader = cmd.ExecuteReader();
                    // 循环读取数据
                    while (reader.Read())
                    {
                        // 读取名称文本
                        if (!reader.IsDBNull(0))
                        {
                            // 加入列表
                            list.Add(reader.GetString(0));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录日志
                LogHelper.WriteLog($"[PersonalDb] GetNamesByBrand 异常: {ex.Message}");
            }

            // 返回名称列表
            return list;
        }

        /// <summary>
        /// 根据品牌和元器件名称获取个人库中的所有去重产品系列列表（支持按品牌与名称联动过滤）
        /// </summary>
        /// <param name="brand">指定品牌 (为空表示不限品牌)</param>
        /// <param name="name">指定元器件名称 (为空表示不限名称)</param>
        /// <returns>产品系列列表</returns>
        public static List<string> GetSeriesByBrandAndName(string? brand, string? name)
        {
            // 初始化系列集合
            var list = new List<string>();

            try
            {
                // 获取连接字符串
                string connStr = GetConnectionString();

                // 加锁执行查询
                lock (_dbLock)
                {
                    // 创建连接并打开
                    using var conn = new SQLiteConnection(connStr);
                    conn.Open();

                    // 动态构建去重查询 SQL 语句
                    var sb = new StringBuilder("SELECT DISTINCT series FROM components WHERE series IS NOT NULL AND TRIM(series) != '' ");
                    // 若指定了品牌则添加品牌相等过滤
                    if (!string.IsNullOrWhiteSpace(brand))
                    {
                        sb.Append("AND brand = @brand ");
                    }
                    // 若指定了名称则添加名称包含过滤
                    if (!string.IsNullOrWhiteSpace(name))
                    {
                        sb.Append("AND name LIKE @name ");
                    }
                    // 按系列正序排列
                    sb.Append("ORDER BY series ASC;");

                    // 创建命令并按需绑定参数
                    using var cmd = new SQLiteCommand(sb.ToString(), conn);
                    if (!string.IsNullOrWhiteSpace(brand))
                    {
                        cmd.Parameters.AddWithValue("@brand", brand!.Trim());
                    }
                    if (!string.IsNullOrWhiteSpace(name))
                    {
                        cmd.Parameters.AddWithValue("@name", $"%{name!.Trim()}%");
                    }

                    // 执行读取并收集非空系列文本
                    using var reader = cmd.ExecuteReader();
                    while (reader.Read())
                    {
                        if (!reader.IsDBNull(0))
                        {
                            list.Add(reader.GetString(0));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录查询异常日志
                LogHelper.WriteLog($"[PersonalDb] GetSeriesByBrandAndName 异常: {ex.Message}");
            }

            // 返回产品系列列表
            return list;
        }

        /// <summary>
        /// 供元器件数据管理窗口全量/条件拉取物料明细数据
        /// </summary>
        /// <param name="brand">品牌过滤条件</param>
        /// <param name="nameKeyword">名称过滤条件</param>
        /// <param name="seriesKeyword">产品系列过滤条件</param>
        /// <returns>符合条件的个人库物料实体列表</returns>
        public static List<ComponentApiDto> QueryManageComponents(string? brand, string? nameKeyword, string? seriesKeyword = null)
        {
            // 初始化返回列表
            var result = new List<ComponentApiDto>();

            try
            {
                // 获取连接字符串
                string connStr = GetConnectionString();

                // 加锁执行
                lock (_dbLock)
                {
                    // 创建连接
                    using var conn = new SQLiteConnection(connStr);
                    // 打开连接
                    conn.Open();

                    // 构建 SQL 基础查询 (末尾追加 series 列以保持既有索引兼容)
                    var sb = new StringBuilder(@"
                        SELECT id, brand, name, model, price, remark, param1, param2, current, poles, tripping, order_number, ics, frame_current, series 
                        FROM components 
                        WHERE 1=1 
                    "); // --硬编码-- 查询字段列表

                    // 品牌筛选
                    if (!string.IsNullOrWhiteSpace(brand))
                    {
                        sb.Append("AND brand = @brand ");
                    }
                    // 名称筛选
                    if (!string.IsNullOrWhiteSpace(nameKeyword))
                    {
                        sb.Append("AND name LIKE @name ");
                    }
                    // 产品系列筛选
                    if (!string.IsNullOrWhiteSpace(seriesKeyword))
                    {
                        sb.Append("AND series LIKE @series ");
                    }
                    // 按主键降序排列
                    sb.Append("ORDER BY id DESC;");

                    // 创建 SQL 命令
                    using var cmd = new SQLiteCommand(sb.ToString(), conn);
                    // 绑定品牌参数
                    if (!string.IsNullOrWhiteSpace(brand))
                    {
                        cmd.Parameters.AddWithValue("@brand", brand!.Trim());
                    }
                    // 绑定名称模糊参数
                    if (!string.IsNullOrWhiteSpace(nameKeyword))
                    {
                        cmd.Parameters.AddWithValue("@name", $"%{nameKeyword!.Trim()}%");
                    }
                    // 绑定产品系列模糊参数
                    if (!string.IsNullOrWhiteSpace(seriesKeyword))
                    {
                        cmd.Parameters.AddWithValue("@series", $"%{seriesKeyword!.Trim()}%");
                    }

                    // 执行查询
                    using var reader = cmd.ExecuteReader();
                    // 遍历提取记录
                    while (reader.Read())
                    {
                        // 映射 DTO 实体
                        result.Add(MapReaderToDto(reader));
                    }
                }
            }
            catch (Exception ex)
            {
                // 异常日志
                LogHelper.WriteLog($"[PersonalDb] QueryManageComponents 异常: {ex.Message}");
            }

            // 返回结果集合
            return result;
        }

        /// <summary>
        /// 综合检索与智能模糊查询核心方法 (支持本地 SQLite 个人物料库多维检索与智能降级)
        /// </summary>
        public static List<ComponentApiDto> SearchComponents(
            string? searchKeyword,
            string? name,
            string? current,
            string? pole,
            string? tripMode,
            string? brand,
            List<MustContainRule>? mustContainRules,
            int maxResults = 100)
        {
            // 将单个品牌包装为列表转调多品牌重载
            var brands = string.IsNullOrWhiteSpace(brand) ? null : new List<string> { brand };
            // 执行多品牌查询
            return SearchComponents(searchKeyword, name, current, pole, tripMode, brands, mustContainRules, maxResults);
        }

        /// <summary>
        /// 根据多维度参数组合从本地 SQLite 数据库中快速检索匹配的元器件记录 (原生支持多选品牌筛选)
        /// </summary>
        public static List<ComponentApiDto> SearchComponents(
            string? searchKeyword,
            string? name,
            string? current,
            string? pole,
            string? tripMode,
            IEnumerable<string>? brands,
            List<MustContainRule>? mustContainRules,
            int maxResults = 100)
        {
            // 初始化返回值列表
            var result = new List<ComponentApiDto>();

            try
            {
                // 获取连接字符串
                string connStr = GetConnectionString();

                // 加锁线程安全读取
                lock (_dbLock)
                {
                    // 提取并清洗有效品牌列表 (自动排除通配项与空字符串)
                    var cleanBrands = brands?
                        .Where(b => !string.IsNullOrWhiteSpace(b))
                        .Select(b => b.Trim())
                        .Where(b => !string.Equals(b, "全部", StringComparison.OrdinalIgnoreCase) &&
                                    !string.Equals(b, "全部品牌", StringComparison.OrdinalIgnoreCase) &&
                                    !string.Equals(b, "All", StringComparison.OrdinalIgnoreCase))
                        .Distinct(StringComparer.OrdinalIgnoreCase)
                        .ToList() ?? new List<string>();

                    // 创建数据库连接
                    using var conn = new SQLiteConnection(connStr);
                    // 打开连接
                    conn.Open();

                    // 构建查询 (末尾追加 series 列以保持既有索引兼容)
                    var sb = new StringBuilder(@"
                        SELECT id, brand, name, model, price, remark, param1, param2, current, poles, tripping, order_number, ics, frame_current, series 
                        FROM components 
                        WHERE 1=1 
                    ");

                    // 创建命令
                    using var cmd = new SQLiteCommand(conn);

                    // 1. 品牌精确过滤 (支持单选与多选品牌 IN 条件)
                    if (cleanBrands.Count == 1)
                    {
                        sb.Append("AND brand = @brand ");
                        cmd.Parameters.AddWithValue("@brand", cleanBrands[0]);
                    }
                    else if (cleanBrands.Count > 1)
                    {
                        var brandParamNames = new List<string>();
                        for (int bi = 0; bi < cleanBrands.Count; bi++)
                        {
                            string pName = $"@brand{bi}";
                            brandParamNames.Add(pName);
                            cmd.Parameters.AddWithValue(pName, cleanBrands[bi]);
                        }
                        sb.Append($"AND brand IN ({string.Join(", ", brandParamNames)}) ");
                    }

                    // 2. 名称模糊过滤
                    if (!string.IsNullOrWhiteSpace(name))
                    {
                        sb.Append("AND name LIKE @name ");
                        cmd.Parameters.AddWithValue("@name", $"%{name!.Trim()}%");
                    }

                    // 3. 额定电流过滤 (兼容大于等于指定电流，以实现规格向上选型展示)
                    int? parsedCurrent = ExtractIntegerCurrent(current);
                    if (parsedCurrent.HasValue)
                    {
                        int cVal = parsedCurrent.Value;
                        sb.Append("AND (current >= @current OR (current IS NULL AND (model LIKE @curLike1 OR model LIKE @curLike2 OR model LIKE @curLike3))) ");
                        cmd.Parameters.AddWithValue("@current", cVal);
                        cmd.Parameters.AddWithValue("@curLike1", $"%{cVal}A%");
                        cmd.Parameters.AddWithValue("@curLike2", $"%/{cVal}%");
                        cmd.Parameters.AddWithValue("@curLike3", $"%{cVal}%");
                    }

                    // 4. 极数过滤 (兼容 3 与 3P 以及型号中内嵌)
                    string cleanPoles = NormalizePolesParam(pole);
                    if (!string.IsNullOrEmpty(cleanPoles))
                    {
                        sb.Append("AND (poles = @pole OR poles = @poleP OR (poles IS NULL AND (model LIKE @poleLike1 OR model LIKE @poleLike2))) ");
                        cmd.Parameters.AddWithValue("@pole", cleanPoles);
                        cmd.Parameters.AddWithValue("@poleP", $"{cleanPoles}P");
                        cmd.Parameters.AddWithValue("@poleLike1", $"%{cleanPoles}P%");
                        cmd.Parameters.AddWithValue("@poleLike2", $"%/{cleanPoles}%");
                    }

                    // 5. 脱扣方式过滤
                    if (!string.IsNullOrWhiteSpace(tripMode))
                    {
                        sb.Append("AND tripping LIKE @trip ");
                        cmd.Parameters.AddWithValue("@trip", $"%{tripMode!.Trim()}%");
                    }

                    // 6. 用户关键字模糊匹配 (同时命中 model、name、series、param1、remark 或 order_number)
                    if (!string.IsNullOrWhiteSpace(searchKeyword))
                    {
                        string kw = searchKeyword!.Trim();
                        sb.Append("AND (model LIKE @kw OR name LIKE @kw OR series LIKE @kw OR param1 LIKE @kw OR remark LIKE @kw OR order_number LIKE @kw) ");
                        cmd.Parameters.AddWithValue("@kw", $"%{kw}%");
                    }

                    // 7. 动态包含约束规则 (多条规则间为 OR 或关系，满足任意一个启用的关键字即可)
                    if (mustContainRules != null && mustContainRules.Count > 0)
                    {
                        // 筛选已启用且关键字非空白的约束项
                        var activeRules = mustContainRules
                            .Where(r => r.Enabled && !string.IsNullOrWhiteSpace(r.Keyword))
                            .ToList();

                        // 仅当存在生效规则时组装 OR 语句
                        if (activeRules.Count > 0)
                        {
                            // 构造 OR 条件子句集合
                            var orClauses = new List<string>();
                            // 遍历激活的规则并绑定参数
                            for (int ruleIndex = 0; ruleIndex < activeRules.Count; ruleIndex++)
                            {
                                // 生成防冲突的 SQL 参数名
                                string paramName = $"@rule_{ruleIndex}";
                                // 添加单条 model LIKE 模糊匹配子句
                                orClauses.Add($"model LIKE {paramName}");
                                // 将关键字内容绑定至参数
                                cmd.Parameters.AddWithValue(paramName, $"%{activeRules[ruleIndex].Keyword.Trim()}%");
                            }
                            // 将所有条件通过 OR 结合并包围后追加至 SQL
                            sb.Append($"AND ({string.Join(" OR ", orClauses)}) ");
                        }
                    }

                    // 排序并限制返回条数 (优先按电流大小升序排序)
                    sb.Append($"ORDER BY CASE WHEN current IS NOT NULL THEN current ELSE 999999 END ASC, id ASC LIMIT {Math.Max(maxResults, 100)};");
                    cmd.CommandText = sb.ToString();

                    // 执行主要条件查询
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            result.Add(MapReaderToDto(reader));
                        }
                    }

                    // 8. 智能降级机制：当用户主动在搜索框输入了关键字，但由于单元格带入的名称等其他约束导致 0 命中时，自动按用户输入的关键字在当前品牌下检索
                    if (result.Count == 0 && !string.IsNullOrWhiteSpace(searchKeyword))
                    {
                        var fallbackSb = new StringBuilder(@"
                            SELECT id, brand, name, model, price, remark, param1, param2, current, poles, tripping, order_number, ics, frame_current, series 
                            FROM components 
                            WHERE 1=1 
                        ");
                        using var fallbackCmd = new SQLiteCommand(conn);
                        // 降级检索同样支持多品牌过滤
                        if (cleanBrands.Count == 1)
                        {
                            fallbackSb.Append("AND brand = @fbBrand ");
                            fallbackCmd.Parameters.AddWithValue("@fbBrand", cleanBrands[0]);
                        }
                        else if (cleanBrands.Count > 1)
                        {
                            var fbBrandParamNames = new List<string>();
                            for (int bi = 0; bi < cleanBrands.Count; bi++)
                            {
                                string pName = $"@fbBrand{bi}";
                                fbBrandParamNames.Add(pName);
                                fallbackCmd.Parameters.AddWithValue(pName, cleanBrands[bi]);
                            }
                            fallbackSb.Append($"AND brand IN ({string.Join(", ", fbBrandParamNames)}) ");
                        }
                        string kw = searchKeyword!.Trim();
                        fallbackSb.Append("AND (model LIKE @fbKw OR name LIKE @fbKw OR series LIKE @fbKw OR param1 LIKE @fbKw OR remark LIKE @fbKw OR order_number LIKE @fbKw) ");
                        fallbackCmd.Parameters.AddWithValue("@fbKw", $"%{kw}%");

                        // 必含规则约束 (多条规则间为 OR 或关系，满足任一关键字即可)
                        if (mustContainRules != null && mustContainRules.Count > 0)
                        {
                            // 筛选已启用且关键字非空白的约束项
                            var fbActiveRules = mustContainRules
                                .Where(r => r.Enabled && !string.IsNullOrWhiteSpace(r.Keyword))
                                .ToList();

                            // 仅当存在生效规则时组装降级 OR 语句
                            if (fbActiveRules.Count > 0)
                            {
                                // 构造降级 OR 条件子句集合
                                var fbOrClauses = new List<string>();
                                // 遍历添加降级 SQL 参数
                                for (int ruleIdx = 0; ruleIdx < fbActiveRules.Count; ruleIdx++)
                                {
                                    // 生成独立参数名称
                                    string paramName = $"@fbRule_{ruleIdx}";
                                    // 添加 model LIKE 条件
                                    fbOrClauses.Add($"model LIKE {paramName}");
                                    // 绑定降级模糊查询参数值
                                    fallbackCmd.Parameters.AddWithValue(paramName, $"%{fbActiveRules[ruleIdx].Keyword.Trim()}%");
                                }
                                // 将所有条件通过 OR 结合并追加至降级 SQL
                                fallbackSb.Append($"AND ({string.Join(" OR ", fbOrClauses)}) ");
                            }
                        }

                        fallbackSb.Append($"ORDER BY CASE WHEN current IS NOT NULL THEN current ELSE 999999 END ASC, id ASC LIMIT {Math.Max(maxResults, 100)};");
                        fallbackCmd.CommandText = fallbackSb.ToString();

                        using var fbReader = fallbackCmd.ExecuteReader();
                        while (fbReader.Read())
                        {
                            result.Add(MapReaderToDto(fbReader));
                        }
                    }

                    // 9. 内存级精确过滤与按电流大小升序排序 (确保结果集严格按电流升序呈现)
                    if (parsedCurrent.HasValue)
                    {
                        int targetCurVal = parsedCurrent.Value;
                        result = result
                            .Where(it => (it.Current ?? ExtractIntegerCurrent(it.Model) ?? 0) >= targetCurVal)
                            .OrderBy(it => it.Current ?? ExtractIntegerCurrent(it.Model) ?? int.MaxValue)
                            .ThenBy(it => it.Price)
                            .ThenBy(it => it.Id)
                            .Take(maxResults)
                            .ToList();
                    }
                    else
                    {
                        result = result
                            .OrderBy(it => it.Current ?? ExtractIntegerCurrent(it.Model) ?? int.MaxValue)
                            .ThenBy(it => it.Price)
                            .ThenBy(it => it.Id)
                            .Take(maxResults)
                            .ToList();
                    }
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[PersonalDb] SearchComponents 异常: {ex.Message}");
            }

            return result;
        }

        /// <summary>
        /// 根据品牌与型号规格在本地 SQLite 数据库中检索已存在的元器件记录 (同品牌下型号必须唯一)
        /// </summary>
        /// <param name="brand">所属品牌</param>
        /// <param name="model">规格型号</param>
        /// <returns>若存在返回实体 DTO，不存在返回 null</returns>
        public static ComponentApiDto? FindExistingComponent(string? brand, string? model)
        {
            // 防御空值参数校验
            if (string.IsNullOrWhiteSpace(brand) || string.IsNullOrWhiteSpace(model))
            {
                // 空参数直接返回不存在
                return null;
            }

            try
            {
                // 获取本地数据库连接串
                string connStr = GetConnectionString();
                // 加线程锁保证 SQLite 并发安全
                lock (_dbLock)
                {
                    // 打开数据库连接
                    using var conn = new SQLiteConnection(connStr);
                    conn.Open();
                    // 构造查询语句，严格精确匹配品牌与型号规格 (不区分大小写)
                    string sql = @"
                        SELECT id, brand, original_id, name, series, model, price, remark, param1, param2, current, poles, tripping, order_number, ics, frame_current 
                        FROM components 
                        WHERE UPPER(TRIM(brand)) = UPPER(TRIM(@brand)) 
                          AND UPPER(TRIM(model)) = UPPER(TRIM(@model)) 
                        LIMIT 1;";
                    using var cmd = new SQLiteCommand(sql, conn);
                    // 绑定品牌与型号过滤参数
                    cmd.Parameters.AddWithValue("@brand", brand.Trim());
                    cmd.Parameters.AddWithValue("@model", model.Trim());
                    // 执行数据读取
                    using var reader = cmd.ExecuteReader();
                    // 若存在匹配记录
                    if (reader.Read())
                    {
                        // 组装并返回 DTO 实体
                        return new ComponentApiDto
                        {
                            Id = Convert.ToInt32(reader["id"]),
                            Brand = Convert.ToString(reader["brand"]) ?? string.Empty,
                            Name = Convert.ToString(reader["name"]) ?? string.Empty,
                            // 映射产品系列字段
                            Series = Convert.ToString(reader["series"]),
                            Model = Convert.ToString(reader["model"]) ?? string.Empty,
                            Price = Convert.ToDecimal(reader["price"]),
                            Remark = Convert.ToString(reader["remark"]),
                            Param1 = Convert.ToString(reader["param1"]),
                            Param2 = Convert.ToString(reader["param2"]),
                            Current = reader["current"] == DBNull.Value ? null : Convert.ToInt32(reader["current"]),
                            Poles = Convert.ToString(reader["poles"]),
                            Tripping = Convert.ToString(reader["tripping"]),
                            // 映射订货号字段
                            OrderNumber = Convert.ToString(reader["order_number"]),
                            // 映射 Ics 分断能力字段
                            Ics = Convert.ToString(reader["ics"]),
                            // 映射壳架电流字段
                            FrameCurrent = reader["frame_current"] == DBNull.Value ? null : Convert.ToInt32(reader["frame_current"])
                        };
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录检索异常日志
                LogHelper.WriteLog($"[PersonalDb] FindExistingComponent 异常: {ex.Message}");
            }
            // 默认返回 null
            return null;
        }

        /// <summary>
        /// 批量新增元器件至本地个人物料库 (采用事务高速插入)
        /// </summary>
        /// <param name="requests">新增请求列表</param>
        /// <returns>新增成功并填充了自增 ID 的实体列表</returns>
        public static List<ComponentApiDto> CreateComponents(List<CreateComponentApiRequest> requests)
        {
            var createdList = new List<ComponentApiDto>();
            if (requests == null || requests.Count == 0) return createdList;

            try
            {
                string connStr = GetConnectionString();
                lock (_dbLock)
                {
                    using var conn = new SQLiteConnection(connStr);
                    conn.Open();
                    // 开启事务极速批处理
                    using var trans = conn.BeginTransaction();

                    string insertSql = @"
                        INSERT INTO components (brand, name, series, model, price, remark, param1, param2, current, frame_current, poles, tripping, order_number, ics, created_at, updated_at) 
                        VALUES (@brand, @name, @series, @model, @price, @remark, @param1, @param2, @current, @frame_current, @poles, @tripping, @order_number, @ics, @created_at, @updated_at);
                        SELECT last_insert_rowid();
                    ";

                    string nowIso = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");

                    foreach (var req in requests)
                    {
                        // 插入前检查同品牌下是否已存在该型号规格 (保证唯一性不能重复)
                        string checkSql = "SELECT id FROM components WHERE UPPER(TRIM(brand)) = UPPER(TRIM(@brand)) AND UPPER(TRIM(model)) = UPPER(TRIM(@model)) LIMIT 1;";
                        using (var checkCmd = new SQLiteCommand(checkSql, conn, trans))
                        {
                            checkCmd.Parameters.AddWithValue("@brand", req.Brand?.Trim() ?? "通用"); // --硬编码-- 默认品牌
                            checkCmd.Parameters.AddWithValue("@model", req.Model?.Trim() ?? string.Empty);
                            object? existingObj = checkCmd.ExecuteScalar();
                            if (existingObj != null && existingObj != DBNull.Value)
                            {
                                // 若同品牌已存在相同型号，跳过新增以防重复
                                continue;
                            }
                        }

                        using var cmd = new SQLiteCommand(insertSql, conn, trans);
                        cmd.Parameters.AddWithValue("@brand", req.Brand?.Trim() ?? "通用"); // --硬编码-- 默认品牌
                        cmd.Parameters.AddWithValue("@name", req.Name?.Trim() ?? string.Empty);
                        // 绑定产品系列参数
                        cmd.Parameters.AddWithValue("@series", req.Series?.Trim() ?? string.Empty);
                        cmd.Parameters.AddWithValue("@model", req.Model?.Trim() ?? string.Empty);
                        cmd.Parameters.AddWithValue("@price", Convert.ToDouble(req.Price));
                        cmd.Parameters.AddWithValue("@remark", req.Remark ?? string.Empty);
                        cmd.Parameters.AddWithValue("@param1", req.Param1 ?? string.Empty);
                        cmd.Parameters.AddWithValue("@param2", req.Param2 ?? string.Empty);
                        cmd.Parameters.AddWithValue("@current", (object?)req.Current ?? DBNull.Value);
                        // 绑定壳架电流整型参数
                        cmd.Parameters.AddWithValue("@frame_current", (object?)req.FrameCurrent ?? DBNull.Value);
                        cmd.Parameters.AddWithValue("@poles", req.Poles ?? string.Empty);
                        cmd.Parameters.AddWithValue("@tripping", req.Tripping ?? string.Empty);
                        // 绑定订货号参数
                        cmd.Parameters.AddWithValue("@order_number", req.OrderNumber ?? string.Empty);
                        // 绑定 Ics 分断能力参数
                        cmd.Parameters.AddWithValue("@ics", req.Ics ?? string.Empty);
                        cmd.Parameters.AddWithValue("@created_at", nowIso);
                        cmd.Parameters.AddWithValue("@updated_at", nowIso);

                        // 获取刚插入的主键自增 ID
                        long newId = (long)cmd.ExecuteScalar();

                        createdList.Add(new ComponentApiDto
                        {
                            Id = (int)newId,
                            Brand = req.Brand,
                            Name = req.Name,
                            // 填充返回的产品系列
                            Series = req.Series,
                            Model = req.Model,
                            Price = req.Price,
                            Remark = req.Remark,
                            Param1 = req.Param1,
                            Param2 = req.Param2,
                            Current = req.Current,
                            // 填充返回的壳架电流
                            FrameCurrent = req.FrameCurrent,
                            Poles = req.Poles,
                            Tripping = req.Tripping,
                            // 填充返回的订货号
                            OrderNumber = req.OrderNumber,
                            // 填充返回的 Ics 分断能力
                            Ics = req.Ics
                        });
                    }

                    // 提交事务
                    trans.Commit();
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[PersonalDb] CreateComponents 异常: {ex.Message}");
            }

            return createdList;
        }

        /// <summary>
        /// 批量更新本地个人物料库元器件 (采用事务批量执行)
        /// </summary>
        /// <param name="requests">待更新列表</param>
        /// <returns>成功更新的行数</returns>
        public static int UpdateComponents(List<UpdateComponentApiRequest> requests)
        {
            if (requests == null || requests.Count == 0) return 0;
            int updatedCount = 0;

            try
            {
                string connStr = GetConnectionString();
                lock (_dbLock)
                {
                    using var conn = new SQLiteConnection(connStr);
                    conn.Open();
                    using var trans = conn.BeginTransaction();

                    string updateSql = @"
                        UPDATE components 
                        SET brand = @brand,
                            name = @name,
                            series = @series,
                            model = @model,
                            price = @price,
                            remark = @remark,
                            param1 = @param1,
                            param2 = @param2,
                            current = @current,
                            frame_current = @frame_current,
                            poles = @poles,
                            tripping = @tripping,
                            order_number = @order_number,
                            ics = @ics,
                            updated_at = @updated_at 
                        WHERE id = @id;
                    ";

                    string nowIso = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");

                    foreach (var req in requests)
                    {
                        using var cmd = new SQLiteCommand(updateSql, conn, trans);
                        cmd.Parameters.AddWithValue("@id", req.Id);
                        cmd.Parameters.AddWithValue("@brand", req.Brand?.Trim() ?? "通用");
                        cmd.Parameters.AddWithValue("@name", req.Name?.Trim() ?? string.Empty);
                        // 绑定产品系列参数
                        cmd.Parameters.AddWithValue("@series", req.Series?.Trim() ?? string.Empty);
                        cmd.Parameters.AddWithValue("@model", req.Model?.Trim() ?? string.Empty);
                        cmd.Parameters.AddWithValue("@price", Convert.ToDouble(req.Price ?? 0m));
                        cmd.Parameters.AddWithValue("@remark", req.Remark ?? string.Empty);
                        cmd.Parameters.AddWithValue("@param1", req.Param1 ?? string.Empty);
                        cmd.Parameters.AddWithValue("@param2", req.Param2 ?? string.Empty);
                        cmd.Parameters.AddWithValue("@current", (object?)req.Current ?? DBNull.Value);
                        // 绑定壳架电流整型参数
                        cmd.Parameters.AddWithValue("@frame_current", (object?)req.FrameCurrent ?? DBNull.Value);
                        cmd.Parameters.AddWithValue("@poles", req.Poles ?? string.Empty);
                        cmd.Parameters.AddWithValue("@tripping", req.Tripping ?? string.Empty);
                        // 绑定更新订货号参数
                        cmd.Parameters.AddWithValue("@order_number", req.OrderNumber ?? string.Empty);
                        // 绑定更新 Ics 分断能力参数
                        cmd.Parameters.AddWithValue("@ics", req.Ics ?? string.Empty);
                        cmd.Parameters.AddWithValue("@updated_at", nowIso);

                        int rows = cmd.ExecuteNonQuery();
                        if (rows > 0) updatedCount++;
                    }

                    trans.Commit();
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[PersonalDb] UpdateComponents 异常: {ex.Message}");
            }

            return updatedCount;
        }

        /// <summary>
        /// 根据主键 ID 列表从本地个人物料库批量物理删除
        /// </summary>
        /// <param name="ids">待删除 ID 列表</param>
        /// <returns>成功删除的行数</returns>
        public static int DeleteComponents(List<int> ids)
        {
            if (ids == null || ids.Count == 0) return 0;
            int deletedCount = 0;

            try
            {
                string connStr = GetConnectionString();
                lock (_dbLock)
                {
                    using var conn = new SQLiteConnection(connStr);
                    conn.Open();
                    using var trans = conn.BeginTransaction();

                    // 分块执行删除 (防范 IN 条件参数过长)
                    const int batchSize = 100;
                    for (int i = 0; i < ids.Count; i += batchSize)
                    {
                        var chunk = ids.Skip(i).Take(batchSize).ToList();
                        string inClause = string.Join(",", chunk);
                        string sql = $"DELETE FROM components WHERE id IN ({inClause});";

                        using var cmd = new SQLiteCommand(sql, conn, trans);
                        deletedCount += cmd.ExecuteNonQuery();
                    }

                    trans.Commit();
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[PersonalDb] DeleteComponents 异常: {ex.Message}");
            }

            return deletedCount;
        }

        /// <summary>
        /// 查询配套附件 (根据品牌、名称及 param1='附件' 与 param2 型号适配查询)
        /// </summary>
        public static List<ComponentApiDto> GetAttachments(string? brand, string? name, string? model)
        {
            var result = new List<ComponentApiDto>();
            try
            {
                string connStr = GetConnectionString();
                lock (_dbLock)
                {
                    using var conn = new SQLiteConnection(connStr);
                    conn.Open();

                    // 新规范: 附件标记从扩展参数1移至极数(poles) --硬编码: 附件标识--
                    string sql = @"
                        SELECT id, brand, name, model, price, remark, param1, param2, current, poles, tripping, order_number, ics, frame_current, series 
                        FROM components 
                        WHERE brand = @brand AND poles = '附件' 
                        ORDER BY id DESC;
                    "; // --硬编码-- 附件筛选条件

                    using var cmd = new SQLiteCommand(sql, conn);
                    cmd.Parameters.AddWithValue("@brand", brand?.Trim() ?? string.Empty);

                    using var reader = cmd.ExecuteReader();
                    while (reader.Read())
                    {
                        var item = MapReaderToDto(reader);
                        // 新规范: 若指定了本体型号且附件 remark(备注列) 声明了适用型号，则进行内存包含比对
                        if (!string.IsNullOrWhiteSpace(model) && !string.IsNullOrWhiteSpace(item.Remark))
                        {
                            // 提取主体型号文本并去除首尾空格
                            string targetModel = model!.Trim();
                            // 若当前型号已包含“+”累加附件标记 (如 "DZ47s-63 +MX3脱扣器")，剥离出核心主体型号
                            if (targetModel.Contains("+"))
                            {
                                // 截取加号之前的主体型号
                                targetModel = targetModel.Substring(0, targetModel.IndexOf('+')).Trim();
                            }

                            // 拆分备注中用逗号或分号分隔的适用主体型号代号
                            var allowedModels = item.Remark!.Split(new[] { ',', ';', '，', '；' }, StringSplitOptions.RemoveEmptyEntries);
                            // 若主体型号与任一适用代号双向包含命中，则加入匹配结果列表
                            if (allowedModels.Any(m => 
                            {
                                // 获取单条适用代号并剔除空白字符
                                string trimM = m.Trim();
                                // 空白项直接跳过
                                if (string.IsNullOrEmpty(trimM)) return false;
                                // 双向包含比对：主体型号包含代号 或 代号包含主体型号
                                return targetModel.IndexOf(trimM, StringComparison.OrdinalIgnoreCase) >= 0
                                    || trimM.IndexOf(targetModel, StringComparison.OrdinalIgnoreCase) >= 0;
                            }))
                            {
                                // 命中则添加至结果集
                                result.Add(item);
                            }
                        }
                        else
                        {
                            // 若未指定主体型号或未限制适用型号，则直接加入结果集
                            result.Add(item);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[PersonalDb] GetAttachments 异常: {ex.Message}");
            }

            return result;
        }

        /// <summary>
        /// 从 IDataReader 安全映射为 ComponentApiDto 实体
        /// </summary>
        private static ComponentApiDto MapReaderToDto(IDataReader reader)
        {
            return new ComponentApiDto
            {
                Id = reader.IsDBNull(0) ? 0 : Convert.ToInt32(reader.GetInt64(0)),
                Brand = reader.IsDBNull(1) ? string.Empty : reader.GetString(1),
                Name = reader.IsDBNull(2) ? string.Empty : reader.GetString(2),
                Model = reader.IsDBNull(3) ? string.Empty : reader.GetString(3),
                Price = reader.IsDBNull(4) ? 0.00m : Convert.ToDecimal(reader.GetDouble(4)),
                Remark = reader.IsDBNull(5) ? string.Empty : reader.GetString(5),
                Param1 = reader.IsDBNull(6) ? string.Empty : reader.GetString(6),
                Param2 = reader.IsDBNull(7) ? string.Empty : reader.GetString(7),
                Current = reader.IsDBNull(8) ? null : (int?)reader.GetInt32(8),
                Poles = reader.IsDBNull(9) ? string.Empty : reader.GetString(9),
                Tripping = reader.IsDBNull(10) ? string.Empty : reader.GetString(10),
                // 提取订货号 (若字段存在)
                OrderNumber = reader.FieldCount > 11 && !reader.IsDBNull(11) ? reader.GetString(11) : string.Empty,
                // 提取 Ics 分断能力 (若字段存在)
                Ics = reader.FieldCount > 12 && !reader.IsDBNull(12) ? reader.GetString(12) : string.Empty,
                // 提取壳架电流整型值 (若字段存在)
                FrameCurrent = reader.FieldCount > 13 && !reader.IsDBNull(13) ? (int?)reader.GetInt32(13) : null,
                // 提取产品系列文本 (若字段存在)
                Series = reader.FieldCount > 14 && !reader.IsDBNull(14) ? reader.GetString(14) : string.Empty
            };
        }

        /// <summary>
        /// 从电流字符串中提取纯数字整型 (如 "32A", "100A", "≥225", "32" ➔ 32)
        /// </summary>
        private static int? ExtractIntegerCurrent(string? currentStr)
        {
            if (string.IsNullOrWhiteSpace(currentStr)) return null;
            // 清洗字符串并去除可能存在的符号与单位
            string clean = currentStr.Trim().ToUpper();
            // 剥离可能存在的比较符或空格 (如 "≥225", ">=225", ">225")
            clean = clean.TrimStart('≥', '>', '=', ' ');
            if (clean.EndsWith("A"))
            {
                clean = clean.Substring(0, clean.Length - 1).Trim();
            }
            if (int.TryParse(clean, out int curVal)) return curVal;
            if (double.TryParse(clean, out double dVal)) return (int)Math.Round(dVal);

            // 正则匹配型号文本中的电流数字 (如 CDQ1s-100/4P 32A 或 /100A)
            var m = System.Text.RegularExpressions.Regex.Match(currentStr, @"(\d+)\s*A\b", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            if (m.Success && int.TryParse(m.Groups[1].Value, out int regCur))
            {
                return regCur;
            }

            return null;
        }

        /// <summary>
        /// 规范化极数入参 (数据库中存储的是 "4", "3", "2", "1" 等，剥离末尾的 P 字符)
        /// </summary>
        private static string NormalizePolesParam(string? poleStr)
        {
            if (string.IsNullOrWhiteSpace(poleStr)) return string.Empty;
            string clean = poleStr.Trim().ToUpper();
            if (clean.EndsWith("P") && clean.Length > 1)
            {
                clean = clean.Substring(0, clean.Length - 1).Trim();
            }
            return clean;
        }
    }
}
