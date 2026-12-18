using System;
using System.Text.Json;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo.Controllers
{
    /// <summary>
    /// 按目标表调价控制器：负责 WebView2 前端 IPC JSON 解析与服务层调度
    /// </summary>
    public class TargetPriceAdjustController
    {
        // 统一小驼峰 JSON 序列化选项
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = false
        };

        /// <summary>
        /// 获取初始化工作表清单与持久化配置
        /// </summary>
        public string GetInitData()
        {
            try
            {
                var data = ExcelServices.GetTargetPriceAdjustInitData();
                return JsonSerializer.Serialize(new { action = "onInitData", data }, JsonOptions);
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[TargetPriceAdjustController] GetInitData 异常: {ex.Message}");
                return JsonSerializer.Serialize(new
                {
                    action = "onInitData",
                    data = new TargetPriceAdjustInitData { Success = false, Message = $"初始化失败: {ex.Message}" }
                }, JsonOptions);
            }
        }

        /// <summary>
        /// 保存用户自定义规则与列配置到本地
        /// </summary>
        public string SaveConfig(string requestJson)
        {
            try
            {
                using var doc = JsonDocument.Parse(requestJson);
                TargetPriceAdjustConfig? cfg = null;
                if (doc.RootElement.TryGetProperty("config", out var cfgEl))
                {
                    cfg = JsonSerializer.Deserialize<TargetPriceAdjustConfig>(cfgEl.GetRawText(), JsonOptions);
                }

                bool ok = cfg != null && ExcelServices.SaveTargetPriceAdjustConfig(cfg);
                return JsonSerializer.Serialize(new
                {
                    action = "onConfigSaved",
                    data = new { success = ok, message = ok ? "规则配置已保存" : "保存规则配置失败" }
                }, JsonOptions);
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[TargetPriceAdjustController] SaveConfig 异常: {ex.Message}");
                return JsonSerializer.Serialize(new
                {
                    action = "onConfigSaved",
                    data = new { success = false, message = $"保存配置失败: {ex.Message}" }
                }, JsonOptions);
            }
        }

        /// <summary>
        /// 重置规则为系统默认（人工费/辅材/箱体）
        /// </summary>
        public string ResetConfig()
        {
            try
            {
                var cfg = ExcelServices.ResetTargetPriceAdjustConfig();
                return JsonSerializer.Serialize(new
                {
                    action = "onConfigReset",
                    data = new { success = true, config = cfg, message = "已恢复默认可调行规则" }
                }, JsonOptions);
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[TargetPriceAdjustController] ResetConfig 异常: {ex.Message}");
                return JsonSerializer.Serialize(new
                {
                    action = "onConfigReset",
                    data = new { success = false, message = $"恢复默认失败: {ex.Message}" }
                }, JsonOptions);
            }
        }

        /// <summary>
        /// 执行只读预览测算与前置体检
        /// </summary>
        public string Preview(string requestJson)
        {
            try
            {
                var req = ExtractRequest(requestJson);
                if (req == null)
                {
                    return JsonSerializer.Serialize(new
                    {
                        action = "onPreviewResult",
                        data = new TargetPriceAdjustResult { Success = false, Message = "请求参数解析失败" }
                    }, JsonOptions);
                }

                var result = ExcelServices.PreviewTargetPriceAdjust(req);
                return JsonSerializer.Serialize(new { action = "onPreviewResult", data = result }, JsonOptions);
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[TargetPriceAdjustController] Preview 异常: {ex.Message}");
                return JsonSerializer.Serialize(new
                {
                    action = "onPreviewResult",
                    data = new TargetPriceAdjustResult { Success = false, Message = $"预览测算失败: {ex.Message}" }
                }, JsonOptions);
            }
        }

        /// <summary>
        /// 执行另存副本调价与报告生成
        /// </summary>
        public string Execute(string requestJson)
        {
            try
            {
                var req = ExtractRequest(requestJson);
                if (req == null)
                {
                    return JsonSerializer.Serialize(new
                    {
                        action = "onExecuteResult",
                        data = new TargetPriceAdjustResult { Success = false, Message = "请求参数解析失败" }
                    }, JsonOptions);
                }

                var result = ExcelServices.ExecuteTargetPriceAdjust(req);
                return JsonSerializer.Serialize(new { action = "onExecuteResult", data = result }, JsonOptions);
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[TargetPriceAdjustController] Execute 异常: {ex.Message}");
                return JsonSerializer.Serialize(new
                {
                    action = "onExecuteResult",
                    data = new TargetPriceAdjustResult { Success = false, Message = $"执行调价失败: {ex.Message}" }
                }, JsonOptions);
            }
        }

        /// <summary>
        /// 跳转定位至 Excel 指定工作表与单元格
        /// </summary>
        public string LocateCell(string requestJson)
        {
            try
            {
                using var doc = JsonDocument.Parse(requestJson);
                string sheet = doc.RootElement.TryGetProperty("sheetName", out var sEl) ? sEl.GetString() ?? "" : "";
                string cell = doc.RootElement.TryGetProperty("cellAddress", out var cEl) ? cEl.GetString() ?? "" : "";
                bool ok = ExcelServices.LocateTargetPriceCell(sheet, cell);
                return JsonSerializer.Serialize(new { action = "onLocateResult", data = new { success = ok } }, JsonOptions);
            }
            catch
            {
                return JsonSerializer.Serialize(new { action = "onLocateResult", data = new { success = false } }, JsonOptions);
            }
        }

        /// <summary>
        /// 兼容顶层字段或 payload 字段反序列化请求实体
        /// </summary>
        private static TargetPriceAdjustRequest? ExtractRequest(string requestJson)
        {
            using var doc = JsonDocument.Parse(requestJson);
            if (doc.RootElement.TryGetProperty("payload", out var payloadEl))
            {
                return JsonSerializer.Deserialize<TargetPriceAdjustRequest>(payloadEl.GetRawText(), JsonOptions);
            }
            return JsonSerializer.Deserialize<TargetPriceAdjustRequest>(requestJson, JsonOptions);
        }
    }
}
