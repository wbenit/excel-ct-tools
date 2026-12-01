using System.Collections.Generic;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo.Controllers
{
    /// <summary>
    /// 二次元器件汇总业务控制器
    /// 充当前端 Vue 3 向导界面与 ExcelServices 业务逻辑层之间的轻量解耦中介
    /// </summary>
    public class SecondaryComponentSummaryController
    {
        // 声明二次元器件汇总向导窗体宿主引用
        private readonly Forms.SecondaryComponentSummaryForm _form;

        /// <summary>
        /// 构造函数：注入向导窗体宿主引用
        /// </summary>
        /// <param name="form">二次元器件汇总向导窗体实例</param>
        public SecondaryComponentSummaryController(Forms.SecondaryComponentSummaryForm form)
        {
            // 保存宿主窗体引用
            _form = form;
        }

        /// <summary>
        /// 获取二次元器件汇总向导初始化数据（有效分类列表、项目名称及已有表状态）
        /// </summary>
        /// <returns>初始化数据 DTO 模型</returns>
        public SecondaryComponentSummaryInitDataDto GetInitData()
        {
            // 委托公共业务服务扫描当前活动工作簿
            return ExcelServices.GetSecondaryComponentSummaryInitData();
        }

        /// <summary>
        /// 执行二次元器件汇总导出业务
        /// </summary>
        /// <param name="selectedCategorySheets">勾选的分类工作表名称集合</param>
        /// <param name="sortBy">排序策略: brand_name_model 或 name_model</param>
        /// <returns>导出执行结果对象</returns>
        public SecondaryComponentSummaryExportResult ExportSummary(List<string> selectedCategorySheets, string sortBy = "brand_name_model")
        {
            // 委托 ExcelServices 执行静默展开、聚合与模板克隆导出
            return ExcelServices.ExportSecondaryComponentsToCurrentWorkbook(selectedCategorySheets, sortBy);
        }
    }
}
