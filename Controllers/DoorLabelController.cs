using System.Collections.Generic;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo.Controllers
{
    /// <summary>
    /// 门板标签统计业务控制器
    /// 充当前端 Vue 3 向导界面与 ExcelServices 业务逻辑层之间的轻量解耦中介
    /// </summary>
    public class DoorLabelController
    {
        // 声明门板标签向导窗体宿主引用
        private readonly Forms.DoorLabelForm _form;

        /// <summary>
        /// 构造函数：注入门板标签向导窗体引用
        /// </summary>
        /// <param name="form">门板标签分类选择向导窗体实例</param>
        public DoorLabelController(Forms.DoorLabelForm form)
        {
            // 保存宿主窗体引用
            _form = form;
        }

        /// <summary>
        /// 获取门板标签统计初始化数据（包含有效分类明细表清单、项目名称与已有表状态）
        /// </summary>
        /// <returns>门板标签统计初始化数据模型</returns>
        public DoorLabelInitDataDto GetInitData()
        {
            // 委托公共服务扫描当前活动工作簿
            return ExcelServices.GetDoorLabelInitData();
        }

        /// <summary>
        /// 执行门板标签统计导出业务
        /// </summary>
        /// <param name="selectedCategorySheets">前端勾选的分类工作表名称集合</param>
        /// <returns>导出执行结果</returns>
        public DoorLabelExportResult ExportDoorLabels(List<string> selectedCategorySheets)
        {
            // 委托 ExcelServices 执行静默统计、模板克隆与二维矩阵导出
            return ExcelServices.ExportDoorLabelsToCurrentWorkbook(selectedCategorySheets);
        }
    }
}
