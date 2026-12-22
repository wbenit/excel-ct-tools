using System;
using System.Collections.Concurrent;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using ExcelDna.Integration.CustomUI;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Ribbon GUI 界面控制器，负责自定义选项卡与 Excel 菜单回调交互
    /// </summary>
    [ComVisible(true)]
    // 特别标注加壳特性：排除类与回调方法的名称重命名混淆，确保商业加壳后 Ribbon XML 反射调用不受影响
    [Obfuscation(Exclude = true, ApplyToMembers = true)]
    public class RibbonController : ExcelRibbon
    {
        // 缓存 Ribbon UI 控制接口句柄
        private IRibbonUI? _ribbon;
        // 静态缓存 Ribbon UI 控制接口，支持跨类触发 Ribbon 状态重绘
        private static IRibbonUI? _ribbonInstance;
        // 标记是否已订阅授权会话变更事件，防止重复挂载
        private static bool _authEventSubscribed;
        // 缓存已解码的 Ribbon 图标位图（与 xingren-portal 同源 SVG 渲染的 64x64 透明 PNG）
        private static readonly ConcurrentDictionary<string, Bitmap> _ribbonIconCache = new(StringComparer.OrdinalIgnoreCase);
        // 缓存当前程序集内所有 RibbonIcons 嵌入资源清单名
        private static readonly Lazy<string[]> _embeddedIconResourceNames = new(() =>
            Assembly.GetExecutingAssembly()
                .GetManifestResourceNames()
                .Where(n => n.IndexOf(".RibbonIcons.", StringComparison.OrdinalIgnoreCase) >= 0 &&
                            n.EndsWith(".png", StringComparison.OrdinalIgnoreCase))
                .ToArray());

        /// <summary>
        /// CustomUI loadImage 统一回调：按图标名称从嵌入资源加载与官网 1:1 一致的 PNG 位图
        /// </summary>
        public Bitmap? OnLoadImage(string imageName)
        {
            if (string.IsNullOrWhiteSpace(imageName)) return null;
            if (_ribbonIconCache.TryGetValue(imageName, out var cached)) return cached;

            try
            {
                string suffix = $".RibbonIcons.{imageName}.png";
                string? resName = _embeddedIconResourceNames.Value
                    .FirstOrDefault(n => n.EndsWith(suffix, StringComparison.OrdinalIgnoreCase));
                if (string.IsNullOrEmpty(resName)) return null;

                using Stream? stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(resName);
                if (stream == null) return null;

                using var ms = new MemoryStream();
                stream.CopyTo(ms);
                ms.Position = 0;
                using var tempBmp = new Bitmap(ms);
                // 克隆为独立 GDI+ Bitmap，避免底层流释放后绘制异常
                var standaloneBmp = new Bitmap(tempBmp);
                _ribbonIconCache[imageName] = standaloneBmp;
                return standaloneBmp;
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// 全局静态触发 Ribbon 界面状态刷新
        /// </summary>
        public static void InvalidateRibbon()
        {
            try
            {
                // 调用原生 Invalidate 刷新选项卡各控件状态
                _ribbonInstance?.Invalidate();
            }
            catch { }
        }

        /// <summary>
        /// 动态控制 Ribbon 两处「在线查价」按钮的可见性（仅白名单管理员可见）
        /// </summary>
        public bool GetOnlinePriceSearchVisible(IRibbonControl control)
        {
            // 读取受 ECDSA 签名租约保护的管理员权限标记，未登录或普通客户一律隐藏
            return Auth.PluginAuthService.Instance.IsCloudAdmin;
        }

        /// <summary>
        /// 授权会话变化回调：切回 Excel 主线程刷新 Ribbon 控件可见性
        /// </summary>
        private static void OnAuthSessionChangedForRibbon()
        {
            try
            {
                // 后台心跳线程可能触发此事件，统一排队至 Excel 主线程执行 Invalidate
                ExcelDna.Integration.ExcelAsyncUtil.QueueAsMacro(InvalidateRibbon);
            }
            catch
            {
                // 兜底直接调用刷新，避免异常阻断会话广播链路
                InvalidateRibbon();
            }
        }

        /// <summary>
        /// 重写 GetCustomUI 方法，返回 Excel 选项卡 UI 结构的 XML 源码
        /// </summary>
        public override string GetCustomUI(string ribbonId)
        {
            // 返回 100% 符合 Office CustomUI 规范的标准 Ribbon UI XML 定义
            return @"<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui' onLoad='OnRibbonLoad' loadImage='OnLoadImage'>
  <ribbon>
    <tabs>
      <tab id='tabDemo' label='XR成套报价'>
        <!-- 账户控件分组 -->
        <group id='grpAccount' label='账户'>
          <!-- “我的” 下拉菜单控件 (使用 Office 标准账户菜单图标 AccountMenu) -->
          <menu id='menuUser' label='我的' image='AccountMenu' size='large'>
            <!-- 企业设置按钮 (使用标准企业组织架构图标) -->
            <button id='btnEnterprise' label='企业设置' image='OrganizationChartLayoutStandard' onAction='OnMenuAction' />
            <!-- 我的资料按钮 (使用标准个人资料名片图标) -->
            <button id='btnProfile' label='我的资料' image='GroupPersonalInfo' onAction='OnMenuAction' />
            <!-- 分割线 -->
            <menuSeparator id='sepAccountAbout' />
            <!-- 关于与更新入口 (免授权放行) -->
            <button id='btnMenuAboutUpdate' label='关于与更新' image='SortUp' screentip='关于与更新' supertip='查看 XR成套报价/XR三箱/XR电气 本机与最新版本、更新日志与官方平台入口' onAction='OnMenuAction' />
          </menu>
        </group>
        <!-- “我的项目” 功能分组 -->
        <group id='grpProjects' label='我的项目'>
          <!-- 本机项目 (切换大按钮：动态呈现当前工作簿是否已收录在控制台表格中) -->
          <toggleButton id='tglLocalProject' label='本机项目' image='Folder' size='large' getPressed='GetLocalProjectPressed' onAction='OnLocalProjectToggleAction' screentip='本机项目 (本地文件管理控制台)' supertip='点击唤起本地文件管理控制台。若当前活动工作簿已在控制台表格中收录登记，此按钮将自动保持高亮按压状态。' />
          <!-- 云项目下拉菜单 -->
          <menu id='menuCloudProject' label='云项目' image='ServerProperties' size='large'>
            <!-- 绑定云端项目按钮 -->
            <button id='btnBindCloudProject' label='绑定云端项目...' image='ServerConnection' onAction='OnMenuAction' screentip='绑定云端项目' supertip='将当前 Excel 工作簿绑定至 DrawCode 云端工程项目，实现数据互联互通。' />
            <!-- 推送箱柜至云端按钮 -->
            <button id='btnSyncCabinetsToCloud' label='推送到云端箱柜...' image='ExportTextFile' onAction='OnMenuAction' screentip='推送到云端箱柜' supertip='将当前工程所有箱柜提取并直推同步至 DrawCode 云端系统图箱柜库，支持按 2-1 复合序号精准匹配并可选择覆盖。' />
          </menu>
          <!-- 快捷文件操作小按钮组 (垂直堆叠 2 个小图标：打开目录、复制) -->
          <box id='boxProjectFileQuickActions' boxStyle='vertical'>
            <!-- 打开目录小按钮 -->
            <button id='btnOpenWorkbookDir' label='打开目录' image='Folder' screentip='打开目录' supertip='在 Windows 资源管理器中打开当前打开文件的所在目录并选中该文件' onAction='OnMenuAction' />
            <!-- 保存并复制文件到剪贴板小按钮 -->
            <button id='btnSaveAndCopyWorkbook' label='复制' image='Copy' screentip='保存并复制文件' supertip='先保存当前打开的文件，再将文件本身复制到系统剪贴板' onAction='OnMenuAction' />
          </box>
        </group>
        <!-- ①建项目→ 功能分组 -->
        <group id='grpBuildProject' label='①建项目→'>
          <!-- 新建项目按钮 -->
          <button id='btnNewProject' label='新建项目' image='FileNew' size='large' onAction='OnMenuAction' />
          <!-- 分类功能按钮 (SplitButton 支持大图标与下拉菜单，完整对齐 ExWinner 布局) -->
          <splitButton id='splitCategory' size='large'>
            <!-- 顶部大图标一键直接触发新建分类 -->
            <button id='btnCategorySub' label='分类' image='GroupOutline' onAction='OnMenuAction' />
            <!-- 下拉菜单列表 (配置分组大纲图标) -->
            <menu id='menuCategory' label='分类' image='GroupOutline'>
              <!-- 1. 新建分类 -->
              <button id='btnNewCategory' label='新建分类' image='GroupOutline' onAction='OnMenuAction' />
              <!-- 2. 编辑分类 (使用标准设计编辑图标) -->
              <button id='btnEditCategory' label='编辑分类' image='DesignMode' onAction='OnMenuAction' />
              <!-- 3. 复制分类 -->
              <button id='btnCopyCategory' label='复制分类' image='Copy' onAction='OnMenuAction' />
              <!-- 4. 插入复制的分类 -->
              <button id='btnInsertCopiedCategory' label='插入复制的分类' image='Paste' onAction='OnMenuAction' />
              <!-- 5. 合并分类 -->
              <button id='btnMergeCategory' label='合并分类' image='MergeCells' screentip='合并分类' supertip='将指定分类的所有箱柜明细完整迁移合并到目标分类中，并自动更新项目汇总。' onAction='OnMenuAction' />
              <!-- 6. 删除分类 -->
              <button id='btnDeleteCategory' label='删除分类' image='Delete' onAction='OnMenuAction' />
              <!-- 分割线 -->
              <menuSeparator id='sepCategoryCleanup' />
              <!-- 7. 删除无数量的箱柜 -->
              <button id='btnDeleteZeroQuantityCabinets' label='删除无数量的箱柜' image='TableRowsDelete' screentip='删除无数量的箱柜' supertip='一键扫描当前分类表中顶部汇总行数量为 0 或未填写的箱柜，批量安全删除其汇总行、底表明细块及定义名称。' onAction='OnMenuAction' />
            </menu>
          </splitButton>
          <!-- 箱柜下拉菜单 -->
          <menu id='menuCabinet' label='箱柜' image='CreateForm' size='large'>
            <!-- 1. 新建箱柜按钮 -->
            <button id='btnNewCabinet' label='新建箱柜' image='CreateForm' onAction='OnMenuAction' />
            <!-- 2. 新建无明细箱柜按钮 (配置单行表格插入图标) -->
            <button id='btnNewCabinetNoDetail' label='新建无明细箱柜' image='TableInsert' onAction='OnMenuAction' />
            <!-- 3. 批建箱柜按钮 (配置多项表单批量创建图标) -->
            <button id='btnBatchNewCabinet' label='批建箱柜' image='CreateFormWithMultipleItems' onAction='OnMenuAction' />
            <!-- 4. 编辑箱柜信息按钮 (使用标准设计编辑图标) -->
            <button id='btnEditCabinet' label='编辑箱柜信息' image='DesignMode' onAction='OnMenuAction' />
            <!-- 5. 剪切箱柜按钮 -->
            <button id='btnCutCabinet' label='剪切箱柜' image='Cut' onAction='OnMenuAction' />
            <!-- 6. 复制箱柜按钮 -->
            <button id='btnCopyCabinet' label='复制箱柜' image='Copy' onAction='OnMenuAction' />
            <!-- 7. 插入复制的箱柜按钮 -->
            <button id='btnInsertCopiedCabinet' label='插入复制的箱柜' image='Paste' onAction='OnMenuAction' />
            <!-- 8. 删除箱柜按钮 -->
            <button id='btnDeleteCabinet' label='删除箱柜' image='Delete' onAction='OnMenuAction' />
            <!-- 9. 箱柜调序按钮 (使用标准升序排序图标) -->
            <button id='btnReorderCabinet' label='箱柜调序' image='SortUp' onAction='OnMenuAction' />
            <!-- 10. 导入箱柜BOM按钮 -->
            <button id='btnImportCabinetBOM' label='导入箱柜BOM' image='ImportTextFile' onAction='OnMenuAction' />
            <!-- 11. 智能导入箱柜BOM按钮 (使用标准XML导入图标) -->
            <button id='btnSmartImportCabinetBOM' label='智能导入箱柜BOM' image='XmlImport' onAction='OnMenuAction' />
            <!-- 12. 推送箱柜至云端系统图库按钮 -->
            <button id='btnSyncCabinetsToCloudMenu' label='推送到云端箱柜...' image='ExportTextFile' onAction='OnMenuAction' screentip='推送到云端箱柜' supertip='将当前工程所有箱柜提取并直推同步至 DrawCode 云端系统图箱柜库，支持按 2-1 复合序号精准匹配并可选择覆盖。' />
          </menu>
        </group>
        <!-- ②录元件 功能分组 -->
        <group id='grpInputComponents' label='②录元件'>
          <!-- 云方案按钮 -->
          <button id='btnCloudSolution' label='云方案' image='ServerProperties' size='large' onAction='OnMenuAction' />
          <!-- 云物料功能按钮 (SplitButton 支持大图标一键直达与下拉菜单高级项，完整对齐 ExWinner 布局) -->
          <splitButton id='splitCloudMaterial' size='large'>
            <!-- 顶部大图标一键直接触发云物料一体化工作台 -->
            <button id='btnCloudMaterialMain' label='云物料' image='DatabaseSqlServer' onAction='OnMenuAction' screentip='云物料一体化工作台' supertip='打开集成了物料库、柜体计算器、母排计算器与载流量速查的云物料工作台' />
            <!-- 下拉菜单列表 (使用标准SQL企业物料数据库图标) -->
            <menu id='menuCloudMaterial' label='云物料' image='DatabaseSqlServer'>
              <!-- 1. 物料匹配与品牌规则按钮 -->
              <button id='btnCloudMatchSetting' label='物料匹配与品牌规则...' image='ControlProperties' screentip='物料匹配与品牌规则' supertip='配置元器件型号识别解析管道及品牌优先匹配规则' onAction='OnMenuAction' />
              <!-- 2. 在线查价按钮 (电气天下/天工，仅管理员可见) -->
              <button id='btnCloudOnlinePriceSearch' label='在线查价 (电气天下/天工)...' image='WebPagePreview' getVisible='GetOnlinePriceSearchVisible' screentip='在线查价与静默回写' supertip='从电气天下或天工矩阵实时拉取元器件单价，支持一键批量回写' onAction='OnMenuAction' />
              <!-- 3. 元器件数据管理按钮 -->
              <button id='btnCloudComponentManage' label='元器件数据管理...' image='TableInsertRowsAbove' screentip='元器件数据管理' supertip='直接在 Excel 中维护和批量管理元器件基础数据' onAction='OnMenuAction' />
              <!-- 4. 选配配套附件按钮 (按用户要求排在最后一项) -->
              <button id='btnCloudComponentAttachment' label='选配配套附件...' image='AccessFormWizard' screentip='选配配套附件' supertip='打开当前元器件选配配套附件工作台' onAction='OnMenuAction' />
            </menu>
          </splitButton>
        </group>
        <!-- ③调价格→ 功能分组 -->
        <group id='grpAdjustPrice' label='③调价格→'>
          <!-- 元件批调下拉菜单 -->
          <menu id='menuBatchAdjust' label='元件批调' image='AutoSum' size='large'>
            <!-- 1. 汇总调价按钮 -->
            <button id='btnSummaryAdjustPrice' label='汇总调价' image='AutoSum' screentip='汇总调价' supertip='汇总项目元件，快速调改名称、型号、...、价格...' onAction='OnMenuAction' />
            <!-- 2. 分布调价按钮 -->
            <button id='btnDistributedAdjustPrice' label='分布调价' image='PivotTableInsert' onAction='OnMenuAction' />
            <!-- 2.5 总价一键调整按钮 (与费用设定双向联动入口) -->
            <button id='btnOneKeyAdjustTotalBatch' label='总价一键调整' image='CalculateNow' screentip='总价一键调整' supertip='按目标总价倒推反算，支持元件加价/报出系数与计费区域比例系数按权重联动调整' onAction='OnMenuAction' />
            <!-- 4. 一键匹配价格按钮 (使用官方标准箭头选择指针图标) -->
            <button id='btnAutoMatchPrice' label='一键匹配价格' image='ObjectsSelect' onAction='OnMenuAction' />
            <!-- 5. 在线查价按钮 (电气天下/天工矩阵，仅管理员可见) -->
            <button id='btnOnlinePriceSearch' label='在线查价 (电气天下/天工)' image='WebPagePreview' getVisible='GetOnlinePriceSearchVisible' screentip='在线查价与静默回写' supertip='从电气天下或天工矩阵实时拉取元器件单价，支持框选一键静默批量回写与自主选择回填列' onAction='OnMenuAction' />
            <!-- 6. 母排用量一键预估按钮 -->
            <button id='btnEstimateBusbarUsage' label='母排用量一键预估' image='ChartInsert' onAction='OnMenuAction' />
            <!-- 7. 箱体尺寸一键预估级联菜单 (使用官方标准标尺测量图标) -->
            <menu id='menuEstimateCabinetSize' label='箱体尺寸一键预估' image='ShowRuler'>
              <!-- 箱体尺寸一键预估子项 (配置标尺测量标准图标) -->
              <button id='btnEstimateCabinetSizeSub' label='箱体尺寸一键预估' image='ShowRuler' onAction='OnMenuAction' />
            </menu>
            <!-- 8. 母排一键改价按钮 -->
            <button id='btnBusbarBatchPrice' label='母排一键改价' image='TableInsertRowsAbove' onAction='OnMenuAction' />
            <!-- 9. 箱体一键改价按钮 (使用标准矩形柜体图标) -->
            <button id='btnCabinetBatchPrice' label='箱体一键改价' image='ShapeRectangle' onAction='OnMenuAction' />
            <!-- 10. 多方案报价级联菜单 -->
            <menu id='menuMultiPlanQuote' label='多方案报价' image='FileNew'>
              <!-- 多方案报价子项 (配置多页方案对比标准图标) -->
              <button id='btnMultiPlanQuoteSub' label='多方案报价' image='MultiplePages' onAction='OnMenuAction' />
            </menu>
            <!-- 11. 报价智能核验项 (排查同型号价格冲突、公式破坏、AA/AB图纸参数缺失与价格倒挂) -->
            <button id='btnQuotationCheckSub' label='报价智能核验' image='ReviewAcceptChange' onAction='OnMenuAction' screentip='报价智能核验' supertip='全面排查全表同型号价格冲突、公式覆写破坏、面价漏填、AA/AB图纸参数缺失及价格倒挂，支持一键自愈修复' />
          </menu>
          <!-- 型号识别(提取极数与电流) 拆分按钮 (主按钮一键直接识别回填，下拉菜单打开设置界面) -->
          <splitButton id='splitModelParamParser' size='large'>
            <!-- 主按钮：点击直接读取已保存规则识别当前选中单列并写回 Excel -->
            <button id='btnModelParamParser' label='识别极数电流' image='Filter' screentip='识别极数电流' supertip='读取已保存的识别规则，直接对 Excel 当前选中单列源型号执行识别并按工作表固定列写回结果' onAction='OnMenuAction' />
            <!-- 下拉菜单：仅保留“设置”项弹出原配置界面 -->
            <menu id='menuModelParamParser' label='识别极数电流' image='Filter'>
              <!-- 打开原元器件型号参数识别设置界面 -->
              <button id='btnModelParamParserSettings' label='设置' image='PropertySheet' screentip='型号参数识别设置' supertip='打开元器件型号参数识别设置窗口，配置分类词库、正则规则与白名单并进行沙盒测试' onAction='OnMenuAction' />
            </menu>
          </splitButton>
          <!-- 二次元件组拆分按钮 (主按钮直接生成当前分类，下拉菜单提供绑定二次、当前箱柜、全部分类与生成设置) -->
          <splitButton id='splitComponentGroupRule' size='large'>
            <!-- 主按钮：直接对当前分类表全部箱柜生成二次元件 -->
            <button id='btnComponentGroupRule' label='生成二次元件' image='TableFormulaDialog' screentip='生成二次元件（当前分类）' supertip='按已保存的二次元件规则管道，立即为当前活动分类表的全部箱柜生成二次元件组并写入套数' onAction='OnMenuAction' />
            <!-- 下拉菜单：绑定二次、范围直达与生成设置 -->
            <menu id='menuComponentGroupRule' label='生成二次元件选项' image='TableFormulaDialog'>
              <!-- 1. 绑定二次：独立弹出二次图绑定工作台 (支持分类多选) -->
              <button id='btnSecondaryDwgBinding' label='绑定二次' image='Folder' screentip='二次图绑定' supertip='打开二次图绑定工作台，支持按分类明细单选或多选绑定二次回路图号到 Excel 第 32 列 (AF)' onAction='OnMenuAction' />
              <!-- 2. 仅生成当前箱柜 -->
              <button id='btnComponentGroupCurrentCabinet' label='仅生成当前箱柜' image='ObjectsSelect' screentip='仅生成当前箱柜' supertip='按已保存的二次元件规则，仅对当前光标所在的单个箱柜生成二次元件组' onAction='OnMenuAction' />
              <!-- 3. 生成全部项目分类 -->
              <button id='btnComponentGroupAllCategories' label='生成全部项目分类' image='GroupOutline' screentip='生成全部项目分类' supertip='按已保存的二次元件规则，遍历当前工程的全部标准分类明细表批量生成二次元件组（执行前弹窗确认）' onAction='OnMenuAction' />
              <!-- 分割线 -->
              <menuSeparator id='sepComponentGroupSetting' />
              <!-- 4. 生成设置 (弹出原规则管道构建器窗口) -->
              <button id='btnComponentGroupSetting' label='生成设置' image='ControlProperties' screentip='二次元件生成设置' supertip='打开二次元件组规则管道构建器，配置匹配规则、智能匹配组、列映射及沙盒测试' onAction='OnMenuAction' />
            </menu>
          </splitButton>

          <!-- 智能算料/辅材壳体填写 拆分按钮 (主按钮打开更新当前分类确认小窗，下拉菜单含当前箱柜填写、更新当前/所有分类及设置) -->
          <splitButton id='splitCabinetAuxCalc' size='large'>
            <!-- 主按钮：打开「更新当前分类」参数确认小窗 -->
            <button id='btnCabinetAuxCalc' label='辅材壳体填写' image='CalculateNow' screentip='辅材壳体填写（更新当前分类）' supertip='打开参数确认小窗，快速核对加点系数、铜价与 PZ30 优先后一键更新当前分类表的全部箱柜' onAction='OnMenuAction' />
            <!-- 下拉菜单：当前箱柜填写、更新范围直达及原设置界面 -->
            <menu id='menuCabinetAuxCalc' label='辅材壳体填写选项' image='CalculateNow'>
              <!-- 1. 当前箱柜填写：弹出 360x700 伴随式瀑布流小窗 -->
              <button id='btnCabinetAuxCurrentCabinet' label='当前箱柜填写' image='ObjectsSelect' screentip='当前箱柜填写' supertip='打开 360×700 伴随式瀑布流小窗，随 Excel 鼠标选区联动刷新并一键写入当前箱柜的壳体、铜排、辅材与人工' onAction='OnMenuAction' />
              <!-- 2. 更新当前分类 -->
              <button id='btnCabinetAuxUpdateCurrent' label='更新当前分类' image='CalculateNow' screentip='更新当前分类' supertip='核对加点系数、铜价与 PZ30 优先后，直接更新当前活动分类表的全部箱柜' onAction='OnMenuAction' />
              <!-- 3. 更新所有分类 -->
              <button id='btnCabinetAuxUpdateAll' label='更新所有分类' image='GroupOutline' screentip='更新所有分类' supertip='核对加点系数、铜价与 PZ30 优先后，批量更新当前工程所有分类表的全部箱柜' onAction='OnMenuAction' />
              <!-- 分割线 -->
              <menuSeparator id='sepCabinetAuxSetting' />
              <!-- 4. 设置 (弹出原辅材壳体计算中心大界面) -->
              <button id='btnCabinetAuxSettings' label='设置' image='PropertySheet' screentip='辅材壳体计算设置' supertip='打开完整的智能辅材与壳体计算中心，配置定额规则、铜排/导线参数与全柜报警监控' onAction='OnMenuAction' />
            </menu>
          </splitButton>
          <!-- 报价核验大图标直达按钮 (全面排查同型号价格冲突、公式破坏、AA/AB图纸参数缺失与价格倒挂) -->
          <button id='btnQuotationCheck' label='报价核验' image='ReviewAcceptChange' size='large' screentip='报价智能核验与防错' supertip='全面排查全表同型号价格冲突、公式覆写破坏、面价漏填、AA/AB图纸参数缺失及价格倒挂，支持一键自愈修复' onAction='OnMenuAction' />
          <!-- 费用设定下拉菜单 (使用 Office 经典会计货币标准图标 AccountingFormat，确保各版本大图标均能正常显现) -->
          <menu id='menuFeeSetting' label='费用设定' image='AccountingFormat' size='large'>
            <!-- 1. 公式法调费按钮 (对应图二样式与提示) -->
            <button id='btnFormulaAdjustFee' label='公式法调费' image='Calculator' screentip='公式法调费' supertip='按明细总价，套用公式算成套费(管理费、利润等)。' onAction='OnMenuAction' />
            <!-- 2. 系数法调费按钮 (使用官方标准百分比符号图标) -->
            <button id='btnCoefficientAdjustFee' label='系数法调费' image='PercentStyle' onAction='OnMenuAction' />
            <!-- 3. 智能算料按钮 -->
            <button id='btnSmartMaterial' label='智能算料' image='AutoSum' onAction='OnMenuAction' />
            <!-- 4. 费用公式转值按钮 (使用官方标准数值与选择性粘贴图标) -->
            <button id='btnFormulaToValue' label='费用公式转值' image='PasteSpecialDialog' onAction='OnMenuAction' />
            <!-- 5. 总价一键调整按钮 (使用官方标准计算器即时重算图标) -->
            <button id='btnOneKeyAdjustTotal' label='总价一键调整' image='CalculateNow' onAction='OnMenuAction' />
            <!-- 6. 总价高级调整按钮 (使用官方高级筛选与调控图标) -->
            <button id='btnAdvancedAdjustTotal' label='总价高级调整' image='SortAndFilterAdvanced' onAction='OnMenuAction' />
            <!-- 7. 按目标表调价按钮 (按目标价格表批量比例调价并另存副本) -->
            <button id='btnTargetSheetPriceAdjust' label='按目标表调价' image='TableFormulaDialog' screentip='按目标表调价' supertip='按当前工作簿中目标表的箱柜单价，优先调整 M 列（无联动公式时回退 H 列）并另存为副本输出调价核对报告' onAction='OnMenuAction' />
            <!-- 默认费用设定子菜单选项 (同样配置 AccountingFormat 图标) -->
            <button id='btnFeeSettingSub' label='费用设定' image='AccountingFormat' onAction='OnMenuAction' />
          </menu>
          <!-- 撤销/还原下拉菜单 (动态标记撤销与还原内容，不绑定快捷键) -->
          <menu id='menuUndoRedo' label='撤销/还原' image='Undo' size='large'>
            <!-- 1. 撤销指令 (动态显示可撤销内容，禁用快捷键) -->
            <button id='btnUndoAction' getLabel='GetUndoLabel' image='Undo' getScreentip='GetUndoScreentip' getSupertip='GetUndoSupertip' getEnabled='GetUndoEnabled' onAction='OnMenuAction' />
            <!-- 2. 还原/重做指令 (动态显示可还原内容，禁用快捷键) -->
            <button id='btnRedoAction' getLabel='GetRedoLabel' image='Redo' getScreentip='GetRedoScreentip' getSupertip='GetRedoSupertip' getEnabled='GetRedoEnabled' onAction='OnMenuAction' />
            <!-- 分割线 -->
            <menuSeparator id='sepUndoRedo' />
            <!-- 3. 清空历史记录 -->
            <button id='btnClearUndoHistory' label='清空撤销历史' image='Delete' screentip='清空撤销历史' supertip='清空当前已记录的全部撤销与重做历史记录' getEnabled='GetClearHistoryEnabled' onAction='OnMenuAction' />
          </menu>
        </group>
        <!-- ④出报表 功能分组 -->
        <group id='grpExportReports' label='④出报表'>
          <!-- 报价分析大屏 (大图标直达，ECharts 5 全维度绚丽可视化大屏) -->
          <button id='btnQuoteAnalysis' label='报价分析大屏' image='ChartInsert' size='large' screentip='报价全景分析大屏' supertip='基于 ECharts 5 绚丽呈现工程报价全貌，包含成本结构双环旭日图、箱柜玫瑰图、价值排布帕累托分析、元器件树图及动态利润测算模拟器' onAction='OnMenuAction' />
          <!-- 标书报表下拉菜单 (使用官方标准报表与打印预览图标，支持多级级联导出) -->
          <menu id='menuTenderReport' label='标书报表' image='FilePrintPreview' size='large'>
            <!-- 甲方投标报表 级联子菜单 -->
            <menu id='menuPartyAReport' label='甲方投标报表' image='FileSaveAsExcelXlsx'>
              <!-- 常规样式报表 (核心实施项，使用官方标准电子表格图标) -->
              <button id='btnReportRegular' label='常规样式报表' image='TableExcelSpreadsheetInsert' onAction='OnMenuAction' screentip='常规样式报表' supertip='生成标准甲方商务投标报表，包含《封面》、《屏柜汇总表》及《屏柜分项表》' />
              <!-- 用户定制报表 (暂未配置模板) -->
              <button id='btnReportCustomUser' label='用户定制报表' image='FileNew' enabled='false' onAction='OnMenuAction' />
            </menu>
          </menu>
          <!-- 材料统计下拉菜单 -->
          <menu id='menuMaterialStat' label='材料统计' image='ChartInsert' size='large'>
            <!-- 材料统计项 (配置图表插入统计图标) -->
            <button id='btnMaterialStatSub' label='材料统计' image='ChartInsert' onAction='OnMenuAction' />
            <!-- 领料清单项 (基于采购清单生成成套设备装配领料单) -->
            <button id='btnPickListSub' label='领料清单' image='CreateForm' onAction='OnMenuAction' screentip='导出装配领料单' supertip='直接基于现有【采购清单】及其 J 列库存标记，快速生成成套设备装配领料单' />
            <!-- 人工清单项 (基于各分类表明细生成成套设备装配人工清单，使用标准人员信息图标 GroupPersonalInfo) -->
            <button id='btnLaborListSub' label='人工清单' image='GroupPersonalInfo' onAction='OnMenuAction' screentip='导出装配人工清单' supertip='基于各分类表明细中箱柜台套与人工费，一键导出成套设备制作与装配人工清单' />
            <!-- 成品交接单项 (基于各分类表明细中箱柜台套、型号、主进线电流及防护等级生成成品交接单，使用标准交付图标) -->
            <button id='btnFinishedHandoverSub' label='成品交接单' image='FileSendMenu' onAction='OnMenuAction' screentip='生成成品交接单' supertip='基于各分类表明细中的箱柜台套、型号、主进线开关整定电流及防护等级，一键生成成品出厂交接单' />
            <!-- 尺寸安装方式项 (基于各分类表明细中箱柜台套、外形尺寸与安装方式生成尺寸安装方式表，使用标准标尺测量图标 ShowRuler) -->
            <button id='btnDimensionsInstallModeSub' label='尺寸安装方式' image='ShowRuler' onAction='OnMenuAction' screentip='生成尺寸安装方式表' supertip='基于各分类表明细中的箱柜台套、外形尺寸(宽高深)与安装方式，一键生成尺寸安装方式表' />
            <!-- 门板标签项 (统计所选分类明细中绑定元件组的门板标签，生成 9x41 标签打印页及数量汇总表) -->
            <button id='btnDoorLabelsSub' label='门板标签' image='TagMarkComplete' onAction='OnMenuAction' screentip='统计门板标签' supertip='统计所选分类明细中绑定二次方案的元件组门板标签（乘以数量），并在最后一页生成 9x41标签 排版与统计表' />
            <!-- 二次元器件汇总项 (展开所选分类明细中绑定元件组的二次方案子 BOM，生成二次元器件汇总采购表) -->
            <button id='btnSecondaryComponentsSub' label='二次元器件汇总' image='TableSelectAll' onAction='OnMenuAction' screentip='二次元器件汇总' supertip='统计所选分类明细中绑定二次方案的元件组内全部子元器件（乘以台数与套数），并在最后一页生成【二次元器件汇总】工作表' />
          </menu>
        </group>
        <!-- 辅助项 功能分组 -->
        <group id='grpAuxiliary' label='辅助项'>
          <!-- 聚光灯复合分割按钮 (快速开关 + 样式设置与模式选择菜单) -->
          <splitButton id='splitSpotlight' size='large'>
            <!-- 上半部主按钮：快速开启/关闭聚光灯 (使用官方标准荧光高亮图标) -->
            <toggleButton id='btnToggleSpotlight' label='聚光灯' image='ReviewHighlightChanges' getPressed='GetSpotlightPressed' onAction='OnSpotlightAction' screentip='行列聚光灯 (Ctrl+Alt+L)' supertip='点击快速开启/关闭聚光灯。以半透明柔和色彩高亮选中单元格所在行与列，无损Excel撤销重做(Ctrl+Z)且零文件修改' />
            <!-- 下半部下拉菜单：模式切换与个性化外观设置 (配置属性设置图标) -->
            <menu id='menuSpotlightOptions' itemSize='normal' image='PropertySheet'>
              <button id='btnSpotlightSettings' label='⚙️ 聚光灯设置...' image='PropertySheet' onAction='OnMenuAction' screentip='聚光灯外观设置' supertip='打开聚光灯设置面板，自定义颜色、透明度、模式及活动单元格镂空效果' />
              <!-- 高亮模式分割线 -->
              <menuSeparator id='sepSpotlightModes' title='高亮模式' />
              <!-- 十字高亮模式 (使用官方标准交叉表交叉十字图标) -->
              <button id='btnSpotlightModeCross' label='十字高亮 (行+列)' image='QueryCrosstab' onAction='OnMenuAction' />
              <button id='btnSpotlightModeRow' label='仅高亮当前行' image='TableRowSelect' onAction='OnMenuAction' />
              <button id='btnSpotlightModeCol' label='仅高亮当前列' image='TableColumnSelect' onAction='OnMenuAction' />
            </menu>
          </splitButton>
          <!-- 修复功能拆分按钮 (大图标一键修复当前活动表分类，下拉菜单选择修复全部) -->
          <splitButton id='splitRepairDefinedNames' size='large'>
            <!-- 主按钮：点击直接修复当前活动表分类并对齐项目信息表 -->
            <button id='btnRepairCurrentCategory' label='修复' image='AutoCorrect' onAction='OnMenuAction' screentip='修复当前活动分类表' supertip='一键检查并修复当前活动分类表中的箱柜定义名称(Cab_Sum/Det/Subsum/Tolsum)、双向超链接、底部明细元器件行计算公式(A/G/H/J/K列)与小计总计公式，并深度对齐项目信息表' />
            <!-- 下拉菜单：提供当前分类表与全量分类表修复选项 -->
            <menu id='menuRepairDefinedNames' label='修复选项' image='AutoCorrect'>
              <button id='btnRepairCurrentCategorySub' label='修复当前分类表' image='AutoCorrect' onAction='OnMenuAction' screentip='修复当前分类表' supertip='仅对当前处于活动状态的分类明细表执行箱柜拓扑校准与公式自愈，并深度对齐项目信息表' />
              <button id='btnRepairAllCategories' label='修复全部' image='ReviewAcceptChange' onAction='OnMenuAction' screentip='修复全部 (所有分类表)' supertip='全面检查并修复当前工作簿中的所有分类表，深度对齐【项目信息】主表与各个分类表的汇总映射、公式体系及双向超链接，并全量清理失效死链' />
            </menu>
          </splitButton>
          <!-- AutoCAD 5:5 均等分屏按钮 -->
          <button id='btnToggleCadTaskPane' label='CAD分屏' image='ViewSideBySide' size='large' screentip='AutoCAD 5:5 均等分屏' supertip='一键将当前 Excel 与 AutoCAD 在屏幕上 5:5 均等并排排列，再次点击还原 Excel 全屏最大化' onAction='OnMenuAction' />
          <!-- 联动CAD夹点显示切换按钮 -->
          <toggleButton id='btnToggleCadSync' label='联动CAD' image='SelectionPane' size='large' getPressed='GetCadSyncPressed' onAction='OnCadSyncAction' screentip='联动AutoCAD夹点' supertip='选中行时自动读取AA列句柄，在AutoCAD中即时高亮并激活夹点显示' />
          <!-- 右键菜单模式切换按钮 (按下高亮=业务专属右键菜单，弹起=Excel原生右键菜单) -->
          <toggleButton id='btnToggleContextMenuMode' label='右键菜单模式' image='ControlsGallery' size='large' getPressed='GetContextMenuModePressed' onAction='OnContextMenuModeAction' screentip='切换右键菜单模式' supertip='按下高亮启用【业务专属右键菜单】，弹起切换为【Excel 原生右键菜单】' />
          <!-- 项目工具下拉菜单 (使用标准工具箱图标 ControlToolboxOutlook，解决大图标空白问题) -->
          <menu id='menuProjectTools' label='项目工具' image='ControlToolboxOutlook' size='large'>
            <!-- 修复当前分类表项 (在项目工具下拉菜单中同步提供快捷入口) -->
            <button id='btnRepairCurrentInTools' label='修复当前分类表' image='AutoCorrect' onAction='OnMenuAction' screentip='修复当前分类表' supertip='仅对当前处于活动状态的分类明细表执行箱柜拓扑校准与公式自愈，并深度对齐项目信息表' />
            <!-- 修复全部项 (在项目工具下拉菜单中同步提供快捷入口) -->
            <button id='btnRepairAllInTools' label='修复全部' image='ReviewAcceptChange' onAction='OnMenuAction' screentip='修复全部 (所有分类表)' supertip='全面检查并修复当前工作簿中的所有分类表，深度对齐【项目信息】主表与各个分类表' />
            <!-- 母排铜排计算按钮 (根据W列电流与X列极数计算并插入明细行) -->
            <button id='btnCopperBusbarCalc' label='母排铜排计算' image='ChartInsert' screentip='母排铜排智能计算' supertip='根据W列电流与X列级数智能计算各箱柜主母排与分支排用量，一键安全插入元器件明细行' onAction='OnMenuAction' />
            <!-- 智能输入按钮 -->
            <button id='btnSmartInput' label='智能输入' image='SmartArtInsert' screentip='智能输入' supertip='配置元器件去重词库与C列输入智能联动选项' onAction='OnMenuAction' />
            <!-- 三箱型号添写按钮 (使用标准属性规则图标 ControlProperties) -->
            <button id='btnCabinetModelPipeline' label='三箱型号添写' image='ControlProperties' screentip='三箱型号添写' supertip='根据箱体高度、深度及内部元器件特征，在管道中智能推导并批量添写三箱型号(PZ30/JXF/XL-21/ATS等)' onAction='OnMenuAction' />
            <!-- 报价智能核验按钮 -->
            <button id='btnQuotationCheckTools' label='报价智能核验' image='ReviewAcceptChange' screentip='报价智能核验与防错' supertip='全面排查全表同型号价格冲突、公式覆写破坏、面价漏填、AA/AB图纸参数缺失及价格倒挂，支持一键自愈修复' onAction='OnMenuAction' />
            <!-- 图纸参数匹配按钮 (元器件图纸参数匹配 200x800 伴随式侧边浮窗) -->
            <button id='btnComponentParamMatch' label='图纸参数匹配' image='ShapesInsertGallery' screentip='图纸参数匹配' supertip='打开元器件图纸参数匹配伴随式侧边浮窗，浏览或自动扫描DWG图纸几何尺寸与安装进深并回写' onAction='OnMenuAction' />
            <!-- 跨表查找按钮 (支持多工作簿/多表/行列区域查找及按列展示跳转) -->
            <button id='btnCrossSheetFind' label='跨表查找' image='FindDialog' screentip='跨表查找' supertip='支持同时选择多个已打开工作簿、本地文件或文件夹，按表/列/行/区域查找内容，自定义列列出结果并一键跳转查看' onAction='OnMenuAction' />
          </menu>
          <!-- 设置按钮 (使用标准应用程序选项齿轮图标 ApplicationOptionsDialog，彻底解决大图标空白) -->
          <button id='btnSettings' label='设置' image='ApplicationOptionsDialog' size='large' onAction='OnMenuAction' />
        </group>
        <!-- 鑫壬平台 功能分组（3 个云端平台直达 + 版本更新红点入口，全部免授权放行） -->
        <group id='grpXingRenPlatforms' label='鑫壬平台'>
          <!-- 无代码平台直达按钮 -->
          <button id='btnPlatformService' label='无代码平台' image='ServerProperties' size='large' screentip='鑫壬服务 · 无代码平台' supertip='在默认浏览器中打开无代码平台（DIY 表单、微页面、一物一码与生产流转）' onAction='OnMenuAction' />
          <!-- 鑫壬商城直达按钮 -->
          <button id='btnPlatformMall' label='鑫壬商城' image='AccountingFormat' size='large' screentip='鑫壬商城 · 工业电气商城' supertip='在默认浏览器中打开鑫壬商城（WMS 实时库存镜像、型号分词检索）' onAction='OnMenuAction' />
          <!-- 电气共享平台直达按钮 -->
          <button id='btnPlatformFlat' label='电气共享平台' image='WebPagePreview' size='large' screentip='电气共享平台 · 工程协同网络' supertip='在默认浏览器中打开电气共享平台（设计/接线/调试任务发包与结算）' onAction='OnMenuAction' />
          <!-- 版本更新与生态中心按钮（有新版时动态高亮文案） -->
          <button id='btnEcosystemUpdate' getLabel='GetEcosystemUpdateLabel' image='SortUp' size='large' screentip='版本更新与鑫壬生态' supertip='查看全部 3 款插件的本机与最新版本、更新说明、下载更新及平台二维码' onAction='OnMenuAction' />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        /// <summary>
        /// 聚光灯切换按钮状态获取回调：读取当前聚光灯激活状态
        /// </summary>
        public bool GetSpotlightPressed(IRibbonControl control)
        {
            // 读取 ExcelServices 中的聚光灯开关状态
            return ExcelServices.IsSpotlightEnabled;
        }

        /// <summary>
        /// 聚光灯切换按钮点击回调：开启或关闭聚光灯功能
        /// </summary>
        public void OnSpotlightAction(IRibbonControl control, bool isPressed)
        {
            // 统一授权守卫校验并记录中文功能名
            if (!Auth.PluginAuthService.Instance.EnsureAuthorized("btnToggleSpotlight", "聚光灯")) { InvalidateRibbon(); return; }
            // 同步切换聚光灯状态
            if (isPressed)
            {
                // 开启聚光灯
                ExcelServices.EnableSpotlight();
            }
            else
            {
                // 关闭聚光灯
                ExcelServices.DisableSpotlight();
            }
        }

        /// <summary>
        /// 动态获取【本机项目】切换按钮的按压/选中状态
        /// 规则：当前活动工作簿路径若已存在于本地文件管理控制台表格中，返回 true 显示高亮 Checked 状态
        /// </summary>
        public bool GetLocalProjectPressed(IRibbonControl control)
        {
            // 调用公共业务服务层判定当前活动工作簿是否在本地控制台工程表中
            return ExcelServices.IsActiveWorkbookInLocalProjectTable();
        }

        /// <summary>
        /// 响应【本机项目】切换按钮点击动作（模式一：指示状态 + 点击打开控制台）
        /// </summary>
        public void OnLocalProjectToggleAction(IRibbonControl control, bool isPressed)
        {
            // 统一授权守卫校验并记录中文功能名
            if (!Auth.PluginAuthService.Instance.EnsureAuthorized("tglLocalProject", "本机项目")) { InvalidateRibbon(); return; }
            // 弹出基于 WebView2 + Vue 3 的“本地文件管理控制台”窗口
            ExcelServices.ShowLocalProjectDialog();
            // 点击后即时刷新 Ribbon 控件按压状态重绘
            InvalidateRibbon();
        }

        /// <summary>
        /// 切换按钮状态获取回调：读取是否开启与 AutoCAD 夹点联动
        /// </summary>
        public bool GetCadSyncPressed(IRibbonControl control)
        {
            // 读取 CadSyncClient 中的联动开关状态
            return Services.CadSyncClient.SyncToCadEnabled;
        }

        /// <summary>
        /// 切换按钮点击回调：切换与 AutoCAD 夹点联动开关
        /// </summary>
        public void OnCadSyncAction(IRibbonControl control, bool isPressed)
        {
            // 统一授权守卫校验并记录中文功能名
            if (!Auth.PluginAuthService.Instance.EnsureAuthorized("btnToggleCadSync", "联动CAD")) { InvalidateRibbon(); return; }
            // 将用户最新切换的状态同步至 CadSyncClient
            Services.CadSyncClient.SyncToCadEnabled = isPressed;
        }

        /// <summary>
        /// 切换按钮状态获取回调：读取是否启用业务专属右键菜单
        /// </summary>
        public bool GetContextMenuModePressed(IRibbonControl control)
        {
            // 读取当前配置中的右键菜单模式（默认启用业务专属菜单）
            return ConfigManager.Instance.Current?.Excel?.UseCustomContextMenu ?? true;
        }

        /// <summary>
        /// 切换按钮点击回调：静默切换业务专属右键菜单与 Excel 原生右键菜单
        /// </summary>
        public void OnContextMenuModeAction(IRibbonControl control, bool isPressed)
        {
            // 统一授权守卫校验，未授权时还原按钮状态并阻断
            if (!Auth.PluginAuthService.Instance.EnsureAuthorized()) { InvalidateRibbon(); return; }
            // 静默更新并持久化右键菜单模式，同时清理 CommandBars 残留
            ExcelEventManager.SetContextMenuModeSilent(isPressed);
            // 立即重绘 Ribbon 确保按钮按压状态与配置保持同步
            InvalidateRibbon();
        }

        /// <summary>
        /// 按钮回调：弹出基于 WebView2 + Vue 3 的用户登录与配置窗口
        /// </summary>
        public void OnShowLoginClicked(IRibbonControl control)
        {
            // 调用业务层服务在独立 STA 线程中弹出登录窗体
            ExcelServices.ShowLoginDialog();
        }

        /// <summary>
        /// Ribbon 加载完成后的回调函数
        /// </summary>
        public void OnRibbonLoad(IRibbonUI ribbon)
        {
            // 保存 Ribbon UI 对象引用以便需要时刷新 UI
            _ribbon = ribbon;
            // 同步更新静态实例引用以支持外部类调用 InvalidateRibbon
            _ribbonInstance = ribbon;
            // 仅首次挂载授权会话变更监听，登录/注销/心跳撤权时实时刷新 Ribbon 按钮显隐
            if (!_authEventSubscribed)
            {
                _authEventSubscribed = true;
                Auth.PluginAuthService.Instance.AuthSessionChanged += OnAuthSessionChangedForRibbon;
            }
            // 若静默恢复租约早于 Ribbon 加载完成，立即刷新一次初始显隐状态
            InvalidateRibbon();
        }

        /// <summary>
        /// 按钮回调：插入当前时间戳
        /// </summary>
        public void OnInsertDataClicked(IRibbonControl control)
        {
            // 统一授权守卫校验
            if (!Auth.PluginAuthService.Instance.EnsureAuthorized()) return;
            // 执行业务层逻辑，在活动单元格填入时间数据
            ExcelServices.InsertTimestampAndData();
        }

        /// <summary>
        /// 按钮回调：清空当前选中区域
        /// </summary>
        public void OnClearRangeClicked(IRibbonControl control)
        {
            // 统一授权守卫校验
            if (!Auth.PluginAuthService.Instance.EnsureAuthorized()) return;
            // 执行业务层逻辑，清除选中单元格的格式与内容
            ExcelServices.ClearActiveRange();
        }

        /// <summary>
        /// 复选框状态获取回调：加载复选框是否选中的初始化状态
        /// </summary>
        public bool GetAutoHighlightPressed(IRibbonControl control)
        {
            // 读取业务服务类中高亮标识状态
            return ExcelServices.IsAutoHighlightEnabled;
        }

        /// <summary>
        /// 复选框状态改变回调：响应用户勾选/取消勾选操作
        /// </summary>
        public void OnAutoHighlightToggled(IRibbonControl control, bool pressed)
        {
            // 将最新的勾选状态同步给业务服务类
            ExcelServices.IsAutoHighlightEnabled = pressed;
        }

        /// <summary>
        /// 编辑框默认文本获取回调：加载文本框初始显示内容
        /// </summary>
        public string GetCustomMessageText(IRibbonControl control)
        {
            // 读取业务服务类中保存的文本框值
            return ExcelServices.CustomMessageText;
        }

        /// <summary>
        /// 编辑框内容修改回调：响应用户在界面输入新文本
        /// </summary>
        public void OnCustomMessageChanged(IRibbonControl control, string text)
        {
            // 更新保存自定义消息文本
            ExcelServices.CustomMessageText = text;
        }

        /// <summary>
        /// 动态获取 Ribbon 右侧「版本更新」按钮文案（检测到未跳过新版时高亮提示）
        /// </summary>
        public string GetEcosystemUpdateLabel(IRibbonControl control)
        {
            // 有新版本时显示醒目红点与版本号，否则显示常规文案
            return ExcelServices.HasPendingPluginUpdate && !string.IsNullOrWhiteSpace(ExcelServices.PendingUpdateVersion)
                ? $"● 发现新版 v{ExcelServices.PendingUpdateVersion}"
                : "版本更新";
        }

        /// <summary>
        /// 统一处理所有菜单按钮点击事件分发
        /// </summary>
        public void OnMenuAction(IRibbonControl control)
        {
            // 读取触发响应的控件唯一标识 ID，按具体按钮记录中文名称（避免全部归为 OnMenuAction）
            string controlId = control.Id;

            // 鑫壬平台与版本更新入口全部免登录、免授权放行
            if (controlId == "btnPlatformService")
            {
                ExcelServices.OpenEcosystemPlatform("xingren_service");
                return;
            }
            if (controlId == "btnPlatformMall")
            {
                ExcelServices.OpenEcosystemPlatform("xingren_mall");
                return;
            }
            if (controlId == "btnPlatformFlat")
            {
                ExcelServices.OpenEcosystemPlatform("ele_flat");
                return;
            }
            if (controlId == "btnEcosystemUpdate" || controlId == "btnMenuAboutUpdate")
            {
                ExcelServices.ShowAboutEcosystemDialog(startupToastMode: false);
                return;
            }

            if (!Auth.PluginAuthService.Instance.EnsureAuthorized(controlId, ResolveMenuLabel(controlId))) return;

            // 响应“新建箱柜”按钮指令
            if (controlId == "btnNewCabinet")
            {
                // 调用业务层服务：直接在顶部“成套产品报价清单”插入行并复制模板明细
                ExcelServices.CreateNewCabinetFromSelection();
            }
            // 响应“新建无明细箱柜”按钮指令
            else if (controlId == "btnNewCabinetNoDetail")
            {
                // 调用业务层服务：在顶部汇总表插入 1 行无明细箱柜，不创建底部明细与超链接
                ExcelServices.CreateNewCabinetNoDetailFromSelection();
            }
            // 响应“批建箱柜”按钮指令
            else if (controlId == "btnBatchNewCabinet")
            {
                // 弹出基于 WebView2 + Vue 3 的“批建箱柜”管理窗口
                ExcelServices.ShowBatchNewCabinetDialog();
            }
            // 响应“编辑箱柜信息”按钮指令
            else if (controlId == "btnEditCabinet")
            {
                // 弹出基于 WebView2 + Vue 3 的“编辑箱柜信息”窗口
                ExcelServices.ShowEditCabinetDialog();
            }
            // 响应“剪切箱柜”按钮指令
            else if (controlId == "btnCutCabinet")
            {
                // 调用业务层服务：整块暂存当前箱柜至内存并打标剪切模式
                ExcelServices.CutCurrentCabinet();
            }
            // 响应“复制箱柜”按钮指令
            else if (controlId == "btnCopyCabinet")
            {
                // 调用业务层服务：整块暂存当前箱柜数据至内存剪贴板
                ExcelServices.CopyCurrentCabinet();
            }
            // 响应“插入复制的箱柜”按钮指令
            else if (controlId == "btnInsertCopiedCabinet")
            {
                // 调用业务层服务：在目标位置安全插入复制或剪切的箱柜
                ExcelServices.InsertCopiedCabinet();
            }
            // 响应“删除箱柜”按钮指令
            else if (controlId == "btnDeleteCabinet")
            {
                // 调用业务层服务：删除当前选中的箱柜及其明细数据
                ExcelServices.DeleteCabinetFromSelection();
            }
            // 响应“箱柜调序”按钮指令
            else if (controlId == "btnReorderCabinet")
            {
                // 弹出基于 WebView2 + Vue 3 的“箱柜调序”窗口
                ExcelServices.ShowCabinetReorderDialog();
            }
            // 响应“智能导入箱柜BOM”与“导入箱柜BOM”按钮指令
            else if (controlId == "btnSmartImportCabinetBOM" || controlId == "btnImportCabinetBOM")
            {
                // 弹出基于 WebView2 + Vue 3 的“智能导入箱柜BOM”工作台向导
                ExcelServices.ShowSmartImportDialog();
            }
            // 响应“本机项目”主按钮及下拉菜单指令
            else if (controlId == "btnLocalProjectMain" || controlId == "btnLocalProj1" || controlId == "menuLocalProject" || controlId == "tglLocalProject")
            {
                // 弹出基于 WebView2 + Vue 3 的“本地文件管理控制台”窗口
                ExcelServices.ShowLocalProjectDialog();
            }
            // 响应“绑定云端项目”按钮指令
            else if (controlId == "btnBindCloudProject")
            {
                // 弹出基于 WebView2 + Vue 3 的绑定云端项目窗口
                ExcelServices.ShowProjectBindDialog();
            }
            // 响应“推送到云端箱柜”按钮指令 (支持用户确认后覆盖与 2-1 复合序号直推)
            else if (controlId == "btnSyncCabinetsToCloud" || controlId == "btnSyncCabinetsToCloudMenu")
            {
                // 弹出基于 WebView2 + Vue 3 的箱柜直推云端窗口
                ExcelServices.ShowCloudEBoxSyncDialog();
            }
            // 响应“企业设置”按钮指令
            else if (controlId == "btnEnterprise")
            {
                // 弹出基于 WebView2 + Vue 3 的“企业设置”窗口
                ExcelServices.ShowEnterpriseSettingsDialog();
            }
            // 响应“设置”按钮指令 (弹出系统设置与工作空间配置)
            else if (controlId == "btnSettings")
            {
                // 弹出基于 WebView2 + Vue 3 的“系统设置”窗口
                ExcelServices.ShowAppSettingsDialog();
            }
            // 响应“新建项目”按钮指令
            else if (controlId == "btnNewProject")
            {
                // 弹出基于 WebView2 + Vue 3 的“新建项目”窗口
                ExcelServices.ShowCreateProjectDialog();
            }
            // 响应“我的资料”按钮指令
            else if (controlId == "btnProfile")
            {
                // 弹出用户登录与配置窗体
                ExcelServices.ShowLoginDialog();
            }
            // 响应“公式法调费”及“费用设定”按钮指令
            else if (controlId == "btnFormulaAdjustFee" || controlId == "btnFeeSettingSub")
            {
                // 弹出基于 WebView2 + Vue 3 的“公式法调费”窗口
                ExcelServices.ShowFormulaAdjustFeeDialog();
            }
            // 响应“新建分类”按钮指令 (支持 splitButton 顶部直达与下拉菜单新建项)
            else if (controlId == "btnCategorySub" || controlId == "btnNewCategory" || controlId == "btnCategorySubMenu")
            {
                // 弹出基于 WebView2 + Vue 3 的新建分类窗口
                ExcelServices.ShowCategoryDialog("create");
            }
            // 响应“编辑分类”按钮指令
            else if (controlId == "btnEditCategory")
            {
                // 弹出基于 WebView2 + Vue 3 的编辑分类名称窗口
                ExcelServices.ShowEditCategoryDialog();
            }
            // 响应“复制分类”按钮指令
            else if (controlId == "btnCopyCategory")
            {
                // 暂存记忆当前选中的分类工作表
                ExcelServices.CopyCurrentCategory();
            }
            // 响应“插入复制的分类”按钮指令
            else if (controlId == "btnInsertCopiedCategory")
            {
                // 弹出插入复制分类确认窗口并执行克隆与项目信息联动
                ExcelServices.ShowInsertCopiedCategoryDialog();
            }
            // 响应“合并分类”按钮指令
            else if (controlId == "btnMergeCategory")
            {
                // 弹出基于 WebView2 + Vue 3 的合并分类窗口
                ExcelServices.ShowMergeCategoryDialog();
            }
            // 响应“删除分类”按钮指令
            else if (controlId == "btnDeleteCategory")
            {
                // 执行删除分类全流程 (含防呆二次确认与项目信息汇总行同步物理移除)
                ExcelServices.DeleteCurrentCategory();
            }
            // 响应“删除无数量的箱柜”按钮指令
            else if (controlId == "btnDeleteZeroQuantityCabinets")
            {
                // 执行删除当前分类表中数量为0或空的箱柜
                ExcelServices.DeleteZeroQuantityCabinets();
            }
            // 响应“汇总调价”按钮指令
            else if (controlId == "btnSummaryAdjustPrice")
            {
                // 弹出基于 WebView2 + Vue 3 的“汇总调价”窗口
                ExcelServices.ShowSummaryAdjustPriceDialog();
            }
            // 响应“分布调价”按钮指令
            else if (controlId == "btnDistributedAdjustPrice")
            {
                // 弹出基于 WebView2 + Vue 3 的“分布调价”窗口 (二维矩阵交叉表)
                ExcelServices.ShowDistributedAdjustPriceDialog();
            }
            // 响应“总价一键调整”按钮指令 (支持元件批调菜单项与费用设定菜单项双向调用)
            else if (controlId == "btnOneKeyAdjustTotal" || controlId == "btnOneKeyAdjustTotalBatch")
            {
                // 弹出基于 WebView2 + Vue 3 的“总价一键调整”窗口
                ExcelServices.ShowTotalPriceAdjustDialog();
            }
            // 响应“按目标表调价”按钮指令 (费用设定下拉子项)
            else if (controlId == "btnTargetSheetPriceAdjust")
            {
                // 弹出基于 WebView2 + Vue 3 的“按目标表调价”工作台窗口
                ExcelServices.ShowTargetPriceAdjustDialog();
            }
            // 响应“母排铜排计算”按钮指令
            else if (controlId == "btnCopperBusbarCalc")
            {
                // 弹出基于 WebView2 + Vue 3 的智能母排/铜排计算器工作台
                ExcelServices.OpenCopperBusbarCalcDialog();
            }
            // 响应“母排一键改价”按钮指令 (元件批调下拉子项)
            else if (controlId == "btnBusbarBatchPrice")
            {
                // 弹出基于 WebView2 + Vue 3 的“母排一键改价”工作台
                ExcelServices.ShowBusbarBatchPriceDialog();
            }
            // 响应“箱体一键改价”按钮指令 (元件批调下拉子项)
            else if (controlId == "btnCabinetBatchPrice")
            {
                // 弹出基于 WebView2 + Vue 3 的“箱体一键改价”工作台
                ExcelServices.ShowCabinetBatchPriceDialog();
            }
            // 响应“智能输入”按钮指令
            else if (controlId == "btnSmartInput")
            {
                // 弹出基于 WebView2 + Vue 3 的“智能输入配置”窗口
                ExcelServices.ShowSmartInputDialog();
            }
            // 响应“三箱型号添写”按钮指令
            else if (controlId == "btnCabinetModelPipeline")
            {
                // 弹出基于 WebView2 + Vue 3 的“三箱型号添写向导”窗口
                ExcelServices.ShowCabinetModelPipelineDialog();
            }
            // 响应“报价核验”按钮指令 (排查同型号价格冲突、公式破坏、AA/AB图纸参数缺失与价格倒挂)
            else if (controlId == "btnQuotationCheck" || controlId == "btnQuotationCheckSub" || controlId == "btnQuotationCheckTools")
            {
                // 弹出基于 WebView2 + Vue 3 的“报价智能核验与防错体检”向导
                ExcelServices.ShowQuotationCheckDialog();
            }
            // 响应“图纸参数匹配”按钮指令 (打开元器件图纸参数匹配 200x800 伴随式侧边浮窗)
            else if (controlId == "btnComponentParamMatch")
            {
                // 调起并激活“元器件图纸参数匹配 (200x800)”伴随式侧边浮窗
                ExcelServices.ShowComponentParamMatchDialog();
            }
            // 响应“跨表查找”按钮指令 (打开跨表查找工作台)
            else if (controlId == "btnCrossSheetFind")
            {
                // 调起并激活基于 WebView2 + Vue 3 的跨表查找工作台
                ExcelServices.ShowCrossSheetFindDialog();
            }
            // 响应“修复当前活动表分类”指令 (点击主按钮或下拉子菜单项)
            else if (controlId == "btnRepairCurrentCategory" || controlId == "btnRepairCurrentCategorySub" || controlId == "btnRepairCurrentInTools")
            {
                // 调用业务层服务：只修复当前活动工作表分类并深度对齐项目信息表
                ExcelServices.RepairCurrentCategory();
            }
            // 响应“修复全部 (所有分类表)”指令 (点击下拉菜单项或兼容旧入口)
            else if (controlId == "btnRepairAllCategories" || controlId == "btnRepairAllInTools" || controlId == "btnRepairDefinedNames" || controlId == "btnRepairDefinedNamesSub")
            {
                // 调度业务层服务执行全表定义名称自愈与项目信息主表全量双向对齐
                ExcelServices.RepairAllCategoriesAndAlign();
            }
            // 响应“识别极数电流”主按钮指令（直接读取已保存配置输出识别结果）
            else if (controlId == "btnModelParamParser")
            {
                // 直接执行当前选中单列的快速参数识别与写回
                ExcelServices.ExecuteQuickModelParamParse();
            }
            // 响应“识别极数电流 -> 设置”下拉菜单指令（弹出原配置界面）
            else if (controlId == "btnModelParamParserSettings")
            {
                // 弹出基于 WebView2 + Vue 3 的“型号参数识别设置”窗口
                ExcelServices.ShowModelParamParserDialog();
            }
            // 响应“生成二次元件”主按钮指令（直接对当前分类表全部箱柜生成）
            else if (controlId == "btnComponentGroupRule")
            {
                // 直接对当前活动分类表全部箱柜执行二次元件生成
                ExcelServices.RunDirectComponentGroupGeneration(Models.ComponentGroupBatchScope.CurrentSheet);
            }
            // 响应“绑定二次”下拉菜单指令（独立弹出二次图绑定工作台）
            else if (controlId == "btnSecondaryDwgBinding")
            {
                // 弹出独立的【二次图绑定】全屏工作台窗口
                ExcelServices.ShowSecondaryBindingDialog();
            }
            // 响应“仅生成当前箱柜”下拉菜单指令
            else if (controlId == "btnComponentGroupCurrentCabinet")
            {
                // 直接对当前光标所在的单个箱柜执行二次元件生成
                ExcelServices.RunDirectComponentGroupGeneration(Models.ComponentGroupBatchScope.ActiveCabinet);
            }
            // 响应“生成全部项目分类”下拉菜单指令
            else if (controlId == "btnComponentGroupAllCategories")
            {
                // 弹窗二次确认后遍历全部标准分类明细表批量生成
                ExcelServices.RunDirectComponentGroupGeneration(Models.ComponentGroupBatchScope.AllCategories);
            }
            // 响应“生成设置”下拉菜单指令（弹出原规则管道构建器窗口）
            else if (controlId == "btnComponentGroupSetting")
            {
                // 弹出基于 WebView2 + Vue 3 的“二次元件组规则管道构建器”窗口
                ExcelServices.ShowComponentGroupBuilderDialog();
            }
            // 响应“云方案”按钮指令
            else if (controlId == "btnCloudSolution")
            {
                // 弹出基于 WebView2 + Vue 3 的“云方案中心 (行业方案/企业方案)”窗口
                ExcelServices.ShowCloudSolutionDialog();
            }
            // 响应“云物料”一体化工作台按钮指令 (大图标直达或母排预估入口)
            else if (controlId == "btnCloudMaterialMain" || controlId == "btnEstimateBusbarUsage")
            {
                // 依据触发来源决定默认激活选项卡 ("copper" 或 "material")
                string initialTab = controlId == "btnEstimateBusbarUsage" ? "copper" : "material";
                // 弹出基于 WebView2 + Vue 3 的“云物料”一体化工作台
                ExcelServices.ShowCloudMaterialHubDialog(initialTab);
            }
            // 响应“元器件管理”按钮指令 (支持大图标与云物料下拉菜单项)
            else if (controlId == "btnComponentManage" || controlId == "btnCloudComponentManage")
            {
                // 弹出基于 WebView2 + Vue 3 的“元器件数据管理”悬浮窗口
                ExcelServices.ShowComponentManageDialog();
            }
            // 响应“物料匹配与品牌规则”按钮指令 (云物料下拉菜单项)
            else if (controlId == "btnCloudMatchSetting")
            {
                // 弹出基于 WebView2 + Vue 3 的“物料匹配与品牌规则”设置窗口
                ExcelServices.ShowComponentMatchDialog();
            }
            // 响应“选配配套附件”按钮指令 (云物料下拉菜单最后一项)
            else if (controlId == "btnCloudComponentAttachment")
            {
                // 弹出基于 WebView2 + Vue 3 的“选配配套附件”浮窗
                ExcelServices.ShowComponentAttachmentOverlay();
            }
            // 响应“辅材壳体填写”主按钮与“更新当前分类”菜单项（打开更新当前分类参数确认小窗）
            else if (controlId == "btnCabinetAuxCalc" || controlId == "btnCabinetAuxUpdateCurrent")
            {
                // 弹出“更新当前分类”参数确认小窗
                ExcelServices.ShowCabinetAuxQuickUpdateDialog(allCategories: false);
            }
            // 响应“更新所有分类”菜单项（打开更新所有分类参数确认小窗）
            else if (controlId == "btnCabinetAuxUpdateAll")
            {
                // 弹出“更新所有分类”参数确认小窗
                ExcelServices.ShowCabinetAuxQuickUpdateDialog(allCategories: true);
            }
            // 响应“当前箱柜填写”菜单项（弹出 360x700 瀑布流联动小窗）
            else if (controlId == "btnCabinetAuxCurrentCabinet")
            {
                // 弹出“当前箱柜填写”360x700 伴随式小窗
                ExcelServices.ShowCabinetAuxQuickPanelDialog();
            }
            // 响应“辅材壳体计算设置”/“智能算料”/“箱体尺寸预估”按钮指令（打开原大界面）
            else if (controlId == "btnCabinetAuxSettings" || controlId == "btnSmartMaterial" || controlId == "btnEstimateCabinetSizeSub")
            {
                // 弹出基于 WebView2 + Vue 3 的“智能辅材与壳体计算”原设置大界面
                ExcelServices.ShowCabinetAuxCalcDialog();
            }
            // 响应“在线查价 (电气天下/天工)”按钮指令 (支持大图标与云物料下拉菜单项)
            else if (controlId == "btnOnlinePriceSearch" || controlId == "btnOnlinePriceSearchBig" || controlId == "btnCloudOnlinePriceSearch")
            {
                // 弹出基于 WebView2 + Vue 3 的“在线查价与静默回写”工作台
                ExcelServices.ShowOnlinePriceSearchDialog();
            }
            // 响应“CAD分屏”5:5 均等分屏按钮指令
            else if (controlId == "btnToggleCadTaskPane")
            {
                // 执行 Excel 与 AutoCAD 5:5 均等分屏与全屏还原切换
                ExcelServices.ToggleCadSideBySide();
            }
            // 响应“聚光灯设置”按钮指令
            else if (controlId == "btnSpotlightSettings")
            {
                // 弹出基于 WebView2 + Vue 3 的“聚光灯外观个性化设置”工作台
                ExcelServices.ShowSpotlightSettingDialog();
            }
            // 响应“聚光灯十字模式”切换指令
            else if (controlId == "btnSpotlightModeCross")
            {
                // 切换为十字交叉高亮模式
                ExcelServices.SetSpotlightMode(Models.SpotlightMode.Crosshair);
            }
            // 响应“聚光灯仅行模式”切换指令
            else if (controlId == "btnSpotlightModeRow")
            {
                // 切换为仅高亮整行模式
                ExcelServices.SetSpotlightMode(Models.SpotlightMode.RowOnly);
            }
            // 响应“聚光灯仅列模式”切换指令
            else if (controlId == "btnSpotlightModeCol")
            {
                // 切换为仅高亮整列模式
                ExcelServices.SetSpotlightMode(Models.SpotlightMode.ColumnOnly);
            }
            // 响应“报价分析大屏”指令 (基于 ECharts 5 绚丽大屏)
            else if (controlId == "btnQuoteAnalysis")
            {
                // 弹出基于 WebView2 + Vue 3 + ECharts 5 的报价全景分析与可视化大屏
                ExcelServices.ShowQuoteAnalysisDialog();
            }
            // 响应“常规样式报表”及“标书报表”指令
            else if (controlId == "btnReportRegular" || controlId == "btnTenderReportSub")
            {
                // 弹出基于 WebView2 + Vue 3 的“常规样式投标报表导出向导”窗口
                ExcelServices.ShowTenderReportRegularDialog();
            }

            // 响应“材料统计”按钮与菜单指令 (弹出分类明细选择向导窗口并生成【采购清单】)
            else if (controlId == "btnMaterialStatSub" || controlId == "menuMaterialStat")
            {
                // 调度业务服务分部类：弹出基于 WebView2 + Vue 3 的材料统计与分类选择向导
                ExcelServices.ShowMaterialStatDialog();
            }
            // 响应“领料清单”按钮指令 (直接根据现有的【采购清单】及其 J 列库存标记生成装配领料单)
            else if (controlId == "btnPickListSub")
            {
                // 调度业务服务分部类：全量导入采购清单物料并导出领料清单
                ExcelServices.ExportPickListFromCurrentWorkbook();
            }
            // 响应“人工清单”按钮指令 (基于各分类表明细中箱柜台套与人工费生成成套设备制作人工清单)
            else if (controlId == "btnLaborListSub")
            {
                // 调度业务服务分部类：智能分流或弹出分类选择向导导出人工清单
                ExcelServices.ShowLaborListDialogOrExport();
            }
            // 响应“成品交接单”按钮指令 (基于各分类表明细中箱柜台套、型号、主进线电流及防护等级生成成品交接单)
            else if (controlId == "btnFinishedHandoverSub")
            {
                // 调度业务服务分部类：智能分流或弹出分类选择向导导出成品交接单
                ExcelServices.ShowFinishedHandoverDialogOrExport();
            }
            // 响应“尺寸安装方式”按钮指令 (基于各分类表明细中箱柜台套、外形尺寸及安装方式生成尺寸安装方式表)
            else if (controlId == "btnDimensionsInstallModeSub")
            {
                // 调度业务服务分部类：智能分流或弹出分类选择向导导出尺寸安装方式表
                ExcelServices.ShowCabinetDimensionsDialogOrExport();
            }
            // 响应“门板标签”按钮指令 (统计绑定元件组门板标签并在最后一页生成 9x41标签)
            else if (controlId == "btnDoorLabelsSub")
            {
                // 调度业务服务分部类：智能分流或弹出分类选择向导统计门板标签
                ExcelServices.ShowDoorLabelDialogOrExport();
            }
            // 响应“二次元器件汇总”按钮指令 (展开绑定元件组子 BOM 并在最后一页生成【二次元器件汇总】)
            else if (controlId == "btnSecondaryComponentsSub")
            {
                // 调度业务服务分部类：智能分流或弹出分类选择向导汇总二次元器件
                ExcelServices.ShowSecondaryComponentSummaryDialogOrExport();
            }
            // 响应“撤销”按钮指令 (标记内容，不使用快捷键)
            else if (controlId == "btnUndoAction" || controlId == "btnUndoRedoSub")
            {
                // 若有可撤销操作则执行撤销
                if (ExcelServices.CanUndo)
                {
                    // 调度执行撤销业务
                    ExcelServices.Undo();
                    // 撤销后即时刷新 Ribbon 按钮的显示文本与启用状态
                    InvalidateRibbon();
                }
                else
                {
                    // 给出友好状态提示
                    System.Windows.Forms.MessageBox.Show("当前没有可撤销的插件操作记录。", "撤销提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
                }
            }
            // 响应“还原/重做”按钮指令 (标记内容，不使用快捷键)
            else if (controlId == "btnRedoAction")
            {
                // 若有可还原重做操作则执行重做
                if (ExcelServices.CanRedo)
                {
                    // 调度执行重做业务
                    ExcelServices.Redo();
                    // 还原后即时刷新 Ribbon 按钮的显示文本与启用状态
                    InvalidateRibbon();
                }
                else
                {
                    // 给出友好状态提示
                    System.Windows.Forms.MessageBox.Show("当前没有可还原的重做记录。", "还原提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
                }
            }
            // 响应“清空撤销历史”按钮指令
            else if (controlId == "btnClearUndoHistory")
            {
                // 调度执行清空所有历史
                ExcelServices.ClearUndoHistory();
                // 即时刷新 Ribbon 控件状态为禁用/无记录
                InvalidateRibbon();
                // 弹出清空成功提示
                System.Windows.Forms.MessageBox.Show("已成功清空所有撤销与还原历史记录！", "系统提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
            }
            // 响应“打开目录”小图标按钮指令
            else if (controlId == "btnOpenWorkbookDir")
            {
                // 调用公共业务服务打开当前活动工作簿所在目录
                ExcelServices.OpenCurrentWorkbookDirectory();
            }
            // 响应“复制”小图标按钮指令
            else if (controlId == "btnSaveAndCopyWorkbook")
            {
                // 调用公共业务服务保存并复制当前活动工作簿到系统剪贴板
                ExcelServices.SaveAndCopyCurrentWorkbookToClipboard();
            }
        }

        #region 撤销/还原动态标记与状态控制回调 (无快捷键)

        /// <summary>
        /// 动态获取撤销按钮的显示标签：标记具体可撤销的内容，不包含快捷键
        /// </summary>
        public string GetUndoLabel(IRibbonControl control)
        {
            // 判断当前是否有可撤销记录
            if (ExcelServices.CanUndo)
            {
                // 获取当前可撤销操作的业务描述
                string name = ExcelServices.CurrentUndoName ?? "上一步操作";
                // 若描述文本过长则进行安全截断保护，防止溢出功能区
                return name.Length > 16 ? $"撤销: {name.Substring(0, 15)}..." : $"撤销: {name}";
            }
            // 无记录时返回默认纯净标签 (杜绝出现快捷键)
            return "撤销 (无)";
        }

        /// <summary>
        /// 动态获取还原按钮的显示标签：标记具体可还原的内容，不包含快捷键
        /// </summary>
        public string GetRedoLabel(IRibbonControl control)
        {
            // 判断当前是否有可还原重做记录
            if (ExcelServices.CanRedo)
            {
                // 获取当前可还原操作的业务描述
                string name = ExcelServices.CurrentRedoName ?? "上一步操作";
                // 若描述文本过长则进行安全截断保护
                return name.Length > 16 ? $"还原: {name.Substring(0, 15)}..." : $"还原: {name}";
            }
            // 无记录时返回默认纯净标签 (杜绝出现快捷键)
            return "还原 (无)";
        }

        /// <summary>
        /// 动态获取撤销按钮的屏幕提示 (Screentip)
        /// </summary>
        public string GetUndoScreentip(IRibbonControl control)
        {
            // 若有可撤销记录展示明确操作名，否则展示无记录提示
            return ExcelServices.CanUndo ? $"撤销: {ExcelServices.CurrentUndoName}" : "暂无可撤销记录";
        }

        /// <summary>
        /// 动态获取还原按钮的屏幕提示 (Screentip)
        /// </summary>
        public string GetRedoScreentip(IRibbonControl control)
        {
            // 若有可还原记录展示明确操作名，否则展示无记录提示
            return ExcelServices.CanRedo ? $"还原: {ExcelServices.CurrentRedoName}" : "暂无可还原记录";
        }

        /// <summary>
        /// 动态获取撤销按钮的高级气泡提示 (Supertip)
        /// </summary>
        public string GetUndoSupertip(IRibbonControl control)
        {
            // 判断撤销状态
            if (ExcelServices.CanUndo)
            {
                // 标记可撤回的内容详情
                return $"标记撤回内容：{ExcelServices.CurrentUndoName}\n点击即可将工作表数据安全回滚至操作前状态，并在表格中自动定位高亮该内容。";
            }
            // 返回无记录说明
            return "当前历史栈中没有可以撤销的插件操作记录。";
        }

        /// <summary>
        /// 动态获取还原按钮的高级气泡提示 (Supertip)
        /// </summary>
        public string GetRedoSupertip(IRibbonControl control)
        {
            // 判断还原状态
            if (ExcelServices.CanRedo)
            {
                // 标记可还原的内容详情
                return $"标记还原内容：{ExcelServices.CurrentRedoName}\n点击即可重新应用已被撤销的操作。";
            }
            // 返回无记录说明
            return "当前历史栈中没有可以还原的重做操作记录。";
        }

        /// <summary>
        /// 动态获取撤销按钮的启用/禁用状态
        /// </summary>
        public bool GetUndoEnabled(IRibbonControl control)
        {
            // 依据业务撤销栈深度动态启用或禁用
            return ExcelServices.CanUndo;
        }

        /// <summary>
        /// 动态获取还原按钮的启用/禁用状态
        /// </summary>
        public bool GetRedoEnabled(IRibbonControl control)
        {
            // 依据业务重做栈深度动态启用或禁用
            return ExcelServices.CanRedo;
        }

        /// <summary>
        /// 动态获取清空撤销历史按钮的启用状态
        /// </summary>
        public bool GetClearHistoryEnabled(IRibbonControl control)
        {
            // 仅当存在撤销或重做历史时允许点击清空
            return ExcelServices.CanUndo || ExcelServices.CanRedo;
        }

        /// <summary>
        /// 将 Ribbon 控件 ID 解析为中文功能展示名称，供后台监控统计使用
        /// </summary>
        private static string ResolveMenuLabel(string controlId)
        {
            // 按按钮 ID 映射对应的中文标签，未命中时回退原 ID（服务端仍会二次兜底翻译）
            return controlId switch
            {
                "btnEnterprise" => "企业设置",
                "btnProfile" => "我的资料",
                "btnBindCloudProject" => "绑定云端项目",
                "btnSyncCabinetsToCloud" or "btnSyncCabinetsToCloudMenu" => "推送到云端箱柜",
                "btnOpenWorkbookDir" => "打开文件目录",
                "btnSaveAndCopyWorkbook" => "保存并复制文件",
                "btnNewProject" => "新建项目",
                "btnCategorySub" => "分类",
                "btnNewCategory" => "新建分类",
                "btnEditCategory" => "编辑分类",
                "btnCopyCategory" => "复制分类",
                "btnInsertCopiedCategory" => "插入复制的分类",
                "btnMergeCategory" => "合并分类",
                "btnDeleteCategory" => "删除分类",
                "btnDeleteZeroQuantityCabinets" => "删除无数量的箱柜",
                "btnNewCabinet" => "新建箱柜",
                "btnNewCabinetNoDetail" => "新建无明细箱柜",
                "btnBatchNewCabinet" => "批建箱柜",
                "btnEditCabinet" => "编辑箱柜信息",
                "btnCutCabinet" => "剪切箱柜",
                "btnCopyCabinet" => "复制箱柜",
                "btnInsertCopiedCabinet" => "插入复制的箱柜",
                "btnDeleteCabinet" => "删除箱柜",
                "btnReorderCabinet" => "箱柜调序",
                "btnImportCabinetBOM" => "导入箱柜BOM",
                "btnSmartImportCabinetBOM" => "智能导入箱柜BOM",
                "btnCloudSolution" => "云方案",
                "btnCloudMaterialMain" => "云物料",
                "btnCloudMatchSetting" => "物料匹配与品牌规则",
                "btnCloudOnlinePriceSearch" or "btnOnlinePriceSearch" => "在线查价",
                "btnCloudComponentManage" => "元器件数据管理",
                "btnCloudComponentAttachment" => "选配配套附件",
                "btnSummaryAdjustPrice" => "汇总调价",
                "btnDistributedAdjustPrice" => "分布调价",
                "btnOneKeyAdjustTotalBatch" or "btnOneKeyAdjustTotal" => "总价一键调整",
                "btnAutoMatchPrice" => "一键匹配价格",
                "btnEstimateBusbarUsage" => "母排用量一键预估",
                "btnEstimateCabinetSizeSub" => "箱体尺寸一键预估",
                "btnBusbarBatchPrice" => "母排一键改价",
                "btnCabinetBatchPrice" => "箱体一键改价",
                "btnMultiPlanQuoteSub" => "多方案报价",
                "btnQuotationCheckSub" or "btnQuotationCheck" or "btnQuotationCheckTools" => "报价智能核验",
                "btnModelParamParser" => "识别极数电流",
                "btnModelParamParserSettings" => "极数电流识别设置",
                "btnComponentGroupRule" => "生成二次元件",
                "btnSecondaryDwgBinding" => "绑定二次图纸",
                "btnComponentGroupCurrentCabinet" => "仅生成当前箱柜二次",
                "btnComponentGroupAllCategories" => "生成全部项目分类二次",
                "btnComponentGroupSetting" => "二次生成设置",
                "btnCabinetAuxCalc" => "辅材壳体填写",
                "btnCabinetAuxCurrentCabinet" => "当前箱柜辅材填写",
                "btnCabinetAuxUpdateCurrent" => "更新当前分类辅材",
                "btnCabinetAuxUpdateAll" => "更新所有分类辅材",
                "btnCabinetAuxSettings" => "辅材壳体设置",
                "btnFormulaAdjustFee" => "公式法调费",
                "btnCoefficientAdjustFee" => "系数法调费",
                "btnSmartMaterial" => "智能算料",
                "btnFormulaToValue" => "费用公式转值",
                "btnAdvancedAdjustTotal" => "总价高级调整",
                "btnTargetSheetPriceAdjust" => "按目标表调价",
                "btnFeeSettingSub" => "费用设定",
                "btnUndoAction" => "撤销操作",
                "btnRedoAction" => "重做操作",
                "btnClearUndoHistory" => "清空撤销历史",
                "btnQuoteAnalysis" => "报价分析大屏",
                "btnReportRegular" => "常规样式报表",
                "btnReportCustomUser" => "用户定制报表",
                "btnMaterialStatSub" => "材料统计",
                "btnPickListSub" => "领料清单",
                "btnLaborListSub" => "人工清单",
                "btnFinishedHandoverSub" => "成品交接单",
                "btnDimensionsInstallModeSub" => "尺寸安装方式",
                "btnDoorLabelsSub" => "门板标签",
                "btnSecondaryComponentsSub" => "二次元器件汇总",
                "btnSpotlightSettings" => "聚光灯设置",
                "btnSpotlightModeCross" => "聚光灯十字高亮",
                "btnSpotlightModeRow" => "聚光灯高亮当前行",
                "btnSpotlightModeCol" => "聚光灯高亮当前列",
                "btnRepairCurrentCategory" or "btnRepairCurrentCategorySub" or "btnRepairCurrentInTools" => "修复当前分类表",
                "btnRepairAllCategories" or "btnRepairAllInTools" => "修复全部分类表",
                "btnToggleCadTaskPane" => "CAD分屏",
                "btnCopperBusbarCalc" => "母排铜排计算",
                "btnSmartInput" => "智能输入",
                "btnCabinetModelPipeline" => "三箱型号添写",
                "btnComponentParamMatch" => "图纸参数匹配",
                "btnCrossSheetFind" => "跨表查找",
                "btnSettings" => "插件设置",
                "btnMenuAboutUpdate" => "关于与更新",
                "btnPlatformService" => "无代码平台",
                "btnPlatformMall" => "鑫壬商城",
                "btnPlatformFlat" => "电气共享平台",
                "btnEcosystemUpdate" => "版本更新",
                _ => controlId
            };
        }

        #endregion
    }
}
