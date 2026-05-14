using System;
using System.Collections.Generic;
using System.Data;
using MySql.Data.MySqlClient;
using System.Windows.Forms;
using OHLD.Common;
using OHLD.Model;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using OHLD.Model.Structure;

namespace OHLD.UI
{
    public partial class CloudDataManage : Form
    {
        public static List<string> disconnecttensionHead = new List<string> { "ID", "覆冰厚度(mm)", "冰区：轻冰区L，中冰区M，重冰区H", "地形(平丘、山地，只有轻冰区需要填写)", "杆塔类型名称(直线塔、耐张塔)", "塔型编号(1代表直线塔，2代表耐张塔)", "地线断线张力百分比", "单导线断线张力百分比", "双分裂导线断线张力百分比", "三分裂及以上导线断线张力百分比", "备注","填写人", "填写时间", "校核人", "校核时间", "审核人", "审核时间", "批准人", "批准时间" };
        public static List<string> iceunbalancetensionHead = new List<string> { "ID", "覆冰厚度(mm)", "冰区：轻冰区L，中冰区M，重冰区H", "杆塔类型名称(直线塔、耐张塔)", "塔型编号(1代表直线塔，2代表耐张塔)", "线路重要等级","地线不平衡张力百分比", "导线不平衡张力百分比","备注","填写人", "填写时间", "校核人", "校核时间", "审核人", "审核时间", "批准人", "批准时间" };
        public static List<string> ground_deviceHead = new List<string> {"ID", "类别", "型号", "电压等级(kV)", "土壤电阻率(Ωm)", "工频电阻(Ω)", 
                                                                        "图文件名", "塔基地形", "主要尺寸H(m)", "主要尺寸L(m)", "主要尺寸S(m)", 
                                                                        "圆钢接地体长度(m)", "圆钢接地体质量(kg)", "接地角钢长度(m)", "接地角钢质量(kg)", "石墨围框与射线长度(m)", 
                                                                        "石墨围框与射线质量(kg)", "石墨布质量(kg)", "石墨布长度(m)", "引下线连接件(套)", "水平接地连接件(套)", 
                                                                        "水平接地连接件质量(kg)", "引下线长度(m)", "引下线质量(kg)", "引下装置个数", "引下镀锌扁钢质量(kg)", 
                                                                        "石墨接地引下线连接件质量(kg)", "紧固件质量(kg)", "接地材料总质量(kg)", "接地模块数", "土石方量(m3)",
                                                                        "备注", "型号和参数来源","累计下载次数", "填写人", "填写时间", 
                                                                        "校核人", "校核时间", "审核人", "审核时间", "批准人", "批准时间" };
        public static List<string> hardware_adjlengthHead = new List<string> { "ID", "类别", "型号", "结构强度(kN)", "质量(kg)", "几档调节", "调长1(mm)", "调长2(mm)", "调长3(mm)", "调长4(mm)", "调长5(mm)", "调长6(mm)", "调长7(mm)", "调长8(mm)", "调长9(mm)", "调长10(mm)", "调长11(mm)", "调长12(mm)", "调长13(mm)", "备注", "型号和参数来源", "填写人", "填写时间", "校核人", "校核时间", "审核人", "审核时间", "批准人", "批准时间" };
        public static List<string> hardware_protectiveHead = new List<string> { "ID", "类别", "型号", "适用导线", "导线分裂数","导线分裂间距(mm)","质量(kg)", "备注", "型号和参数来源", "填写人", "填写时间", "校核人", "校核时间", "审核人", "审核时间", "批准人", "批准时间" };
        public static List<string> hardware_totowerHead = new List<string> { "ID", "类别", "型号",  "结构强度(kN)", "要求塔材挂点板数", "宽度L(mm)", "高度H(mm)", "开口宽度C(mm)", "螺杆直径M(mm)", "质量(kg)", "备注", "型号和参数来源", "填写人", "填写时间", "校核人", "校核时间", "审核人", "审核时间", "批准人", "批准时间" };
        public static List<string> insulatorHead = new List<string> { "ID", "类别", "材质", "型号", "名称", "交直流", "电压等级(kV)","破坏负荷(kN)", "质量(kg)", "公称直径(mm)", "结构高度(mm)", "爬电距离(kV/mm)","连接标记", "低压端均压环外径(mm)", "高压端均压环外径(mm)", "受风面积(m2)", "备注", "型号和参数来源", "填写人", "填写时间", "校核人", "校核时间", "审核人", "审核时间", "批准人", "批准时间" };
        public static List<string> insulator_stringHead = new List<string> { "ID","型号", "电压等级(kV)", "导线型号", "串型", "图文件名", "单肢荷载强度(kN)", "绝缘子类别", "联数", "挂点数", "导线分裂间距(mm)",
                                                        "联间距(mm)","国网金具串型号","国网金具串名称","不含均压屏蔽环的串质量(kg)","均压屏蔽环质量(kg)","金具总质量(kg)","不含调长金具的串长或V串肢长(mm)","适用导线或地线","导线分裂数","导线布置方式",
                                                        "每根子导线线夹数","连塔金具一","外肢连塔金具","受风面积(m2)","挂点侧绝缘子连接金具型号","电线侧绝缘子连接金具型号","耐张串DB板型号","耐张串调长用P板型号","耐张串PT板型号","I串DB板型号",
                                                        "I串PT板1型号","I串PT板2型号","V串内肢DB板型号","V串外肢DB板型号","V串内肢PT板1型号","V串内肢PT板2型号","V串内肢PT板3型号","V串外肢PT板1型号","V串外肢PT板2型号","V串外肢PT板3型号",
                                                        "V串联板挂孔间距(mm)","V串联板挂孔以下至最下端子导线长度(mm)", "跳线支撑管型号","跳线支撑管质量(kg)","跳线支撑管长度(m)","跳线支撑管受风面积(m2)","备注","累计下载次数","型号和参数来源", "填写人",
                                                        "填写时间" , "校核人", "校核时间", "审核人", "审核时间", "批准人", "批准时间" };
        public static List<string> weatherHead = new List<string> { "ID","气象区名称", "风速(m/s)", "覆冰(mm)", "最低气温(℃)", "平均气温(℃)", "大风同时气温(℃)", "覆冰同时气温(℃)", "最高气温(℃)", "冰区轻L中M重H", "曾用工程","备注","填写人", "填写时间", "校核人", "校核时间", "审核人", "审核时间", "批准人", "批准时间" };
        public static List<string> wireHead = new List<string> { "ID", "型号", "截面积(mm2)", "直径(mm)", "额定拉断力(N)", "单位质量(kg/m)", "弹性模量(N/mm2)", "温度膨胀系数", "新线降温值(℃)", "新线系数", "防舞增重系数", "铝钢截面比参考值", "型号和参数来源", "填写人", "填写时间", "校核人", "校核时间", "审核人", "审核时间", "批准人", "批准时间" };
        public static List<string> userinformHead = new List<string> { "ID", "用户RTX", "用户名",  "最近登录时间" , "累计登录次数", "部门","重置密码" };
        public static List<string> voltageidHead = new List<string> { "ID", "电压等级(kV)", "回路数，用于杆塔荷载计算和光缆长度计算", "每回相极数", "对应电压等级工程中最常用的导线分裂数", "跳线长度m", "杆塔最高点至最下层导线横担的垂距(m)，仅用于计算光缆长度", "较长一侧地线横担长度(m)，仅用于计算光缆长度", "线路重要等级", "常用耐张塔 每相需要跳线金具串数", "每串跳线重锤片质量(kg)", "中导线与下导线垂距(m)，开荷载用", "常用直线塔 每相悬垂金具串数", "字段" };
        public static List<string> seansonfHead = new List<string> { "ID", "埋设深度(m)", "季节系数" };
        public static List<string> spacerHead = new List<string> { "ID", "平均次档距(m)", "安装1只时档内最小线长(m)","安装2只时档内最小线长(m)", "安装3只时档内最小线长(m)", "安装4只时档内最小线长(m)", "安装5只时档内最小线长(m)", "安装6只时档内最小线长(m)", "安装7只时档内最小线长(m)", "安装8只时档内最小线长(m)", "安装9只时档内最小线长(m)", "安装10只时档内最小线长(m)",
                                                                    "安装11只时档内最小线长(m)","安装12只时档内最小线长(m)","安装13只时档内最小线长(m)","安装14只时档内最小线长(m)","安装15只时档内最小线长(m)","安装16只时档内最小线长(m)","安装17只时档内最小线长(m)","安装18只时档内最小线长(m)","安装19只时档内最小线长(m)","安装20只时档内最小线长(m)",
                                                                    "安装21只时档内最小线长(m)","安装22只时档内最小线长(m)","安装23只时档内最小线长(m)","安装24只时档内最小线","安装25只时档内最小线长(m)","安装26只时档内最小线长(m)","安装27只时档内最小线长(m)",
                                                                    "备注", "填写人","填写时间" , "校核人", "校核时间", "审核人", "审核时间", "批准人", "批准时间" };
        public static List<string> spacer_wireHead = new List<string> { "ID",  "安装方案", "导线分裂数", "平均次档距", "导线型号", "参考覆冰值","图文件名","安装1只时档内最小线长(m)","安装2只时档内最小线长(m)", "安装3只时档内最小线长(m)", "安装4只时档内最小线长(m)", "安装5只时档内最小线长(m)", "安装6只时档内最小线长(m)", "安装7只时档内最小线长(m)", "安装8只时档内最小线长(m)", "安装9只时档内最小线长(m)", "安装10只时档内最小线长(m)",
                                                                    "安装11只时档内最小线长(m)","安装12只时档内最小线长(m)","安装13只时档内最小线长(m)","安装14只时档内最小线长(m)","安装15只时档内最小线长(m)","安装16只时档内最小线长(m)","安装17只时档内最小线长(m)","安装18只时档内最小线长(m)","安装19只时档内最小线长(m)","安装20只时档内最小线长(m)",
                                                                    "安装21只时档内最小线长(m)","安装22只时档内最小线长(m)","安装23只时档内最小线长(m)","安装24只时档内最小线","安装25只时档内最小线长(m)","安装26只时档内最小线长(m)","安装27只时档内最小线长(m)",
                                                                    "备注", "填写人","填写时间" , "校核人", "校核时间", "审核人", "审核时间", "批准人", "批准时间" };
        public static List<string> usecountHead = new List<string> { "ID",  "功能模块", "使用次数" };
        public static List<string> UserinformPrompt = new List<string>//用户信息表的提示信息
        {
            "不能为空且不能重复，请严格按顺序编号",
            "建议采用RTX号作为用户名",
            "用户的真实姓名",
            "不用填，用户登录后会自动更新",
            "只能是≥0的整数，不填也行",
            "填实际部门即可，不影响啥",
            "待各列填写无误，点击上方“保存”键后，再点击“重置密码”按钮"
        };
        public CloudDataManage()
        {
            InitializeComponent();
        }

        private void CloudDataManage_Load(object sender, EventArgs e)
        {
            DataGridViewHelper.EnableDoubleBuffering(this.dataGridView1);// 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.AddRowNumbers(this.dataGridView1);//datagridview添加行号
            this.Text = "云端数据库数据管理";
            Remark00.Text = "如需添加数据，请在最下方空白行添加，然后点“保存”键";
            dataGridView1.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter; //设置表头文字居中对齐
            dataGridView1.DefaultCellStyle.Font = new Font("Microsoft Sans Serif", 11); // 设置字体大小为11
            LoadTreeViewData();// 1. 首先加载TreeView的结构数据（原有的代码）
            treeView1.AfterSelect += TreeView1_AfterSelect;
        }

        private void LoadTreeViewData()
        {
            Dictionary<string, string> tableNameMap = new Dictionary<string, string>()
            {
                {"files_mb", "文件_计算模板等"},
                {"files_mx", "文件_金具串三维模型"},
                {"files_tu", "文件_图纸"},
                {"disconnecttension", "数据_断线纵向张力规范取值"},
                {"iceunbalancetension", "数据_覆冰纵向不平衡张力规范取值"},
                {"ground_device", "数据_接地装置"},
                {"hardware_adjlength", "数据_调长金具"},
                {"hardware_protective", "数据_防护金具"},
                {"hardware_totower", "数据_连塔金具"},                

                {"insulator", "数据_绝缘子"},
                {"insulator_string", "数据_金具串"},
                {"seansonf", "数据_土壤季节系数"},
                {"spacer", "数据_间隔棒安装方案"},
                {"spacer_wire", "数据_不同导线和覆冰值的常用间隔棒安装方案"},
                {"voltageid", "数据_电压等级及其对应的通用参数"},
                {"weather", "数据_气象条件"},
                {"wire", "数据_导地线"},
                {"userinform", "用户信息"},
                {"usecount", "功能模块使用次数" }
            };

            // 从数据库加载所有表名并构建树结构
            DataTable tableNamesTable = new DataTable();
            using (var conn = new MySqlConnection(Global.SQLConnectionString))
            {
                try
                {
                    conn.Open();
                    // 查询数据库中所有表名
                    string tableQuery = "SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA = @Schema ORDER BY TABLE_NAME";
                    MySqlCommand cmd = new MySqlCommand(tableQuery, conn);
                    cmd.Parameters.AddWithValue("@Schema", conn.Database); // 获取当前连接的数据库名
                    MySqlDataAdapter adapter = new MySqlDataAdapter(cmd);
                    adapter.Fill(tableNamesTable);
                    // 清空原有树节点
                    treeView1.Nodes.Clear();

                    // 构建表名树节点
                    foreach (DataRow row in tableNamesTable.Rows)
                    {
                        string originalTableName = row["TABLE_NAME"].ToString();

                        // 查找中文名称（如果没有映射则显示原表名）
                        string chineseName = tableNameMap.TryGetValue(originalTableName, out string name)
                            ? name
                            : originalTableName; // 未映射时显示原表名

                        // 创建节点（显示中文，但Tag保留原表名用于后续操作）
                        TreeNode tableNode = new TreeNode(chineseName);
                        tableNode.Tag = $"Table|{originalTableName}"; // Tag存原表名，方便后续查询等操作
                        treeView1.Nodes.Add(tableNode);
                    }

                    // 展开所有节点
                    foreach (TreeNode node in treeView1.Nodes)
                    {
                        node.Expand();
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"表名加载错误: {ex.Message}");
                }
            }

        }
        private void TreeView1_AfterSelect(object sender, TreeViewEventArgs e)
        {
            // 包含代码中所有涉及的表名，后续新增表只需在此添加，大小写不敏感
            var allowedTables = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "files_mb", "files_mx", "files_tu",// 1文件类特殊表                
                "userinform","usecount",//"// 2用户信息特殊表
                "disconnecttension", "iceunbalancetension", "hardware_adjlength",
                "hardware_protective", "hardware_totower", "ground_device", "insulator",
                "insulator_string", "seansonf", "spacer", "spacer_wire", "voltageid",
                "weather", "wire"// 3普通业务表
            };
            // 获取选中的节点
            TreeNode selectedNode = e.Node;
            if (selectedNode == null) return;

            // 解析 Tag 获取原始表名（Tag 格式为 "Table|原始表名"）
            string tagValue = selectedNode.Tag?.ToString();
            if (string.IsNullOrEmpty(tagValue) || !tagValue.StartsWith("Table|"))
            {
                // 不是表节点，清空 DataGridView
                dataGridView1.DataSource = null;
                dataGridView1.Columns.Clear(); // 清空列
                dataGridView1.Rows.Clear(); // 清空行
                lblTableName.Text = "数据库中数据表名：";
                return;
            }
            // 获取选中的节点

            // ========== 改造点2：优化Split分割，增加数组长度判断，避免索引越界 ==========
            string[] tagParts = tagValue.Split('|');
            if (tagParts.Length < 2 || string.IsNullOrEmpty(tagParts[1]))
            {
                MessageBox.Show("Tag格式错误，未获取到有效的表名", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                dataGridView1.DataSource = null;
                lblTableName.Text = "数据库中数据表名：";
                return;
            }

            // 提取原始表名（数据库中实际的表名）并去除首尾空格
            string originalTableName = tagParts[1].Trim();

            // ========== 改造点3：白名单核心校验 - 防注入关键步骤 ==========
            if (!allowedTables.Contains(originalTableName))
            {
                MessageBox.Show($"非法表名【{originalTableName}】，拒绝访问！", "安全提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                dataGridView1.DataSource = null;
                lblTableName.Text = "数据库中数据表名：";
                return;
            }

            // 表名合法，设置显示
            lblTableName.Text = originalTableName;

            // 构造查询语句（使用原始表名查询）
            List<string> columnHeaders = new List<string>();

            // 1处理特殊表：files_mb、files_mx、files_tu，这几个是包含文件的表，二进制数那一栏不能显示出来，否则会卡死。
            if (originalTableName.Equals("files_mb", StringComparison.OrdinalIgnoreCase) ||
                originalTableName.Equals("files_mx", StringComparison.OrdinalIgnoreCase) ||
                originalTableName.Equals("files_tu", StringComparison.OrdinalIgnoreCase))
            {
                save.Visible = false;//隐藏保存按钮
                delete.Visible = false;//隐藏删除按钮
                if (Global.AdministratorOrNot == 2)//超级管理员才允许删除文件
                    delete.Visible = true;//显示删除按钮
                refresh.Visible = true;//显示刷新按钮 
                upload.Visible = true;//显示上传按钮
                download.Visible = true;//显示下载按钮
                Remark00.Text = "如需添加文件，请点击“上传”键。";
                Remark00.ForeColor = Color.LightPink;
                dataGridView1.Columns.Clear();
                if (dataGridView1.Columns.Contains("ResetPwdCol"))
                {
                    dataGridView1.Columns.Remove("ResetPwdCol");
                }
                // ========== 改造点4：MySQL表名用反引号`包裹，规范拼接 ==========
                string query = $"SELECT file_type, file_name, file_format, file_size, upload_date, uploader FROM `{originalTableName}`";
                DataGridViewHelper.CloudToDGV(query, originalTableName, dataGridView1);
                dataGridView1.ClearSelection(); //清除蓝色选中行
            }

            // 2处理特殊表：userinform，这个表更特殊，为了保密，不能显示用户的密码，也没有显示用户的层级：是管理员还是超级管理员。
            else if (originalTableName.Equals("userinform", StringComparison.OrdinalIgnoreCase))
            {
                DataGridViewHelper.BindColumnTooltips(dataGridView1, UserinformPrompt);//给DataGridView每一列设置注释提醒
                upload.Visible = false;//隐藏上传按钮
                download.Visible = false;//隐藏下载按钮
                refresh.Visible = false;//隐藏刷新按钮,因为一刷新有些列就换了。导致错误
                delete.Visible = true;//显示删除按钮
                save.Visible = true;//显示保存按钮
                Remark00.Text = "注：如需添加用户，请先在最下方空白单元格填入索引号、用户名等信息、然后点上方“保存”键，最后点重置密码。";
                Remark00.ForeColor = Color.Red;
                // ========== 改造点4：MySQL表名用反引号`包裹，规范拼接 ==========
                string query = $"SELECT ID, UserRTX, UserName, LastLoginTime, NumberOfLogins, Department FROM `{originalTableName}`";
                DataGridViewHelper.CloudToDGV(query, originalTableName, dataGridView1);

                foreach (DataGridViewRow row in dataGridView1.Rows)
                {
                    if (!row.IsNewRow)// 跳过新增行（IsNewRow是DataGridView自带的“空白新增行”，不用处理）
                    {
                        row.Tag = row.Cells["UserRTX"].Value?.ToString(); // 把当前行的UserRTX原始值存到row.Tag属性
                    }
                }

                dataGridView1.ClearSelection(); //清除蓝色选中行

                if (dataGridView1.Columns.Contains("ResetPwdCol"))
                {
                    dataGridView1.Columns.Remove("ResetPwdCol");
                }

                // 2. 添加「重置密码为123456」按钮列
                DataGridViewButtonColumn resetCol = new DataGridViewButtonColumn();
                resetCol.Name = "ResetPwdCol"; // 列唯一标识（用于判断点击事件）
                resetCol.Text = "重置密码为123456"; // 按钮显示文本
                resetCol.UseColumnTextForButtonValue = true; // 按钮文本使用列的Text值
                resetCol.Width = 150; // 按钮列宽度（可按需调整）
                dataGridView1.Columns.Add(resetCol); // 添加到DataGridView最后一列
                                                     // 3. 绑定按钮点击事件（执行密码重置）
                dataGridView1.CellContentClick -= DataGridView1_ResetPwd_Click; // 先移除避免重复绑定
                dataGridView1.CellContentClick += DataGridView1_ResetPwd_Click;
            }
            else
            {
                upload.Visible = false;//隐藏上传按钮
                download.Visible = false;//隐藏下载按钮
                refresh.Visible = true;//隐藏刷新按钮                
                delete.Visible = true;//显示删除按钮
                save.Visible = true;//显示保存按钮
                Remark00.Text = "注：如需添加数据，请先在最下方空白单元格填入、然后点上方“保存”键。";
                Remark00.ForeColor = Color.LightPink;
                if (originalTableName == "disconnecttension") columnHeaders = disconnecttensionHead;
                else if (originalTableName == "iceunbalancetension") columnHeaders = iceunbalancetensionHead;
                else if (originalTableName == "hardware_adjlength") columnHeaders = hardware_adjlengthHead;
                else if (originalTableName == "hardware_protective") columnHeaders = hardware_protectiveHead;
                else if (originalTableName == "hardware_totower") columnHeaders = hardware_totowerHead;
                else if (originalTableName == "ground_device") columnHeaders = ground_deviceHead;

                else if (originalTableName == "insulator") columnHeaders = insulatorHead;
                else if (originalTableName == "insulator_string") columnHeaders = insulator_stringHead;
                
                else if (originalTableName == "seansonf") columnHeaders = seansonfHead;
                else if (originalTableName == "spacer") columnHeaders = spacerHead;
                else if (originalTableName == "spacer_wire") columnHeaders = spacer_wireHead;
                else if (originalTableName == "voltageid") columnHeaders = voltageidHead;
                else if (originalTableName == "weather") columnHeaders = weatherHead;
                else if (originalTableName == "wire") columnHeaders = wireHead;
                else if (originalTableName == "usecount") columnHeaders = usecountHead;
                dataGridView1.Columns.Clear();
                if (dataGridView1.Columns.Contains("ResetPwdCol"))
                {
                    dataGridView1.Columns.Remove("ResetPwdCol");
                }
                // 调用已有方法加载数据到 DataGridView
                DataGridViewHelper.CloudAllToDGV(originalTableName, columnHeaders, dataGridView1);//加载数据到DataGridView
            }
        }

        private void DataGridView1_ResetPwd_Click(object sender, DataGridViewCellEventArgs e)
        {
            // 只处理「重置密码」列的点击（排除表头行）
            if (e.ColumnIndex == dataGridView1.Columns["ResetPwdCol"].Index && e.RowIndex >= 0)
            {
                // 获取当前行的用户信息（ID是唯一标识，UserName用于提示）
                DataGridViewRow selectedRow = dataGridView1.Rows[e.RowIndex];
                int userId = Convert.ToInt32(selectedRow.Cells["ID"].Value); // 假设ID列名是ID
                string userName = selectedRow.Cells["UserName"].Value?.ToString() ?? "未知用户";

                // 弹出确认提示框
                DialogResult result = MessageBox.Show(
                    $"是否确定将用户【{userName}】（ID：{userId}）的密码重置为 123456？\n重置后请告知用户及时修改密码！",
                    "确认重置密码", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

                if (result == DialogResult.Yes)
                {
                    // 执行MySQL密码更新（重置为123456）
                    ResetUserPasswordToMySQL(userId);
                }
            }
        }

        private void ResetUserPasswordToMySQL(int userId)
        {
            // MySQL连接字符串（替换为你的实际配置）
            string newPwd = "123456"; // 要重置的密码
            // 【重要】实际项目请加密密码（示例用SHA256，替换下方注释代码）
            // newPwd = EncryptPassword(newPwd);

            try
            {
                using (MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString))
                {
                    conn.Open();
                    // SQL更新语句（参数化查询，防止SQL注入）
                    string updateSql = "UPDATE userinform SET Password = @NewPwd WHERE ID = @UserId;";
                    MySqlCommand cmd = new MySqlCommand(updateSql, conn);

                    // 添加参数（避免SQL注入，必须用参数化！）
                    cmd.Parameters.AddWithValue("@NewPwd", newPwd);
                    cmd.Parameters.AddWithValue("@UserId", userId);

                    // 执行更新并获取受影响行数
                    int affectedRows = cmd.ExecuteNonQuery();
                    if (affectedRows > 0)
                    {
                        MessageBox.Show($"用户密码重置成功！\n新密码：123456", "成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show("密码重置失败：未找到该用户或密码未变更", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"密码重置异常：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // --------------- 可选：密码加密方法（SHA256，实际项目必用）---------------
        private string EncryptPassword(string pwd)
        {
            using (System.Security.Cryptography.SHA256 sha256 = System.Security.Cryptography.SHA256.Create())
            {
                byte[] pwdBytes = System.Text.Encoding.UTF8.GetBytes(pwd);
                byte[] hashBytes = sha256.ComputeHash(pwdBytes);
                return BitConverter.ToString(hashBytes).Replace("-", "").ToLower();
            }
        }

        /// <summary>
        /// 获取指定表的所有列名（用于 DataGridView 表头）
        /// </summary>
        private List<string> GetTableColumnNames(string tableName)
        {
            List<string> columnNames = new List<string>();
            using (var conn = new MySqlConnection(Global.SQLConnectionString))
            {
                try
                {
                    conn.Open();
                    // 查询表的列信息（适用于 MySQL）
                    string query = @"SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = @Schema AND TABLE_NAME = @TableName ORDER BY ORDINAL_POSITION"; // 按列顺序排序

                    MySqlCommand cmd = new MySqlCommand(query, conn);
                    cmd.Parameters.AddWithValue("@Schema", conn.Database); // 当前数据库名
                    cmd.Parameters.AddWithValue("@TableName", tableName);

                    using (MySqlDataReader reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            string colName = reader["COLUMN_NAME"].ToString();
                            columnNames.Add(colName);
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"获取列名失败: {ex.Message}");
                    return null;
                }
            }
            return columnNames;
        }

        private void refresh_Click(object sender, EventArgs e)
        {
            // 复用全局合法表名白名单
            var allowedTables = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "userinform", "wire", "weather", "spacer_wire",
                "files_mb", "files_mx", "files_tu", "hardware_adjlength",
                "hardware_protective", "hardware_totower", "ground_device",
                "insulator", "insulator_string", "disconnecttension", "iceunbalancetension",
                "voltageid", "seansonf", "spacer","usecount"
            };

            // 1. 获取并校验表名
            string tableName = lblTableName.Text.Trim();
            if (string.IsNullOrWhiteSpace(tableName))
            {
                MessageBox.Show("未获取到有效的数据表名！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (!allowedTables.Contains(tableName))
            {
                MessageBox.Show($"非法表名【{tableName}】，拒绝执行刷新操作！", "安全提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // 2. 构造SQL语句
            string strSql = string.Empty;
            if (tableName.Equals("userinform", StringComparison.OrdinalIgnoreCase))
            {
                strSql = $"SELECT ID, UserRTX, UserName, LastLoginTime, NumberOfLogins, Department FROM `{tableName}`";
            }
            else if (tableName.Equals("files_mb", StringComparison.OrdinalIgnoreCase) ||
                     tableName.Equals("files_mx", StringComparison.OrdinalIgnoreCase) ||
                     tableName.Equals("files_tu", StringComparison.OrdinalIgnoreCase))
            {
                strSql = $"SELECT file_type, file_name, file_format, file_size, upload_date, uploader FROM `{tableName}`";
            }
            else
            {
                strSql = $"SELECT * FROM `{tableName}`";
            }

            // 3. 数据库操作+绑定数据+从MySQL读取备注设置表头
            try
            {
                // 存储字段名-中文备注的映射
                Dictionary<string, string> colCommentMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                using (MySqlConnection Conn = new MySqlConnection(Global.SQLConnectionString))
                {
                    Conn.Open();

                    // ========== 步骤1：查询当前表的字段中文备注 ==========
                    string commentSql = $@"SELECT COLUMN_NAME, COLUMN_COMMENT 
                                   FROM INFORMATION_SCHEMA.COLUMNS 
                                   WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = @TableName 
                                   ORDER BY ORDINAL_POSITION";
                    using (MySqlCommand commentCmd = new MySqlCommand(commentSql, Conn))
                    {
                        commentCmd.Parameters.AddWithValue("@TableName", tableName);
                        using (MySqlDataReader commentDr = commentCmd.ExecuteReader())
                        {
                            while (commentDr.Read())
                            {
                                string colName = commentDr["COLUMN_NAME"].ToString();
                                string colComment = commentDr["COLUMN_COMMENT"].ToString();
                                // 备注非空时才添加映射
                                if (!string.IsNullOrWhiteSpace(colComment))
                                {
                                    colCommentMap[colName] = colComment;
                                }
                            }
                        }
                    }

                    // ========== 步骤2：执行原有查询，绑定数据 ==========
                    using (MySqlCommand Comm = new MySqlCommand(strSql, Conn))
                    {
                        using (MySqlDataReader dr0 = Comm.ExecuteReader())
                        {
                            DataTable dt = new DataTable();
                            dt.Load(dr0);
                            dataGridView1.DataSource = null;
                            dataGridView1.DataSource = dt;
                            dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue;
                        }
                    }
                }

                // ========== 核心改造：将字段备注映射为表头 ==========
                foreach (DataGridViewColumn col in dataGridView1.Columns)
                {
                    // 如果字段有备注，替换为备注；无备注则保留原字段名
                    if (colCommentMap.ContainsKey(col.Name))
                    {
                        col.HeaderText = colCommentMap[col.Name];
                    }
                    // 表头居中
                    col.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter;
                }

                // 清除选中行
                dataGridView1.ClearSelection();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"数据刷新失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                Console.WriteLine($"刷新失败详情：{ex.ToString()}");
            }
        }
        /// <summary>
        /// 删除按钮点击事件
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void delete_Click(object sender, EventArgs e)
        {
            // 1. 检查是否选中行（至少选中一行）
            if (dataGridView1.SelectedRows.Count == 0)
            {
                MessageBox.Show("请先选中要删除的行！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            // 2. 弹出确认对话框，防止误删
            DialogResult confirmResult = MessageBox.Show("确定要删除选中的行吗？删除后不可恢复！","删除确认",MessageBoxButtons.YesNo,MessageBoxIcon.Warning);

            if (confirmResult != DialogResult.Yes)
            {
                return; // 用户取消删除，直接返回
            }
            label1.Text = "正在删除，请稍等";
            // 3. 获取选中行的「主键字段值」（关键：用于同步删除 MySQL 数据）
            string primaryKeyColumn = "ID"; // 替换为你的 MySQL 表的主键列名（如 tower_id、project_id）
            string originalTableName = lblTableName.Text;

            if (originalTableName == "files_mb" || originalTableName == "files_mx" || originalTableName == "files_tu")
            {
                primaryKeyColumn = "file_name"; // 替换为你的 MySQL 表的主键列名（如 tower_id、project_id）
            }
            DataGridViewRow selectedRow = dataGridView1.SelectedRows[0]; // 获取第一行选中行（如果允许多选，可遍历 SelectedRows）

            // 校验主键值是否存在（避免空值）            
            object primaryKeyValue = selectedRow.Cells[primaryKeyColumn].Value;
            if (primaryKeyValue == null || primaryKeyValue == DBNull.Value || string.IsNullOrWhiteSpace(primaryKeyValue.ToString()))
            {
                MessageBox.Show("选中行的主键值为空，无法删除！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // 4. 先删除 MySQL 数据库中的对应数据（确保数据一致性：数据库删除成功后，再删界面行）
            bool deleteDbSuccess = DeleteRowFromMySql(primaryKeyColumn, primaryKeyValue.ToString(), Global.SQLConnectionString, lblTableName.Text);
            if (!deleteDbSuccess)
            {
                MessageBox.Show("数据库删除失败！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // 5. 再删除 DataGridView 中的选中行（界面同步）
            dataGridView1.Rows.Remove(selectedRow);

            // 6. 提示删除成功
            MessageBox.Show("选中行已成功删除！", "操作成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
            label1.Text = "";
        }
        private bool DeleteRowFromMySql(string primaryKeyColumn, string primaryKeyValue, string connectionString, string tableName)
        {
            try
            {
                using (var connection = new MySqlConnection(connectionString))
                {
                    connection.Open();

                    // 构建删除 SQL（参数化查询，避免 SQL 注入，且兼容主键值为字符串/数字的情况）
                    string deleteSql = $"DELETE FROM `{tableName}` WHERE `{primaryKeyColumn}` = @PrimaryKeyValue";

                    using (var command = new MySqlCommand(deleteSql, connection))
                    {
                        // 添加参数（自动适配主键类型，无需手动转换）
                        command.Parameters.AddWithValue("@PrimaryKeyValue", primaryKeyValue);

                        // 执行删除：返回受影响的行数（1 表示删除成功，0 表示未找到对应行）
                        int affectedRows = command.ExecuteNonQuery();
                        return affectedRows > 0;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"数据库删除异常：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }
        /// <summary>
        /// 保存按钮点击事件
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void save_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show("是否保存数据？", "保存确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
            switch (result)
            {
                case DialogResult.Yes:// 执行保存操作                    
                    string tableName = lblTableName.Text;
                    if(lblTableName.Text == "userinform")//假如是userinform不像其他的数据表，它有两列隐藏了操作方式不一样
                    {
                        DataGridViewHelper.BulkUpdateDataGridToMySql(this.dataGridView1, tableName, Global.SQLConnectionString);//这个是更新。
                    }
                    else 
                    { 
                        DataGridViewHelper.BulkInsertDataGridToMySql(this.dataGridView1, tableName, Global.SQLConnectionString);
                    }
                    break;
                case DialogResult.No:
                    // 取消关闭操作
                    return;
            }

        }
        /// <summary>
        /// 上传按钮点击事件,可用来向数据库内上传文件
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>

        private async void upload_Click(object sender, EventArgs e)
        {
            // 禁用按钮防止重复点击
            upload.Enabled = false;
            Cursor.Current = Cursors.WaitCursor; // 显示等待光标
            label1.ForeColor = Color.Black;
            label1.Text = "准备上传...";

            try
            {
                // 1. 配置文件选择对话框（优化重复代码、明确允许格式）
                OpenFileDialog openFileDialog = new OpenFileDialog
                {
                    Title = "请选择文件",
                    // 合并重复的Filter，明确允许的格式（去重+排序）
                    Filter = "支持的文件格式|*.doc;*.docx;*.pdf;*.dwg|Word文件(*.doc;*.docx)|*.doc;*.docx|PDF文件(*.pdf)|*.pdf|CAD文件(*.dwg)|*.dwg|所有文件(*.*)|*.*",
                    FilterIndex = 1, // 默认显示"支持的文件格式"
                    Multiselect = true,
                    // 优化文件选择体验：记忆上次选择路径
                    RestoreDirectory = true,
                    // 限制文件大小（可选，根据实际需求调整，这里限制100MB）
                    CheckFileExists = true,
                    CheckPathExists = true
                };

                // 2. 提示用户重复文件覆盖规则（用MessageBoxButtons确认，避免误操作）
                DialogResult confirmResult = MessageBox.Show(
                    "请注意：数据库中同名文件会被覆盖！\n是否继续上传？",
                    "覆盖提示",
                    MessageBoxButtons.OKCancel,
                    MessageBoxIcon.Warning);
                if (confirmResult != DialogResult.OK)
                {
                    label1.Text = "上传已取消";
                    return;
                }

                // 3. 选择文件并验证
                if (openFileDialog.ShowDialog() != DialogResult.OK)
                {
                    label1.Text = "未选择任何文件";
                    return;
                }

                string[] selectedFiles = openFileDialog.FileNames;
                int totalCount = selectedFiles.Length;
                if (totalCount == 0)
                {
                    label1.Text = "未选择任何文件";
                    return;
                }

                // 验证数据库表名是否有效
                string DataBaseName = lblTableName.Text.Trim();
                if (string.IsNullOrEmpty(DataBaseName) || !IsValidTableName(DataBaseName))
                {
                    MessageBox.Show("无效的数据库表名！请先选择左侧数据表", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    label1.Text = "上传失败：无效表名";
                    return;
                }

                // 4. 异步上传（避免UI卡死，支持大文件上传）
                int successCount = 0;
                string fstyle = "";
                if (lblTableName.Text == "files_mb")
                {
                    fstyle = "计算模板";
                }
                if (lblTableName.Text == "files_mx")
                {
                    fstyle = "常用金具串三维模型";
                }
                if (lblTableName.Text == "files_tu")
                {
                    using (var styleForm = new StyleSelectForm())
                    {
                        if (styleForm.ShowDialog() == DialogResult.OK)
                        {
                            fstyle = styleForm.SelectedStyle;
                        }
                        else
                        {
                            label1.Text = "已取消选择，上传终止";
                            return;
                        }
                    }
                }
                string username = Global.Username ?? "未知用户"; // 容错：避免用户名空值

                // 遍历选中文件，异步执行上传（不阻塞UI）
                for (int i = 0; i < totalCount; i++)
                {
                    string filePath = selectedFiles[i];
                    string fname = Path.GetFileName(filePath);
                    label1.Text = $"正在上传：{i + 1}/{totalCount} - {fname}";

                    // 异步上传单个文件（避免UI卡死）
                    bool uploadSuccess = await UploadSingleFileAsync(filePath, DataBaseName, fstyle, username);
                    if (uploadSuccess)
                    {
                        successCount++;
                        label1.Text = $"上传成功：{i + 1}/{totalCount} - {fname}";
                    }
                    else
                    {
                        label1.Text = $"上传失败：{i + 1}/{totalCount} - {fname}";
                        // 可选：提示具体失败原因（这里简化为继续上传其他文件）
                        MessageBox.Show($"文件 {fname} 上传失败，请检查文件是否被占用或格式正确", "上传失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }

                // 5. 上传完成总结
                label1.ForeColor = Color.DarkRed;
                if (successCount == totalCount)
                {
                    label1.Text = "全部上传成功！";
                    MessageBox.Show($"{DateTime.Now:yyyy-MM-dd HH:mm:ss}\n共{totalCount}个文件，全部上传成功！", "上传完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    label1.Text = $"部分上传成功：{successCount}/{totalCount}";
                    MessageBox.Show($"{DateTime.Now:yyyy-MM-dd HH:mm:ss}\n共{totalCount}个文件，成功{successCount}个，失败{totalCount - successCount}个", "上传完成（部分失败）", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                // 全局异常捕获，避免程序崩溃
                label1.Text = "上传异常";
                MessageBox.Show($"上传过程中发生错误：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                Console.WriteLine($"上传异常详情：{ex.StackTrace}");
            }
            finally
            {
                // 恢复按钮状态和光标
                upload.Enabled = true;
                Cursor.Current = Cursors.Default;
            }
        }

        /// <summary>
        /// 异步上传单个文件到数据库（核心上传逻辑）
        /// </summary>
        /// <param name="filePath">文件路径</param>
        /// <param name="tableName">数据库表名</param>
        /// <param name="fileStyle">文件类别</param>
        /// <param name="username">创建人</param>
        /// <returns>上传是否成功</returns>

        private async Task<bool> UploadSingleFileAsync(string filePath, string tableName, string fileStyle, string username)
        {
            string fname = Path.GetFileName(filePath); // 提前声明到try块外部，使catch块可访问
            try
            {
                // 验证文件是否存在（防止用户中途删除文件）
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"文件不存在：{filePath}");
                    return false;
                }

                string fformat = Path.GetExtension(filePath).ToLower(); // 统一格式为小写（如.DWG→.dwg）
                long fileSizeLong = 0;
                byte[] data = null;

                // 读取文件（使用using自动释放流，避免手动Dispose遗漏）
                using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, true))
                {
                    fileSizeLong = fs.Length;

                    // 限制文件大小（可选，这里限制300MB，根据实际需求调整）
                    if (fileSizeLong > 1024 * 1024 * 300)
                    {
                        MessageBox.Show($"文件 {fname} 超过300MB限制，无法上传", "文件过大", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return false;
                    }

                    // 避免int溢出（300MB约314572800字节，int最大值2147483647，这里暂时安全，但建议用long）
                    int filesize = Convert.ToInt32(fileSizeLong);
                    data = new byte[filesize];

                    // 异步读取文件（using确保流在读取后自动释放）
                    await fs.ReadAsync(data, 0, filesize);
                }

                // 数据库操作（使用using自动释放连接和命令对象，无需手动Dispose）
                using (var conn = new MySqlConnection(Global.SQLConnectionString))
                {
                    await conn.OpenAsync(); // 异步打开连接

                    // 1. 删除重复文件（参数化查询，防止SQL注入）
                    string deleteSql = $"DELETE FROM `{tableName}` WHERE file_name = @fname LIMIT 1";
                    using (var deleteCmd = new MySqlCommand(deleteSql, conn))
                    {
                        deleteCmd.Parameters.AddWithValue("@fname", fname);
                        deleteCmd.CommandTimeout = 90;
                        await deleteCmd.ExecuteNonQueryAsync();
                    }

                    // 2. 插入新文件（参数化查询，避免SQL注入和特殊字符问题）
                    string insertSql = $@"INSERT INTO `{tableName}` (ID, file_type, file_name, file_format, file_size, binary_data, upload_date, uploader) VALUES ( @id, @fstyle, @fname, @fformat, @filesize, @binary_data, @upload_date, @Username)";
                    using (var insertCmd = new MySqlCommand(insertSql, conn))
                    {
                        // 添加参数（避免SQL注入，支持特殊字符文件名）
                        insertCmd.Parameters.AddWithValue("@id", Guid.NewGuid().ToString()); // 唯一ID
                        insertCmd.Parameters.AddWithValue("@fstyle", fileStyle);
                        insertCmd.Parameters.AddWithValue("@fname", fname);
                        insertCmd.Parameters.AddWithValue("@fformat", fformat);
                        insertCmd.Parameters.AddWithValue("@filesize", fileSizeLong); // 用long避免溢出
                        insertCmd.Parameters.Add("@binary_data", MySqlDbType.LongBlob).Value = data; // 大文件用LongBlob
                        insertCmd.Parameters.AddWithValue("@upload_date", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")); // 直接传DateTime，让数据库处理格式
                        insertCmd.Parameters.AddWithValue("@Username", username);

                        insertCmd.CommandTimeout = 180; // 超时时间3分钟
                        await insertCmd.ExecuteNonQueryAsync();
                    }
                }

                return true;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"单个文件上传失败：{filePath}，错误：{ex.Message}，堆栈：{ex.StackTrace}");
                MessageBox.Show($"文件 {fname} 上传失败：{ex.Message}", "上传错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }
        /// <summary>
        /// 验证表名是否合法（防止SQL注入和无效表名）
        /// </summary>
        /// <param name="tableName">表名</param>
        /// <returns>是否合法</returns>
        private bool IsValidTableName(string tableName)
        {
            // 表名规则：仅允许字母、数字、下划线，且不能以数字开头（MySQL表名规范）
            if (string.IsNullOrEmpty(tableName)) return false;
            return System.Text.RegularExpressions.Regex.IsMatch(tableName, @"^[a-zA-Z_][a-zA-Z0-9_]*$");
        }

        /// <summary>
        /// 下载按钮点击事件,可用来从数据库内下载文件
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void download_Click(object sender, EventArgs e)
        {
            // 1. 校验选中行
            if (dataGridView1.SelectedRows.Count == 0)
            {
                MessageBox.Show("请先选择要下载的行", "提示");
                return;
            }

            // 2. 选择保存目录
            using (var folderBrowser = new FolderBrowserDialog
            {
                SelectedPath = @"D:\",
                Description = "请选择保存文件的文件夹"
            })
            {
                if (folderBrowser.ShowDialog() != DialogResult.OK) return;
                string saveDir = folderBrowser.SelectedPath;

                int successCount = 0;
                List<string> failedFiles = new List<string>(); // 收集失败文件，批量提示

                // 3. 遍历选中行下载
                foreach (DataGridViewRow row in dataGridView1.SelectedRows)
                {
                    if (row.IsNewRow) continue; // 跳过新行

                    string fileName = row.Cells[1].Value?.ToString();
                    if (string.IsNullOrEmpty(fileName))
                    {
                        failedFiles.Add("（行数据无效，无文件名）");
                        continue;
                    }

                    try
                    {
                        byte[] fileData = GetFileDataFromDB(fileName, lblTableName.Text);
                        if (fileData == null || fileData.Length == 0)
                        {
                            failedFiles.Add($"{fileName}（数据为空或无效）");
                            continue;
                        }

                        string savePath = Path.Combine(saveDir, fileName);
                        SaveFileToDisk(fileData, savePath);
                        successCount++;
                    }
                    catch (MySqlException ex)
                    {
                        failedFiles.Add($"{fileName}（数据库错误：{ex.Message}）");
                    }
                    catch (IOException ex)
                    {
                        failedFiles.Add($"{fileName}（文件写入错误：{ex.Message}）");
                    }
                    catch (Exception ex)
                    {
                        failedFiles.Add($"{fileName}（未知错误：{ex.Message}）");
                    }
                }

                // 4. 批量提示结果
                ShowDownloadSummary(successCount, failedFiles, saveDir);
            }
        }

        // 提取“从数据库获取文件数据”的逻辑，增强可读性
        private byte[] GetFileDataFromDB(string fileName, string tableName)
        {
            using (var conn = new MySqlConnection(Global.SQLConnectionString))
            {
                conn.Open();
                string sql = $"SELECT binary_data FROM `{tableName}` WHERE file_name = @FileName";
                using (var cmd = new MySqlCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@FileName", fileName);
                    using (var reader = cmd.ExecuteReader())
                    {
                        if (reader.Read() && reader["binary_data"] != DBNull.Value)
                        {
                            return (byte[])reader["binary_data"];
                        }
                        MessageBox.Show($"数据库中找不到文件'{fileName}'", "警告");
                        return null;
                    }
                }
            }
        }

        // 提取“写入文件到磁盘”的逻辑
        private void SaveFileToDisk(byte[] fileData, string savePath)
        {
            using (var fs = new FileStream(savePath, FileMode.Create))
            {
                fs.Write(fileData, 0, fileData.Length);
            }
        }

        // 批量提示下载结果，优化用户体验
        private void ShowDownloadSummary(int successCount, List<string> failedFiles, string saveDir)
        {
            if (successCount > 0)
            {
                string msg = $"成功下载 {successCount} 个文件到\r\n{saveDir}";
                if (failedFiles.Count > 0)
                {
                    msg += $"\r\n\r\n以下文件下载失败：\r\n{string.Join("\r\n", failedFiles)}";
                }
                MessageBox.Show(msg, "下载完成");
            }
            else
            {
                MessageBox.Show("没有成功下载任何文件", "提示");
            }
        }
        /// <summary>
        /// 模糊查询
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void button1_Click(object sender, EventArgs e)
        {
            DataGridViewHelper.EnableDoubleBuffering(this.dataGridView1); // 打开双缓冲区，提高刷新速度

            // 复用全局合法表名白名单（和TreeView、refresh按钮一致，保证规则统一）
            var allowedTables = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "userinform", "wire", "weather", "spacer_wire",
                "files_mb", "files_mx", "files_tu", "hardware_adjlength",
                "hardware_protective", "hardware_totower", "ground_device",
                "insulator", "insulator_string","usecount"
            };

            // 初始化变量
            DataTable dt = new DataTable();
            string strSql = "";
            string tableName = lblTableName.Text.Trim();
            string queryKey = DataName.Text.Trim(); // 获取用户查询关键词，去除首尾空格

            try
            {
                // 1. 基础入参校验：提前拦截无效操作，避免无意义的数据库连接
                if (string.IsNullOrWhiteSpace(tableName))
                {
                    MessageBox.Show("未指定表名，无法执行查询", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                if (string.IsNullOrWhiteSpace(queryKey))
                {
                    MessageBox.Show("请输入查询关键词", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // 2. 白名单核心校验：防表名注入，拦截非法/篡改的表名
                if (!allowedTables.Contains(tableName))
                {
                    MessageBox.Show($"非法表名【{tableName}】，拒绝执行查询！", "安全提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // 3. 构建SQL查询语句：Like通配符%写在SQL中，用户值用@QueryKey参数占位，表名反引号包裹
                if (tableName.Equals("userinform", StringComparison.OrdinalIgnoreCase))
                {
                    strSql = $"SELECT ID, UserRTX, UserName, LastLoginTime, NumberOfLogins, Department FROM `{tableName}` WHERE UserRTX LIKE CONCAT('%', @QueryKey, '%')";
                }
                else if (tableName.Equals("wire", StringComparison.OrdinalIgnoreCase))
                {
                    strSql = $"SELECT * FROM `{tableName}` WHERE name LIKE CONCAT('%', @QueryKey, '%')";
                }
                else if (tableName.Equals("weather", StringComparison.OrdinalIgnoreCase))
                {
                    strSql = $"SELECT * FROM `{tableName}` WHERE WeatherName LIKE CONCAT('%', @QueryKey, '%')";
                }
                else if (tableName.Equals("spacer_wire", StringComparison.OrdinalIgnoreCase))
                {
                    strSql = $"SELECT * FROM `{tableName}` WHERE InstallationPlan LIKE CONCAT('%', @QueryKey, '%')";
                }
                else if (tableName.Equals("files_mb", StringComparison.OrdinalIgnoreCase) ||
                         tableName.Equals("files_mx", StringComparison.OrdinalIgnoreCase) ||
                         tableName.Equals("files_tu", StringComparison.OrdinalIgnoreCase))
                {
                    strSql = $"SELECT file_type, file_name, file_format, file_size, upload_date, uploader FROM `{tableName}` WHERE file_name LIKE CONCAT('%', @QueryKey, '%')";
                }
                else if (tableName.Equals("hardware_adjlength", StringComparison.OrdinalIgnoreCase) ||
                         tableName.Equals("hardware_protective", StringComparison.OrdinalIgnoreCase) ||
                         tableName.Equals("hardware_totower", StringComparison.OrdinalIgnoreCase) ||
                         tableName.Equals("ground_device", StringComparison.OrdinalIgnoreCase) ||
                         tableName.Equals("insulator", StringComparison.OrdinalIgnoreCase) ||
                         tableName.Equals("insulator_string", StringComparison.OrdinalIgnoreCase))
                {
                    strSql = $"SELECT * FROM `{tableName}` WHERE Model LIKE CONCAT('%', @QueryKey, '%')";
                }
                else
                {
                    MessageBox.Show($"未找到与表名 '{tableName}' 对应的查询规则", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // 4. 数据库操作：用using块管理资源，自动释放，避免手动Close的遗漏
                using (MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString))
                {
                    conn.Open();
                    using (MySqlCommand comm = new MySqlCommand(strSql, conn))
                    {
                        // 核心防注入：绑定查询参数，用户输入仅作为纯值传递，彻底杜绝注入
                        comm.Parameters.AddWithValue("@QueryKey", queryKey);

                        // 执行查询并加载数据
                        using (MySqlDataReader dr0 = comm.ExecuteReader())
                        {
                            dt.Load(dr0);
                        }
                    }
                }

                // 5. 绑定数据到表格，先清空旧数据避免残留
                dataGridView1.DataSource = null;
                dataGridView1.DataSource = dt;
                dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue;

                // 空结果提示
                if (dt.Rows.Count == 0)
                {
                    MessageBox.Show("未查询到符合条件的数据", "查询结果", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                // 捕获并显示所有异常，打印堆栈方便调试
                MessageBox.Show($"查询过程中发生错误：{ex.Message}", "错误提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                Console.WriteLine($"查询错误详情：{ex.ToString()}");
            }
            finally
            {
                dataGridView1.ClearSelection(); // 清除选中行
            }
        }
        private void 关于上传文件ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string tableName = "上传、删除和下载文件";
            string tipContent = "上传文件的注意事项：\r\n" +
                "\r\n" +
                " 1、文件均以二进制格式存在于云数据库中。包含图纸、模型、荷载模版、间隙计算模版等。\r\n" +
                "\r\n" +
                " 2、请慎重上传文件，所上传的文件会替换掉数据库中已有的同名文件，所以上传之前建议下载并备份原文件。\r\n" +
                "\r\n" +
                " 3、文件类包含【文件_图纸】、【文件_金具串三维模型】、【文件_计算模板】三个数据库，请将金具串图、接地装置图、其他模板分别上传到对应数据库中。\r\n" +
                "\r\n" +
                " 4、“金具串图”、“接地装置图”、“防振设施图”需在【文件_图纸】中上传，金具串三维模型需在【文件_金具串三维模型】中上传，其他模板需在【文件_计算模板】中上传。\r\n" +
                "\r\n" +
                "删除文件注意事项：\r\n" +
                "\r\n" +
                " 1、请慎重删除文件，因为部分文件名称与软件代码关联，如删除文件则可能导致程序运行异常。\r\n" +
                "\r\n" +
                " 2、如确需删除文件，建议先下载该文件备份后，再删除，避免数据丢失后续难以找回。\r\n" +
                "\r\n";
            FormHelper.FormVis(tableName, tipContent);
        }

        private void 关于补充数据ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // 关键修复：用\r\n替代\n作为换行符，WinForm控件专属
            string tableName = "处理数据";
            string tipContent = "补充数据的注意事项:\r\n" +
                "\r\n" +
                " 1、数据均存在于云数据库中，包含用户信息、导地线、金具串、绝缘子、金具、间隔棒安装方案、部分计算的规范取值等。\r\n" +
                "\r\n" +
                " 2、如需补充数据，请在数据表的最后一行添加拟补充的数据并保存。注意ID是数据的查询符，非常关键，请按顺序填写，且不得与已有数据的ID重复！\r\n" +
                "\r\n" +
                "删除数据注意事项：\r\n" +
                "\r\n" +
                " 1、请慎重删除数据，避免删除后无法找回。\r\n" +
                "\r\n" +
                " 2、如确需删除数据，建议先由超级管理员下载该文件备份后，再删除，避免数据丢失后续难以找回。\r\n" +
                "\r\n";

            FormHelper.FormVis(tableName, tipContent);
        }
        private void 关于导地线ToolStripMenuItem_Click(object sender, EventArgs e)
        {

            string tableName = "关于导地线数据";
            string tipContent = "导地线数据处理的注意事项：\r\n" +
                "\r\n" +
                "1、请慎重删除数据，避免丢失后难以找回。\r\n" +
                "\r\n" +
                "2、如确需补充，首先确认“数据_导地线”内无拟补充导地线数据，避免数据出现重复。\r\n" +
                "\r\n" +
                "3、需严格则参照“数据_导地线”已有的数据格式补充数据。\r\n" +
                "\r\n" +
                "4、在补充导地线数据之后，需确认“数据_防护金具”中是否存在该导地线对应的防振锤、导线间隔棒、跳线间隔棒、跳线重锤、补修管、接续管等防护金具，没有则需补充。";

            FormHelper.FormVis(tableName, tipContent);

        }
        private void 关于金具串ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string tableName = "关于金具串数据";
            string tipContent = "当你需要补充新的金具串时，\r\n" +
                "1、首先确认“数据_金具串”内无拟补充金具串数据，避免重复补充。\r\n" +
                "\r\n" +
                "2、如确需补充，则严格参照“数据_金具串”已有数据补充。建议金具串型中特殊符号均采用半角拼写方式！\r\n" +
                "\r\n" +
                "3、同时请确认“数据_连塔金具”、“数据_调长金具”中该金具串的联塔金具和调长金具是否已存在，如不存在则须补充。\r\n" +
                "\r\n" +
                "4、同时请严格按照所补充串的“图文件名”上传.PDF和.dwg两种串图（图文件名的半角全角必须保持一致）";

            FormHelper.FormVis(tableName, tipContent);

        }
        private void 关于接地装置ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string tableName = "关于接地装置";
            string tipContent = "当你需要补充新的接地装置时，\r\n" +
                "\r\n" +
                "1、首先确认“数据_接地装置”内无拟补充接地装置数据。\r\n" +
                "\r\n" +
                "2、如确需补充，则严格参照“数据_接地装置”已有数据补充。\r\n" +
                "\r\n" +
                "3、请严格按照所补充接地装置数据中的“图文件名”上传.PDF和.dwg两种接地装置图（图文件名的半角全角也要保持一致）。";

            FormHelper.FormVis(tableName, tipContent);
        }





    }
}
