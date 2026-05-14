using MySql.Data.MySqlClient;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace WF1Test
{
    public partial class Form3 : Form
    {
        // 自定义的可过滤DataGridView控件
        private FilterableDataGridView filterableDataGridView1;
        // 数据库连接字符串（包含服务器地址、端口、用户名、密码和数据库名）
        private const string ConnectionString = @"server=nj-cdb-0f7gahj7.sql.tencentcdb.com;user id=client_01;password=Zhouh0014;database=company management;port=63866";

        public Form3()
        {
            InitializeComponent();
            InitializeDataGridView(); // 初始化DataGridView控件
        }

        // 初始化并添加自定义DataGridView到窗体
        private void InitializeDataGridView()
        {
            filterableDataGridView1 = new FilterableDataGridView
            {
                Dock = DockStyle.Fill,    // 填充整个窗体
                Location = new Point(0, 0),
                Size = new Size(800, 450),
                TabIndex = 0,
                Name = "filterableDataGridView1"
            };

            this.Controls.Add(filterableDataGridView1);
        }

        // 刷新按钮点击事件处理
        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            LoadDataFromMySQL();  // 重新从数据库加载数据
        }

        // 从MySQL数据库加载数据
        private void LoadDataFromMySQL()
        {
            try
            {
                using (var connection = new MySqlConnection(ConnectionString))
                {
                    connection.Open();
                    // 查询用户信息表
                    const string query = "SELECT UserCode AS 账户, UserName AS 姓名, UserMajor AS 部门 FROM user_inform";
                    using (var adapter = new MySqlDataAdapter(query, connection))
                    {
                        var dataTable = new DataTable();
                        adapter.Fill(dataTable);  // 填充DataTable
                        filterableDataGridView1.SetDataSource(dataTable);  // 绑定到自定义DataGridView
                    }
                }
            }
            catch (Exception ex)
            {
                // 数据库连接失败时使用示例数据
                MessageBox.Show($"数据库连接失败: {ex.Message}\n\n将使用示例数据", "数据库错误",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                InitializeSampleData();
            }
        }

        // 初始化示例数据（当数据库不可用时）
        private void InitializeSampleData()
        {
            var table = new DataTable();
            // 创建列
            table.Columns.Add("ID", typeof(int));
            table.Columns.Add("姓名", typeof(string));
            table.Columns.Add("部门", typeof(string));
            table.Columns.Add("职位", typeof(string));
            table.Columns.Add("薪资", typeof(decimal));

            // 添加示例行
            table.Rows.Add(1, "张三", "技术部", "工程师", 15000);
            table.Rows.Add(2, "李四", "市场部", "经理", 22000);
            // ...（其他行省略）
            table.Rows.Add(10, "王十二", "市场部", "经理", 23000);

            filterableDataGridView1.SetDataSource(table);
        }

        // 窗体加载事件处理
        private void Form3_Load(object sender, EventArgs e)
        {
            LoadDataFromMySQL();  // 初始加载数据
        }
    }

    /// <summary>
    /// 可过滤的自定义DataGridView控件
    /// </summary>
    public class FilterableDataGridView : DataGridView
    {
        private DataTable _originalData;  // 原始数据副本
        private readonly Dictionary<string, List<object>> _filterOptions = new Dictionary<string, List<object>>();  // 各列筛选选项
        private readonly Dictionary<string, object> _currentFilters = new Dictionary<string, object>();  // 当前应用的筛选条件
        private PopupFilter _filterPopup;  // 筛选弹出窗口
        private string _currentFilterColumn;  // 当前正在筛选的列名

        public FilterableDataGridView()
        {
            AutoGenerateColumns = false;  // 禁止自动生成列
            AllowUserToAddRows = false;   // 禁止用户添加行
            // 注册事件处理
            CellMouseClick += DataGridView_CellMouseClick;
            ColumnHeaderMouseClick += DataGridView_ColumnHeaderMouseClick;
        }

        // 处理单元格点击（主要是表头区域）
        private void DataGridView_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.RowIndex != -1 || e.ColumnIndex < 0) return;  // 只处理表头点击
            HandleHeaderClick(e.ColumnIndex);
        }

        // 处理列标题点击
        private void DataGridView_ColumnHeaderMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.RowIndex != -1 || e.ColumnIndex < 0) return;
            HandleHeaderClick(e.ColumnIndex);
        }

        // 处理表头点击事件
        private void HandleHeaderClick(int columnIndex)
        {
            if (_originalData == null || _originalData.Rows.Count == 0) return;

            var columnName = Columns[columnIndex].Name;
            if (!_filterOptions.ContainsKey(columnName)) return;  // 跳过无筛选选项的列

            // 关闭已打开的弹出窗口
            if (_filterPopup != null && _filterPopup.Visible) _filterPopup.Close();

            // 获取当前筛选值（如果有）
            object currentValue = null;
            if (_currentFilters.ContainsKey(columnName)) currentValue = _currentFilters[columnName];

            // 创建并显示筛选弹窗
            _currentFilterColumn = columnName;
            _filterPopup = new PopupFilter(this, columnName, _filterOptions[columnName], currentValue);

            // 计算弹出位置（列头下方）
            Rectangle headerRect = GetCellDisplayRectangle(columnIndex, -1, true);
            _filterPopup.Show(this, new Point(headerRect.Left, headerRect.Bottom));
        }

        // 设置数据源（核心初始化方法）
        public void SetDataSource(DataTable data)
        {
            if (data == null)
            {
                _originalData = new DataTable();
                DataSource = _originalData;  // 重置为空表
                return;
            }

            _originalData = data.Copy();  // 保存原始数据副本
            DataSource = _originalData.Copy();  // 初始显示全部数据
            InitializeColumns();      // 初始化列
            CollectFilterOptions();  // 收集筛选选项
        }

        // 初始化列（根据原始数据创建列）
        private void InitializeColumns()
        {
            Columns.Clear();

            if (_originalData == null || _originalData.Columns.Count == 0)
                return;

            foreach (DataColumn column in _originalData.Columns)
            {
                var col = new DataGridViewTextBoxColumn
                {
                    HeaderText = column.ColumnName,  // 列标题
                    Name = column.ColumnName,        // 列名（唯一标识）
                    DataPropertyName = column.ColumnName,  // 数据绑定属性
                    Width = 150,
                    SortMode = DataGridViewColumnSortMode.Automatic  // 启用排序
                };

                // 设置列头样式（指示可筛选）
                col.HeaderCell.Style.BackColor = Color.LightGray;
                col.HeaderCell.ToolTipText = "点击筛选";

                Columns.Add(col);
            }
        }

        // 收集各列不重复值作为筛选选项
        private void CollectFilterOptions()
        {
            _filterOptions.Clear();
            if (_originalData == null) return;

            foreach (DataColumn column in _originalData.Columns)
            {
                // 跳过二进制类型列（如图片）
                if (column.DataType == typeof(byte[]))
                {
                    _filterOptions[column.ColumnName] = new List<object>();
                    continue;
                }

                // 获取当前列的所有不重复值
                var distinctValues = _originalData.AsEnumerable()
                    .Select(r => r[column.ColumnName])            // 选择列值
                    .Where(v => v != DBNull.Value && v != null)   // 过滤空值
                    .Distinct()                                   // 去重
                    .OrderBy(v => v.ToString())                   // 排序
                    .ToList();

                _filterOptions[column.ColumnName] = distinctValues;
            }
        }

        // 应用筛选条件
        public void ApplyFilter(string columnName, object filterValue)
        {
            // "清除筛选" 处理
            if (filterValue == null || (filterValue is string s && s == "清除筛选"))
            {
                _currentFilters.Remove(columnName);
            }
            else  // 添加/更新筛选条件
            {
                _currentFilters[columnName] = filterValue;
            }

            ApplyFilters();  // 应用所有筛选
        }

        // 应用当前所有筛选条件
        private void ApplyFilters()
        {
            if (_originalData == null) return;

            var filteredData = _originalData.Clone();  // 克隆表结构

            try
            {
                if (_currentFilters.Count > 0)
                {
                    // 生成筛选表达式
                    string filterExpression = GetFilterExpression();
                    // 在原始数据上筛选
                    DataRow[] filteredRows = _originalData.Select(filterExpression);

                    // 导入筛选结果
                    foreach (DataRow row in filteredRows)
                    {
                        filteredData.ImportRow(row);
                    }
                }
                else  // 无筛选条件时显示全部数据
                {
                    foreach (DataRow row in _originalData.Rows)
                    {
                        filteredData.ImportRow(row);
                    }
                }

                DataSource = filteredData;  // 绑定筛选后数据
            }
            catch (Exception ex)
            {
                MessageBox.Show($"筛选出错: {ex.Message}");
            }
        }

        // 生成SQL风格的筛选表达式
        private string GetFilterExpression()
        {
            List<string> expressions = new List<string>();

            foreach (var filter in _currentFilters)
            {
                if (filter.Value == null) continue;

                string value = filter.Value.ToString();
                Type dataType = _originalData.Columns[filter.Key].DataType;

                // 处理SQL注入转义
                if (value.Contains("'")) value = value.Replace("'", "''");

                // 根据数据类型生成不同的表达式
                if (dataType == typeof(string) || dataType == typeof(DateTime))
                {
                    expressions.Add($"[{filter.Key}] = '{value}'");
                }
                else if (dataType == typeof(int) || dataType == typeof(decimal) ||
                         dataType == typeof(double) || dataType == typeof(float))
                {
                    expressions.Add($"[{filter.Key}] = {value}");
                }
                else if (dataType == typeof(bool))
                {
                    expressions.Add($"[{filter.Key}] = {value}");
                }
                else
                {
                    expressions.Add($"[{filter.Key}] = '{value}'");
                }
            }

            return string.Join(" AND ", expressions);  // 组合多个条件
        }
    }

    /// <summary>
    /// 筛选条件弹出窗口
    /// </summary>
    public class PopupFilter : ToolStripDropDown
    {
        private readonly FilterableDataGridView _grid;  // 关联的DataGridView
        private readonly string _columnName;            // 当前列名
        private readonly ListBox _listBox;              // 选项列表框
        private readonly object _currentFilter;         // 当前筛选值

        public PopupFilter(FilterableDataGridView grid, string columnName,
                          List<object> items, object currentFilter)
        {
            _grid = grid;
            _columnName = columnName;
            _currentFilter = currentFilter;

            // 窗口样式设置
            AutoSize = false;
            Margin = Padding.Empty;
            Padding = new Padding(1);
            BackColor = SystemColors.Control;
            Renderer = new ToolStripProfessionalRenderer();

            // 初始化列表框
            _listBox = new ListBox
            {
                BorderStyle = BorderStyle.FixedSingle,
                DrawMode = DrawMode.OwnerDrawFixed,  // 自定义绘制
                ItemHeight = 22,
                Font = SystemFonts.DefaultFont,
                BackColor = SystemColors.Window,
                ForeColor = SystemColors.WindowText,
                IntegralHeight = false
            };

            // 添加筛选选项
            foreach (var item in items) _listBox.Items.Add(item);
            _listBox.Items.Add("清除筛选");  // 添加清除选项

            // 动态设置弹窗尺寸
            int itemCount = _listBox.Items.Count;
            int maxHeight = 300;
            int height = Math.Min(itemCount * _listBox.ItemHeight + 2, maxHeight);
            int width = grid.Columns[columnName].Width - 2;  // 适配列宽

            _listBox.Size = new Size(width, height);

            // 事件注册
            _listBox.DrawItem += ListBox_DrawItem;
            _listBox.MouseClick += ListBox_MouseClick;
            _listBox.KeyDown += ListBox_KeyDown;

            // 将列表框添加到弹窗
            var host = new ToolStripControlHost(_listBox)
            {
                Margin = Padding.Empty,
                Padding = Padding.Empty,
                AutoSize = false,
                Size = new Size(width, height)
            };

            Items.Add(host);
            Size = new Size(width, height);
        }

        // 自定义列表项绘制
        private void ListBox_DrawItem(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0) return;

            e.DrawBackground();

            bool isSelected = (e.State & DrawItemState.Selected) == DrawItemState.Selected;
            bool isClearOption = _listBox.Items[e.Index].ToString() == "清除筛选";

            // 设置不同状态的颜色
            Color backColor = isSelected ? SystemColors.Highlight : SystemColors.Window;
            Color foreColor = isSelected ? SystemColors.HighlightText :
                              isClearOption ? Color.Red : SystemColors.WindowText;

            // 绘制背景
            using (var brush = new SolidBrush(backColor))
            {
                e.Graphics.FillRectangle(brush, e.Bounds);
            }

            // 绘制文本
            string text = _listBox.Items[e.Index].ToString();
            using (var textBrush = new SolidBrush(foreColor))
            {
                e.Graphics.DrawString(text, _listBox.Font, textBrush,
                    new Rectangle(e.Bounds.X + 2, e.Bounds.Y, e.Bounds.Width - 4, e.Bounds.Height),
                    new StringFormat { LineAlignment = StringAlignment.Center });
            }

            // 在当前筛选项旁显示勾选标记
            if (!isClearOption &&
                _currentFilter != null &&
                _currentFilter.Equals(_listBox.Items[e.Index]))
            {
                ControlPaint.DrawMenuGlyph(e.Graphics,
                    new Rectangle(e.Bounds.Right - 22, e.Bounds.Top + (e.Bounds.Height - 16) / 2, 16, 16),
                    MenuGlyph.Checkmark);
            }

            e.DrawFocusRectangle();
        }

        // 处理列表项鼠标点击
        private void ListBox_MouseClick(object sender, MouseEventArgs e)
        {
            int index = _listBox.IndexFromPoint(e.Location);
            if (index < 0) return;

            var selectedValue = _listBox.Items[index];
            _grid.ApplyFilter(_columnName, selectedValue);  // 应用筛选
            Close();  // 关闭弹窗
        }

        // 处理键盘事件
        private void ListBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter && _listBox.SelectedIndex >= 0)
            {
                var selectedValue = _listBox.SelectedItem;
                _grid.ApplyFilter(_columnName, selectedValue);
                Close();
            }
            else if (e.KeyCode == Keys.Escape)  // ESC键关闭弹窗
            {
                Close();
            }
        }
    }
}