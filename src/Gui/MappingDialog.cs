using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace PPTUOS
{
    /// <summary>
    /// 字体映射表编辑对话框：左列是 PPT 里使用的 Windows 字体，右列是 UOS 上的替代字体。
    /// 点击「确定」才写入 exe 同级的 mapping.user.json；取消不保存。
    /// </summary>
    internal sealed class MappingDialog : Form
    {
        private readonly Dictionary<string, string> _builtin;
        private readonly List<string> _uosFonts;
        private readonly string _userPath;

        private DataGridView _grid;
        private Label _lblHint;
        private Button _btnDelete;
        private Button _btnMoveUp;
        private Button _btnMoveDown;

        /// <summary>用户点击「确定」后保存下来的映射表。</summary>
        public Dictionary<string, string> SavedMap { get; private set; }

        public MappingDialog(Dictionary<string, string> current, Dictionary<string, string> builtin,
                             List<string> uosFonts, string userPath)
        {
            _builtin = builtin ?? GuiJson.DefaultMapping();
            _uosFonts = uosFonts ?? GuiJson.DefaultUosFonts();
            _userPath = userPath;
            SavedMap = null;

            InitUi();
            FillGrid(current);
            UpdateButtonStates();
            UpdateHint();
        }

        private void InitUi()
        {
            UiTheme.StyleDialog(this);
            FluentDwm.Apply(this);
            Text = "编辑字体映射表";
            ClientSize = new Size(760, 560);
            MinimumSize = new Size(720, 480);

            GlassRoot root = new GlassRoot();
            root.Dock = DockStyle.Fill;
            root.Padding = new Padding(12, 10, 12, 10);
            root.ColumnCount = 2;
            root.RowCount = 3;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 156F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 46F));
            Controls.Add(root);

            Label intro = UiTheme.MakeWrapLabel(
                "左列填写 PPT 中实际使用的字体名（含中英文字体名均可），右列填写统信 UOS 上已安装的替代字体。"
                + "未列出的字体会按内置规则处理；映射越完整，UOS 上显示越接近原稿。",
                UiTheme.Body, UiTheme.TextMuted, 40);
            intro.Margin = new Padding(0, 0, 0, 6);
            root.Controls.Add(intro, 0, 0);
            root.SetColumnSpan(intro, 2);

            _grid = new DataGridView();
            _grid.Dock = DockStyle.Fill;
            _grid.Margin = new Padding(0, 0, 8, 8);
            _grid.BackgroundColor = UiTheme.FrameBed;
            _grid.BorderStyle = BorderStyle.None;
            _grid.Font = UiTheme.Body;
            _grid.GridColor = UiTheme.Border;
            _grid.RowHeadersVisible = false;
            _grid.AllowUserToResizeRows = false;
            _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _grid.MultiSelect = false;
            _grid.EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2;
            _grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            _grid.ColumnHeadersHeight = 32;
            _grid.RowTemplate.Height = 26;
            _grid.EnableHeadersVisualStyles = false;
            _grid.ColumnHeadersDefaultCellStyle.BackColor = UiTheme.NightSteel;
            _grid.ColumnHeadersDefaultCellStyle.ForeColor = UiTheme.TextMuted;
            _grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = UiTheme.NightSteel;
            _grid.ColumnHeadersDefaultCellStyle.Font = UiTheme.SmallBold;
            _grid.DefaultCellStyle.BackColor = UiTheme.Card;
            _grid.DefaultCellStyle.ForeColor = UiTheme.TextMain;
            _grid.AlternatingRowsDefaultCellStyle.BackColor = UiTheme.ListAlt;
            _grid.AlternatingRowsDefaultCellStyle.ForeColor = UiTheme.TextMain;
            _grid.DefaultCellStyle.SelectionBackColor = UiTheme.AccentSoft;
            _grid.DefaultCellStyle.SelectionForeColor = UiTheme.TextMain;

            DataGridViewTextBoxColumn colFrom = new DataGridViewTextBoxColumn();
            colFrom.HeaderText = "Windows 字体名（PPT 中使用的）";
            colFrom.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            colFrom.FillWeight = 46F;
            colFrom.SortMode = DataGridViewColumnSortMode.NotSortable;
            _grid.Columns.Add(colFrom);

            DataGridViewTextBoxColumn colTo = new DataGridViewTextBoxColumn();
            colTo.HeaderText = "替换为（UOS 上已有的字体）";
            colTo.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            colTo.FillWeight = 54F;
            colTo.SortMode = DataGridViewColumnSortMode.NotSortable;
            _grid.Columns.Add(colTo);

            _grid.CellValueChanged += OnGridCellValueChanged;
            _grid.RowsAdded += OnGridRowsChanged;
            _grid.RowsRemoved += OnGridRowsChanged;
            _grid.SelectionChanged += OnGridSelectionChanged;
            _grid.DataError += OnGridDataError;
            _grid.HandleCreated += delegate { NativeTheme.ApplyDarkScrollbar(_grid); };
            root.Controls.Add(_grid, 0, 1);

            // 右侧操作按钮
            FlowLayoutPanel side = new FlowLayoutPanel();
            side.Dock = DockStyle.Fill;
            side.FlowDirection = FlowDirection.TopDown;
            side.WrapContents = false;
            side.Margin = new Padding(0, 0, 0, 8);
            side.Padding = new Padding(0);

            Button btnAdd = UiTheme.SecondaryButton("新增一行", 144, 30);
            btnAdd.Margin = new Padding(0, 0, 0, 6);
            btnAdd.Click += delegate { AddRow(); };
            side.Controls.Add(btnAdd);

            _btnDelete = UiTheme.SecondaryButton("删除选中", 144, 30);
            _btnDelete.Margin = new Padding(0, 0, 0, 6);
            _btnDelete.Click += delegate { DeleteRow(); };
            side.Controls.Add(_btnDelete);

            _btnMoveUp = UiTheme.SecondaryButton("上移", 144, 30);
            _btnMoveUp.Margin = new Padding(0, 0, 0, 6);
            _btnMoveUp.Click += delegate { MoveRow(-1); };
            side.Controls.Add(_btnMoveUp);

            _btnMoveDown = UiTheme.SecondaryButton("下移", 144, 30);
            _btnMoveDown.Margin = new Padding(0, 0, 0, 6);
            _btnMoveDown.Click += delegate { MoveRow(1); };
            side.Controls.Add(_btnMoveDown);

            Button btnRestore = UiTheme.SecondaryButton("恢复内置映射", 144, 30);
            btnRestore.Margin = new Padding(0, 0, 0, 6);
            btnRestore.Click += delegate { RestoreBuiltin(); };
            side.Controls.Add(btnRestore);

            Button btnImport = UiTheme.SecondaryButton("从文件导入…", 144, 30);
            btnImport.Margin = new Padding(0, 0, 0, 6);
            btnImport.Click += delegate { ImportFromFile(); };
            side.Controls.Add(btnImport);

            Button btnExport = UiTheme.SecondaryButton("导出到文件…", 144, 30);
            btnExport.Margin = new Padding(0, 0, 0, 0);
            btnExport.Click += delegate { ExportToFile(); };
            side.Controls.Add(btnExport);

            root.Controls.Add(side, 1, 1);

            // 底部：提示 + 确定/取消
            Panel footer = new Panel();
            footer.Dock = DockStyle.Fill;
            footer.Margin = new Padding(0);
            footer.BackColor = UiTheme.WindowBg;
            root.Controls.Add(footer, 0, 2);
            root.SetColumnSpan(footer, 2);

            _lblHint = new Label();
            _lblHint.Dock = DockStyle.Left;
            _lblHint.Width = 430;
            _lblHint.TextAlign = ContentAlignment.MiddleLeft;
            _lblHint.Font = UiTheme.Small;
            _lblHint.ForeColor = UiTheme.TextMuted;
            _lblHint.AutoEllipsis = true;
            _lblHint.Text = "保存位置：" + _userPath;
            footer.Controls.Add(_lblHint);

            FlowLayoutPanel actions = new FlowLayoutPanel();
            actions.Dock = DockStyle.Right;
            actions.Width = 230;
            actions.FlowDirection = FlowDirection.RightToLeft;
            actions.WrapContents = false;
            actions.Padding = new Padding(0, 4, 0, 4);
            actions.BackColor = Color.Transparent;
            footer.Controls.Add(actions);

            Button btnOk = UiTheme.PrimaryButton("确定（保存）", 108, 34);
            btnOk.Margin = new Padding(8, 0, 0, 0);
            btnOk.Click += delegate { SaveAndClose(); };
            actions.Controls.Add(btnOk);
            AcceptButton = btnOk;

            Button btnCancel = UiTheme.SecondaryButton("取消", 88, 34);
            btnCancel.DialogResult = DialogResult.Cancel;
            btnCancel.Margin = new Padding(8, 0, 0, 0);
            actions.Controls.Add(btnCancel);
            CancelButton = btnCancel;
        }

        private void FillGrid(Dictionary<string, string> map)
        {
            _grid.AllowUserToAddRows = false;
            _grid.Rows.Clear();
            List<string> keys = new List<string>();
            if (map != null) keys.AddRange(map.Keys);
            keys.Sort(StringComparer.OrdinalIgnoreCase);
            foreach (string key in keys)
            {
                int index = _grid.Rows.Add(key, map[key]);
                DataGridViewRow row = _grid.Rows[index];
                if (!IsKnownUosFont(map[key]))
                {
                    row.Cells[1].Style.ForeColor = UiTheme.Amber;
                    row.Cells[1].ToolTipText = "该字体不在已导入的 UOS 字体清单中，请确认 UOS 上确实存在。";
                }
            }
            _grid.AllowUserToAddRows = true;
            if (_grid.Rows.Count > 0) _grid.ClearSelection();
        }

        private int DataRowCount()
        {
            int n = _grid.Rows.Count;
            if (n > 0 && _grid.Rows[n - 1].IsNewRow) n--;
            return n;
        }

        private void AddRow()
        {
            int index = DataRowCount();
            _grid.Rows.Insert(index, new object[] { "", "" });
            _grid.CurrentCell = _grid.Rows[index].Cells[0];
            _grid.BeginEdit(true);
        }

        private void DeleteRow()
        {
            if (_grid.SelectedRows.Count == 0) return;
            int index = _grid.SelectedRows[0].Index;
            if (index < 0 || index >= DataRowCount()) return;
            _grid.Rows.RemoveAt(index);
        }

        private void MoveRow(int delta)
        {
            if (_grid.SelectedRows.Count == 0) return;
            int index = _grid.SelectedRows[0].Index;
            int count = DataRowCount();
            int target = index + delta;
            if (index < 0 || index >= count || target < 0 || target >= count) return;

            object[] a = ReadRowCells(index);
            object[] b = ReadRowCells(target);
            WriteRowCells(index, b);
            WriteRowCells(target, a);
            _grid.ClearSelection();
            _grid.Rows[target].Selected = true;
        }

        private object[] ReadRowCells(int index)
        {
            DataGridViewRow row = _grid.Rows[index];
            object[] values = new object[row.Cells.Count];
            for (int i = 0; i < row.Cells.Count; i++)
            {
                values[i] = row.Cells[i].Value == null ? "" : row.Cells[i].Value.ToString();
            }
            return values;
        }

        private void WriteRowCells(int index, object[] values)
        {
            DataGridViewRow row = _grid.Rows[index];
            for (int i = 0; i < values.Length && i < row.Cells.Count; i++)
            {
                row.Cells[i].Value = values[i];
            }
        }

        private void RestoreBuiltin()
        {
            if (MessageBox.Show(this, "恢复内置映射表将覆盖当前表格内容，确定继续吗？", "恢复内置映射",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            FillGrid(_builtin);
            UpdateButtonStates();
            UpdateHint();
        }

        private void ImportFromFile()
        {
            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Title = "导入字体映射表";
                dlg.Filter = "映射文件 (*.json;*.txt)|*.json;*.txt|JSON 文件 (*.json)|*.json|文本文件 (*.txt)|*.txt|所有文件 (*.*)|*.*";
                dlg.CheckFileExists = true;
                if (dlg.ShowDialog(this) != DialogResult.OK) return;

                Dictionary<string, string> imported;
                List<string> fonts;
                try
                {
                    string text = GuiUtil.ReadTextAuto(dlg.FileName);
                    if (!GuiJson.TryParseMappingText(text, out imported, out fonts) || imported == null || imported.Count == 0)
                    {
                        MessageBox.Show(this, "未能从文件中解析出任何映射项。\n请确认文件是映射 JSON，或每行「Windows 字体=UOS 字体」的文本。",
                            "导入失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "读取映射文件失败：" + ex.Message, "导入失败",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // 合并：同名覆盖，其余追加
                Dictionary<string, string> current;
                string error;
                if (TryCollect(out current, out error))
                {
                    foreach (KeyValuePair<string, string> kv in imported) current[kv.Key] = kv.Value;
                    FillGrid(current);
                }
                UpdateHint();
                MessageBox.Show(this, "已导入 " + imported.Count + " 项映射（同名项已覆盖）。", "导入完成",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void ExportToFile()
        {
            Dictionary<string, string> map;
            string error;
            if (!TryCollect(out map, out error)) return;
            if (map.Count == 0)
            {
                MessageBox.Show(this, "当前映射表为空，没有可导出的内容。", "导出",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            using (SaveFileDialog dlg = new SaveFileDialog())
            {
                dlg.Title = "导出字体映射表";
                dlg.Filter = "映射文件 (*.json)|*.json|文本文件 (*.txt)|*.txt";
                dlg.FileName = "mapping.json";
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    if (dlg.FileName.EndsWith(".txt", StringComparison.OrdinalIgnoreCase))
                    {
                        List<string> keys = new List<string>(map.Keys);
                        keys.Sort(StringComparer.OrdinalIgnoreCase);
                        System.Text.StringBuilder sb = new System.Text.StringBuilder();
                        sb.AppendLine("# 字体映射表（Windows 字体 = UOS 字体），由 PPT 到 UOS 兼容工具导出");
                        foreach (string key in keys) sb.AppendLine(key + "=" + map[key]);
                        File.WriteAllText(dlg.FileName, sb.ToString(), new System.Text.UTF8Encoding(false));
                    }
                    else
                    {
                        GuiJson.SaveMappingFile(dlg.FileName, map, _uosFonts);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "导出失败：" + ex.Message, "导出失败",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                MessageBox.Show(this, "已导出到：\n" + dlg.FileName, "导出完成",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private bool IsKnownUosFont(string value)
        {
            if (string.IsNullOrEmpty(value) || _uosFonts.Count == 0) return true;
            foreach (string font in _uosFonts)
            {
                if (string.Equals(font, value.Trim(), StringComparison.OrdinalIgnoreCase)) return true;
            }
            // 允许带字重/样式后缀的写法，例如 "Noto Sans CJK SC Bold"
            foreach (string font in _uosFonts)
            {
                if (value.StartsWith(font, StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }

        private void UpdateHint()
        {
            if (_lblHint == null) return;
            int total = 0;
            int unknown = 0;
            for (int i = 0; i < DataRowCount(); i++)
            {
                string value = _grid.Rows[i].Cells[1].Value == null ? "" : _grid.Rows[i].Cells[1].Value.ToString().Trim();
                if (value.Length == 0) continue;
                total++;
                if (!IsKnownUosFont(value)) unknown++;
            }
            string text = "已加载 " + total + " 项映射（保存位置：" + _userPath + "）";
            if (unknown > 0) text += "；其中 " + unknown + " 项不在导入的 UOS 字体清单中（黄色）";
            _lblHint.Text = text;
        }

        private void UpdateButtonStates()
        {
            bool hasSelection = _grid.SelectedRows.Count > 0 && _grid.SelectedRows[0].Index < DataRowCount();
            _btnDelete.Enabled = hasSelection;
            _btnMoveUp.Enabled = hasSelection;
            _btnMoveDown.Enabled = hasSelection;
        }

        private void OnGridSelectionChanged(object sender, EventArgs e)
        {
            UpdateButtonStates();
        }

        private void OnGridRowsChanged(object sender, DataGridViewRowsAddedEventArgs e)
        {
            UpdateHint();
        }

        private void OnGridRowsChanged(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            UpdateHint();
        }

        private void OnGridCellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= DataRowCount()) return;
            if (e.ColumnIndex != 1) return;
            DataGridViewCell cell = _grid.Rows[e.RowIndex].Cells[1];
            string value = cell.Value == null ? "" : cell.Value.ToString().Trim();
            if (value.Length > 0 && !IsKnownUosFont(value))
            {
                cell.Style.ForeColor = UiTheme.Amber;
                cell.ToolTipText = "该字体不在已导入的 UOS 字体清单中，请确认 UOS 上确实存在。";
            }
            else
            {
                cell.Style.ForeColor = UiTheme.TextMain;
                cell.ToolTipText = "";
            }
            UpdateHint();
        }

        private void OnGridDataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            // 用户输入非法内容时静默处理，绝不让异常穿出 UI 线程
            e.ThrowException = false;
        }

        /// <summary>把表格内容收集为映射表；校验失败时提示并返回 false。</summary>
        private bool TryCollect(out Dictionary<string, string> map, out string error)
        {
            map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            error = null;
            int count = DataRowCount();
            for (int i = 0; i < count; i++)
            {
                DataGridViewRow row = _grid.Rows[i];
                string from = row.Cells[0].Value == null ? "" : row.Cells[0].Value.ToString().Trim();
                string to = row.Cells[1].Value == null ? "" : row.Cells[1].Value.ToString().Trim();
                if (from.Length == 0 && to.Length == 0) continue;
                if (from.Length == 0)
                {
                    error = "第 " + (i + 1) + " 行缺少「Windows 字体名」。";
                    MessageBox.Show(this, error + "\n请补全或删除该行。", "映射表校验",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
                if (to.Length == 0)
                {
                    error = "第 " + (i + 1) + " 行字体「" + from + "」缺少「替换为」的字体名。";
                    MessageBox.Show(this, error + "\n请补全或删除该行。", "映射表校验",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
                map[from] = to;
            }
            return true;
        }

        private void SaveAndClose()
        {
            Dictionary<string, string> map;
            string error;
            if (!TryCollect(out map, out error)) return;
            if (map.Count == 0)
            {
                if (MessageBox.Show(this, "映射表为空，确定要保存空表吗？", "保存映射",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            }
            try
            {
                GuiJson.SaveMappingFile(_userPath, map, _uosFonts);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "保存映射文件失败：" + ex.Message + "\n\n路径：" + _userPath,
                    "保存失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            SavedMap = map;
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
