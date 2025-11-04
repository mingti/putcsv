using Microsoft.Office.Tools.Excel;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace putcsv
{
    public partial class ThisAddIn
    {
        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
        }

        /// <summary>
        /// 将选定的 Excel 区域保存为文件（支持多种格式）。
        /// </summary>
        public void PutFile()
        {
            var app = Globals.ThisAddIn.Application;
            var selection = app.Selection as Excel.Range;

            // 检查是否有选中区域
            if (selection == null || selection.Cells.Count <= 1)
            {
                MessageBox.Show("请选择区域!", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            Excel.Range visibleRange;
            try
            {
                // 获取选中区域的可见部分
                visibleRange = selection.SpecialCells(Excel.XlCellType.xlCellTypeVisible);
            }
            catch
            {
                MessageBox.Show("无法获取可见区域!", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // 计算所有可见行的总数
            long allRowCount = CalcAllRowCount(visibleRange);

            // 获取工作簿路径，默认为文档目录
            string workbookPath = app.ActiveWorkbook != null ? app.ActiveWorkbook.Path : "";
            if (string.IsNullOrEmpty(workbookPath))
                workbookPath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);

            // 生成默认文件名
            string defaultName = Path.Combine(workbookPath,
                $"{app.ActiveSheet.Name}_{DateTime.Now:yyyy-MM-dd}_{Math.Max(0, allRowCount - 1)}"); // -1 是减去标题行

            while (true)
            {
                // 显示“另存为”对话框
                object saveAsRes = app.GetSaveAsFilename(defaultName,
                    "csv文件,*.csv,Excel文件,*.xlsx,Excel二进制文件,*.xlsb");
                if (saveAsRes is bool && (bool)saveAsRes == false)
                {
                    // 用户取消保存
                    break;
                }

                string savePath = saveAsRes as string;
                if (string.IsNullOrEmpty(savePath))
                    break;

                // 检查文件是否已存在
                if (!File.Exists(savePath))
                {
                    if (SaveSelectionToPath(visibleRange, savePath))
                        break;
                    else
                        break;
                }
                else
                {
                    // 提示用户是否覆盖文件
                    var dr = MessageBox.Show("已存在相同文件,是否覆盖?", "错误", MessageBoxButtons.OKCancel, MessageBoxIcon.Warning);
                    if (dr == DialogResult.OK)
                    {
                        if (SaveSelectionToPath(visibleRange, savePath))
                            break;
                        else
                            break;
                    }
                    else
                    {
                        // 用户选择取消覆盖，重新显示保存对话框
                        continue;
                    }
                }
            }

            // 释放 visibleRange 引用
            try { System.Runtime.InteropServices.Marshal.ReleaseComObject(visibleRange); } catch { }
        }

        /// <summary>
        /// 计算所有可见区域的总行数，合并重叠或相邻的区域。
        /// </summary>
        /// <param name="visibleRange">可见的 Excel 区域。</param>
        /// <returns>总行数。</returns>
        private long CalcAllRowCount(Excel.Range visibleRange)
        {
            // 获取所有区域
            var areas = visibleRange.Areas;
            int areasCount = areas.Count;

            // 存储每个区域的起始行和结束行
            var mergedRanges = new List<(long StartRow, long EndRow)>();

            // 提取所有区域的起始行和结束行
            for (int i = 1; i <= areasCount; i++)
            {
                var area = areas[i];
                long startRow = area.Row;
                long endRow = area.Row + area.Rows.Count - 1;
                mergedRanges.Add((startRow, endRow));
                System.Runtime.InteropServices.Marshal.ReleaseComObject(area);
            }

            // 合并重叠或相邻的区域
            for (int i = 0; i < mergedRanges.Count; i++)
            {
                var (startRow, endRow) = mergedRanges[i];
                bool isMerged = false;

                for (int j = i + 1; j < mergedRanges.Count; j++)
                {
                    if (mergedRanges[j] == (0, 0))
                    {
                        continue; // 已合并，跳过
                    }
                    else
                    {
                        var (otherStart, otherEnd) = mergedRanges[j];

                        // 检查是否重叠或相邻
                        if (startRow <= otherEnd + 1 && endRow >= otherStart - 1)
                        {
                            // 合并区域
                            startRow = Math.Min(startRow, otherStart);
                            endRow = Math.Max(endRow, otherEnd);
                            mergedRanges[j] = (0, 0); // 标记为已合并
                            isMerged = true;
                        }
                    }
                }

                // 更新合并后的区域
                if (isMerged)
                {
                    mergedRanges[i] = (startRow, endRow);
                    i--; // 重新检查当前区域
                }
            }

            // 计算总行数
            long totalRows = 0;
            foreach (var (startRow, endRow) in mergedRanges)
            {
                if (startRow != 0 || endRow != 0)
                {
                    totalRows += (endRow - startRow + 1);
                }
            }

            return totalRows;
        }

        /// <summary>
        /// 将选定的可见区域保存到指定路径。
        /// </summary>
        /// <param name="visibleRange">可见的 Excel 区域。</param>
        /// <param name="path">保存路径。</param>
        /// <returns>保存是否成功。</returns>
        private bool SaveSelectionToPath(Excel.Range visibleRange, string path)
        {
            var app = Globals.ThisAddIn.Application;
            Excel.Workbook newWb = null;
            Excel.Worksheet newWs = null;
            Excel.Range target = null;

            // 保存原始应用状态以便恢复
            bool prevScreenUpdating = true;
            bool prevDisplayAlerts = true;
            bool prevEnableEvents = true;
            try
            {
                try { prevScreenUpdating = app.ScreenUpdating; } catch { }
                try { prevDisplayAlerts = app.DisplayAlerts; } catch { }
                try { prevEnableEvents = app.EnableEvents; } catch { }

                // 关闭屏幕更新和警告，避免 UI 闪烁与弹窗
                try { app.ScreenUpdating = false; } catch { }
                try { app.DisplayAlerts = false; } catch { }
                try { app.EnableEvents = false; } catch { }

                // 复制可见区域（使用复制/粘贴，但屏幕更新已关闭）
                visibleRange.Copy();

                // 新建工作簿并粘贴（只粘贴值）
                newWb = app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
                newWs = newWb.Worksheets[1] as Excel.Worksheet;
                target = newWs.Range["A1"];
                target.PasteSpecial(Excel.XlPasteType.xlPasteValues);

                // 根据扩展名选择保存格式
                string ext = Path.GetExtension(path).ToLowerInvariant();
                Excel.XlFileFormat format = Excel.XlFileFormat.xlCSV;
                if (ext == ".xlsx")
                    format = Excel.XlFileFormat.xlOpenXMLWorkbook;
                else if (ext == ".xlsb")
                    format = Excel.XlFileFormat.xlExcel12;
                else if (ext == ".xls")
                    format = Excel.XlFileFormat.xlWorkbookNormal;
                else if (ext == ".csv")
                    format = Excel.XlFileFormat.xlCSV;
                else
                    format = Excel.XlFileFormat.xlOpenXMLWorkbook;

                // 保存并关闭新工作簿
                newWb.SaveAs(path, format);
                newWb.Close(false);

                // 清除复制模式
                try { app.CutCopyMode = (Excel.XlCutCopyMode)0; } catch { }

                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("保存文件时出错: " + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                try { newWb?.Close(false); } catch { }
                return false;
            }
            finally
            {
                // 恢复应用状态
                try { app.CutCopyMode = (Excel.XlCutCopyMode)0; } catch { }
                try { app.ScreenUpdating = prevScreenUpdating; } catch { }
                try { app.DisplayAlerts = prevDisplayAlerts; } catch { }
                try { app.EnableEvents = prevEnableEvents; } catch { }

                // 释放 COM 对象
                if (target != null) try { System.Runtime.InteropServices.Marshal.ReleaseComObject(target); } catch { }
                if (newWs != null) try { System.Runtime.InteropServices.Marshal.ReleaseComObject(newWs); } catch { }
                if (newWb != null) try { System.Runtime.InteropServices.Marshal.ReleaseComObject(newWb); } catch { }
            }
        }

        public void CopyAsCommaText()
        {

            var app = Globals.ThisAddIn.Application;
            var selection = app.Selection as Excel.Range;

            // 检查是否有选中区域
            if (selection == null)
            {
                MessageBox.Show("请选择区域!", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            Excel.Range visibleRange;
            try
            {    // 获取选中区域的可见部分
                visibleRange = selection.SpecialCells(Excel.XlCellType.xlCellTypeVisible);
            }
            catch
            {
                MessageBox.Show("无法获取可见区域!", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // 用于存储逗号分隔的文本
            var result = new StringBuilder();
            result.Append("(");
            bool first = true;

            // 遍历所有可见区域
            foreach (Excel.Range area in visibleRange.Areas)
            {
                try
                {
                    int rows = area.Rows.Count;
                    int cols = area.Columns.Count;

                    // 单元格区域只有一个单元格（避免 Value2 返回二维数组/标量的不一致）
                    if (rows == 1 && cols == 1)
                    {
                        object single = area.Value2;
                        if (single != null && !string.IsNullOrWhiteSpace(single.ToString()))
                        {
                            if (!first) result.Append(",");
                            result.Append("'");
                            result.Append(single.ToString().Replace("'", "''"));
                            result.Append("'");
                            first = false;
                        }
                    }
                    else
                    {
                        // 优先把区域整个读成二维数组，减少 COM 交互次数
                        object[,] arr = area.Value2 as object[,];
                        if (arr != null)  
                        {
                            int r1 = arr.GetLowerBound(0), r2 = arr.GetUpperBound(0);
                            int c1 = arr.GetLowerBound(1), c2 = arr.GetUpperBound(1);
                            for (int ir = r1; ir <= r2; ir++)
                            {
                                for (int ic = c1; ic <= c2; ic++)
                                {
                                    object cellVal = arr[ir, ic];
                                    if (cellVal != null && !string.IsNullOrWhiteSpace(cellVal.ToString()))
                                    {
                                        if (!first) result.Append(",");
                                        result.Append("'");
                                        result.Append(cellVal.ToString().Replace("'", "''"));
                                        result.Append("'");
                                        first = false;
                                    }
                                }
                            }
                        }
                        //无法读取为二维数组,如存在合并单元格等情况
                        //ps: ai说存在这种情况, 我让他给了例子, 但仍然没有触发, 先把代码留着吧
                        else
                        {
                            // 备用方案：逐单元格读取并释放 COM 引用
                            foreach (Excel.Range cell in area.Cells)
                            {
                                try
                                {
                                    object v = cell.Value2;
                                    if (v != null && !string.IsNullOrWhiteSpace(v.ToString()))
                                    {
                                        if (!first) result.Append(",");
                                        result.Append("'");
                                        result.Append(v.ToString().Replace("'", "''"));
                                        result.Append("'");
                                        first = false;
                                    }
                                }
                                finally
                                {
                                    try { System.Runtime.InteropServices.Marshal.ReleaseComObject(cell); } catch { }
                                }
                            }
                        }
                    }
                }
                finally
                {
                    try { System.Runtime.InteropServices.Marshal.ReleaseComObject(area); } catch { }
                }
            }

            result.Append(")");

            try
            {
                Clipboard.SetText(result.ToString());
            }
            catch (Exception ex)
            {
                MessageBox.Show("复制到剪贴板失败: " + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                try { System.Runtime.InteropServices.Marshal.ReleaseComObject(visibleRange); } catch { }
            }
        }

    }
}

