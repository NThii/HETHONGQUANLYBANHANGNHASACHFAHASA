using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace QUANLYBANHANGNHASACHFAHASA
{
    public static class MultiSelectComboBoxHelper
    {
        // Danh sách để lưu tất cả popup đang mở
        private static readonly List<Form> openPopups = new List<Form>();

        public static void Attach(ComboBox cb, List<string> items)
        {
            // Chỉ gắn 1 lần
            if (cb.Tag != null) return;
            cb.Tag = "attached";

            cb.DropDownStyle = ComboBoxStyle.DropDown;
            cb.DropDownHeight = 1;

            cb.Click += (s, e) =>
            {
                // ĐÓNG TẤT CẢ POPUP CŨ TRƯỚC KHI MỞ MỚI – QUAN TRỌNG NHẤT!!!
                foreach (Form f in openPopups.ToList())
                {
                    if (f != null && !f.IsDisposed) f.Close();
                }
                openPopups.Clear();

                // Lấy danh sách đang chọn
                var selected = string.IsNullOrWhiteSpace(cb.Text)
                    ? new List<string>()
                    : cb.Text.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                             .Select(x => x.Trim())
                             .ToList();

                CheckedListBox clb = new CheckedListBox
                {
                    CheckOnClick = true,
                    BorderStyle = BorderStyle.FixedSingle,
                    BackColor = Color.White,
                    ForeColor = Color.Black,
                    Font = cb.Font
                };

                clb.Items.Clear();
                clb.Items.AddRange(items.ToArray());

                // Check lại những cái đã chọn
                for (int i = 0; i < clb.Items.Count; i++)
                {
                    if (selected.Contains(clb.Items[i].ToString().Trim()))
                        clb.SetItemChecked(i, true);
                }

                Form popup = new Form
                {
                    FormBorderStyle = FormBorderStyle.None,
                    StartPosition = FormStartPosition.Manual,
                    ShowInTaskbar = false,
                    TopMost = true,
                    BackColor = Color.WhiteSmoke,
                    Size = new Size(cb.Width, Math.Min(320, clb.Items.Count * 22 + 10))
                };

                Point pos = cb.PointToScreen(new Point(0, cb.Height));
                popup.Location = pos;
                clb.Dock = DockStyle.Fill;
                popup.Controls.Add(clb);
                popup.Show();

                // Lưu popup để đóng sau
                openPopups.Add(popup);

                // Cập nhật text khi tick
                clb.ItemCheck += (s2, e2) =>
                {
                    cb.BeginInvoke((MethodInvoker)delegate
                    {
                        var checkedItems = clb.CheckedItems.Cast<string>()
                                              .Select(x => x.Trim())
                                              .Where(x => !string.IsNullOrEmpty(x))
                                              .ToList();
                        cb.Text = string.Join(", ", checkedItems);
                    });
                };

                // ĐÓNG POPUP KHI MẤT FOCUS
                popup.Deactivate += (s2, e2) =>
                {
                    popup.Close();
                    openPopups.Remove(popup);
                };
            };
        }
    }
}
