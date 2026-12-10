using System.Drawing;
using System.Windows.Forms;
using MetroFramework;
using MetroFramework.Controls;

namespace JBAM.UI.Controls
{
    /// <summary>
    /// Double-buffered MetroGrid used as a drop-in replacement for FastBunifuDGV.
    /// </summary>
    public class FastMetroGrid : MetroGrid
    {
        public FastMetroGrid()
        {
            DoubleBuffered = true;
            BorderStyle = BorderStyle.None;
            CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None;
            EnableHeadersVisualStyles = false;
            RowHeadersVisible = false;
            SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            AllowUserToAddRows = false;
            AllowUserToDeleteRows = false;
            AllowUserToResizeRows = false;
            ReadOnly = true;
            BackgroundColor = Color.White;
            Style = MetroColorStyle.Teal;
            Theme = MetroThemeStyle.Light;
            Font = new Font("Segoe UI Semibold", 9.75F, FontStyle.Bold);
        }

        /// <summary>
        /// Applies header / row colors similar to the previous Bunifu themes.
        /// </summary>
        public void ApplyHeaderTheme(Color headerBack, Color headerFore, Color rowBack, Color altRowBack, Color selectionBack, Color selectionFore, Color gridColor)
        {
            ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
            {
                Alignment = DataGridViewContentAlignment.MiddleLeft,
                BackColor = headerBack,
                Font = new Font("Segoe UI Semibold", 11.75F, FontStyle.Bold),
                ForeColor = headerFore,
                SelectionBackColor = headerBack,
                SelectionForeColor = headerFore,
                WrapMode = DataGridViewTriState.True
            };

            DefaultCellStyle = new DataGridViewCellStyle
            {
                Alignment = DataGridViewContentAlignment.MiddleLeft,
                BackColor = rowBack,
                Font = new Font("Segoe UI Semibold", 9.75F, FontStyle.Bold),
                ForeColor = Color.Black,
                SelectionBackColor = selectionBack,
                SelectionForeColor = selectionFore,
                WrapMode = DataGridViewTriState.False
            };

            AlternatingRowsDefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = altRowBack,
                ForeColor = Color.Black,
                SelectionBackColor = selectionBack,
                SelectionForeColor = selectionFore
            };

            GridColor = gridColor;
            ColumnHeadersHeight = 40;
            RowTemplate.Height = 40;
        }
    }
}
