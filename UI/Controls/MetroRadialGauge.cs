using System;
using System.ComponentModel;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using Timer = System.Windows.Forms.Timer;

namespace JBAM.UI.Controls
{
    /// <summary>
    /// Metro-styled radial gauge that replaces BunifuRadialGauge.
    /// Keeps the Value / TransitionValue API used by chart screens.
    /// </summary>
    public class MetroRadialGauge : Control
    {
        private int _minimum;
        private int _maximum = 100;
        private int _value;
        private int _thickness = 30;
        private int _warningMark = 70;
        private string _prefix = string.Empty;
        private string _suffix = string.Empty;
        private Color _progressColor = Color.DodgerBlue;
        private Color _progressBackColor = Color.LightBlue;
        private Color _valueLabelColor = Color.FromArgb(222, 0, 0, 0);
        private bool _showValueLabel = true;
        private Timer _animationTimer;
        private int _animationTarget;
        private int _animationStep = 1;

        public MetroRadialGauge()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw |
                     ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
            Font = new Font("Century Gothic", 18F);
            Size = new Size(307, 232);
        }

        [Category("Behavior")]
        [DefaultValue(0)]
        public int Minimum
        {
            get => _minimum;
            set
            {
                _minimum = value;
                if (_value < _minimum) Value = _minimum;
                Invalidate();
            }
        }

        [Category("Behavior")]
        [DefaultValue(100)]
        public int Maximum
        {
            get => _maximum;
            set
            {
                _maximum = Math.Max(value, _minimum);
                if (_value > _maximum) Value = _maximum;
                Invalidate();
            }
        }

        [Category("Behavior")]
        [DefaultValue(0)]
        public int Value
        {
            get => _value;
            set
            {
                int clamped = Math.Max(_minimum, Math.Min(_maximum, value));
                if (_value == clamped) return;
                _value = clamped;
                Invalidate();
            }
        }

        [Browsable(false)]
        [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
        public int ValueByTransition
        {
            get => _value;
            set => Value = value;
        }

        [Category("Appearance")]
        [DefaultValue(30)]
        public int Thickness
        {
            get => _thickness;
            set
            {
                _thickness = Math.Max(4, value);
                Invalidate();
            }
        }

        [Category("Appearance")]
        [DefaultValue(70)]
        public int WarningMark
        {
            get => _warningMark;
            set => _warningMark = value;
        }

        [Category("Appearance")]
        [DefaultValue("")]
        public string Prefix
        {
            get => _prefix;
            set
            {
                _prefix = value ?? string.Empty;
                Invalidate();
            }
        }

        [Category("Appearance")]
        [DefaultValue("")]
        public string Suffix
        {
            get => _suffix;
            set
            {
                _suffix = value ?? string.Empty;
                Invalidate();
            }
        }

        [Category("Appearance")]
        public Color ProgressColor
        {
            get => _progressColor;
            set
            {
                _progressColor = value;
                Invalidate();
            }
        }

        [Category("Appearance")]
        public Color ProgressColor1
        {
            get => _progressColor;
            set => ProgressColor = value;
        }

        [Category("Appearance")]
        public Color ProgressColor2
        {
            get => _progressColor;
            set => ProgressColor = value;
        }

        [Category("Appearance")]
        public Color ProgressColorHigh
        {
            get => _progressColor;
            set => ProgressColor = value;
        }

        [Category("Appearance")]
        public Color ProgressColorLow
        {
            get => _progressColor;
            set => ProgressColor = value;
        }

        [Category("Appearance")]
        public Color ProgressBackColor
        {
            get => _progressBackColor;
            set
            {
                _progressBackColor = value;
                Invalidate();
            }
        }

        [Category("Appearance")]
        public Color ProgressBgColor
        {
            get => _progressBackColor;
            set => ProgressBackColor = value;
        }

        [Category("Appearance")]
        public Color ValueLabelColor
        {
            get => _valueLabelColor;
            set
            {
                _valueLabelColor = value;
                Invalidate();
            }
        }

        [Category("Appearance")]
        [DefaultValue(true)]
        public bool ShowValueLabel
        {
            get => _showValueLabel;
            set
            {
                _showValueLabel = value;
                Invalidate();
            }
        }

        /// <summary>
        /// Animates Value toward <paramref name="target"/> over roughly <paramref name="durationMs"/> milliseconds.
        /// </summary>
        public void TransitionValue(int target, int durationMs)
        {
            _animationTarget = Math.Max(_minimum, Math.Min(_maximum, target));
            if (_animationTimer == null)
            {
                _animationTimer = new Timer();
                _animationTimer.Tick += AnimationTimer_Tick;
            }

            _animationTimer.Stop();

            int distance = Math.Abs(_animationTarget - _value);
            if (distance == 0 || durationMs <= 0)
            {
                Value = _animationTarget;
                return;
            }

            int interval = Math.Max(15, durationMs / Math.Max(distance, 1));
            _animationStep = Math.Max(1, distance / Math.Max(durationMs / interval, 1));
            _animationTimer.Interval = interval;
            _animationTimer.Start();
        }

        private void AnimationTimer_Tick(object sender, EventArgs e)
        {
            if (_value == _animationTarget)
            {
                _animationTimer.Stop();
                return;
            }

            if (_value < _animationTarget)
            {
                Value = Math.Min(_animationTarget, _value + _animationStep);
            }
            else
            {
                Value = Math.Max(_animationTarget, _value - _animationStep);
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);

            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;

            int diameter = Math.Min(Width, Height) - _thickness - 8;
            if (diameter <= 0) return;

            Rectangle rect = new Rectangle(
                (Width - diameter) / 2,
                (Height - diameter) / 2,
                diameter,
                diameter);

            using (var bgPen = new Pen(_progressBackColor, _thickness) { StartCap = LineCap.Round, EndCap = LineCap.Round })
            using (var fgPen = new Pen(_progressColor, _thickness) { StartCap = LineCap.Round, EndCap = LineCap.Round })
            {
                // Full track
                g.DrawArc(bgPen, rect, -90, 360);

                float range = Math.Max(1, _maximum - _minimum);
                float sweep = 360f * ((_value - _minimum) / range);
                if (sweep > 0)
                {
                    g.DrawArc(fgPen, rect, -90, sweep);
                }
            }

            if (_showValueLabel)
            {
                string text = $"{_prefix}{_value}{_suffix}";
                using (var brush = new SolidBrush(_valueLabelColor))
                {
                    SizeF size = g.MeasureString(text, Font);
                    g.DrawString(
                        text,
                        Font,
                        brush,
                        (Width - size.Width) / 2f,
                        (Height - size.Height) / 2f);
                }
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_animationTimer != null)
                {
                    _animationTimer.Stop();
                    _animationTimer.Dispose();
                    _animationTimer = null;
                }
            }
            base.Dispose(disposing);
        }
    }
}
