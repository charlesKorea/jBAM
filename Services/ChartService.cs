using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using JBAM.UI.Controls;
using MaterialSkinTemplate;

namespace JBAM.Services
{
    public class ChartMetrics
    {
        public int TotalFiles { get; set; }
        public int TotalCount { get; set; }
        public int TotalActualApplied { get; set; }
        public int TotalCost { get; set; }
    }

    /// <summary>
    /// 차트 집계 및 게이지 바인딩 (UI 폼과 분리).
    /// </summary>
    public class ChartService
    {
        public ChartMetrics Calculate(IEnumerable<ChartResultData> chartData)
        {
            var list = chartData.Where(x => x.result.Equals("OK")).ToList();
            return new ChartMetrics
            {
                TotalFiles = list.Count,
                TotalCount = list.Sum(x => x.totalCount),
                TotalActualApplied = list.Sum(x => x.totalChanged),
                // 기존 로직과 동일: 정수 나눗셈 후 Maximum에서 Ceiling
                TotalCost = (list.Sum(x => x.totalCount) * 46) / 185
            };
        }

        public void BindGauges(
            ChartMetrics metrics,
            int sumOfTotalFiles,
            int sumOfTotalCount,
            int sumOfTotalChanged,
            MetroRadialGauge rgConvertedFiles,
            MetroRadialGauge rgConvertedCount,
            MetroRadialGauge rgActualApplied,
            MetroRadialGauge rgConvertedCost,
            MetroRadialGauge rgActualChanged)
        {
            BindGauge(rgConvertedFiles, 0, sumOfTotalFiles, metrics.TotalFiles, metrics.TotalFiles + 1, 20F);
            BindGauge(rgConvertedCount, 0, sumOfTotalCount, metrics.TotalCount, sumOfTotalCount + 1, 20F);
            BindGauge(rgActualApplied, 0, sumOfTotalChanged, metrics.TotalActualApplied, sumOfTotalChanged + 1, 20F);
            int costMax = (int)Math.Ceiling((double)metrics.TotalCost);
            BindGauge(rgConvertedCost, 0, costMax, costMax, costMax + 1, 20F);

            int percent = metrics.TotalCount == 0
                ? 0
                : (int)Math.Ceiling((double)metrics.TotalActualApplied / metrics.TotalCount);
            BindGauge(rgActualChanged, 0, 100, percent, 99, 30F, "%");
        }

        private static void BindGauge(
            MetroRadialGauge gauge,
            int min,
            int max,
            int value,
            int warningMark,
            float fontSize,
            string suffix = "")
        {
            if (gauge == null) return;

            gauge.Minimum = min;
            gauge.Maximum = Math.Max(max, min);
            gauge.Value = 0;
            gauge.Suffix = suffix;
            gauge.TransitionValue(Math.Max(min, Math.Min(gauge.Maximum, value)), 500);
            gauge.Thickness = 30;
            gauge.Font = new Font("Century Gothic", fontSize);
            gauge.WarningMark = warningMark;
        }
    }
}
