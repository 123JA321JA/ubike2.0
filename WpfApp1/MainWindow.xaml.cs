using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using LiveChartsCore;
using LiveChartsCore.SkiaSharpView;
using LiveChartsCore.SkiaSharpView.Painting;
using Microsoft.Win32;
using SkiaSharp;

namespace YouBikeWpf
{
    public partial class MainWindow : Window
    {
        private const string ApiUrl = "https://tcgbusfs.blob.core.windows.net/dotapp/youbike/v2/youbike_immediate.json";
        private static readonly HttpClient _httpClient = new HttpClient();
        private List<YouBikeStation> _allStations = new List<YouBikeStation>();
        private List<YouBikeStation> _filteredStations = new List<YouBikeStation>();

        public MainWindow()
        {
            InitializeComponent();
            Loaded += async (s, e) => await LoadDataAsync();
        }

        private async void BtnFetch_Click(object sender, RoutedEventArgs e)
        {
            await LoadDataAsync();
        }

        private async System.Threading.Tasks.Task LoadDataAsync()
        {
            try
            {
                BtnFetch.IsEnabled = false;
                TxtStatus.Text = "正在讀取臺北市 YouBike 2.0 即時資料...";

                string json = await _httpClient.GetStringAsync(ApiUrl);
                var options = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };
                _allStations = JsonSerializer.Deserialize<List<YouBikeStation>>(json, options) ?? new List<YouBikeStation>();

                // 載入行政區下拉選單
                string currentArea = CmbArea.SelectedItem?.ToString() ?? "全部行政區";
                var areas = _allStations.Select(s => s.Sarea).Where(a => !string.IsNullOrEmpty(a)).Distinct().OrderBy(a => a).ToList();
                areas.Insert(0, "全部行政區");
                CmbArea.ItemsSource = areas;
                CmbArea.SelectedItem = areas.Contains(currentArea) ? currentArea : "全部行政區";

                ApplyFilterAndUpdateUI();
                TxtStatus.Text = $"更新成功！共載入 {_allStations.Count} 個站點（最後讀取：{DateTime.Now:HH:mm:ss}）。";
            }
            catch (Exception ex)
            {
                TxtStatus.Text = "讀取失敗";
                MessageBox.Show($"讀取 API 發生錯誤：\n{ex.Message}", "錯誤", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                BtnFetch.IsEnabled = true;
            }
        }

        private void Filter_Changed(object sender, EventArgs e)
        {
            if (_allStations.Any())
                ApplyFilterAndUpdateUI();
        }

        private void ApplyFilterAndUpdateUI()
        {
            string selectedArea = CmbArea.SelectedItem?.ToString() ?? "全部行政區";
            string keyword = TxtSearch.Text.Trim();
            bool onlyLowBikes = ChkLowBikes.IsChecked == true;

            _filteredStations = _allStations
                .Where(s => selectedArea == "全部行政區" || s.Sarea == selectedArea)
                .Where(s => string.IsNullOrEmpty(keyword) || s.Sna.Contains(keyword, StringComparison.OrdinalIgnoreCase) || s.Ar.Contains(keyword, StringComparison.OrdinalIgnoreCase))
                .Where(s => !onlyLowBikes || s.AvailableRentBikes < 3)
                .ToList();

            // 更新表格
            DgStations.ItemsSource = _filteredStations;

            // 更新 KPI
            TxtStationCount.Text = $"{_filteredStations.Count} 站";
            TxtTotalRent.Text = $"{_filteredStations.Sum(s => s.AvailableRentBikes):N0} 輛";
            TxtTotalReturn.Text = $"{_filteredStations.Sum(s => s.AvailableReturnBikes):N0} 位";
            TxtLowBikeCount.Text = $"{_filteredStations.Count(s => s.AvailableRentBikes < 3)} 站";

            // 更新 LiveCharts2 圖表（取前 12 筆避免 X 軸過擠）
            var chartData = _filteredStations.Take(12).ToList();
            BikeChart.Series = new ISeries[]
            {
                new ColumnSeries<int>
                {
                    Name = "可借車輛",
                    Values = chartData.Select(s => s.AvailableRentBikes).ToArray(),
                    Fill = new SolidColorPaint(SKColors.SeaGreen)
                },
                new ColumnSeries<int>
                {
                    Name = "可還空位",
                    Values = chartData.Select(s => s.AvailableReturnBikes).ToArray(),
                    Fill = new SolidColorPaint(SKColors.CornflowerBlue)
                }
            };
            BikeChart.XAxes = new[]
            {
                new Axis
                {
                    Labels = chartData.Select(s => s.ShortName).ToArray(),
                    LabelsRotation = 45
                }
            };
        }

        // 匯出 CSV（使用 UTF-8 BOM 確保 Excel 開啟不亂碼）
        private void BtnExportCsv_Click(object sender, RoutedEventArgs e)
        {
            if (!_filteredStations.Any())
            {
                MessageBox.Show("目前沒有可匯出的資料！", "提示");
                return;
            }

            var dialog = new SaveFileDialog
            {
                Filter = "CSV 檔案 (*.csv)|*.csv",
                FileName = $"YouBike_Filtered_{DateTime.Now:yyyyMMdd_HHmm}.csv"
            };

            if (dialog.ShowDialog() == true)
            {
                var sb = new StringBuilder();
                sb.AppendLine("站點代號,行政區,站點名稱,地址,可借車輛,可還空位,總格數,狀態,更新時間");
                foreach (var s in _filteredStations)
                {
                    sb.AppendLine($"{s.Sno},{s.Sarea},\"{s.DisplayName}\",\"{s.Ar}\",{s.AvailableRentBikes},{s.AvailableReturnBikes},{s.Quantity},{s.StatusText},{s.Mday}");
                }
                File.WriteAllText(dialog.FileName, sb.ToString(), new UTF8Encoding(true));
                TxtStatus.Text = $"已成功匯出 CSV：{dialog.FileName}";
            }
        }

        // 匯出 JSON
        private void BtnExportJson_Click(object sender, RoutedEventArgs e)
        {
            if (!_filteredStations.Any())
            {
                MessageBox.Show("目前沒有可匯出的資料！", "提示");
                return;
            }

            var dialog = new SaveFileDialog
            {
                Filter = "JSON 檔案 (*.json)|*.json",
                FileName = $"YouBike_Filtered_{DateTime.Now:yyyyMMdd_HHmm}.json"
            };

            if (dialog.ShowDialog() == true)
            {
                var options = new JsonSerializerOptions
                {
                    WriteIndented = true,
                    Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
                };
                string json = JsonSerializer.Serialize(_filteredStations, options);
                File.WriteAllText(dialog.FileName, json, Encoding.UTF8);
                TxtStatus.Text = $"已成功匯出 JSON：{dialog.FileName}";
            }
        }
    }

    // 對應 data.gov.tw/dataset/137993 的欄位結構
    public class YouBikeStation
    {
        [JsonPropertyName("sno")]
        public string Sno { get; set; } = "";

        [JsonPropertyName("sna")]
        public string Sna { get; set; } = "";

        [JsonPropertyName("sarea")]
        public string Sarea { get; set; } = "";

        [JsonPropertyName("mday")]
        public string Mday { get; set; } = "";

        [JsonPropertyName("ar")]
        public string Ar { get; set; } = "";

        [JsonPropertyName("act")]
        public string Act { get; set; } = "";

        [JsonPropertyName("Quantity")]
        public int Quantity { get; set; }

        [JsonPropertyName("available_rent_bikes")]
        public int AvailableRentBikes { get; set; }

        [JsonPropertyName("available_return_bikes")]
        public int AvailableReturnBikes { get; set; }

        [JsonPropertyName("latitude")]
        public double Latitude { get; set; }

        [JsonPropertyName("longitude")]
        public double Longitude { get; set; }

        // 去掉前綴 "YouBike2.0_" 讓畫面更乾淨
        [JsonIgnore]
        public string DisplayName => Sna.Replace("YouBike2.0_", "");

        [JsonIgnore]
        public string ShortName => DisplayName.Length > 7 ? DisplayName.Substring(0, 7) + "…" : DisplayName;

        [JsonIgnore]
        public string StatusText => Act == "1" ? "營運中" : "暫停營運";
    }
}