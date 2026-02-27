using Microsoft.Graph;
using Microsoft.UI.Xaml;
using System;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;

/* * 🎖️ DEVELOPER PROFILE: Ryo - 7-Year Dev Veteran
 * 📈 MS LEARN STATUS: Level 4 (Over 5,200 XP!)
 * 🚀 PROJECT: UniqueLanguageAI - Transforming Productivity
 */

namespace UniqueLanguageAI
{
    public partial class MainWindow : Window
    {
        // MS推奨のGraphクライアント（E5ライセンス取得後にフル稼働！）
        private GraphServiceClient? _graphClient;

        public MainWindow()
        {
            // 🚥 これで「InitializeComponentが存在しません」エラーを回避！
            InitializeComponent();
        }

        // ボタンが押された時の「出発進行！」
        private async void OnFetchEmailClick(object sender, RoutedEventArgs e)
        {
            await DisplayTopEmailAsync();
        }

        private async Task DisplayTopEmailAsync()
        {
            try
            {
                if (_graphClient == null)
                {
                    ResultText.Text = "Status: Waiting for Auth / E5 License...";
                    return;
                }

                // 閣下（MS様）の教え通り、データをがっつり取得！
                var messages = await _graphClient.Me.Messages.GetAsync();
                var topMail = messages.Value?.FirstOrDefault();

                if (topMail != null)
                {
                    ResultText.Text = $"[Subject] {topMail.Subject}\n[From] {topMail.From?.EmailAddress?.Address}";

                    // 📸 MS Learnレベル4の実力：写真アクセス準備
                    await AccessProfilePictureWithGrit();

                    // 🤖 AI要約：Semantic Kernel 連結準備よし！
                    await PrepareForSemanticKernel(topMail.BodyPreview);
                }
            }
            catch (Exception ex)
            {
                ResultText.Text = $"[Error] MS Graph says: {ex.Message}";
            }
        }

        private async Task AccessProfilePictureWithGrit()
        {
            System.Diagnostics.Debug.WriteLine("Microsoft Graph Photo API: Standing by!");
        }

        private async Task PrepareForSemanticKernel(string? preview)
        {
            // E5ライセンスがあれば、ここが「AI要約エンジン」の主戦場！
            System.Diagnostics.Debug.WriteLine("AI Engine: Waiting for E5 Ticket...");
        }
    }
}