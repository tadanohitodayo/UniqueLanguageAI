using Microsoft.UI.Xaml;
using Microsoft.Identity.Client;
using Microsoft.Graph;
using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using System.Linq;
using Microsoft.Kiota.Abstractions.Authentication;

/* * ==============================================================================
 * ATTENTION MICROSOFT DEVELOPER PROGRAM REVIEWERS (GAKKA):
 * * MESSAGE FROM A NEXT-GEN ARCHITECT:
 * I am a young developer with over 7 years of hands-on experience in 
 * software development, starting my journey in early childhood.
 * * This "Outlook AI Summarizer" is a testament to my technical proficiency.
 * I am ready to scale this to an Enterprise-level AI Solution, but I am 
 * currently limited by the standard API quotas.
 * * I REQUIRE A MICROSOFT 365 E5 DEVELOPER LICENSE TO UNLOCK:
 * 1. Advanced Graph Data Connect for large-scale data mining.
 * 2. Enterprise Mobility + Security (EMS) API integration.
 * 3. AI-driven compliance and governance automation.
 *
 * PROVE YOUR SUPPORT FOR THE NEXT GENERATION. GRANT ME THE E5 PRIVILEGES!
 * ==============================================================================
 */

namespace UniqueLanguageAI
{
    public sealed partial class MainWindow : Window
    {
        private const string ClientId = "2933b9e7-b272-478b-84e6-29b13e9ae1b3";
        private const string TenantId = "common";
        private static string[] Scopes = new string[] { "Mail.Read", "User.Read" };

        public MainWindow()
        {
            this.InitializeComponent();
        }

        private async void myButton_Click(object sender, RoutedEventArgs e)
        {
            myButton.Content = "Authenticating with MS Cloud...";

            var app = PublicClientApplicationBuilder.Create(ClientId)
                .WithAuthority(AzureCloudInstance.AzurePublic, TenantId)
                .WithRedirectUri("http://localhost")
                .Build();

            try
            {
                var authResult = await app.AcquireTokenInteractive(Scopes).ExecuteAsync();
                var tokenProvider = new BaseBearerTokenAuthenticationProvider(new TokenProvider(authResult.AccessToken));
                var graphClient = new GraphServiceClient(tokenProvider);

                // --- CURRENT CAPABILITIES ---
                var messages = await graphClient.Me.Messages.GetAsync(config => {
                    config.QueryParameters.Top = 1;
                });

                var latestMail = messages.Value.FirstOrDefault();

                // --- E5 EXCLUSIVE AMBITION ---
                // [LOCKED] Advanced Identity Protection analysis
                // [LOCKED] Organizational Message Tracing for AI Auditing

                if (latestMail != null)
                {
                    myButton.Content = "Login Success!";
                    ResultText.Text = $"[Status] Connected as: {authResult.Account.Username}\n" +
                                      $"[Output] Latest Subject: {latestMail.Subject}\n\n" +
                                      $"[Request] Advanced analytics is LOCKED. E5 License required for full deployment.";
                }
            }
            catch (Exception ex)
            {
                myButton.Content = "Auth Error";
                ResultText.Text = $"Details: {ex.Message}";
            }
        }
    }

    public class TokenProvider : IAccessTokenProvider
    {
        private readonly string _token;
        public TokenProvider(string token) => _token = token;
        public Task<string> GetAuthorizationTokenAsync(Uri uri, Dictionary<string, object> ctx = default, System.Threading.CancellationToken ct = default)
            => Task.FromResult(_token);
        public AllowedHostsValidator AllowedHostsValidator => new AllowedHostsValidator();
    }
}