using System;
using System.IO;
using System.Windows.Forms;
using System.Drawing;
using System.Runtime.InteropServices;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace InventorySystem.Desktop
{
    public partial class MainForm : Form
    {
        private WebView2 webView;

        public MainForm()
        {
            InitializeComponent();
        }

        private async void MainForm_Load(object sender, EventArgs e)
        {
            webView = new WebView2
            {
                Dock = DockStyle.Fill
            };
            Controls.Add(webView);

            var env = await CoreWebView2Environment.CreateAsync();
            await webView.EnsureCoreWebView2Async(env);

            string wwwroot = Path.Combine(AppContext.BaseDirectory, "wwwroot");
            webView.CoreWebView2.SetVirtualHostNameToFolderMapping(
                "app", wwwroot, CoreWebView2HostResourceAccessKind.Allow);

            try
            {
                var logoPng = Path.Combine(wwwroot, "assets", "images", "logo-v1.png");
                if (File.Exists(logoPng))
                {
                    this.Icon = LoadIconFromPng(logoPng);
                }
            }
            catch { /* non-fatal */ }

            webView.CoreWebView2.DownloadStarting += CoreWebView2_DownloadStarting;
            webView.CoreWebView2.NewWindowRequested += CoreWebView2_NewWindowRequested;

            webView.CoreWebView2.Navigate("https://app/index.html");
        }

        private void CoreWebView2_DownloadStarting(object sender, CoreWebView2DownloadStartingEventArgs e)
        {
            string downloads = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "SSS Downloads");
            Directory.CreateDirectory(downloads);
            string name = Path.GetFileName(e.ResultFilePath);
            e.ResultFilePath = Path.Combine(downloads, name);
            e.Handled = false;
        }

        private async void CoreWebView2_NewWindowRequested(object sender, CoreWebView2NewWindowRequestedEventArgs e)
        {
            e.Handled = true;
            var child = new Form
            {
                Width = 1024,
                Height = 768,
                StartPosition = FormStartPosition.CenterParent,
                Text = "Preview"
            };
            var view = new WebView2 { Dock = DockStyle.Fill };
            child.Controls.Add(view);
            child.Show(this);
            await view.EnsureCoreWebView2Async();
            // Provide the created CoreWebView2 to the opener so window.open('') works with document.write
            e.NewWindow = view.CoreWebView2;
            if (!string.IsNullOrEmpty(e.Uri) && !string.Equals(e.Uri, "about:blank", StringComparison.OrdinalIgnoreCase))
            {
                view.CoreWebView2.Navigate(e.Uri);
            }
        }

        private static Icon LoadIconFromPng(string path)
        {
            using (var bmp = new Bitmap(path))
            {
                var hIcon = bmp.GetHicon();
                try
                {
                    using (var tmp = Icon.FromHandle(hIcon))
                    {
                        return (Icon)tmp.Clone();
                    }
                }
                finally
                {
                    DestroyIcon(hIcon);
                }
            }
        }

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern bool DestroyIcon(IntPtr handle);
    }
}
