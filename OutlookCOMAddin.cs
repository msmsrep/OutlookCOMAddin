using System;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using Extensibility;
using Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;
using System.Reflection;
using System.IO;

namespace OutlookCOMAddin
{
    [ComVisible(true)]
    [Guid("ee797fc8-1c9b-4e3c-8e10-04f40681cac4")]  // ←GUIDを入れる
    [ProgId("OutlookCOMAddin.Connect")]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private Outlook.Application outlookApp;
        private Outlook.Explorer olExplorer;
        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            outlookApp = (Outlook.Application)application;
            outlookApp.ItemSend += new Outlook.ApplicationEvents_11_ItemSendEventHandler(OnItemSend);
        }

        public void OnDisconnection(ext_DisconnectMode disconnectMode, ref Array custom)
        {
            if (outlookApp != null)
            {
                outlookApp.ItemSend -= new Outlook.ApplicationEvents_11_ItemSendEventHandler(OnItemSend);
                outlookApp = null;
            }
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        private void OnItemSend(object item, ref bool cancel)
        {
            if (item is Outlook.MailItem mail)
            {
                MessageBox.Show(
                    "メールを送ります。",
                    "送信確認",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
        }

        public string GetCustomUI(string RibbonID)
        {
            switch (RibbonID)
            {
                case "Microsoft.Outlook.Explorer":
                    return LoadRibbonXML("OutlookCOMAddin.Ribbon.ExplorerRibbon.xml");
                case "Microsoft.Outlook.Mail.Compose":
                    return LoadRibbonXML("OutlookCOMAddin.Ribbon.ComposeRibbon.xml");
                case "Microsoft.Outlook.Mail.Read":
                    return LoadRibbonXML("OutlookCOMAddin.Ribbon.ReadRibbon.xml");
                default:
                    return string.Empty;
            }
        }
        private string LoadRibbonXML(string resourceName)
        {
            var assembly = Assembly.GetExecutingAssembly();
            using (Stream stream = assembly.GetManifestResourceStream(resourceName))
            using (StreamReader reader = new StreamReader(stream))
            {
                return reader.ReadToEnd();
            }
        }

        public void btnExplorer_onAction(IRibbonControl control)
        {
            olExplorer = outlookApp.ActiveExplorer();
            if (olExplorer.Selection.Count > 0)
            {
                // Outlook.Selectionは1始まり
                object item = olExplorer.Selection[1];
                if (item is Outlook.MailItem mailItem)
                {
                    MessageBox.Show(mailItem.Subject);
                }
            }
        }
        public void btnCompose_onAction(IRibbonControl control)
        {
            Outlook.Inspector inspector = outlookApp.ActiveInspector();
            if (inspector?.CurrentItem is Outlook.MailItem mail)
            {
                MessageBox.Show($"件名：{mail.Subject}");
            }
        }

        public void btnRead_onAction(IRibbonControl control)
        {
            Outlook.Inspector inspector = outlookApp.ActiveInspector();
            if (inspector?.CurrentItem is Outlook.MailItem mail)
            {
                MessageBox.Show($"閲覧中の件名：{mail.Subject}");
            }
        }

    }
}