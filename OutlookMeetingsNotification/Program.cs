using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.Media;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookMeetingsNotification
{
    internal static class Program
    {
        [STAThread]
        static void Main()
        {
            ApplicationConfiguration.Initialize();
            Application.Run(new TrayApp());
        }
    }

    public class TrayApp : Form
    {
        private NotifyIcon trayIcon;
        private System.Windows.Forms.Timer timer;
        private HashSet<string> alertedAppointments = new();

        public TrayApp()
        {
            AddToStartup();

            trayIcon = new NotifyIcon()
            {
                Icon = SystemIcons.Information,
                Visible = true,
                Text = "Outlook Calendar Notifier"
            };

            trayIcon.ContextMenuStrip = new ContextMenuStrip();
            trayIcon.ContextMenuStrip.Items.Add("Exit", null, OnExit);

            timer = new System.Windows.Forms.Timer();
            timer.Interval = 60000;
            timer.Tick += (s, e) => CheckCalendar();

            // Delay the first check to let Outlook COM initialize
            Task.Delay(15000).ContinueWith(_ =>
            {
                BeginInvoke(new Action(() =>
                {
                    CheckCalendar();
                    timer.Start();
                }));
            });
        }

        private void AddToStartup()
        {
            try
            {
                string exePath = Application.ExecutablePath;
                using (var key = Registry.CurrentUser.OpenSubKey(
                    "SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\Run", true))
                {
                    key?.SetValue("OutlookMeetingsNotification", $"\"{exePath}\"");
                }
            }
            catch { }
        }

        private void CheckCalendar()
        {
            try
            {
                Outlook.Application outlookApp = new Outlook.Application();
                Outlook.NameSpace outlookNS = outlookApp.GetNamespace("MAPI");
                outlookNS.Logon(Missing.Value, Missing.Value, false, false);

                Outlook.MAPIFolder calendarFolder = outlookNS.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderCalendar);
                Outlook.Items items = calendarFolder.Items;
                items.IncludeRecurrences = true;
                items.Sort("[Start]");

                DateTime now = DateTime.Now;
                DateTime windowStart = now.AddMinutes(-30); // Look back 30 mins to catch ongoing meetings
                DateTime windowEnd = now.AddMinutes(15);    // Look ahead 15 mins for upcoming meetings

                string filter = $"[Start] >= '{windowStart:MM/dd/yyyy HH:mm}' AND [Start] <= '{windowEnd:MM/dd/yyyy HH:mm}'";
                Outlook.Items relevantItems = items.Restrict(filter);

                foreach (object item in relevantItems)
                {
                    if (item is Outlook.AppointmentItem appt)
                    {
                        bool inCall = now >= appt.Start && now < appt.End;
                         TimeSpan timeToStart = appt.Start - now;

                        if (timeToStart.TotalMinutes <= 11 && timeToStart.TotalMinutes > 9)
                        {
                            string id = $"{appt.EntryID}-{appt.Start:yyyyMMddHHmm}-10";
                            if (!inCall && !alertedAppointments.Contains(id))
                                TriggerAlert(appt, "10-minute reminder", id);
                        }
                        else if (timeToStart.TotalMinutes <= 6 && timeToStart.TotalMinutes > 4)
                        {
                            string id = $"{appt.EntryID}-{appt.Start:yyyyMMddHHmm}-5";
                            if (!inCall && !alertedAppointments.Contains(id))
                                TriggerAlert(appt, "5-minute reminder", id);
                        }
                        else if (timeToStart.TotalMinutes <= 2 && timeToStart.TotalMinutes >= 0)
                        {
                            string id = $"{appt.EntryID}-{appt.Start:yyyyMMddHHmm}-0";
                            if (!alertedAppointments.Contains(id))
                                TriggerAlert(appt, "Starting now", id);
                        }
                    }
                }

                outlookNS.Logoff();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Calendar check failed: " + ex.Message);
            }
        }

        private void TriggerAlert(Outlook.AppointmentItem appt, string timing, string alertId)
        {
            alertedAppointments.Add(alertId);
            string message = $"📞 {timing}: {appt.Subject} at {appt.Start:t}";

            Thread ringThread = new Thread(() =>
            {
                using SoundPlayer player = new SoundPlayer("C:\\Windows\\Media\\Ring10.wav");
                player.Load();
                player.PlayLooping();

                DialogResult result = MessageBox.Show(
                    message,
                    "Outlook Meeting Reminder",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);

                player.Stop();
            });

            ringThread.SetApartmentState(ApartmentState.STA);
            ringThread.Start();
            ringThread.Join();
        }

        private void OnExit(object? sender, EventArgs e)
        {
            trayIcon.Visible = false;
            Application.Exit();
        }

        protected override void OnLoad(EventArgs e)
        {
            Visible = false;
            ShowInTaskbar = false;
            base.OnLoad(e);
        }
    }
}
