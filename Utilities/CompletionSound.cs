// Utilities/CompletionSound.cs

using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace Dossier.Utilities;

// Plays the "batch complete" chime (audio/confirmed.mp3). Shared by every tab so each one
// signals completion the same way. Best-effort and never throws — a missing player or file
// just means no sound.
public static class CompletionSound
{
    [DllImport("winmm.dll", CharSet = CharSet.Auto)]
    private static extern long mciSendString(string strCommand, StringBuilder? strReturn, int iReturnLength, IntPtr hwndCallback);

    public static void Play()
    {
        try
        {
            string soundPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "audio", "confirmed.mp3");
            if (!File.Exists(soundPath))
            {
                // Running from source: audio/ sits at the project root, three levels up from bin/.
                string devPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", "..", "..", "audio", "confirmed.mp3");
                if (File.Exists(devPath)) soundPath = devPath;
            }
            if (!File.Exists(soundPath)) return;

            if (RuntimeInformation.IsOSPlatform(OSPlatform.OSX))
            {
                Process.Start(new ProcessStartInfo { FileName = "afplay", Arguments = $"\"{soundPath}\"", CreateNoWindow = true, UseShellExecute = false });
            }
            else if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows))
            {
                string fullPath = Path.GetFullPath(soundPath);
                mciSendString($"open \"{fullPath}\" type mpegvideo alias dossierChime", null, 0, IntPtr.Zero);
                mciSendString("play dossierChime from 0", null, 0, IntPtr.Zero);
            }
            else if (RuntimeInformation.IsOSPlatform(OSPlatform.Linux))
            {
                // Try PulseAudio then ALSA; whichever exists plays, the other is ignored.
                try { Process.Start(new ProcessStartInfo { FileName = "paplay", Arguments = $"\"{soundPath}\"", CreateNoWindow = true, UseShellExecute = false }); }
                catch { Process.Start(new ProcessStartInfo { FileName = "aplay", Arguments = $"\"{soundPath}\"", CreateNoWindow = true, UseShellExecute = false }); }
            }
        }
        catch (Exception ex) { Debug.WriteLine($"CompletionSound error: {ex.Message}"); }
    }
}
