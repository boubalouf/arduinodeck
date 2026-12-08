param()
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::InputEncoding = [System.Text.Encoding]::UTF8

$source = @"
using System;
using System.Runtime.InteropServices;
using System.Threading;

namespace ArduinoDeck {
  [ComImport, Guid("BCDE0395-E52F-467C-8E3D-C4579291692E")]
  internal class MMDeviceEnumeratorComObject { }

  [Guid("A95664D2-9614-4F35-A746-DE8DB63617E6"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
  internal interface IMMDeviceEnumerator {
    int EnumAudioEndpoints(int dataFlow, int stateMask, out IntPtr devices);
    int GetDefaultAudioEndpoint(int dataFlow, int role, out IMMDevice device);
  }

  [Guid("D666063F-1587-4E43-81F1-B948E807363F"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
  internal interface IMMDevice {
    int Activate(ref Guid iid, int clsCtx, IntPtr activationParams, [MarshalAs(UnmanagedType.IUnknown)] out object iface);
    int OpenPropertyStore(int access, out IntPtr properties);
    int GetId([MarshalAs(UnmanagedType.LPWStr)] out string id);
    int GetState(out int state);
  }

  [Guid("5CDF2C82-841E-4546-9722-0CF74078229A"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
  internal interface IAudioEndpointVolume {
    int RegisterControlChangeNotify(IntPtr notify);
    int UnregisterControlChangeNotify(IntPtr notify);
    int GetChannelCount(out int count);
    int SetMasterVolumeLevel(float level, Guid context);
    int SetMasterVolumeLevelScalar(float level, Guid context);
    int GetMasterVolumeLevel(out float level);
    int GetMasterVolumeLevelScalar(out float level);
    int SetChannelVolumeLevel(uint channel, float level, Guid context);
    int SetChannelVolumeLevelScalar(uint channel, float level, Guid context);
    int GetChannelVolumeLevel(uint channel, out float level);
    int GetChannelVolumeLevelScalar(uint channel, out float level);
    int SetMute([MarshalAs(UnmanagedType.Bool)] bool mute, Guid context);
    int GetMute([MarshalAs(UnmanagedType.Bool)] out bool mute);
  }

  public static class Audio {
    private const int DataFlowRender = 0;
    private const int DataFlowCapture = 1;
    private const int RoleConsole = 0;
    private const int ClsCtxAll = 23;

    [DllImport("user32.dll")]
    private static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo);

    private const uint KeyUp = 0x0002;

    private static IAudioEndpointVolume Endpoint(int flow) {
      var enumerator = (IMMDeviceEnumerator)(object)new MMDeviceEnumeratorComObject();
      IMMDevice device;
      int hr = enumerator.GetDefaultAudioEndpoint(flow, RoleConsole, out device);
      if (hr != 0) Marshal.ThrowExceptionForHR(hr);
      Guid iid = typeof(IAudioEndpointVolume).GUID;
      object iface;
      hr = device.Activate(ref iid, ClsCtxAll, IntPtr.Zero, out iface);
      if (hr != 0) Marshal.ThrowExceptionForHR(hr);
      return (IAudioEndpointVolume)iface;
    }

    public static int GetVolume() {
      float level;
      int hr = Endpoint(DataFlowRender).GetMasterVolumeLevelScalar(out level);
      if (hr != 0) Marshal.ThrowExceptionForHR(hr);
      return (int)Math.Round(level * 100);
    }

    public static bool GetMute() {
      bool muted;
      int hr = Endpoint(DataFlowRender).GetMute(out muted);
      if (hr != 0) Marshal.ThrowExceptionForHR(hr);
      return muted;
    }

    public static object GetMicMute() {
      try {
        bool muted;
        int hr = Endpoint(DataFlowCapture).GetMute(out muted);
        if (hr != 0) return null;
        return muted;
      } catch {
        return null;
      }
    }

    public static int Adjust(int delta) {
      var vol = Endpoint(DataFlowRender);
      float current;
      int hr = vol.GetMasterVolumeLevelScalar(out current);
      if (hr != 0) Marshal.ThrowExceptionForHR(hr);
      float next = Math.Min(1f, Math.Max(0f, current + delta / 100f));
      hr = vol.SetMasterVolumeLevelScalar(next, Guid.Empty);
      if (hr != 0) Marshal.ThrowExceptionForHR(hr);
      return (int)Math.Round(next * 100);
    }

    public static bool ToggleMute() {
      var vol = Endpoint(DataFlowRender);
      bool muted;
      int hr = vol.GetMute(out muted);
      if (hr != 0) Marshal.ThrowExceptionForHR(hr);
      hr = vol.SetMute(!muted, Guid.Empty);
      if (hr != 0) Marshal.ThrowExceptionForHR(hr);
      return !muted;
    }

    public static bool ToggleMic() {
      var vol = Endpoint(DataFlowCapture);
      bool muted;
      int hr = vol.GetMute(out muted);
      if (hr != 0) Marshal.ThrowExceptionForHR(hr);
      hr = vol.SetMute(!muted, Guid.Empty);
      if (hr != 0) Marshal.ThrowExceptionForHR(hr);
      return !muted;
    }

    public static void SendKey(int[] modifiers, int vk) {
      if (modifiers != null) {
        foreach (int mod in modifiers) keybd_event((byte)mod, 0, 0, UIntPtr.Zero);
      }
      Thread.Sleep(25);
      keybd_event((byte)vk, 0, 0, UIntPtr.Zero);
      Thread.Sleep(35);
      keybd_event((byte)vk, 0, KeyUp, UIntPtr.Zero);
      if (modifiers != null) {
        for (int i = modifiers.Length - 1; i >= 0; i--) {
          keybd_event((byte)modifiers[i], 0, KeyUp, UIntPtr.Zero);
          Thread.Sleep(12);
        }
      }
    }

    public static void MediaKey(string command) {
      byte vk = (byte)0xB3;
      if (command == "next") vk = (byte)0xB0;
      else if (command == "previous") vk = (byte)0xB1;
      keybd_event(vk, 0, 0, UIntPtr.Zero);
      Thread.Sleep(30);
      keybd_event(vk, 0, KeyUp, UIntPtr.Zero);
    }
  }
}
"@

Add-Type -TypeDefinition $source -Language CSharp

function Write-Response($response) {
  $json = $response | ConvertTo-Json -Compress -Depth 4
  [Console]::Out.WriteLine($json)
  [Console]::Out.Flush()
}

while ($true) {
  $line = [Console]::In.ReadLine()
  if ($null -eq $line) { break }
  $line = $line.Trim()
  if ($line -eq '') { continue }

  $response = @{ ok = $true }
  try {
    $request = $line | ConvertFrom-Json
    switch ($request.cmd) {
      'ping' {
        $response.pong = $true
      }
      'state' {
        $response.volume = [ArduinoDeck.Audio]::GetVolume()
        $response.muted = [ArduinoDeck.Audio]::GetMute()
        $response.micMuted = [ArduinoDeck.Audio]::GetMicMute()
      }
      'up' {
        $step = 5
        if ($null -ne $request.step) { $step = [int]$request.step }
        $response.volume = [ArduinoDeck.Audio]::Adjust($step)
        $response.muted = [ArduinoDeck.Audio]::GetMute()
      }
      'down' {
        $step = 5
        if ($null -ne $request.step) { $step = [int]$request.step }
        $response.volume = [ArduinoDeck.Audio]::Adjust(-$step)
        $response.muted = [ArduinoDeck.Audio]::GetMute()
      }
      'togglemute' {
        $response.muted = [ArduinoDeck.Audio]::ToggleMute()
        $response.volume = [ArduinoDeck.Audio]::GetVolume()
      }
      'togglemic' {
        $response.micMuted = [ArduinoDeck.Audio]::ToggleMic()
      }
      'micstate' {
        $response.micMuted = [ArduinoDeck.Audio]::GetMicMute()
      }
      'key' {
        $mods = @()
        if ($null -ne $request.mods) { $mods = @($request.mods | ForEach-Object { [int]$_ }) }
        [ArduinoDeck.Audio]::SendKey([int[]]$mods, [int]$request.vk)
      }
      'media' {
        [ArduinoDeck.Audio]::MediaKey([string]$request.value)
      }
      default {
        throw "Commande inconnue : $($request.cmd)"
      }
    }
  } catch {
    $response.ok = $false
    $response.error = $_.Exception.Message
  }
  Write-Response $response
}
