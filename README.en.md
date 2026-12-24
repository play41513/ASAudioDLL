# ASAudioDLL
[繁體中文](README.md) | [English](README.en.md)

## Overview
`ASAudioDLL` is a C++ Windows Dynamic Link Library (DLL) designed for automated audio hardware testing on factory production lines and Windows audio device routing, accompanied by a C# WinForms test application (`WinFormsApp1`).

The library combines **PortAudio** (dual-channel sine wave generation), **Windows Multimedia API (`waveIn` / `waveOut` / `mixer`)**, **Windows Core Audio API (`IMMDeviceEnumerator` / `IAudioEndpointVolume`)**, **DirectShow**, and **FFTW3** to perform loopback-style playback and capture analysis. It measures left/right channel fundamental frequency, fundamental level (dBFS), channel level imbalance, THD+N, and SNR. It also provides stereo WAV playback, DirectShow software audio loopback, switching the Windows default playback device, and toggling the microphone "Listen to this device" setting.

When a quality test (`AudioTest` or `SNR`) fails and a valid `ownerHwnd` is passed to `MacroTest`, the DLL displays a native diagnostic dialog (`FailureDialog`) containing operator troubleshooting guidance, measured vs. threshold metrics, time-domain waveforms, FFT spectra, and a Retry button.

---

## Project Structure
```text
ASAudioDLL/
├── ASAudioDLL/                      # Visual Studio solution directory
│   ├── ASAudioDLL.sln               # VS 2022 solution (C++ DLL + C# WinForms)
│   ├── audio.ini                    # Main automated test configuration file
│   ├── switchAudio.ini              # Sample configuration for switching default audio device
│   ├── errorcode.txt                # Error code reference notes
│   ├── ASAudioDLL/                  # C++ DLL project (Platform Toolset v143)
│   │   ├── ASAudioDLL.vcxproj       # C++ project file
│   │   ├── ASAudioDLL.h / .cpp      # Exported C APIs and MacroTest entry point
│   │   ├── AudioManager.h / .cpp    # Test orchestration and pass/fail evaluation
│   │   ├── ASAudio.h / .cpp         # Core audio engine (PortAudio / Wave / CoreAudio / DirectShow / FFTW3)
│   │   ├── ConfigManager.h / .cpp   # INI configuration parser
│   │   ├── ConstantString.h         # Sample rate (44100), BUFFER_SIZE (2205), constants
│   │   ├── FailureDialog.h / .cpp   # Native failure diagnostics dialog (waveform, spectrum, Retry)
│   │   ├── FailureDialog.rc / Resource.rc / resource.h
│   │   ├── dllmain.cpp / framework.h / pch.h / pch.cpp
│   │   ├── fftw3.h / fftw/          # FFTW3 header and x64/x86 binaries
│   │   └── libfftw3*-3.* / portaudio_x*.dll/.lib
│   └── WinFormsApp1/                # C# WinForms test client (.NET 9.0)
│       ├── WinFormsApp1.csproj
│       ├── Form1.cs                 # P/Invoke sample calling MacroTest
│       └── Program.cs
├── PortAudio/                       # PortAudio v19.7.0 source and MSVC build folder
├── doc/                             # Manuals, reference docs, and third-party libraries
└── *.wav / errorcode.txt            # Root test WAV files and notes
```

---

## Prerequisites
- **IDE / Compiler**: Visual Studio 2022 (Platform Toolset `v143`, Windows 10 SDK, Unicode character set)
- **Test App Runtime**: .NET 9.0 SDK / .NET 9.0 Desktop Runtime (`net9.0-windows`, WinForms)
- **Runtime Dependencies**:
  - **FFTW3**: `libfftw3-3.dll`, `libfftw3f-3.dll`, `libfftw3l-3.dll` (matching the target `x64` or `Win32` architecture)
  - **PortAudio**: `portaudio_x64.dll` (x64) or `portaudio_x86.dll` (Win32)
  - **NirSoft `SoundVolumeView.exe`**: Required in the working directory or system `PATH` when `[SwitchDefaultAudio]` or `[SetListenToThisDevice]` is enabled (invoked via `_wsystem`)
- **Hardware / OS**: Windows 10 / 11 with stereo playback and recording devices (e.g., USB audio adapter and loopback test cable) supporting 44,100 Hz, 16-bit PCM stereo.

---

## Configuration Files (`audio.ini` / `switchAudio.ini`)
`MacroTest` loads the INI file at the given `filePath` via `ConfigManager::ReadConfig`:

### `[Device]`
| Key | Code Default | Description |
| :--- | :--- | :--- |
| `outDeviceName` | `""` | Substring keyword to match the playback device friendly name (e.g., `USB`) |
| `outDeviceVolume` | `0` | Playback volume (`0`–`100`); ~`40` is recommended to prevent clipping |
| `inDeviceName` | `""` | Substring keyword to match the recording device friendly name (e.g., `USB`) |
| `inDeviceVolume` | `0` | Recording volume (`0`–`100`); ~`40` is recommended to avoid ADC overload |

### `[AudioTest]`
| Key | Code Default | Description |
| :--- | :--- | :--- |
| `AudioTestEnable` | `0` | Enable THD+N / frequency / level test (`1`: enable, `0`: disable) |
| `frequencyL` | `0` | Left channel sine wave frequency (Hz), e.g., `2000` |
| `frequencyR` | `0` | Right channel sine wave frequency (Hz), e.g., `1000` (distinct values catch swapped L/R channels) |
| `waveOutDelay` | `0` | Delay in milliseconds after playback starts before recording begins (e.g., `500`) |
| `thd_n` | `0` | Maximum allowed THD+N (dB); measured value must be `<= thd_n` (e.g., `-60`) |
| `FundamentalLevel_dBFS` | `0` | Minimum allowed fundamental level (dBFS); measured value must be `>= FundamentalLevel_dBFS` (e.g., `-10`) |
| `MaxLevelDifference_dB` | `2` | Maximum allowed L/R fundamental level difference (dB) |
| `FundamentalBandwidthHz` | `100` | Integration bandwidth (Hz) around the fundamental peak (`200` recommended in `audio.ini` for Blackman-Harris windowing) |
| `SNRTestEnable` | `0` | Enable silent noise-floor SNR test (`1`: enable, `0`: disable; requires `AudioTestEnable=1`) |
| `SNRThreshold` | `80` | Minimum allowed SNR (dB); measured value must be `>= SNRThreshold` (`75` in `audio.ini`) |

### `[PlayWAVFile]`
| Key | Code Default | Description |
| :--- | :--- | :--- |
| `PlayWAVFileEnable` | `0` | Enable WAV file playback (`1`: enable, `0`: disable) |
| `CloseWAVFileEnable` | `0` | Stop WAV playback and close the `waveOut` handle (`1`: enable, `0`: disable) |
| `AutoCloseWAVFile` | `0` | Wait for playback completion and automatically close the device (`1`: synchronous wait, `0`: async) |
| `WAVFilePath` | `""` | Path to the WAV file (must be 2-channel stereo `nChannels == 2`) |

### `[AudioLoopBack]`
| Key | Code Default | Description |
| :--- | :--- | :--- |
| `AudioLoopBackEnable` | `0` | Enable DirectShow software audio loopback control (`1`: enable, `0`: disable) |
| `AudioLoopBackStart` | `0` | `1`: open Windows Sound Recording control panel and start capture-to-render graph; `0`: stop loopback |

### `[SwitchDefaultAudio]`
| Key | Code Default | Description |
| :--- | :--- | :--- |
| `SwitchDefaultAudioEnable` | `0` | Enable switching the Windows default playback device (`1`: enable, `0`: disable) |
| `AudioName` / `AudioName1` ... | — | Target device name keywords (read sequentially as `AudioName`, `AudioName1`, `AudioName2`, ... until empty) |
| `AudioIndex` | `0` | Zero-based index selecting which matching device to activate |

### `[SetListenToThisDevice]`
| Key | Code Default | Description |
| :--- | :--- | :--- |
| `SetListenToThisDeviceEnable` | `0` | Enable toggling "Listen to this device" on a capture endpoint (`1`: enable, `0`: disable) |
| `AudioName` | `""` | Target capture device keyword (note: `ConfigManager.cpp` reads key `AudioName`, whereas sample `audio.ini` uses `ListenDeviceName`) |
| `SetListen` | `-1` | `1`: enable listening, `0`: disable listening, `-1`: default |

---

## Exported APIs & Usage Example

### C++ Exported Functions (`ASAudioDLL.h`)
All functions are exported with `extern "C"` and `__cdecl` calling convention:

```cpp
// Main entry point: reads INI config, runs enabled tests, returns formatted result BSTR
extern "C" ASAUDIODLL_API BSTR MacroTest(HWND ownerHwnd, const char* filePath);

// Configure device keywords, volumes, test frequencies, and playback delay (ms)
extern "C" ASAUDIODLL_API void fft_set_test_parm(
    const char* szOutDevName, int WaveOutVolumeValue,
    const char* szInDevName, int WaveInVolumeValue,
    int frequencyL, int frequencyR,
    int WaveOutdelay);

// Returns FFT buffer size (BUFFER_SIZE = 2205; 20 Hz per bin at 44,100 Hz)
extern "C" ASAUDIODLL_API int fft_get_buffer_size();

// Immediately apply speaker and microphone system volumes
extern "C" ASAUDIODLL_API void fft_set_audio_volume(
    const char* szOutDevName, int WaveOutVolumeValue,
    const char* szInDevName, int WaveInVolumeValue);

// Toggle Windows SPI_SETSOUNDSENTRY setting
extern "C" ASAUDIODLL_API void fft_set_system_sound_mute(bool Mute);

// Retrieve L/R results [2] from the latest THD+N run
extern "C" ASAUDIODLL_API void fft_get_thd_n_db(double* thd_n, double* FundamentalLevel_dBFS, double* freq);

// Retrieve L/R total energy level in dBFS [2] from the latest mute run
extern "C" ASAUDIODLL_API void fft_get_mute_db(double* FundamentalLevel_dBFS);

// Retrieve L/R SNR values [2] in dB (capped at 144.0 dB)
extern "C" ASAUDIODLL_API void fft_get_snr(double* snr);

// Execute THD+N capture & FFT analysis; outputs time-domain and spectrum arrays of length BUFFER_SIZE
extern "C" ASAUDIODLL_API int fft_thd_n_exe(
    short* leftAudioData, short* rightAudioData,
    double* leftSpectrumData, double* rightSpectrumData);

// Execute mute noise-floor capture & FFT analysis
extern "C" ASAUDIODLL_API int fft_mute_exe(
    bool MuteWaveOut, bool MuteWaveIn,
    short* leftAudioData, short* rightAudioData,
    double* leftSpectrumData, double* rightSpectrumData);
```

### C# WinForms Example (`WinFormsApp1/Form1.cs`)
```csharp
using System.Runtime.InteropServices;

[DllImport("ASAudioDLL.dll", EntryPoint = "MacroTest", CallingConvention = CallingConvention.Cdecl)]
[return: MarshalAs(UnmanagedType.BStr)]
public static extern string MacroTest(IntPtr ownerHwnd, string filePath);

private void button1_Click(object sender, EventArgs e)
{
    // Pass this.Handle to show the failure diagnostics dialog on quality test errors, or IntPtr.Zero for headless runs
    textBox1.Text = MacroTest(this.Handle, @"C:\path\to\audio.ini");
}
```

---

## Execution Workflow & Return Codes

### `MacroTest` Workflow
1. Initializes COM (`COINIT_MULTITHREADED`) and resets internal audio/analysis buffers.
2. Calls `ConfigManager::ReadConfig`; returns `LOG:ERROR_CONFIG_NOT_FOUND#` if the file cannot be opened.
3. Calls `AudioManager::ExecuteTestsFromConfig` to run enabled stages in order:
   - **Device Check**: Polls up to 5 seconds for `outDeviceName` and `inDeviceName` and sets volumes.
   - **AudioTest**: Generates L/R sine waves via PortAudio, waits `waveOutDelay + 100` ms, captures 2,205 stereo 16-bit PCM samples at 44,100 Hz via `waveIn` (discarding the first buffer), applies a 4-term Blackman-Harris window + FFTW3 with a 20 Hz high-pass cutoff, and evaluates `thd_n`, `FundamentalLevel_dBFS`, `MaxLevelDifference_dB`, and `frequencyL`/`frequencyR`.
   - **SNR Test**: Mutes playback (`MuteWaveOut=true`), records noise floor, computes SNR in dB, and compares against `SNRThreshold`.
   - **WAV Playback / AudioLoopBack / SwitchDefaultAudio / SetListenToThisDevice**: Executes enabled utility actions.
4. On quality test failure (`AudioTestEnable` or `SNRTestEnable`) with `ownerHwnd != NULL`, displays `FailureDialog`; if the operator clicks Retry, the test loop reruns.
5. Formats the `BSTR` result string, appending `#DATA:{...}#` JSON containing only actually measured valid metrics (`!= 0.0` and `!= -999.0`); when no valid metrics are present (such as non-quality tests), returns the status ending with `#` without `DATA`.

### Return String Format & Error Codes
- **Pass with metrics (only actually measured valid fields are included)**:
  ```text
  LOG:PASS#DATA:{"Freq_L":"2000","Freq_R":"1000","Level_L":"-5.12","Level_R":"-5.20","THD+N_L":"-72.4","THD+N_R":"-71.8","SNR_L":"86.5","SNR_R":"85.9"}#
  ```
- **Non-quality tests / pass without quality metrics (no `DATA`)**: `LOG:PASS#`

| Return Prefix | Meaning |
| :--- | :--- |
| `LOG:ERROR_CONFIG_NOT_FOUND#` | Configuration file missing or no target device names provided |
| `LOG:ERROR_AUDIO_OTHER#` | COM initialization failed, or `SNRTestEnable=1` without `AudioTestEnable=1` |
| `LOG:ERROR_AUDIO_WAVEOUT_DEVICE_NOT_FOUND#` | Specified playback device was not found |
| `LOG:ERROR_AUDIO_WAVEIN_DEVICE_NOT_FOUND#` | Specified recording device was not found |
| `LOG:ERROR_AUDIO_THD_N#` | THD+N exceeded `thd_n` threshold (`measured > thd_n`) |
| `LOG:ERROR_AUDIO_FUNDAMENTAL_LEVEL#` | Fundamental level fell below `FundamentalLevel_dBFS` |
| `LOG:ERROR_AUDIO_LEVEL_IMBALANCE#` | L/R channel level difference exceeded `MaxLevelDifference_dB` |
| `LOG:ERROR_AUDIO_FREQUENCY#` | Measured dominant frequency did not match `frequencyL` / `frequencyR` |
| `LOG:ERROR_AUDIO_SNR#` | Measured SNR fell below `SNRThreshold` |
| `LOG:ERROR_AUDIO_WAVE_FILE_OPEN#` | Failed to open WAV file or file is not 2-channel stereo |
| `LOG:ERROR_AUDIO_WAVEOUT_PLAYBACK_TIMEOUT_OR_DISCONNECTED#` | WAV playback timed out or output device disconnected |
| `LOG:ERROR_AUDIO_LOOPBACK_SETTING#` | Failed to construct or connect DirectShow loopback filter graph |
| `LOG:ERROR_AUDIO_FIND_DEVICE#` | Failed to enumerate or match Core Audio endpoint device |
| `LOG:ERROR_AUDIO_CHANGE_DEFAULT_DEVICE#` | `SoundVolumeView.exe /SetDefault` returned non-zero exit code |
| `LOG:ERROR_AUDIO_SET_LISTEN_FAILED#` | `SoundVolumeView.exe /SetListenToThisDevice` returned non-zero exit code |

> Note: Low-level functions `fft_thd_n_exe` and `fft_mute_exe` return Windows `MMRESULT` codes (`0` = `MMSYSERR_NOERROR`, `MMSYSERR_INVALHANDLE` on recording timeout/device error, or `MMSYSERR_NODRIVER` when no input device is found).

---

## Build & Test Instructions
1. **Verify Project Paths**:
   - `ASAudioDLL\ASAudioDLL\ASAudioDLL.vcxproj` currently uses absolute paths for `PortAudio` and `libfftw3*-3.lib`. Update `AdditionalIncludeDirectories` and `AdditionalDependencies` if building from a different directory, and verify `Release` configurations link the matching `portaudio_x64.lib` / `portaudio_x86.lib`.
2. **Build the Solution**:
   - Open `ASAudioDLL\ASAudioDLL.sln` in Visual Studio 2022 and build `Debug | x64` (or `Release | x64`).
3. **Prepare Runtime Dependencies**:
   - Ensure the DLL path in `WinFormsApp1\Form1.cs` (`[DllImport(...)]`) matches your built `ASAudioDLL.dll`, or copy `ASAudioDLL.dll` next to the application executable.
   - Place architecture-matching `libfftw3-3.dll`, `libfftw3f-3.dll`, `libfftw3l-3.dll`, `portaudio_x64.dll` (or `portaudio_x86.dll`), and `SoundVolumeView.exe` in the runtime directory or `PATH`.
4. **Run the Test App**:
   - Update `audio.ini` (device keywords, `WAVFilePath`, thresholds), launch `WinFormsApp1`, and click the test button to invoke `MacroTest` and inspect the output in `textBox1`.
