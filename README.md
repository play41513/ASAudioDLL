# ASAudioDLL
[繁體中文](README.md) | [English](README.en.md)

## 專案簡介
`ASAudioDLL` 是一套專為 Windows 產線音訊硬體自動化測試與音訊控制設計的 C++ 動態連結函式庫（DLL），並隨附 C# WinForms 測試應用程式（`WinFormsApp1`）。

本專案結合 **PortAudio**（即時雙聲道正弦波產生）、**Windows Multimedia API (`waveIn` / `waveOut` / `mixer`)**、**Windows Core Audio API (`IMMDeviceEnumerator` / `IAudioEndpointVolume`)**、**DirectShow** 與 **FFTW3**，透過「播放測試音並同步錄音」的迴路分析機制，計算左右聲道的頻率、基頻電平（dBFS）、左右聲道電平差、總諧波失真加雜訊（THD+N）與訊噪比（SNR）。此外亦支援雙聲道 WAV 播放、軟體音訊迴路（Loopback）、切換系統預設播放裝置，以及控制麥克風「聆聽此裝置」設定。

當品質測試（THD+N 或 SNR）失敗且呼叫端傳入有效的視窗控制代碼（`ownerHwnd`）時，DLL 會自動彈出原生診斷視窗（`FailureDialog`），顯示白話文排障建議、實測數據與左右聲道時域波形 / 頻譜圖，並提供重試（Retry）功能。

---

## 專案結構
```text
ASAudioDLL/
├── ASAudioDLL/                      # Visual Studio 解決方案根目錄
│   ├── ASAudioDLL.sln               # VS 2022 解決方案 (C++ DLL + C# WinForms)
│   ├── audio.ini                    # 主要自動化測試設定檔
│   ├── switchAudio.ini              # 切換預設音訊裝置範例設定檔
│   ├── errorcode.txt                # 錯誤代碼參考紀錄
│   ├── ASAudioDLL/                  # C++ DLL 專案 (Platform Toolset v143)
│   │   ├── ASAudioDLL.vcxproj       # C++ 專案檔
│   │   ├── ASAudioDLL.h / .cpp      # 匯出 API 與 MacroTest 主流程進入點
│   │   ├── AudioManager.h / .cpp    # 測試流程排程與允收門檻判定
│   │   ├── ASAudio.h / .cpp         # 核心音訊引擎 (PortAudio / Wave / CoreAudio / DirectShow / FFTW3)
│   │   ├── ConfigManager.h / .cpp   # INI 設定檔讀取器
│   │   ├── ConstantString.h         # 取樣率 (44100)、緩衝區大小 (2205) 與常數定義
│   │   ├── FailureDialog.h / .cpp   # 失敗診斷圖表視窗 (波形、頻譜、Retry)
│   │   ├── FailureDialog.rc / Resource.rc / resource.h
│   │   ├── dllmain.cpp / framework.h / pch.h / pch.cpp
│   │   ├── fftw3.h / fftw/          # FFTW3 標頭檔與 x64/x86 函式庫
│   │   └── libfftw3*-3.* / portaudio_x*.dll/.lib
│   └── WinFormsApp1/                # C# WinForms 測試端 (.NET 9.0)
│       ├── WinFormsApp1.csproj
│       ├── Form1.cs                 # P/Invoke 呼叫 MacroTest 範例
│       └── Program.cs
├── PortAudio/                       # PortAudio v19.7.0 原始碼與 MSVC 建置目錄
├── doc/                             # 設計手冊、參考文件與第三方函式庫說明
└── *.wav / errorcode.txt            # 根目錄測試用 WAV 音檔與筆記
```

---

## 開發與執行環境需求
- **開發工具**：Visual Studio 2022（Platform Toolset `v143`，Windows 10 SDK，Unicode 字元集）
- **測試程式環境**：.NET 9.0 SDK / .NET 9.0 Desktop Runtime（`net9.0-windows`，WinForms）
- **執行期相依函式庫**：
  - **FFTW3**：`libfftw3-3.dll`、`libfftw3f-3.dll`、`libfftw3l-3.dll`（需與目標平台 `x64` 或 `Win32` 相符）
  - **PortAudio**：`portaudio_x64.dll`（x64）或 `portaudio_x86.dll`（Win32）
  - **NirSoft `SoundVolumeView.exe`**：當啟用 `[SwitchDefaultAudio]` 或 `[SetListenToThisDevice]` 時，程式會透過 `_wsystem` 呼叫 `SoundVolumeView.exe`，需將其置於執行目錄或系統 `PATH` 中
- **硬體與作業系統**：Windows 10 / 11；需連接支援 44,100 Hz、16-bit PCM 雙聲道的播放與錄音裝置（例如 USB 音效卡與治具迴路線材）。

---

## 設定檔說明（`audio.ini` / `switchAudio.ini`）
`MacroTest` 會透過 `ConfigManager::ReadConfig` 讀取指定路徑的 INI 設定檔：

### `[Device]` 裝置設定
| 參數名稱 | 預設值 | 說明 |
| :--- | :--- | :--- |
| `outDeviceName` | 空字串 | 播放裝置名稱關鍵字（部分比對），例如 `USB` |
| `outDeviceVolume` | `0` | 播放音量（`0`–`100`）；建議設為 `40` 左右避免削峰失真 |
| `inDeviceName` | 空字串 | 錄音裝置名稱關鍵字（部分比對），例如 `USB` |
| `inDeviceVolume` | `0` | 錄音音量（`0`–`100`）；建議設為 `40` 左右避免 ADC 過載 |

### `[AudioTest]` 音訊品質測試
| 參數名稱 | 程式預設值 | 說明 |
| :--- | :--- | :--- |
| `AudioTestEnable` | `0` | 是否啟用 THD+N / 頻率 / 電平測試（`1`：啟用，`0`：停用） |
| `frequencyL` | `0` | 左聲道測試正弦波頻率（Hz），例如 `2000` |
| `frequencyR` | `0` | 右聲道測試正弦波頻率（Hz），例如 `1000`（設不同頻率可防呆左右聲道接反） |
| `waveOutDelay` | `0` | 開始播放後延遲錄音的毫秒數（ms），建議 `500` |
| `thd_n` | `0` | THD+N 允收上限（dB），實測值必須 `<= thd_n`（例如 `-60`） |
| `FundamentalLevel_dBFS` | `0` | 基頻最低電平門檻（dBFS），實測值必須 `>= FundamentalLevel_dBFS`（例如 `-10`） |
| `MaxLevelDifference_dB` | `2` | 左右聲道基頻電平最大允許差異（dB），超過即判定失衡 |
| `FundamentalBandwidthHz` | `100` | 計算基頻能量的頻寬（Hz）；配合 Blackman-Harris 視窗，`audio.ini` 建議設為 `200` |
| `SNRTestEnable` | `0` | 是否啟用 SNR 靜音底噪測試（`1`：啟用，`0`：停用；需同時啟用 `AudioTestEnable=1`） |
| `SNRThreshold` | `80` | SNR 允收下限（dB），實測值必須 `>= SNRThreshold`（`audio.ini` 範例為 `75`） |

### `[PlayWAVFile]` WAV 檔案播放
| 參數名稱 | 預設值 | 說明 |
| :--- | :--- | :--- |
| `PlayWAVFileEnable` | `0` | 是否啟用播放 WAV 檔案（`1`：啟用，`0`：停用） |
| `CloseWAVFileEnable` | `0` | 是否執行停止播放並關閉 `waveOut` 控制代碼（`1`：啟用，`0`：停用） |
| `AutoCloseWAVFile` | `0` | 播放完畢後是否自動等待結束並關閉裝置（`1`：同步等待關閉，`0`：非同步播放） |
| `WAVFilePath` | 空字串 | WAV 檔案路徑（目前僅支援雙聲道 `nChannels == 2` WAV 檔） |

### `[AudioLoopBack]` DirectShow 軟體音訊迴路
| 參數名稱 | 預設值 | 說明 |
| :--- | :--- | :--- |
| `AudioLoopBackEnable` | `0` | 是否啟用 DirectShow Loopback 控制（`1`：啟用，`0`：停用） |
| `AudioLoopBackStart` | `0` | `1`：開啟音效控制台並啟動擷取至渲染迴路；`0`：停止迴路 |

### `[SwitchDefaultAudio]` 切換系統預設播放裝置
| 參數名稱 | 預設值 | 說明 |
| :--- | :--- | :--- |
| `SwitchDefaultAudioEnable` | `0` | 是否切換系統預設播放裝置（`1`：啟用，`0`：停用） |
| `AudioName` / `AudioName1` ... | — | 目標裝置名稱關鍵字（依序讀取 `AudioName`、`AudioName1`、`AudioName2`... 直至空值） |
| `AudioIndex` | `0` | 若有多個符合的裝置，選取第幾個（從 `0` 開始） |

### `[SetListenToThisDevice]` 麥克風「聆聽此裝置」設定
| 參數名稱 | 預設值 | 說明 |
| :--- | :--- | :--- |
| `SetListenToThisDeviceEnable` | `0` | 是否設定錄音裝置的「聆聽此裝置」（`1`：啟用，`0`：停用） |
| `AudioName` | 空字串 | 目標錄音裝置名稱關鍵字（註：`ConfigManager.cpp` 讀取鍵名為 `AudioName`，非範例 `audio.ini` 中的 `ListenDeviceName`） |
| `SetListen` | `-1` | `1`：開啟聆聽，`0`：取消聆聽，`-1`：預設值 |

---

## 匯出函式與使用範例

### C++ 匯出函式（`ASAudioDLL.h`）
所有匯出函式皆採 `extern "C"` 與 `__cdecl` 呼叫慣例（由 `WinFormsApp1` 驗證）：

```cpp
// 主要測試進入點：讀取 INI 並依序執行各項啟用的測試，回傳結果字串 (BSTR)
extern "C" ASAUDIODLL_API BSTR MacroTest(HWND ownerHwnd, const char* filePath);

// 設定測試參數 (裝置名稱關鍵字、音量、左右聲道頻率、播放延遲 ms)
extern "C" ASAUDIODLL_API void fft_set_test_parm(
    const char* szOutDevName, int WaveOutVolumeValue,
    const char* szInDevName, int WaveInVolumeValue,
    int frequencyL, int frequencyR,
    int WaveOutdelay);

// 取得 FFT 緩衝區大小 (固定回傳 BUFFER_SIZE = 2205，於 44100 Hz 下每 bin = 20 Hz)
extern "C" ASAUDIODLL_API int fft_get_buffer_size();

// 立即套用指定播放與錄音裝置的系統音量
extern "C" ASAUDIODLL_API void fft_set_audio_volume(
    const char* szOutDevName, int WaveOutVolumeValue,
    const char* szInDevName, int WaveInVolumeValue);

// 設定系統音效 Sentry 參數開關
extern "C" ASAUDIODLL_API void fft_set_system_sound_mute(bool Mute);

// 取得最近一次 THD+N 測試的左右聲道結果陣列 [L, R]
extern "C" ASAUDIODLL_API void fft_get_thd_n_db(double* thd_n, double* FundamentalLevel_dBFS, double* freq);

// 取得最近一次靜音測試的左右聲道總能量電平 (dBFS) [L, R]
extern "C" ASAUDIODLL_API void fft_get_mute_db(double* FundamentalLevel_dBFS);

// 取得最近一次 SNR 測試的左右聲道結果 [L, R] (上限 144.0 dB)
extern "C" ASAUDIODLL_API void fft_get_snr(double* snr);

// 執行單次 THD+N 測試並輸出左右聲道時域波形與頻譜陣列 (長度皆為 BUFFER_SIZE)
extern "C" ASAUDIODLL_API int fft_thd_n_exe(
    short* leftAudioData, short* rightAudioData,
    double* leftSpectrumData, double* rightSpectrumData);

// 執行靜音底噪擷取與頻譜分析 (MuteWaveOut / MuteWaveIn 控制是否靜音播放或錄音)
extern "C" ASAUDIODLL_API int fft_mute_exe(
    bool MuteWaveOut, bool MuteWaveIn,
    short* leftAudioData, short* rightAudioData,
    double* leftSpectrumData, double* rightSpectrumData);
```

### C# WinForms 呼叫範例（摘自 `WinFormsApp1/Form1.cs`）
```csharp
using System.Runtime.InteropServices;

[DllImport("ASAudioDLL.dll", EntryPoint = "MacroTest", CallingConvention = CallingConvention.Cdecl)]
[return: MarshalAs(UnmanagedType.BStr)]
public static extern string MacroTest(IntPtr ownerHwnd, string filePath);

private void button1_Click(object sender, EventArgs e)
{
    // 傳入視窗控制代碼 (失敗時可彈出診斷圖表視窗) 與 INI 設定檔路徑
    textBox1.Text = MacroTest(this.Handle, @"C:\path\to\audio.ini");
}
```
> 若不希望失敗時跳出診斷對話框（例如純背景自動化腳本），可將 `ownerHwnd` 傳入 `IntPtr.Zero`。

---

## 執行流程與回傳值 / 錯誤代碼

### `MacroTest` 執行流程
1. 初始化 COM（`COINIT_MULTITHREADED`），重置音訊與分析狀態。
2. 呼叫 `ConfigManager::ReadConfig` 讀取 INI 檔；若找不到檔案則回傳 `LOG:ERROR_CONFIG_NOT_FOUND#`。
3. 透過 `AudioManager::ExecuteTestsFromConfig` 依序執行已啟用的項目：
   - **Device Check**：確認 `outDeviceName` 與 `inDeviceName` 存在（最長等待 5 秒）並套用音量。
   - **AudioTest**：使用 PortAudio 輸出雙聲道正弦波，延遲 `waveOutDelay` + 100 ms 後由 `waveIn` 錄製 2,205 樣本（44,100 Hz 雙聲道 16-bit PCM，捨棄首個緩衝區），套用 4-term Blackman-Harris 視窗與 FFTW3 分析並排除 20 Hz 以下低頻雜訊，最後比對 `thd_n`、`FundamentalLevel_dBFS`、`MaxLevelDifference_dB` 與 `frequencyL`/`frequencyR`。
   - **SNR Test**：在播放靜音（`MuteWaveOut=true`）下錄製底噪能量，計算基頻能量與底噪總能量比值（dB），並與 `SNRThreshold` 比對。
   - **WAV Playback / AudioLoopBack / SwitchDefaultAudio / SetListenToThisDevice**：依設定依序執行對應功能。
4. 若為品質測試錯誤且 `ownerHwnd != NULL`，顯示 `FailureDialog`；若操作員點擊 Retry，將重新執行測試迴圈。
5. 將實際量測到的有效數據（排除預設值 `0.0` 與失敗值 `-999.0`）組裝為 `#DATA:{...}#` JSON 附加於結果字串後回傳（格式為 `BSTR`）；若無有效量測數據（例如僅執行非品質測試項目）則直接以 `#` 結尾而不附帶 `DATA`。

### 回傳格式範例
- **測試通過（含品質量測數據，僅包含實際量測到之有效欄位）**：
  ```text
  LOG:PASS#DATA:{"Freq_L":"2000","Freq_R":"1000","Level_L":"-5.12","Level_R":"-5.20","THD+N_L":"-72.4","THD+N_R":"-71.8","SNR_L":"86.5","SNR_R":"85.9"}#
  ```
- **僅執行非品質測試項目或全部停用且成功（不含 `DATA`）**：`LOG:PASS#`

### 常見錯誤代碼（`MacroTest` 回傳字串）
| 錯誤字串 | 說明 |
| :--- | :--- |
| `LOG:ERROR_CONFIG_NOT_FOUND#` | 找不到設定檔或設定檔中未提供目標裝置名稱 |
| `LOG:ERROR_AUDIO_OTHER#` | COM 初始化失敗或啟用 SNR 測試時未同時啟用 `AudioTestEnable` |
| `LOG:ERROR_AUDIO_WAVEOUT_DEVICE_NOT_FOUND#` | 找不到指定的播放裝置 |
| `LOG:ERROR_AUDIO_WAVEIN_DEVICE_NOT_FOUND#` | 找不到指定的錄音裝置 |
| `LOG:ERROR_AUDIO_THD_N#` | THD+N 超出設定門檻（`實測值 > thd_n`） |
| `LOG:ERROR_AUDIO_FUNDAMENTAL_LEVEL#` | 基頻電平低於設定門檻（`實測值 < FundamentalLevel_dBFS`） |
| `LOG:ERROR_AUDIO_LEVEL_IMBALANCE#` | 左右聲道電平差大於 `MaxLevelDifference_dB` |
| `LOG:ERROR_AUDIO_FREQUENCY#` | 偵測到的主頻與 `frequencyL` / `frequencyR` 不符 |
| `LOG:ERROR_AUDIO_SNR#` | SNR 低於 `SNRThreshold` |
| `LOG:ERROR_AUDIO_WAVE_FILE_OPEN#` | 開啟 WAV 檔失敗或該檔案非雙聲道 |
| `LOG:ERROR_AUDIO_WAVEOUT_PLAYBACK_TIMEOUT_OR_DISCONNECTED#` | WAV 播放逾時或裝置中斷連線 |
| `LOG:ERROR_AUDIO_LOOPBACK_SETTING#` | DirectShow 音訊迴路建置或啟動失敗 |
| `LOG:ERROR_AUDIO_FIND_DEVICE#` | 列舉或搜尋指定端點裝置失敗 |
| `LOG:ERROR_AUDIO_CHANGE_DEFAULT_DEVICE#` | 呼叫 `SoundVolumeView.exe` 切換預設播放裝置失敗 |
| `LOG:ERROR_AUDIO_SET_LISTEN_FAILED#` | 呼叫 `SoundVolumeView.exe` 設定「聆聽此裝置」失敗 |

> 註：低階函式 `fft_thd_n_exe` 與 `fft_mute_exe` 直接回傳 Windows `MMRESULT` 狀態碼（`0` 為 `MMSYSERR_NOERROR`；錄音逾時或裝置異常時回傳 `MMSYSERR_INVALHANDLE`）。

---

## 建置與測試步驟
1. **檢查專案路徑設定**：
   - `ASAudioDLL\ASAudioDLL\ASAudioDLL.vcxproj` 中的 `AdditionalIncludeDirectories` 與 `AdditionalDependencies` 目前包含絕對路徑（指向 `PortAudio` 與 `libfftw3*-3.lib`）；若在不同磁碟機或目錄建置，請先依實際路徑調整，並確認 `Release` 組態連結正確平台的 `portaudio_x64.lib` / `portaudio_x86.lib`。
2. **建置 C++ DLL 與 C# 測試程式**：
   - 以 Visual Studio 2022 開啟 `ASAudioDLL\ASAudioDLL.sln`，選擇 `Debug | x64`（或 `Release | x64`）進行建置。
3. **準備執行期檔案**：
   - 確認 `ASAudioDLL.dll` 路徑與 `WinFormsApp1\Form1.cs` 中的 `[DllImport(...)]` 路徑一致，或將 `ASAudioDLL.dll` 複製至 `WinFormsApp1` 輸出目錄。
   - 將對應架構的 `libfftw3-3.dll`、`libfftw3f-3.dll`、`libfftw3l-3.dll`、`portaudio_x64.dll`（或 `portaudio_x86.dll`）與 `SoundVolumeView.exe` 置於可被載入的目錄。
4. **執行測試**：
   - 調整 `audio.ini` 中的裝置關鍵字、`WAVFilePath` 與各項門檻後，啟動 `WinFormsApp1` 並點擊介面按鈕執行 `MacroTest`，檢視 `textBox1` 輸出的結果字串。
