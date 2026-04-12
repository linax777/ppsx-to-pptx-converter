# PPSX to PPTX WPF 設計規格書

日期：2026-04-12
專案：`PpsxToPptx`
語言：C#
平台：Windows WPF
狀態：已核准，準備實作

## 1) 目標

建置一個 Windows WPF GUI 工具，將 `.ppsx` 檔案轉換為可編輯的 `.pptx` 檔案。

主要成果：
- 使用者可以選擇單一檔案或目錄作為輸入來源。
- 目錄模式僅掃描一層（非遞迴）。
- 已存在的目標 `.pptx` 檔案會被跳過，不會被覆寫。
- 輸出模式支援同資料夾模式和自訂輸出目錄模式。
- UI 顯示轉換摘要和每個檔案的詳細結果。
- 程式可封裝為 Windows 可執行檔。

## 2) 技術堆疊

| 元件 | 選擇 |
|------|------|
| 語言 | C# 12+ |
| Framework | .NET 8 + WPF |
| Office 整合 | Microsoft.Office.Interop.PowerPoint (NuGet) |
| 測試框架 | xUnit |
| 封裝 | dotnet publish (self-contained 或 framework-dependent) |

## 3) 架構

採用分層設計以維持可維護性：

```
PpsxToPptx/
├── App.xaml                          # 應用程式進入點
├── MainWindow.xaml / .cs             # 主視窗
├── Domain/
│   └── Models.cs                     # ConversionRequest, ConversionResult, ConversionSummary, enums
├── Infrastructure/
│   ├── FileDiscovery.cs              # 非遞迴 .ppsx 探索
│   └── PowerPointConverter.cs       # PowerPoint COM 配接器
├── Services/
│   └── ConversionService.cs          # 轉換流程協調，跳過邏輯，摘要統計
├── ViewModels/
│   └── MainViewModel.cs              # MVVM 繫結和命令
└── Resources/
    ├── Strings.resx                  # 預設英文字串
    └── Strings.zh-Hant.resx          # 繁體中文字串
```

職責分工：
- **ViewModel**：表單狀態驗證、命令執行、進度更新、結果集合
- **ConversionService**：協調轉換流程、錯誤隔離、摘要產生
- **FileDiscovery**：來源路徑驗證、單層列舉、`.ppsx` 過濾
- **PowerPointConverter**：COM 自動化 — 開啟、另存新檔、關閉、釋放資源

## 4) 多語言支援

使用 .NET Resource Manager (.resx) 實作語系自動切換。

### 語系判斷邏輯

1. 程式啟動時讀取 `CultureInfo.CurrentUICulture`
2. 檢查是否為 `zh-Hant`（繁體中文）—— 是則使用繁體中文，否則使用英文
3. 可擴充：未來可加入 `zh-Hans`（簡體中文）、日文等

### 資源檔結構

| 檔案 | 用途 |
|------|------|
| `Resources/Strings.resx` | 預設英文（fallback） |
| `Resources/Strings.zh-Hant.resx` | 繁體中文 |

### 資源字串列表

| Key | 英文 | 繁體中文 |
|-----|------|---------|
| `AppTitle` | PPSX to PPTX Converter | PPSX 轉 PPTX 轉換器 |
| `InputLabel` | Input | 輸入 |
| `FileMode` | File | 檔案 |
| `DirectoryMode` | Folder | 資料夾 |
| `SourcePathLabel` | Source path | 來源路徑 |
| `BrowseButton` | Browse... | 瀏覽... |
| `DropHint` | Drop .ppsx file or folder here | 拖放 .ppsx 檔案或資料夾至此 |
| `OutputLabel` | Output | 輸出 |
| `SameFolderMode` | Same folder | 同資料夾 |
| `CustomFolderMode` | Custom folder | 自訂資料夾 |
| `OutputPathLabel` | Output folder | 輸出資料夾 |
| `StartButton` | Start Conversion | 開始轉換 |
| `SuccessLabel` | Success | 成功 |
| `SkippedLabel` | Skipped | 跳過 |
| `FailedLabel` | Failed | 失敗 |
| `StatusSuccess` | [success] | [成功] |
| `StatusSkipped` | [skipped] | [跳過] |
| `StatusFailed` | [failed] | [失敗] |
| `ErrorInvalidDrop` | Invalid file type. Please drop a .ppsx file or a folder. | 無效的檔案類型。請拖放 .ppsx 檔案或資料夾。 |
| `ErrorSourceNotFound` | Source path does not exist. | 來源路徑不存在。 |
| `ErrorOutputFolderRequired` | Output folder is required for custom output mode. | 自訂輸出模式需要輸出資料夾。 |
| `ErrorOutputFolderInvalid` | Output folder must be an existing directory. | 輸出資料夾必須是已存在的目錄。 |
| `ErrorConversionFailed` | Conversion failed | 轉換失敗 |
| `TargetExists` | Target already exists | 目標已存在 |

### 語系切換時機

- **僅在程式啟動時**：根據 `CultureInfo.CurrentUICulture` 一次性載入，執行期間不變更

### 實作方式

1. 建立 `Resources/Strings.resx` 並設定 Default Runtime Behaviour 為 `Public`
2. 在 XAML 中使用 `x:Static` 靜態繫結到強型別資源類別
3. ViewModel 中的錯誤訊息透過 `Strings.ErrorXxx` 取得

## 5) 資料模型

### InputKind (列舉)
- `File` — 單一檔案模式
- `Directory` — 目錄模式

### OutputMode (列舉)
- `SameFolder` — 輸出到同資料夾
- `CustomFolder` — 輸出到自訂資料夾

### ConversionRequest (Record)
- `SourcePath: FileInfo`
- `InputKind: InputKind`
- `OutputMode: OutputMode`
- `OutputDir: DirectoryInfo?`

### ConversionResult (Record)
- `Source: FileInfo`
- `Target: FileInfo`
- `Status: string` — `"success" | "skipped" | "failed"`
- `Message: string` — 錯誤或跳過原因

### ConversionSummary (Record)
- `Success: int`
- `Skipped: int`
- `Failed: int`

## 6) 元件設計

### MainViewModel

屬性：
- `InputKind: InputKind` — 資料繫結到 RadioButton
- `OutputMode: OutputMode` — 資料繫結到 RadioButton
- `SourcePath: string` — 來源路徑
- `OutputPath: string` — 輸出資料夾路徑（自訂模式啟用時）
- `Results: ObservableCollection<string>` — 結果列表
- `Summary: string` — 摘要文字
- `IsRunning: bool` — 轉換中停用 UI
- `StartCommand: ICommand`
- `BrowseSourceCommand: ICommand`
- `BrowseOutputCommand: ICommand`

驗證規則：
- 來源路徑必須存在
- 自訂輸出模式時，輸出資料夾必須存在且為目錄

### ConversionService

方法：
- `RunAsync(ConversionRequest, IProgress<string>, CancellationToken): Task<ConversionSummary>`
- `_targetPath(source, request): FileInfo` — 根據 OutputMode 解析目標路徑

行為：
1. 呼叫 PowerPointConverter.Probe() 確認 COM 可用
2. 呼叫 FileDiscovery.Discover() 取得候選檔案清單
3. 對每個檔案：
   - 解析目標路徑
   - 若目標存在 → 加入 `skipped` 結果
   - 否則呼叫 converter.convert() → 加入 `success` 或 `failed` 結果
4. 彙整 ConversionSummary

錯誤處理：每個檔案的例外會被隔離，不會中止後續檔案。

### FileDiscovery

方法：`Discover(FileInfo source, InputKind inputKind): FileInfo[]`

行為：
- `File` 模式：驗證副檔名為 `.ppsx`，傳回單一檔案
- `Directory` 模式：列舉目錄內容，過濾 `.ppsx` 檔案（不遞迴），忽略非檔案項目

### PowerPointConverter

方法：
- `Probe(): void` — 嘗試建立 PowerPoint COM 物件並關閉，驗證可用性
- `Convert(FileInfo source, FileInfo target): void`

行為：
1. 建立 `PowerPoint.Application`
2. 開啟 `Presentations.Open(sourcePath, WithWindow=False)`
3. `presentation.SaveAs(targetPath, ppSaveAsOpenXMLPresentation=24)`
4. `presentation.Close()`
5. `app.Quit()`
6. 所有關閉/結束操作放在 finally 區塊確保執行

錯誤包裝：若有 COM 錯誤，拋出 `RuntimeException` 並附上可讀的訊息。

## 7) UI 配置

```
+----------------------------------------------------------+
|  [Input]  ○ 檔案   ○ 資料夾                              |
|                                                          |
|  [__________來源路徑________________________] [瀏覽]       |
|                                                          |
|  +----------------------------------------------------+  |
|  |      拖放 .ppsx 檔案或資料夾至此                   |  |
|  +----------------------------------------------------+  |
|                                                          |
|  [Output]  ○ 同資料夾   ○ 自訂資料夾                     |
|                                                          |
|  [__________輸出資料夾________________________] [瀏覽]   |
|                                                          |
|  [        開始轉換        ]   Success: 0  Skipped: 0  Failed: 0
|                                                          |
|  +----------------------------------------------------+  |
|  | [結果列表]                                         |  |
|  | [success] a.ppsx → a.pptx                         |  |
|  | [skipped] b.pptx 已存在                           |  |
|  +----------------------------------------------------+  |
+----------------------------------------------------------+
```

元件說明：
- RadioButton 群組用於 InputKind 和 OutputMode
- 拖放區域使用 WPF 的 AllowDrop 和 DragEnter/Drop 事件
- 結果區域為唯讀的 ListBox 或 TextBox
- 轉換執行期間 Start 按鈕設為禁用

## 8) 拖放行為

規則：
- 接受一個拖放的項目（檔案或資料夾）
- 若是 `.ppsx` 檔案：自動切換為檔案模式並填入路徑
- 若是資料夾：自動切換為資料夾模式並填入路徑
- 非 `.ppsx` 檔案：顯示錯誤訊息

實作：
- `AllowDrop="True"`
- `Drop` 事件處理常式：解析 `e.Data.GetDataPresent(DataFormats.FileDrop)` 並驗證

## 9) 執行緒模型

1. 使用者點擊「開始」
2. ViewModel 在背景執行緒執行 `ConversionService.RunAsync()`
3. 轉換進度透過 `IProgress<string>` 回報
4. ViewModel 將進度字串加入到 ObservableCollection
5. 完成後，Summary 屬性更新為最終統計數字
6. 所有 UI 更新透過 `Dispatcher.Invoke()` 回到 UI 執行緒

## 10) 驗證策略

單元測試（xUnit）：
- `FileDiscoveryTests` — 驗證檔案/目錄模式行為
- `ConversionServiceTests` — 驗證跳過邏輯、自訂輸出資料夾、錯誤隔離
- `PowerPointConverterTests` — 使用 mock 驗證 COM 呼叫順序

整合測試（手動）：
- 單一 `.ppsx` 檔案轉換成功
- 目錄批量轉換多個 `.ppsx` 檔案
- 已存在目標檔案時顯示 `skipped`
- 自訂輸出資料夾正確放置檔案
- 無效的拖放檔案類型被拒絕

## 11) 錯誤處理

前置檢查：
- 來源路徑存在
- 自訂輸出資料夾存在且為目錄
- PowerPoint COM 物件可建立

執行期行為：
- 每個檔案的例外會隔離，不中止批次處理
- 詳細結果列表顯示標準化的錯誤訊息
- 永遠釋放 COM 資源，避免孤立的 PowerPoint 程序

## 12) 封裝與發布

目标：產出可在 Windows 執行的 .exe。

發布選項：
- `dotnet publish -c Release -r win-x64 --self-contained` — 自包含，包含 .NET 執行期
- `dotnet publish -c Release` — framework-dependent，需目標機器安裝 .NET 8

使用者需要：
- Windows
- 已安裝 Microsoft PowerPoint

## 13) 驗收標準

功能被驗收的條件：
- [x] 使用者可從選擇的檔案或資料夾轉換（非遞迴）
- [x] 使用者可選擇同資料夾輸出或自訂輸出資料夾
- [x] 已存在的 `.pptx` 檔案會被跳過
- [x] 拖放支援一個檔案或一個資料夾
- [x] 結果顯示摘要和每個檔案的狀態
- [x] 程式可封裝為 Windows `.exe` 並執行
- [x] 語系自動根據 Windows 系統語系切換（英文/繁體中文）