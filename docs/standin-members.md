# Excel 互換レイヤーの対応状況

RAS 上の実行（`ras run`・`ras test`・Excel を使わないデバッグ実行）の Excel 互換レイヤーが再現するオブジェクトの、メンバーごとの対応状況です。互換レイヤーの実装から作った一覧（`crates/ras-compiler/stdlib/standin.json`）と同梱の型定義から `ras doc --stand-in` で生成しています。使えないメンバーは `ras check --target stand-in` で警告され、言語サーバーのクイック情報と `ras doc` にも表示されます。型定義で `object` を返すメンバー（互換レイヤーに無いオブジェクトを返す `Worksheet.queryTables` など、値によって種類の変わる `selection`・`FormatConditions.item` など、引数の有無で単体とコレクションが変わる `Worksheet.chartObjects(...)` など）が返すオブジェクトのメンバーは、型が分からないため検査しません。

互換レイヤーに無いオブジェクト（`Excel.Graphic`・`Excel.HeaderFooter`・`Excel.Page`）は、RAS 上の実行では得られません。プログラムにその型を書くと `ras check --target stand-in` で警告されます。

1050 / 1668 個のメンバーを互換レイヤーで使えます。

| 記号 | 意味 |
|---|---|
| ✓ | 使える |
| ✗ | 互換レイヤーに無い（実行時エラー 438。VBA の関数は 445） |
| Excel | Excel が必要（実行時エラー 445） |
| 保存なし | 設定できるが、ブックに保存されない（実行中に設定した値を返すだけ） |

## Excel.Application

73 / 128 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `activeCell` | `Application.ActiveCell` | ✓ |
| `activeChart` | `Application.ActiveChart` | ✗ |
| `activePrinter` | `Application.ActivePrinter` | ✗ |
| `activeSheet` | `Application.ActiveSheet` | ✓ |
| `activeWindow` | `Application.ActiveWindow` | ✓ |
| `activeWorkbook` | `Application.ActiveWorkbook` | ✓ |
| `addCustomList` | `Application.AddCustomList` | ✗ |
| `addIns` | `Application.AddIns` | ✗ |
| `application` | `Application.Application` | ✓ |
| `askToUpdateLinks` | `Application.AskToUpdateLinks` | ✓ |
| `automationSecurity` | `Application.AutomationSecurity` | ✓ |
| `build` | `Application.Build` | ✓ |
| `calculate` | `Application.Calculate` | ✓ |
| `calculateBeforeSave` | `Application.CalculateBeforeSave` | ✓ |
| `calculateFull` | `Application.CalculateFull` | ✓ |
| `calculateFullRebuild` | `Application.CalculateFullRebuild` | ✗ |
| `calculateUntilAsyncQueriesDone` | `Application.CalculateUntilAsyncQueriesDone` | ✗ |
| `calculation` | `Application.Calculation` | ✓ |
| `calculationInterruptKey` | `Application.CalculationInterruptKey` | ✗ |
| `calculationState` | `Application.CalculationState` | ✗ |
| `calculationVersion` | `Application.CalculationVersion` | ✗ |
| `caller` | `Application.Caller` | Excel |
| `caption` | `Application.Caption` | ✓ |
| `cellDragAndDrop` | `Application.CellDragAndDrop` | ✗ |
| `cells` | `Application.Cells` | ✓ |
| `centimetersToPoints` | `Application.CentimetersToPoints` | ✓ |
| `charts` | `Application.Charts` | ✗ |
| `checkSpelling` | `Application.CheckSpelling` | ✗ |
| `columns` | `Application.Columns` | ✓ |
| `comAddIns` | `Application.COMAddIns` | ✗ |
| `commandBars` | `Application.CommandBars` | ✓ |
| `convertFormula` | `Application.ConvertFormula` | ✗ |
| `copyObjectsWithCells` | `Application.CopyObjectsWithCells` | ✗ |
| `cursor` | `Application.Cursor` | ✓ |
| `cutCopyMode` | `Application.CutCopyMode` | ✓ |
| `decimalSeparator` | `Application.DecimalSeparator` | ✓ |
| `defaultFilePath` | `Application.DefaultFilePath` | ✗ |
| `deleteCustomList` | `Application.DeleteCustomList` | ✗ |
| `dialogs` | `Application.Dialogs` | ✗ |
| `displayAlerts` | `Application.DisplayAlerts` | ✓ |
| `displayFormulaBar` | `Application.DisplayFormulaBar` | ✓ |
| `displayFullScreen` | `Application.DisplayFullScreen` | ✓ |
| `displayScrollBars` | `Application.DisplayScrollBars` | ✗ |
| `displayStatusBar` | `Application.DisplayStatusBar` | ✓ |
| `editDirectlyInCell` | `Application.EditDirectlyInCell` | ✗ |
| `enableAnimations` | `Application.EnableAnimations` | ✓ |
| `enableAutoComplete` | `Application.EnableAutoComplete` | ✗ |
| `enableCancelKey` | `Application.EnableCancelKey` | ✓ |
| `enableEvents` | `Application.EnableEvents` | ✓ |
| `evaluate` | `Application.Evaluate` | ✓ |
| `executeExcel4Macro` | `Application.ExecuteExcel4Macro` | ✗ |
| `fileDialog` | `Application.FileDialog` | ✓ |
| `getOpenFilename` | `Application.GetOpenFilename` | Excel |
| `getPhonetic` | `Application.GetPhonetic` | ✓ |
| `getSaveAsFilename` | `Application.GetSaveAsFilename` | Excel |
| `goto` | `Application.Goto` | ✓ |
| `height` | `Application.Height` | ✗ |
| `hwnd` | `Application.Hwnd` | ✓ |
| `inchesToPoints` | `Application.InchesToPoints` | ✓ |
| `index` | `Application.Index` | ✓ |
| `inputBox` | `Application.InputBox` | ✓ |
| `interactive` | `Application.Interactive` | ✓ |
| `international` | `Application.International` | ✗ |
| `intersect` | `Application.Intersect` | ✓ |
| `iteration` | `Application.Iteration` | ✓ |
| `left` | `Application.Left` | ✗ |
| `libraryPath` | `Application.LibraryPath` | ✗ |
| `match` | `Application.Match` | ✓ |
| `maxChange` | `Application.MaxChange` | ✓ |
| `maxIterations` | `Application.MaxIterations` | ✓ |
| `moveAfterReturn` | `Application.MoveAfterReturn` | ✗ |
| `moveAfterReturnDirection` | `Application.MoveAfterReturnDirection` | ✗ |
| `name` | `Application.Name` | ✓ |
| `names` | `Application.Names` | ✓ |
| `onKey` | `Application.OnKey` | ✓ |
| `onRepeat` | `Application.OnRepeat` | ✗ |
| `onTime` | `Application.OnTime` | ✓ |
| `onUndo` | `Application.OnUndo` | ✗ |
| `operatingSystem` | `Application.OperatingSystem` | ✓ |
| `organizationName` | `Application.OrganizationName` | ✗ |
| `parent` | `Application.Parent` | ✓ |
| `path` | `Application.Path` | ✗ |
| `pathSeparator` | `Application.PathSeparator` | ✓ |
| `printCommunication` | `Application.PrintCommunication` | ✓ |
| `productCode` | `Application.ProductCode` | ✗ |
| `quit` | `Application.Quit` | ✓ |
| `range` | `Application.Range` | ✓ |
| `ready` | `Application.Ready` | ✓ |
| `recentFiles` | `Application.RecentFiles` | ✗ |
| `referenceStyle` | `Application.ReferenceStyle` | ✗ |
| `repeat` | `Application.Repeat` | ✗ |
| `rows` | `Application.Rows` | ✓ |
| `run` | `Application.Run` | Excel |
| `screenUpdating` | `Application.ScreenUpdating` | ✓ |
| `selection` | `Application.Selection` | ✓ |
| `sendKeys` | `Application.SendKeys` | ✗ |
| `sheets` | `Application.Sheets` | ✓ |
| `sheetsInNewWorkbook` | `Application.SheetsInNewWorkbook` | ✗ |
| `standardFont` | `Application.StandardFont` | ✗ |
| `standardFontSize` | `Application.StandardFontSize` | ✗ |
| `startupPath` | `Application.StartupPath` | ✗ |
| `statusBar` | `Application.StatusBar` | ✓ |
| `templatesPath` | `Application.TemplatesPath` | ✗ |
| `thisCell` | `Application.ThisCell` | Excel |
| `thisWorkbook` | `Application.ThisWorkbook` | ✓ |
| `thousandsSeparator` | `Application.ThousandsSeparator` | ✓ |
| `top` | `Application.Top` | ✗ |
| `transpose` | `Application.Transpose` | ✓ |
| `undo` | `Application.Undo` | ✗ |
| `union` | `Application.Union` | ✓ |
| `usableHeight` | `Application.UsableHeight` | ✗ |
| `usableWidth` | `Application.UsableWidth` | ✗ |
| `userControl` | `Application.UserControl` | ✓ |
| `userLibraryPath` | `Application.UserLibraryPath` | ✗ |
| `userName` | `Application.UserName` | ✓ |
| `useSystemSeparators` | `Application.UseSystemSeparators` | ✗ |
| `vbe` | `Application.VBE` | ✗ |
| `version` | `Application.Version` | ✓ |
| `visible` | `Application.Visible` | ✓ |
| `vLookup` | `Application.VLookup` | ✓ |
| `volatile` | `Application.Volatile` | ✓ |
| `wait` | `Application.Wait` | ✓ |
| `width` | `Application.Width` | ✗ |
| `windows` | `Application.Windows` | ✓ |
| `windowState` | `Application.WindowState` | ✓ |
| `workbooks` | `Application.Workbooks` | ✓ |
| `worksheetFunction` | `Application.WorksheetFunction` | ✓ |
| `worksheets` | `Application.Worksheets` | ✓ |

## Excel.Areas

2 / 4 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Areas.Application` | ✗ |
| `count` | `Areas.Count` | ✓ |
| `item` | `Areas.Item` | ✓ |
| `parent` | `Areas.Parent` | ✗ |

## Excel.Author

4 / 5 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Author.Application` | ✓ |
| `name` | `Author.Name` | ✓ |
| `parent` | `Author.Parent` | ✗ |
| `providerID` | `Author.ProviderID` | ✓ |
| `userID` | `Author.UserID` | ✓ |

## Excel.AutoFilter

6 / 8 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `AutoFilter.Application` | ✗ |
| `applyFilter` | `AutoFilter.ApplyFilter` | ✓ |
| `filterMode` | `AutoFilter.FilterMode` | ✓ |
| `filters` | `AutoFilter.Filters` | ✓ |
| `parent` | `AutoFilter.Parent` | ✗ |
| `range` | `AutoFilter.Range` | ✓ |
| `showAllData` | `AutoFilter.ShowAllData` | ✓ |
| `sort` | `AutoFilter.Sort` | ✓ |

## Excel.Border

4 / 8 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Border.Application` | 保存なし |
| `color` | `Border.Color` | ✓ |
| `colorIndex` | `Border.ColorIndex` | ✓ |
| `lineStyle` | `Border.LineStyle` | ✓ |
| `parent` | `Border.Parent` | 保存なし |
| `themeColor` | `Border.ThemeColor` | 保存なし |
| `tintAndShade` | `Border.TintAndShade` | 保存なし |
| `weight` | `Border.Weight` | ✓ |

## Excel.Borders

6 / 11 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Borders.Application` | 保存なし |
| `color` | `Borders.Color` | ✓ |
| `colorIndex` | `Borders.ColorIndex` | ✓ |
| `count` | `Borders.Count` | ✓ |
| `item` | `Borders.Item` | ✓ |
| `lineStyle` | `Borders.LineStyle` | ✓ |
| `parent` | `Borders.Parent` | 保存なし |
| `themeColor` | `Borders.ThemeColor` | 保存なし |
| `tintAndShade` | `Borders.TintAndShade` | 保存なし |
| `value` | `Borders.Value` | 保存なし |
| `weight` | `Borders.Weight` | ✓ |

## Excel.Characters

8 / 9 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Characters.Application` | ✗ |
| `caption` | `Characters.Caption` | ✓ |
| `count` | `Characters.Count` | ✓ |
| `delete` | `Characters.Delete` | ✓ |
| `font` | `Characters.Font` | ✓ |
| `insert` | `Characters.Insert` | ✓ |
| `parent` | `Characters.Parent` | ✓ |
| `phoneticCharacters` | `Characters.PhoneticCharacters` | ✓ |
| `text` | `Characters.Text` | ✓ |

## Excel.Chart

11 / 48 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `activate` | `Chart.Activate` | ✗ |
| `application` | `Chart.Application` | ✓ |
| `applyChartTemplate` | `Chart.ApplyChartTemplate` | ✗ |
| `applyLayout` | `Chart.ApplyLayout` | ✗ |
| `axes` | `Chart.Axes` | ✗ |
| `chartArea` | `Chart.ChartArea` | ✗ |
| `chartGroups` | `Chart.ChartGroups` | ✗ |
| `chartObjects` | `Chart.ChartObjects` | ✗ |
| `chartStyle` | `Chart.ChartStyle` | ✗ |
| `chartTitle` | `Chart.ChartTitle` | ✓ |
| `chartType` | `Chart.ChartType` | ✓ |
| `clearToMatchStyle` | `Chart.ClearToMatchStyle` | ✗ |
| `codeName` | `Chart.CodeName` | ✗ |
| `copy` | `Chart.Copy` | ✗ |
| `copyPicture` | `Chart.CopyPicture` | ✗ |
| `dataTable` | `Chart.DataTable` | ✗ |
| `delete` | `Chart.Delete` | ✗ |
| `displayBlanksAs` | `Chart.DisplayBlanksAs` | ✗ |
| `evaluate` | `Chart.Evaluate` | ✗ |
| `export` | `Chart.Export` | ✗ |
| `exportAsFixedFormat` | `Chart.ExportAsFixedFormat` | ✗ |
| `fullSeriesCollection` | `Chart.FullSeriesCollection` | ✗ |
| `hasDataTable` | `Chart.HasDataTable` | ✗ |
| `hasLegend` | `Chart.HasLegend` | ✓ |
| `hasTitle` | `Chart.HasTitle` | ✓ |
| `index` | `Chart.Index` | ✗ |
| `legend` | `Chart.Legend` | ✓ |
| `location` | `Chart.Location` | ✗ |
| `move` | `Chart.Move` | ✗ |
| `name` | `Chart.Name` | ✓ |
| `pageSetup` | `Chart.PageSetup` | ✗ |
| `parent` | `Chart.Parent` | ✓ |
| `paste` | `Chart.Paste` | ✗ |
| `plotArea` | `Chart.PlotArea` | ✗ |
| `plotBy` | `Chart.PlotBy` | ✓ |
| `plotVisibleOnly` | `Chart.PlotVisibleOnly` | ✗ |
| `printOut` | `Chart.PrintOut` | ✗ |
| `printPreview` | `Chart.PrintPreview` | ✗ |
| `protect` | `Chart.Protect` | ✗ |
| `protectContents` | `Chart.ProtectContents` | ✗ |
| `refresh` | `Chart.Refresh` | ✗ |
| `saveChartTemplate` | `Chart.SaveChartTemplate` | ✗ |
| `select` | `Chart.Select` | ✗ |
| `seriesCollection` | `Chart.SeriesCollection` | ✓ |
| `setSourceData` | `Chart.SetSourceData` | ✓ |
| `shapes` | `Chart.Shapes` | ✗ |
| `unprotect` | `Chart.Unprotect` | ✗ |
| `visible` | `Chart.Visible` | ✗ |

## Excel.ChartObject

14 / 29 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `activate` | `ChartObject.Activate` | ✗ |
| `application` | `ChartObject.Application` | ✓ |
| `bottomRightCell` | `ChartObject.BottomRightCell` | ✓ |
| `bringToFront` | `ChartObject.BringToFront` | ✗ |
| `chart` | `ChartObject.Chart` | ✓ |
| `copy` | `ChartObject.Copy` | ✗ |
| `copyPicture` | `ChartObject.CopyPicture` | ✗ |
| `cut` | `ChartObject.Cut` | ✗ |
| `delete` | `ChartObject.Delete` | ✓ |
| `duplicate` | `ChartObject.Duplicate` | ✗ |
| `height` | `ChartObject.Height` | ✓ |
| `index` | `ChartObject.Index` | ✓ |
| `left` | `ChartObject.Left` | ✓ |
| `locked` | `ChartObject.Locked` | ✗ |
| `name` | `ChartObject.Name` | ✓ |
| `parent` | `ChartObject.Parent` | ✓ |
| `placement` | `ChartObject.Placement` | ✓ |
| `printObject` | `ChartObject.PrintObject` | ✗ |
| `protectChartObject` | `ChartObject.ProtectChartObject` | ✗ |
| `roundedCorners` | `ChartObject.RoundedCorners` | ✗ |
| `select` | `ChartObject.Select` | ✗ |
| `sendToBack` | `ChartObject.SendToBack` | ✗ |
| `shadow` | `ChartObject.Shadow` | ✗ |
| `shapeRange` | `ChartObject.ShapeRange` | ✗ |
| `top` | `ChartObject.Top` | ✓ |
| `topLeftCell` | `ChartObject.TopLeftCell` | ✓ |
| `visible` | `ChartObject.Visible` | ✓ |
| `width` | `ChartObject.Width` | ✓ |
| `zOrder` | `ChartObject.ZOrder` | ✗ |

## Excel.ChartObjects

4 / 7 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `ChartObjects.Add` | ✓ |
| `application` | `ChartObjects.Application` | ✗ |
| `count` | `ChartObjects.Count` | ✓ |
| `delete` | `ChartObjects.Delete` | ✓ |
| `item` | `ChartObjects.Item` | ✓ |
| `parent` | `ChartObjects.Parent` | ✗ |
| `select` | `ChartObjects.Select` | ✗ |

## Excel.ChartTitle

3 / 26 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `ChartTitle.Application` | ✗ |
| `caption` | `ChartTitle.Caption` | ✓ |
| `characters` | `ChartTitle.Characters` | ✗ |
| `delete` | `ChartTitle.Delete` | ✓ |
| `format` | `ChartTitle.Format` | ✗ |
| `formula` | `ChartTitle.Formula` | ✗ |
| `formulaLocal` | `ChartTitle.FormulaLocal` | ✗ |
| `formulaR1C1` | `ChartTitle.FormulaR1C1` | ✗ |
| `formulaR1C1Local` | `ChartTitle.FormulaR1C1Local` | ✗ |
| `getProperty` | `ChartTitle.GetProperty` | ✗ |
| `height` | `ChartTitle.Height` | ✗ |
| `horizontalAlignment` | `ChartTitle.HorizontalAlignment` | ✗ |
| `includeInLayout` | `ChartTitle.IncludeInLayout` | ✗ |
| `left` | `ChartTitle.Left` | ✗ |
| `name` | `ChartTitle.Name` | ✗ |
| `orientation` | `ChartTitle.Orientation` | ✗ |
| `parent` | `ChartTitle.Parent` | ✗ |
| `position` | `ChartTitle.Position` | ✗ |
| `readingOrder` | `ChartTitle.ReadingOrder` | ✗ |
| `select` | `ChartTitle.Select` | ✗ |
| `setProperty` | `ChartTitle.SetProperty` | ✗ |
| `shadow` | `ChartTitle.Shadow` | ✗ |
| `text` | `ChartTitle.Text` | ✓ |
| `top` | `ChartTitle.Top` | ✗ |
| `verticalAlignment` | `ChartTitle.VerticalAlignment` | ✗ |
| `width` | `ChartTitle.Width` | ✗ |

## Excel.Comment

9 / 9 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Comment.Application` | ✓ |
| `author` | `Comment.Author` | ✓ |
| `delete` | `Comment.Delete` | ✓ |
| `next` | `Comment.Next` | ✓ |
| `parent` | `Comment.Parent` | ✓ |
| `previous` | `Comment.Previous` | ✓ |
| `shape` | `Comment.Shape` | ✓ |
| `text` | `Comment.Text` | ✓ |
| `visible` | `Comment.Visible` | ✓ |

## Excel.CommentThreaded

11 / 11 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `addReply` | `CommentThreaded.AddReply` | ✓ |
| `application` | `CommentThreaded.Application` | ✓ |
| `author` | `CommentThreaded.Author` | ✓ |
| `date` | `CommentThreaded.Date` | ✓ |
| `delete` | `CommentThreaded.Delete` | ✓ |
| `next` | `CommentThreaded.Next` | ✓ |
| `parent` | `CommentThreaded.Parent` | ✓ |
| `previous` | `CommentThreaded.Previous` | ✓ |
| `replies` | `CommentThreaded.Replies` | ✓ |
| `resolved` | `CommentThreaded.Resolved` | ✓ |
| `text` | `CommentThreaded.Text` | ✓ |

## Excel.Comments

4 / 4 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Comments.Application` | ✓ |
| `count` | `Comments.Count` | ✓ |
| `item` | `Comments.Item` | ✓ |
| `parent` | `Comments.Parent` | ✓ |

## Excel.CommentsThreaded

4 / 4 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `CommentsThreaded.Application` | ✓ |
| `count` | `CommentsThreaded.Count` | ✓ |
| `item` | `CommentsThreaded.Item` | ✓ |
| `parent` | `CommentsThreaded.Parent` | ✓ |

## Excel.ControlFormat

14 / 20 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `addItem` | `ControlFormat.AddItem` | ✓ |
| `application` | `ControlFormat.Application` | ✗ |
| `dropDownLines` | `ControlFormat.DropDownLines` | ✗ |
| `enabled` | `ControlFormat.Enabled` | ✓ |
| `largeChange` | `ControlFormat.LargeChange` | ✓ |
| `linkedCell` | `ControlFormat.LinkedCell` | ✓ |
| `list` | `ControlFormat.List` | ✓ |
| `listCount` | `ControlFormat.ListCount` | ✓ |
| `listFillRange` | `ControlFormat.ListFillRange` | ✓ |
| `listIndex` | `ControlFormat.ListIndex` | ✓ |
| `lockedText` | `ControlFormat.LockedText` | ✗ |
| `max` | `ControlFormat.Max` | ✓ |
| `min` | `ControlFormat.Min` | ✓ |
| `multiSelect` | `ControlFormat.MultiSelect` | ✗ |
| `parent` | `ControlFormat.Parent` | ✗ |
| `printObject` | `ControlFormat.PrintObject` | ✗ |
| `removeAllItems` | `ControlFormat.RemoveAllItems` | ✓ |
| `removeItem` | `ControlFormat.RemoveItem` | ✓ |
| `smallChange` | `ControlFormat.SmallChange` | ✓ |
| `value` | `ControlFormat.Value` | ✓ |

## Excel.DisplayFormat

4 / 20 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `addIndent` | `DisplayFormat.AddIndent` | ✗ |
| `application` | `DisplayFormat.Application` | ✗ |
| `borders` | `DisplayFormat.Borders` | ✓ |
| `characters` | `DisplayFormat.Characters` | ✗ |
| `font` | `DisplayFormat.Font` | ✓ |
| `formulaHidden` | `DisplayFormat.FormulaHidden` | ✗ |
| `horizontalAlignment` | `DisplayFormat.HorizontalAlignment` | ✗ |
| `indentLevel` | `DisplayFormat.IndentLevel` | ✗ |
| `interior` | `DisplayFormat.Interior` | ✓ |
| `locked` | `DisplayFormat.Locked` | ✗ |
| `mergeCells` | `DisplayFormat.MergeCells` | ✗ |
| `numberFormat` | `DisplayFormat.NumberFormat` | ✓ |
| `numberFormatLocal` | `DisplayFormat.NumberFormatLocal` | ✗ |
| `orientation` | `DisplayFormat.Orientation` | ✗ |
| `parent` | `DisplayFormat.Parent` | ✗ |
| `readingOrder` | `DisplayFormat.ReadingOrder` | ✗ |
| `shrinkToFit` | `DisplayFormat.ShrinkToFit` | ✗ |
| `style` | `DisplayFormat.Style` | ✗ |
| `verticalAlignment` | `DisplayFormat.VerticalAlignment` | ✗ |
| `wrapText` | `DisplayFormat.WrapText` | ✗ |

## Excel.Filter

1 / 7 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Filter.Application` | ✗ |
| `count` | `Filter.Count` | ✗ |
| `criteria1` | `Filter.Criteria1` | ✗ |
| `criteria2` | `Filter.Criteria2` | ✗ |
| `on` | `Filter.On` | ✓ |
| `operator` | `Filter.Operator` | ✗ |
| `parent` | `Filter.Parent` | ✗ |

## Excel.Filters

2 / 4 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Filters.Application` | ✗ |
| `count` | `Filters.Count` | ✓ |
| `item` | `Filters.Item` | ✓ |
| `parent` | `Filters.Parent` | ✗ |

## Excel.Font

10 / 17 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Font.Application` | 保存なし |
| `background` | `Font.Background` | 保存なし |
| `bold` | `Font.Bold` | ✓ |
| `color` | `Font.Color` | ✓ |
| `colorIndex` | `Font.ColorIndex` | ✓ |
| `fontStyle` | `Font.FontStyle` | 保存なし |
| `italic` | `Font.Italic` | ✓ |
| `name` | `Font.Name` | ✓ |
| `parent` | `Font.Parent` | 保存なし |
| `size` | `Font.Size` | ✓ |
| `strikethrough` | `Font.Strikethrough` | ✓ |
| `subscript` | `Font.Subscript` | ✓ |
| `superscript` | `Font.Superscript` | ✓ |
| `themeColor` | `Font.ThemeColor` | 保存なし |
| `themeFont` | `Font.ThemeFont` | 保存なし |
| `tintAndShade` | `Font.TintAndShade` | 保存なし |
| `underline` | `Font.Underline` | ✓ |

## Excel.FormatCondition

13 / 23 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `FormatCondition.Application` | ✗ |
| `appliesTo` | `FormatCondition.AppliesTo` | ✓ |
| `borders` | `FormatCondition.Borders` | ✗ |
| `dateOperator` | `FormatCondition.DateOperator` | ✗ |
| `delete` | `FormatCondition.Delete` | ✓ |
| `font` | `FormatCondition.Font` | ✓ |
| `formula1` | `FormatCondition.Formula1` | ✓ |
| `formula2` | `FormatCondition.Formula2` | ✓ |
| `interior` | `FormatCondition.Interior` | ✓ |
| `modify` | `FormatCondition.Modify` | ✗ |
| `modifyAppliesToRange` | `FormatCondition.ModifyAppliesToRange` | ✗ |
| `numberFormat` | `FormatCondition.NumberFormat` | ✓ |
| `operator` | `FormatCondition.Operator` | ✓ |
| `parent` | `FormatCondition.Parent` | ✓ |
| `priority` | `FormatCondition.Priority` | ✓ |
| `ptCondition` | `FormatCondition.PTCondition` | ✗ |
| `scopeType` | `FormatCondition.ScopeType` | ✗ |
| `setFirstPriority` | `FormatCondition.SetFirstPriority` | ✗ |
| `setLastPriority` | `FormatCondition.SetLastPriority` | ✗ |
| `stopIfTrue` | `FormatCondition.StopIfTrue` | ✓ |
| `text` | `FormatCondition.Text` | ✓ |
| `textOperator` | `FormatCondition.TextOperator` | ✗ |
| `type` | `FormatCondition.Type` | ✓ |

## Excel.FormatConditions

5 / 12 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `FormatConditions.Add` | ✓ |
| `addAboveAverage` | `FormatConditions.AddAboveAverage` | ✗ |
| `addColorScale` | `FormatConditions.AddColorScale` | ✗ |
| `addDatabar` | `FormatConditions.AddDatabar` | ✗ |
| `addIconSetCondition` | `FormatConditions.AddIconSetCondition` | ✗ |
| `addTop10` | `FormatConditions.AddTop10` | ✗ |
| `addUniqueValues` | `FormatConditions.AddUniqueValues` | ✗ |
| `application` | `FormatConditions.Application` | ✗ |
| `count` | `FormatConditions.Count` | ✓ |
| `delete` | `FormatConditions.Delete` | ✓ |
| `item` | `FormatConditions.Item` | ✓ |
| `parent` | `FormatConditions.Parent` | ✓ |

## Excel.GroupShapes

2 / 5 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `GroupShapes.Application` | ✗ |
| `count` | `GroupShapes.Count` | ✓ |
| `item` | `GroupShapes.Item` | ✓ |
| `parent` | `GroupShapes.Parent` | ✗ |
| `range` | `GroupShapes.Range` | ✗ |

## Excel.HPageBreak

7 / 7 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `HPageBreak.Application` | ✓ |
| `delete` | `HPageBreak.Delete` | ✓ |
| `dragOff` | `HPageBreak.DragOff` | ✓ |
| `extent` | `HPageBreak.Extent` | ✓ |
| `location` | `HPageBreak.Location` | ✓ |
| `parent` | `HPageBreak.Parent` | ✓ |
| `type` | `HPageBreak.Type` | ✓ |

## Excel.HPageBreaks

5 / 5 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `HPageBreaks.Add` | ✓ |
| `application` | `HPageBreaks.Application` | ✓ |
| `count` | `HPageBreaks.Count` | ✓ |
| `item` | `HPageBreaks.Item` | ✓ |
| `parent` | `HPageBreaks.Parent` | ✓ |

## Excel.Hyperlink

12 / 15 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `address` | `Hyperlink.Address` | ✓ |
| `addToFavorites` | `Hyperlink.AddToFavorites` | ✗ |
| `application` | `Hyperlink.Application` | ✓ |
| `createNewDocument` | `Hyperlink.CreateNewDocument` | ✗ |
| `delete` | `Hyperlink.Delete` | ✓ |
| `emailSubject` | `Hyperlink.EmailSubject` | ✓ |
| `follow` | `Hyperlink.Follow` | ✓ |
| `name` | `Hyperlink.Name` | ✓ |
| `parent` | `Hyperlink.Parent` | ✓ |
| `range` | `Hyperlink.Range` | ✓ |
| `screenTip` | `Hyperlink.ScreenTip` | ✓ |
| `shape` | `Hyperlink.Shape` | ✗ |
| `subAddress` | `Hyperlink.SubAddress` | ✓ |
| `textToDisplay` | `Hyperlink.TextToDisplay` | ✓ |
| `type` | `Hyperlink.Type` | ✓ |

## Excel.Hyperlinks

5 / 6 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `Hyperlinks.Add` | ✓ |
| `application` | `Hyperlinks.Application` | ✗ |
| `count` | `Hyperlinks.Count` | ✓ |
| `delete` | `Hyperlinks.Delete` | ✓ |
| `item` | `Hyperlinks.Item` | ✓ |
| `parent` | `Hyperlinks.Parent` | ✓ |

## Excel.Icon

2 / 2 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `index` | `Icon.Index` | ✓ |
| `parent` | `Icon.Parent` | ✓ |

## Excel.IconSet

3 / 3 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `count` | `IconSet.Count` | ✓ |
| `id` | `IconSet.ID` | ✓ |
| `item` | `IconSet.Item` | ✓ |

## Excel.IconSets

2 / 2 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `count` | `IconSets.Count` | ✓ |
| `item` | `IconSets.Item` | ✓ |

## Excel.Interior

4 / 13 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Interior.Application` | 保存なし |
| `color` | `Interior.Color` | ✓ |
| `colorIndex` | `Interior.ColorIndex` | ✓ |
| `gradient` | `Interior.Gradient` | 保存なし |
| `invertIfNegative` | `Interior.InvertIfNegative` | 保存なし |
| `parent` | `Interior.Parent` | 保存なし |
| `pattern` | `Interior.Pattern` | ✓ |
| `patternColor` | `Interior.PatternColor` | ✓ |
| `patternColorIndex` | `Interior.PatternColorIndex` | 保存なし |
| `patternThemeColor` | `Interior.PatternThemeColor` | 保存なし |
| `patternTintAndShade` | `Interior.PatternTintAndShade` | 保存なし |
| `themeColor` | `Interior.ThemeColor` | 保存なし |
| `tintAndShade` | `Interior.TintAndShade` | 保存なし |

## Excel.Legend

2 / 17 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Legend.Application` | ✗ |
| `clear` | `Legend.Clear` | ✗ |
| `delete` | `Legend.Delete` | ✓ |
| `format` | `Legend.Format` | ✗ |
| `getProperty` | `Legend.GetProperty` | ✗ |
| `height` | `Legend.Height` | ✗ |
| `includeInLayout` | `Legend.IncludeInLayout` | ✗ |
| `left` | `Legend.Left` | ✗ |
| `legendEntries` | `Legend.LegendEntries` | ✗ |
| `name` | `Legend.Name` | ✗ |
| `parent` | `Legend.Parent` | ✗ |
| `position` | `Legend.Position` | ✓ |
| `select` | `Legend.Select` | ✗ |
| `setProperty` | `Legend.SetProperty` | ✗ |
| `shadow` | `Legend.Shadow` | ✗ |
| `top` | `Legend.Top` | ✗ |
| `width` | `Legend.Width` | ✗ |

## Excel.ListColumn

6 / 9 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `ListColumn.Application` | ✗ |
| `dataBodyRange` | `ListColumn.DataBodyRange` | ✓ |
| `delete` | `ListColumn.Delete` | ✗ |
| `index` | `ListColumn.Index` | ✓ |
| `name` | `ListColumn.Name` | ✓ |
| `parent` | `ListColumn.Parent` | ✓ |
| `range` | `ListColumn.Range` | ✓ |
| `total` | `ListColumn.Total` | ✓ |
| `totalsCalculation` | `ListColumn.TotalsCalculation` | ✗ |

## Excel.ListColumns

3 / 5 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `ListColumns.Add` | ✗ |
| `application` | `ListColumns.Application` | ✗ |
| `count` | `ListColumns.Count` | ✓ |
| `item` | `ListColumns.Item` | ✓ |
| `parent` | `ListColumns.Parent` | ✓ |

## Excel.ListObject

13 / 31 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `active` | `ListObject.Active` | ✗ |
| `application` | `ListObject.Application` | ✗ |
| `autoFilter` | `ListObject.AutoFilter` | ✗ |
| `comment` | `ListObject.Comment` | ✗ |
| `dataBodyRange` | `ListObject.DataBodyRange` | ✓ |
| `delete` | `ListObject.Delete` | ✗ |
| `displayName` | `ListObject.DisplayName` | ✓ |
| `headerRowRange` | `ListObject.HeaderRowRange` | ✓ |
| `insertRowRange` | `ListObject.InsertRowRange` | ✗ |
| `listColumns` | `ListObject.ListColumns` | ✓ |
| `listRows` | `ListObject.ListRows` | ✓ |
| `name` | `ListObject.Name` | ✓ |
| `parent` | `ListObject.Parent` | ✓ |
| `queryTable` | `ListObject.QueryTable` | ✗ |
| `range` | `ListObject.Range` | ✓ |
| `refresh` | `ListObject.Refresh` | ✗ |
| `resize` | `ListObject.Resize` | ✗ |
| `showAutoFilter` | `ListObject.ShowAutoFilter` | ✓ |
| `showAutoFilterDropDown` | `ListObject.ShowAutoFilterDropDown` | ✗ |
| `showHeaders` | `ListObject.ShowHeaders` | ✓ |
| `showTableStyleColumnStripes` | `ListObject.ShowTableStyleColumnStripes` | ✗ |
| `showTableStyleFirstColumn` | `ListObject.ShowTableStyleFirstColumn` | ✗ |
| `showTableStyleLastColumn` | `ListObject.ShowTableStyleLastColumn` | ✗ |
| `showTableStyleRowStripes` | `ListObject.ShowTableStyleRowStripes` | ✗ |
| `showTotals` | `ListObject.ShowTotals` | ✓ |
| `sort` | `ListObject.Sort` | ✗ |
| `sourceType` | `ListObject.SourceType` | ✗ |
| `tableStyle` | `ListObject.TableStyle` | ✓ |
| `totalsRowRange` | `ListObject.TotalsRowRange` | ✓ |
| `unlink` | `ListObject.Unlink` | ✗ |
| `unlist` | `ListObject.Unlist` | ✗ |

## Excel.ListObjects

3 / 5 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `ListObjects.Add` | ✗ |
| `application` | `ListObjects.Application` | ✗ |
| `count` | `ListObjects.Count` | ✓ |
| `item` | `ListObjects.Item` | ✓ |
| `parent` | `ListObjects.Parent` | ✓ |

## Excel.ListRow

3 / 5 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `ListRow.Application` | ✗ |
| `delete` | `ListRow.Delete` | ✗ |
| `index` | `ListRow.Index` | ✓ |
| `parent` | `ListRow.Parent` | ✓ |
| `range` | `ListRow.Range` | ✓ |

## Excel.ListRows

3 / 5 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `ListRows.Add` | ✗ |
| `application` | `ListRows.Application` | ✗ |
| `count` | `ListRows.Count` | ✓ |
| `item` | `ListRows.Item` | ✓ |
| `parent` | `ListRows.Parent` | ✓ |

## Excel.Name

6 / 14 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Name.Application` | ✗ |
| `comment` | `Name.Comment` | ✗ |
| `delete` | `Name.Delete` | ✓ |
| `index` | `Name.Index` | ✗ |
| `name` | `Name.Name` | ✓ |
| `nameLocal` | `Name.NameLocal` | ✗ |
| `parent` | `Name.Parent` | ✗ |
| `refersTo` | `Name.RefersTo` | ✓ |
| `refersToLocal` | `Name.RefersToLocal` | ✗ |
| `refersToR1C1` | `Name.RefersToR1C1` | ✗ |
| `refersToR1C1Local` | `Name.RefersToR1C1Local` | ✗ |
| `refersToRange` | `Name.RefersToRange` | ✓ |
| `value` | `Name.Value` | ✓ |
| `visible` | `Name.Visible` | ✓ |

## Excel.Names

3 / 5 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `Names.Add` | ✓ |
| `application` | `Names.Application` | ✗ |
| `count` | `Names.Count` | ✓ |
| `item` | `Names.Item` | ✓ |
| `parent` | `Names.Parent` | ✗ |

## Excel.OLEFormat

2 / 6 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `activate` | `OLEFormat.Activate` | ✗ |
| `application` | `OLEFormat.Application` | ✗ |
| `object` | `OLEFormat.Object` | ✓ |
| `parent` | `OLEFormat.Parent` | ✗ |
| `progID` | `progID` | ✓ |
| `verb` | `OLEFormat.Verb` | ✗ |

## Excel.OLEObject

16 / 39 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `activate` | `OLEObject.Activate` | ✗ |
| `application` | `OLEObject.Application` | ✗ |
| `autoLoad` | `OLEObject.AutoLoad` | ✗ |
| `autoUpdate` | `OLEObject.AutoUpdate` | ✗ |
| `border` | `OLEObject.Border` | ✗ |
| `bottomRightCell` | `OLEObject.BottomRightCell` | ✓ |
| `bringToFront` | `OLEObject.BringToFront` | ✗ |
| `copy` | `OLEObject.Copy` | ✗ |
| `copyPicture` | `OLEObject.CopyPicture` | ✗ |
| `cut` | `OLEObject.Cut` | ✗ |
| `delete` | `OLEObject.Delete` | ✓ |
| `duplicate` | `OLEObject.Duplicate` | ✗ |
| `enabled` | `OLEObject.Enabled` | ✓ |
| `height` | `OLEObject.Height` | ✓ |
| `index` | `OLEObject.Index` | ✗ |
| `interior` | `OLEObject.Interior` | ✗ |
| `left` | `OLEObject.Left` | ✓ |
| `linkedCell` | `OLEObject.LinkedCell` | ✓ |
| `listFillRange` | `OLEObject.ListFillRange` | ✓ |
| `locked` | `OLEObject.Locked` | ✗ |
| `name` | `OLEObject.Name` | ✓ |
| `object` | `OLEObject.Object` | ✓ |
| `oleType` | `OLEObject.OLEType` | ✗ |
| `parent` | `OLEObject.Parent` | ✓ |
| `placement` | `OLEObject.Placement` | ✓ |
| `printObject` | `OLEObject.PrintObject` | ✗ |
| `progID` | `progID` | ✓ |
| `select` | `OLEObject.Select` | ✗ |
| `sendToBack` | `OLEObject.SendToBack` | ✗ |
| `shadow` | `OLEObject.Shadow` | ✗ |
| `shapeRange` | `OLEObject.ShapeRange` | ✗ |
| `sourceName` | `OLEObject.SourceName` | ✗ |
| `top` | `OLEObject.Top` | ✓ |
| `topLeftCell` | `OLEObject.TopLeftCell` | ✓ |
| `update` | `OLEObject.Update` | ✗ |
| `verb` | `OLEObject.Verb` | ✗ |
| `visible` | `OLEObject.Visible` | ✓ |
| `width` | `OLEObject.Width` | ✓ |
| `zOrder` | `OLEObject.ZOrder` | ✗ |

## Excel.OLEObjects

3 / 29 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `OLEObjects.Add` | ✓ |
| `application` | `OLEObjects.Application` | ✗ |
| `autoLoad` | `OLEObjects.AutoLoad` | ✗ |
| `border` | `OLEObjects.Border` | ✗ |
| `bringToFront` | `OLEObjects.BringToFront` | ✗ |
| `copy` | `OLEObjects.Copy` | ✗ |
| `copyPicture` | `OLEObjects.CopyPicture` | ✗ |
| `count` | `OLEObjects.Count` | ✓ |
| `cut` | `OLEObjects.Cut` | ✗ |
| `delete` | `OLEObjects.Delete` | ✗ |
| `duplicate` | `OLEObjects.Duplicate` | ✗ |
| `enabled` | `OLEObjects.Enabled` | ✗ |
| `height` | `OLEObjects.Height` | ✗ |
| `interior` | `OLEObjects.Interior` | ✗ |
| `item` | `OLEObjects.Item` | ✓ |
| `left` | `OLEObjects.Left` | ✗ |
| `locked` | `OLEObjects.Locked` | ✗ |
| `parent` | `OLEObjects.Parent` | ✗ |
| `placement` | `OLEObjects.Placement` | ✗ |
| `printObject` | `OLEObjects.PrintObject` | ✗ |
| `select` | `OLEObjects.Select` | ✗ |
| `sendToBack` | `OLEObjects.SendToBack` | ✗ |
| `shadow` | `OLEObjects.Shadow` | ✗ |
| `shapeRange` | `OLEObjects.ShapeRange` | ✗ |
| `sourceName` | `OLEObjects.SourceName` | ✗ |
| `top` | `OLEObjects.Top` | ✗ |
| `visible` | `OLEObjects.Visible` | ✗ |
| `width` | `OLEObjects.Width` | ✗ |
| `zOrder` | `OLEObjects.ZOrder` | ✗ |

## Excel.Outline

6 / 6 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Outline.Application` | ✓ |
| `automaticStyles` | `Outline.AutomaticStyles` | ✓ |
| `parent` | `Outline.Parent` | ✓ |
| `showLevels` | `Outline.ShowLevels` | ✓ |
| `summaryColumn` | `Outline.SummaryColumn` | ✓ |
| `summaryRow` | `Outline.SummaryRow` | ✓ |

## Excel.PageSetup

35 / 47 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `alignMarginsHeaderFooter` | `PageSetup.AlignMarginsHeaderFooter` | ✓ |
| `application` | `PageSetup.Application` | 保存なし |
| `blackAndWhite` | `PageSetup.BlackAndWhite` | ✓ |
| `bottomMargin` | `PageSetup.BottomMargin` | ✓ |
| `centerFooter` | `PageSetup.CenterFooter` | ✓ |
| `centerFooterPicture` | `PageSetup.CenterFooterPicture` | 保存なし |
| `centerHeader` | `PageSetup.CenterHeader` | ✓ |
| `centerHeaderPicture` | `PageSetup.CenterHeaderPicture` | 保存なし |
| `centerHorizontally` | `PageSetup.CenterHorizontally` | ✓ |
| `centerVertically` | `PageSetup.CenterVertically` | ✓ |
| `differentFirstPageHeaderFooter` | `PageSetup.DifferentFirstPageHeaderFooter` | ✓ |
| `draft` | `PageSetup.Draft` | ✓ |
| `evenPage` | `PageSetup.EvenPage` | 保存なし |
| `firstPage` | `PageSetup.FirstPage` | 保存なし |
| `firstPageNumber` | `PageSetup.FirstPageNumber` | ✓ |
| `fitToPagesTall` | `PageSetup.FitToPagesTall` | ✓ |
| `fitToPagesWide` | `PageSetup.FitToPagesWide` | ✓ |
| `footerMargin` | `PageSetup.FooterMargin` | ✓ |
| `headerMargin` | `PageSetup.HeaderMargin` | ✓ |
| `leftFooter` | `PageSetup.LeftFooter` | ✓ |
| `leftFooterPicture` | `PageSetup.LeftFooterPicture` | 保存なし |
| `leftHeader` | `PageSetup.LeftHeader` | ✓ |
| `leftHeaderPicture` | `PageSetup.LeftHeaderPicture` | 保存なし |
| `leftMargin` | `PageSetup.LeftMargin` | ✓ |
| `oddAndEvenPagesHeaderFooter` | `PageSetup.OddAndEvenPagesHeaderFooter` | ✓ |
| `oddPage` | `PageSetup.OddPage` | 保存なし |
| `order` | `PageSetup.Order` | ✓ |
| `orientation` | `PageSetup.Orientation` | ✓ |
| `paperSize` | `PageSetup.PaperSize` | ✓ |
| `parent` | `PageSetup.Parent` | 保存なし |
| `printArea` | `PageSetup.PrintArea` | ✓ |
| `printComments` | `PageSetup.PrintComments` | ✓ |
| `printErrors` | `PageSetup.PrintErrors` | ✓ |
| `printGridlines` | `PageSetup.PrintGridlines` | ✓ |
| `printHeadings` | `PageSetup.PrintHeadings` | ✓ |
| `printNotes` | `PageSetup.PrintNotes` | ✓ |
| `printQuality` | `PageSetup.PrintQuality` | 保存なし |
| `printTitleColumns` | `PageSetup.PrintTitleColumns` | ✓ |
| `printTitleRows` | `PageSetup.PrintTitleRows` | ✓ |
| `rightFooter` | `PageSetup.RightFooter` | ✓ |
| `rightFooterPicture` | `PageSetup.RightFooterPicture` | 保存なし |
| `rightHeader` | `PageSetup.RightHeader` | ✓ |
| `rightHeaderPicture` | `PageSetup.RightHeaderPicture` | 保存なし |
| `rightMargin` | `PageSetup.RightMargin` | ✓ |
| `scaleWithDocHeaderFooter` | `PageSetup.ScaleWithDocHeaderFooter` | ✓ |
| `topMargin` | `PageSetup.TopMargin` | ✓ |
| `zoom` | `PageSetup.Zoom` | ✓ |

## Excel.Phonetic

9 / 10 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `alignment` | `Phonetic.Alignment` | ✓ |
| `application` | `Phonetic.Application` | ✗ |
| `characterType` | `Phonetic.CharacterType` | ✓ |
| `delete` | `Phonetic.Delete` | ✓ |
| `font` | `Phonetic.Font` | ✓ |
| `length` | `Phonetic.Length` | ✓ |
| `parent` | `Phonetic.Parent` | ✓ |
| `start` | `Phonetic.Start` | ✓ |
| `text` | `Phonetic.Text` | ✓ |
| `visible` | `Phonetic.Visible` | ✓ |

## Excel.Phonetics

7 / 13 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `Phonetics.Add` | ✓ |
| `alignment` | `Phonetics.Alignment` | ✗ |
| `application` | `Phonetics.Application` | ✗ |
| `characterType` | `Phonetics.CharacterType` | ✗ |
| `count` | `Phonetics.Count` | ✓ |
| `delete` | `Phonetics.Delete` | ✓ |
| `font` | `Phonetics.Font` | ✓ |
| `item` | `Phonetics.Item` | ✓ |
| `length` | `Phonetics.Length` | ✗ |
| `parent` | `Phonetics.Parent` | ✓ |
| `start` | `Phonetics.Start` | ✗ |
| `text` | `Phonetics.Text` | ✗ |
| `visible` | `Phonetics.Visible` | ✓ |

## Excel.PivotCache

6 / 11 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `PivotCache.Application` | ✗ |
| `createPivotTable` | `PivotCache.CreatePivotTable` | ✓ |
| `index` | `PivotCache.Index` | ✓ |
| `missingItemsLimit` | `PivotCache.MissingItemsLimit` | ✗ |
| `parent` | `PivotCache.Parent` | ✓ |
| `recordCount` | `PivotCache.RecordCount` | ✗ |
| `refresh` | `PivotCache.Refresh` | ✓ |
| `refreshDate` | `PivotCache.RefreshDate` | ✗ |
| `refreshOnFileOpen` | `PivotCache.RefreshOnFileOpen` | ✗ |
| `sourceData` | `PivotCache.SourceData` | ✓ |
| `sourceType` | `PivotCache.SourceType` | ✓ |

## Excel.PivotCaches

4 / 5 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `PivotCaches.Application` | ✗ |
| `count` | `PivotCaches.Count` | ✓ |
| `create` | `PivotCaches.Create` | ✓ |
| `item` | `PivotCaches.Item` | ✓ |
| `parent` | `PivotCaches.Parent` | ✓ |

## Excel.PivotField

17 / 29 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `PivotField.Application` | ✗ |
| `autoSort` | `PivotField.AutoSort` | ✓ |
| `autoSortOrder` | `PivotField.AutoSortOrder` | ✓ |
| `baseField` | `PivotField.BaseField` | ✗ |
| `baseItem` | `PivotField.BaseItem` | ✗ |
| `calculation` | `PivotField.Calculation` | ✗ |
| `caption` | `PivotField.Caption` | ✓ |
| `clearAllFilters` | `PivotField.ClearAllFilters` | ✓ |
| `clearManualFilter` | `PivotField.ClearManualFilter` | ✗ |
| `currentPage` | `PivotField.CurrentPage` | ✓ |
| `dataRange` | `PivotField.DataRange` | ✗ |
| `enableMultiplePageItems` | `PivotField.EnableMultiplePageItems` | ✗ |
| `function` | `PivotField.Function` | ✓ |
| `hiddenItems` | `PivotField.HiddenItems` | ✓ |
| `labelRange` | `PivotField.LabelRange` | ✗ |
| `layoutBlankLine` | `PivotField.LayoutBlankLine` | ✗ |
| `layoutForm` | `PivotField.LayoutForm` | ✗ |
| `name` | `PivotField.Name` | ✓ |
| `numberFormat` | `PivotField.NumberFormat` | ✓ |
| `orientation` | `PivotField.Orientation` | ✓ |
| `parent` | `PivotField.Parent` | ✓ |
| `pivotFilters` | `PivotField.PivotFilters` | ✗ |
| `pivotItems` | `PivotField.PivotItems` | ✓ |
| `position` | `PivotField.Position` | ✓ |
| `repeatLabels` | `PivotField.RepeatLabels` | ✗ |
| `sourceName` | `PivotField.SourceName` | ✓ |
| `subtotals` | `PivotField.Subtotals` | ✓ |
| `value` | `PivotField.Value` | ✓ |
| `visibleItems` | `PivotField.VisibleItems` | ✓ |

## Excel.PivotFields

3 / 4 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `PivotFields.Application` | ✗ |
| `count` | `PivotFields.Count` | ✓ |
| `item` | `PivotFields.Item` | ✓ |
| `parent` | `PivotFields.Parent` | ✓ |

## Excel.PivotItem

7 / 12 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `PivotItem.Application` | ✗ |
| `caption` | `PivotItem.Caption` | ✓ |
| `dataRange` | `PivotItem.DataRange` | ✗ |
| `delete` | `PivotItem.Delete` | ✗ |
| `labelRange` | `PivotItem.LabelRange` | ✗ |
| `name` | `PivotItem.Name` | ✓ |
| `parent` | `PivotItem.Parent` | ✓ |
| `position` | `PivotItem.Position` | ✓ |
| `showDetail` | `PivotItem.ShowDetail` | ✗ |
| `sourceName` | `PivotItem.SourceName` | ✓ |
| `value` | `PivotItem.Value` | ✓ |
| `visible` | `PivotItem.Visible` | ✓ |

## Excel.PivotItems

3 / 5 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `PivotItems.Add` | ✗ |
| `application` | `PivotItems.Application` | ✗ |
| `count` | `PivotItems.Count` | ✓ |
| `item` | `PivotItems.Item` | ✓ |
| `parent` | `PivotItems.Parent` | ✓ |

## Excel.PivotTable

25 / 43 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `addDataField` | `PivotTable.AddDataField` | ✓ |
| `addFields` | `PivotTable.AddFields` | ✓ |
| `application` | `PivotTable.Application` | ✗ |
| `changePivotCache` | `PivotTable.ChangePivotCache` | ✗ |
| `clearTable` | `PivotTable.ClearTable` | ✓ |
| `columnFields` | `PivotTable.ColumnFields` | ✓ |
| `columnGrand` | `PivotTable.ColumnGrand` | ✓ |
| `columnRange` | `PivotTable.ColumnRange` | ✗ |
| `compactLayoutColumnHeader` | `PivotTable.CompactLayoutColumnHeader` | ✗ |
| `compactLayoutRowHeader` | `PivotTable.CompactLayoutRowHeader` | ✗ |
| `dataBodyRange` | `PivotTable.DataBodyRange` | ✓ |
| `dataFields` | `PivotTable.DataFields` | ✓ |
| `dataLabelRange` | `PivotTable.DataLabelRange` | ✗ |
| `dataPivotField` | `PivotTable.DataPivotField` | ✗ |
| `grandTotalName` | `PivotTable.GrandTotalName` | ✗ |
| `hiddenFields` | `PivotTable.HiddenFields` | ✓ |
| `location` | `PivotTable.Location` | ✓ |
| `manualUpdate` | `PivotTable.ManualUpdate` | ✓ |
| `name` | `PivotTable.Name` | ✓ |
| `pageFields` | `PivotTable.PageFields` | ✓ |
| `pageRange` | `PivotTable.PageRange` | ✗ |
| `parent` | `PivotTable.Parent` | ✓ |
| `pivotCache` | `PivotTable.PivotCache` | ✓ |
| `pivotFields` | `PivotTable.PivotFields` | ✓ |
| `pivotSelect` | `PivotTable.PivotSelect` | ✗ |
| `refreshTable` | `PivotTable.RefreshTable` | ✓ |
| `repeatAllLabels` | `PivotTable.RepeatAllLabels` | ✗ |
| `rowAxisLayout` | `PivotTable.RowAxisLayout` | ✓ |
| `rowFields` | `PivotTable.RowFields` | ✓ |
| `rowGrand` | `PivotTable.RowGrand` | ✓ |
| `rowRange` | `PivotTable.RowRange` | ✗ |
| `showPages` | `PivotTable.ShowPages` | ✗ |
| `showTableStyleColumnHeaders` | `PivotTable.ShowTableStyleColumnHeaders` | ✗ |
| `showTableStyleColumnStripes` | `PivotTable.ShowTableStyleColumnStripes` | ✗ |
| `showTableStyleLastColumn` | `PivotTable.ShowTableStyleLastColumn` | ✗ |
| `showTableStyleRowHeaders` | `PivotTable.ShowTableStyleRowHeaders` | ✗ |
| `showTableStyleRowStripes` | `PivotTable.ShowTableStyleRowStripes` | ✗ |
| `sourceData` | `PivotTable.SourceData` | ✓ |
| `tableRange1` | `PivotTable.TableRange1` | ✓ |
| `tableRange2` | `PivotTable.TableRange2` | ✓ |
| `tableStyle2` | `PivotTable.TableStyle2` | ✓ |
| `value` | `PivotTable.Value` | ✓ |
| `visibleFields` | `PivotTable.VisibleFields` | ✓ |

## Excel.PivotTables

4 / 5 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `PivotTables.Add` | ✓ |
| `application` | `PivotTables.Application` | ✗ |
| `count` | `PivotTables.Count` | ✓ |
| `item` | `PivotTables.Item` | ✓ |
| `parent` | `PivotTables.Parent` | ✓ |

## Excel.Range

105 / 136 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `activate` | `Range.Activate` | ✓ |
| `addComment` | `Range.AddComment` | ✓ |
| `addCommentThreaded` | `Range.AddCommentThreaded` | ✓ |
| `addIndent` | `Range.AddIndent` | ✗ |
| `address` | `Range.Address` | ✓ |
| `addressLocal` | `Range.AddressLocal` | ✓ |
| `advancedFilter` | `Range.AdvancedFilter` | ✓ |
| `application` | `Range.Application` | ✓ |
| `areas` | `Range.Areas` | ✓ |
| `autoFill` | `Range.AutoFill` | ✓ |
| `autoFilter` | `Range.AutoFilter` | ✓ |
| `autoFit` | `Range.AutoFit` | ✓ |
| `borderAround` | `Range.BorderAround` | ✓ |
| `borders` | `Range.Borders` | ✓ |
| `calculate` | `Range.Calculate` | ✓ |
| `cells` | `Range.Cells` | ✓ |
| `characters` | `Range.Characters` | ✓ |
| `checkSpelling` | `Range.CheckSpelling` | ✗ |
| `clear` | `Range.Clear` | ✓ |
| `clearComments` | `Range.ClearComments` | ✓ |
| `clearContents` | `Range.ClearContents` | ✓ |
| `clearFormats` | `Range.ClearFormats` | ✓ |
| `clearHyperlinks` | `Range.ClearHyperlinks` | ✓ |
| `clearNotes` | `Range.ClearNotes` | ✗ |
| `clearOutline` | `Range.ClearOutline` | ✓ |
| `column` | `Range.Column` | ✓ |
| `columnDifferences` | `Range.ColumnDifferences` | ✗ |
| `columns` | `Range.Columns` | ✓ |
| `columnWidth` | `Range.ColumnWidth` | ✓ |
| `comment` | `Range.Comment` | ✓ |
| `commentThreaded` | `Range.CommentThreaded` | ✓ |
| `copy` | `Range.Copy` | ✓ |
| `copyFromRecordset` | `Range.CopyFromRecordset` | ✗ |
| `copyPicture` | `Range.CopyPicture` | ✗ |
| `count` | `Range.CountLarge` | ✓ |
| `countLarge` | `Range.CountLarge` | ✓ |
| `currentArray` | `Range.CurrentArray` | ✗ |
| `currentRegion` | `Range.CurrentRegion` | ✓ |
| `cut` | `Range.Cut` | ✓ |
| `delete` | `Range.Delete` | ✓ |
| `dependents` | `Range.Dependents` | ✗ |
| `directDependents` | `Range.DirectDependents` | ✗ |
| `directPrecedents` | `Range.DirectPrecedents` | ✗ |
| `dirty` | `Range.Dirty` | ✗ |
| `displayFormat` | `Range.DisplayFormat` | ✓ |
| `end` | `Range.End` | ✓ |
| `entireColumn` | `Range.EntireColumn` | ✓ |
| `entireRow` | `Range.EntireRow` | ✓ |
| `exportAsFixedFormat` | `Range.ExportAsFixedFormat` | ✗ |
| `fillDown` | `Range.FillDown` | ✓ |
| `fillLeft` | `Range.FillLeft` | ✓ |
| `fillRight` | `Range.FillRight` | ✓ |
| `fillUp` | `Range.FillUp` | ✓ |
| `find` | `Range.Find` | ✓ |
| `findNext` | `Range.FindNext` | ✓ |
| `findPrevious` | `Range.FindPrevious` | ✓ |
| `font` | `Range.Font` | ✓ |
| `formatConditions` | `Range.FormatConditions` | ✓ |
| `formula` | `Range.Formula` | ✓ |
| `formula2` | `Range.Formula2` | ✓ |
| `formulaArray` | `Range.FormulaArray` | ✗ |
| `formulaHidden` | `Range.FormulaHidden` | ✓ |
| `formulaLocal` | `Range.FormulaLocal` | ✓ |
| `formulaR1C1` | `Range.FormulaR1C1` | ✓ |
| `formulaR1C1Local` | `Range.FormulaR1C1Local` | ✗ |
| `group` | `Range.Group` | ✓ |
| `hasArray` | `Range.HasArray` | ✗ |
| `hasFormula` | `Range.HasFormula` | ✓ |
| `height` | `Range.Height` | ✓ |
| `hidden` | `Range.Hidden` | ✓ |
| `horizontalAlignment` | `Range.HorizontalAlignment` | ✓ |
| `hyperlinks` | `Range.Hyperlinks` | ✓ |
| `id` | `Range.ID` | ✗ |
| `indentLevel` | `Range.IndentLevel` | ✓ |
| `insert` | `Range.Insert` | ✓ |
| `interior` | `Range.Interior` | ✓ |
| `item` | `Range.Item` | ✓ |
| `justify` | `Range.Justify` | ✗ |
| `left` | `Range.Left` | ✓ |
| `listObject` | `Range.ListObject` | ✓ |
| `locked` | `Range.Locked` | ✓ |
| `merge` | `Range.Merge` | ✓ |
| `mergeArea` | `Range.MergeArea` | ✓ |
| `mergeCells` | `Range.MergeCells` | ✓ |
| `name` | `Range.Name` | ✗ |
| `next` | `Range.Next` | ✗ |
| `noteText` | `Range.NoteText` | ✗ |
| `numberFormat` | `Range.NumberFormat` | ✓ |
| `numberFormatLocal` | `Range.NumberFormatLocal` | ✓ |
| `offset` | `Range.Offset` | ✓ |
| `orientation` | `Range.Orientation` | ✓ |
| `outlineLevel` | `Range.OutlineLevel` | ✓ |
| `pageBreak` | `Range.PageBreak` | ✓ |
| `parent` | `Range.Parent` | ✓ |
| `pasteSpecial` | `Range.PasteSpecial` | ✓ |
| `phonetic` | `Range.Phonetic` | ✓ |
| `phonetics` | `Range.Phonetics` | ✓ |
| `pivotTable` | `Range.PivotTable` | ✓ |
| `precedents` | `Range.Precedents` | ✗ |
| `prefixCharacter` | `Range.PrefixCharacter` | ✗ |
| `previous` | `Range.Previous` | ✗ |
| `printOut` | `Range.PrintOut` | ✗ |
| `printPreview` | `Range.PrintPreview` | ✗ |
| `queryTable` | `Range.QueryTable` | ✗ |
| `range` | `Range.Range` | ✓ |
| `removeDuplicates` | `Range.RemoveDuplicates` | ✓ |
| `removeSubtotal` | `Range.RemoveSubtotal` | ✗ |
| `replace` | `Range.Replace` | ✓ |
| `resize` | `Range.Resize` | ✓ |
| `row` | `Range.Row` | ✓ |
| `rowDifferences` | `Range.RowDifferences` | ✗ |
| `rowHeight` | `Range.RowHeight` | ✓ |
| `rows` | `Range.Rows` | ✓ |
| `select` | `Range.Select` | ✓ |
| `setPhonetic` | `Range.SetPhonetic` | ✓ |
| `show` | `Range.Show` | ✓ |
| `showDetail` | `Range.ShowDetail` | ✓ |
| `shrinkToFit` | `Range.ShrinkToFit` | ✓ |
| `sort` | `Range.Sort` | ✓ |
| `specialCells` | `Range.SpecialCells` | ✓ |
| `style` | `Range.Style` | ✓ |
| `subtotal` | `Range.Subtotal` | ✗ |
| `text` | `Range.Text` | ✓ |
| `textToColumns` | `Range.TextToColumns` | ✓ |
| `top` | `Range.Top` | ✓ |
| `ungroup` | `Range.Ungroup` | ✓ |
| `unMerge` | `Range.UnMerge` | ✓ |
| `useStandardHeight` | `Range.UseStandardHeight` | ✗ |
| `useStandardWidth` | `Range.UseStandardWidth` | ✗ |
| `validation` | `Range.Validation` | ✓ |
| `value` | `Range.Value` | ✓ |
| `value2` | `Range.Value2` | ✓ |
| `verticalAlignment` | `Range.VerticalAlignment` | ✓ |
| `width` | `Range.Width` | ✓ |
| `worksheet` | `Range.Worksheet` | ✓ |
| `wrapText` | `Range.WrapText` | ✓ |

## Excel.Series

6 / 63 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Series.Application` | ✗ |
| `applyDataLabels` | `Series.ApplyDataLabels` | ✗ |
| `applyPictToEnd` | `Series.ApplyPictToEnd` | ✗ |
| `applyPictToFront` | `Series.ApplyPictToFront` | ✗ |
| `applyPictToSides` | `Series.ApplyPictToSides` | ✗ |
| `axisGroup` | `Series.AxisGroup` | ✗ |
| `barShape` | `Series.BarShape` | ✗ |
| `bubbleSizes` | `Series.BubbleSizes` | ✗ |
| `chartType` | `Series.ChartType` | ✗ |
| `clearFormats` | `Series.ClearFormats` | ✗ |
| `copy` | `Series.Copy` | ✗ |
| `dataLabels` | `Series.DataLabels` | ✗ |
| `delete` | `Series.Delete` | ✓ |
| `errorBar` | `Series.ErrorBar` | ✗ |
| `errorBars` | `Series.ErrorBars` | ✗ |
| `explosion` | `Series.Explosion` | ✗ |
| `format` | `Series.Format` | ✗ |
| `formula` | `Series.Formula` | ✓ |
| `formulaLocal` | `Series.FormulaLocal` | ✗ |
| `formulaR1C1` | `Series.FormulaR1C1` | ✗ |
| `formulaR1C1Local` | `Series.FormulaR1C1Local` | ✗ |
| `geoMappingLevel` | `Series.GeoMappingLevel` | ✗ |
| `geoProjectionType` | `Series.GeoProjectionType` | ✗ |
| `getProperty` | `Series.GetProperty` | ✗ |
| `has3DEffect` | `Series.Has3DEffect` | ✗ |
| `hasDataLabels` | `Series.HasDataLabels` | ✗ |
| `hasErrorBars` | `Series.HasErrorBars` | ✗ |
| `hasLeaderLines` | `Series.HasLeaderLines` | ✗ |
| `invertColor` | `Series.InvertColor` | ✗ |
| `invertColorIndex` | `Series.InvertColorIndex` | ✗ |
| `invertIfNegative` | `Series.InvertIfNegative` | ✗ |
| `isFiltered` | `Series.IsFiltered` | ✗ |
| `leaderLines` | `Series.LeaderLines` | ✗ |
| `markerBackgroundColor` | `Series.MarkerBackgroundColor` | ✗ |
| `markerBackgroundColorIndex` | `Series.MarkerBackgroundColorIndex` | ✗ |
| `markerForegroundColor` | `Series.MarkerForegroundColor` | ✗ |
| `markerForegroundColorIndex` | `Series.MarkerForegroundColorIndex` | ✗ |
| `markerSize` | `Series.MarkerSize` | ✗ |
| `markerStyle` | `Series.MarkerStyle` | ✗ |
| `name` | `Series.Name` | ✓ |
| `parent` | `Series.Parent` | ✗ |
| `parentDataLabelOption` | `Series.ParentDataLabelOption` | ✗ |
| `paste` | `Series.Paste` | ✗ |
| `pictureType` | `Series.PictureType` | ✗ |
| `pictureUnit2` | `Series.PictureUnit2` | ✗ |
| `plotColorIndex` | `Series.PlotColorIndex` | ✗ |
| `plotOrder` | `Series.PlotOrder` | ✓ |
| `points` | `Series.Points` | ✗ |
| `quartileCalculationInclusiveMedian` | `Series.QuartileCalculationInclusiveMedian` | ✗ |
| `regionLabelOption` | `Series.RegionLabelOption` | ✗ |
| `select` | `Series.Select` | ✗ |
| `seriesColorGradientStyle` | `Series.SeriesColorGradientStyle` | ✗ |
| `seriesColorMaxGradientStop` | `Series.SeriesColorMaxGradientStop` | ✗ |
| `seriesColorMidGradientStop` | `Series.SeriesColorMidGradientStop` | ✗ |
| `seriesColorMinGradientStop` | `Series.SeriesColorMinGradientStop` | ✗ |
| `setProperty` | `Series.SetProperty` | ✗ |
| `shadow` | `Series.Shadow` | ✗ |
| `smooth` | `Series.Smooth` | ✗ |
| `trendlines` | `Series.Trendlines` | ✗ |
| `type` | `Series.Type` | ✗ |
| `values` | `Series.Values` | ✓ |
| `valueSortOrder` | `Series.ValueSortOrder` | ✗ |
| `xValues` | `Series.XValues` | ✓ |

## Excel.SeriesCollection

2 / 8 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `SeriesCollection.Add` | ✗ |
| `application` | `SeriesCollection.Application` | ✗ |
| `count` | `SeriesCollection.Count` | ✓ |
| `extend` | `SeriesCollection.Extend` | ✗ |
| `item` | `SeriesCollection.Item` | ✓ |
| `newSeries` | `SeriesCollection.NewSeries` | ✗ |
| `parent` | `SeriesCollection.Parent` | ✗ |
| `paste` | `SeriesCollection.Paste` | ✗ |

## Excel.Shape

32 / 47 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `alternativeText` | `Shape.AlternativeText` | ✗ |
| `application` | `Shape.Application` | ✗ |
| `autoShapeType` | `Shape.AutoShapeType` | ✓ |
| `bottomRightCell` | `Shape.BottomRightCell` | ✓ |
| `chart` | `Shape.Chart` | ✓ |
| `connector` | `Shape.Connector` | ✓ |
| `controlFormat` | `Shape.ControlFormat` | ✓ |
| `copy` | `Shape.Copy` | ✗ |
| `copyPicture` | `Shape.CopyPicture` | ✗ |
| `cut` | `Shape.Cut` | ✗ |
| `delete` | `Shape.Delete` | ✓ |
| `duplicate` | `Shape.Duplicate` | ✗ |
| `fill` | `Shape.Fill` | ✓ |
| `groupItems` | `Shape.GroupItems` | ✓ |
| `hasChart` | `Shape.HasChart` | ✓ |
| `height` | `Shape.Height` | ✓ |
| `horizontalFlip` | `Shape.HorizontalFlip` | ✓ |
| `hyperlink` | `Shape.Hyperlink` | ✗ |
| `id` | `Shape.ID` | ✗ |
| `incrementLeft` | `Shape.IncrementLeft` | ✓ |
| `incrementRotation` | `Shape.IncrementRotation` | ✓ |
| `incrementTop` | `Shape.IncrementTop` | ✓ |
| `left` | `Shape.Left` | ✓ |
| `line` | `Shape.Line` | ✓ |
| `lockAspectRatio` | `Shape.LockAspectRatio` | ✗ |
| `locked` | `Shape.Locked` | ✗ |
| `name` | `Shape.Name` | ✓ |
| `oleFormat` | `Shape.OLEFormat` | ✓ |
| `onAction` | `Shape.OnAction` | ✓ |
| `parent` | `Shape.Parent` | ✓ |
| `placement` | `Shape.Placement` | ✓ |
| `rotation` | `Shape.Rotation` | ✓ |
| `scaleHeight` | `Shape.ScaleHeight` | ✗ |
| `scaleWidth` | `Shape.ScaleWidth` | ✗ |
| `select` | `Shape.Select` | ✗ |
| `textFrame` | `Shape.TextFrame` | ✓ |
| `textFrame2` | `Shape.TextFrame2` | ✓ |
| `title` | `Shape.Title` | ✗ |
| `top` | `Shape.Top` | ✓ |
| `topLeftCell` | `Shape.TopLeftCell` | ✓ |
| `type` | `Shape.Type` | ✓ |
| `ungroup` | `Shape.Ungroup` | ✗ |
| `verticalFlip` | `Shape.VerticalFlip` | ✓ |
| `visible` | `Shape.Visible` | ✓ |
| `width` | `Shape.Width` | ✓ |
| `zOrder` | `Shape.ZOrder` | ✓ |
| `zOrderPosition` | `Shape.ZOrderPosition` | ✓ |

## Excel.Shapes

8 / 12 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `addChart2` | `Shapes.AddChart2` | ✓ |
| `addFormControl` | `Shapes.AddFormControl` | ✓ |
| `addLine` | `Shapes.AddLine` | ✓ |
| `addPicture` | `Shapes.AddPicture` | ✓ |
| `addShape` | `Shapes.AddShape` | ✓ |
| `addTextbox` | `Shapes.AddTextbox` | ✓ |
| `application` | `Shapes.Application` | ✗ |
| `count` | `Shapes.Count` | ✓ |
| `item` | `Shapes.Item` | ✓ |
| `parent` | `Shapes.Parent` | ✗ |
| `range` | `Shapes.Range` | ✗ |
| `selectAll` | `Shapes.SelectAll` | ✗ |

## Excel.Sheets

9 / 13 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `Sheets.Add` | ✓ |
| `application` | `Sheets.Application` | ✓ |
| `copy` | `Sheets.Copy` | ✓ |
| `count` | `Sheets.Count` | ✓ |
| `delete` | `Sheets.Delete` | ✓ |
| `fillAcrossSheets` | `Sheets.FillAcrossSheets` | ✗ |
| `item` | `Sheets.Item` | ✓ |
| `move` | `Sheets.Move` | ✓ |
| `parent` | `Sheets.Parent` | ✓ |
| `printOut` | `Sheets.PrintOut` | ✗ |
| `printPreview` | `Sheets.PrintPreview` | ✗ |
| `select` | `Sheets.Select` | ✓ |
| `visible` | `Sheets.Visible` | ✗ |

## Excel.Sort

4 / 10 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Sort.Application` | ✗ |
| `apply` | `Sort.Apply` | ✓ |
| `header` | `Sort.Header` | ✗ |
| `matchCase` | `Sort.MatchCase` | ✗ |
| `orientation` | `Sort.Orientation` | ✗ |
| `parent` | `Sort.Parent` | ✗ |
| `rng` | `Sort.Rng` | ✓ |
| `setRange` | `Sort.SetRange` | ✓ |
| `sortFields` | `Sort.SortFields` | ✓ |
| `sortMethod` | `Sort.SortMethod` | ✗ |

## Excel.SortField

9 / 12 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `SortField.Application` | ✗ |
| `customOrder` | `SortField.CustomOrder` | ✗ |
| `dataOption` | `SortField.DataOption` | ✓ |
| `delete` | `SortField.Delete` | ✓ |
| `key` | `SortField.Key` | ✓ |
| `modifyKey` | `SortField.ModifyKey` | ✓ |
| `order` | `SortField.Order` | ✓ |
| `parent` | `SortField.Parent` | ✗ |
| `priority` | `SortField.Priority` | ✓ |
| `setIcon` | `SortField.SetIcon` | ✓ |
| `sortOn` | `SortField.SortOn` | ✓ |
| `sortOnValue` | `SortField.SortOnValue` | ✓ |

## Excel.SortFields

5 / 7 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `SortFields.Add` | ✓ |
| `add2` | `SortFields.Add2` | ✓ |
| `application` | `SortFields.Application` | ✗ |
| `clear` | `SortFields.Clear` | ✓ |
| `count` | `SortFields.Count` | ✓ |
| `item` | `SortFields.Item` | ✓ |
| `parent` | `SortFields.Parent` | ✗ |

## Excel.Tab

1 / 6 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Tab.Application` | 保存なし |
| `color` | `Tab.Color` | ✓ |
| `colorIndex` | `Tab.ColorIndex` | 保存なし |
| `parent` | `Tab.Parent` | 保存なし |
| `themeColor` | `Tab.ThemeColor` | 保存なし |
| `tintAndShade` | `Tab.TintAndShade` | 保存なし |

## Excel.VPageBreak

7 / 7 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `VPageBreak.Application` | ✓ |
| `delete` | `VPageBreak.Delete` | ✓ |
| `dragOff` | `VPageBreak.DragOff` | ✓ |
| `extent` | `VPageBreak.Extent` | ✓ |
| `location` | `VPageBreak.Location` | ✓ |
| `parent` | `VPageBreak.Parent` | ✓ |
| `type` | `VPageBreak.Type` | ✓ |

## Excel.VPageBreaks

5 / 5 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `VPageBreaks.Add` | ✓ |
| `application` | `VPageBreaks.Application` | ✓ |
| `count` | `VPageBreaks.Count` | ✓ |
| `item` | `VPageBreaks.Item` | ✓ |
| `parent` | `VPageBreaks.Parent` | ✓ |

## Excel.Validation

18 / 20 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `Validation.Add` | ✓ |
| `alertStyle` | `Validation.AlertStyle` | ✓ |
| `application` | `Validation.Application` | ✗ |
| `delete` | `Validation.Delete` | ✓ |
| `errorMessage` | `Validation.ErrorMessage` | ✓ |
| `errorTitle` | `Validation.ErrorTitle` | ✓ |
| `formula1` | `Validation.Formula1` | ✓ |
| `formula2` | `Validation.Formula2` | ✓ |
| `ignoreBlank` | `Validation.IgnoreBlank` | ✓ |
| `imeMode` | `Validation.IMEMode` | ✓ |
| `inCellDropdown` | `Validation.InCellDropdown` | ✓ |
| `inputMessage` | `Validation.InputMessage` | ✓ |
| `inputTitle` | `Validation.InputTitle` | ✓ |
| `modify` | `Validation.Modify` | ✓ |
| `operator` | `Validation.Operator` | ✓ |
| `parent` | `Validation.Parent` | ✓ |
| `showError` | `Validation.ShowError` | ✓ |
| `showInput` | `Validation.ShowInput` | ✓ |
| `type` | `Validation.Type` | ✓ |
| `value` | `Validation.Value` | ✗ |

## Excel.Window

36 / 55 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `activate` | `Window.Activate` | ✓ |
| `activateNext` | `Window.ActivateNext` | ✗ |
| `activatePrevious` | `Window.ActivatePrevious` | ✗ |
| `activeCell` | `Window.ActiveCell` | ✓ |
| `activeChart` | `Window.ActiveChart` | ✗ |
| `activeSheet` | `Window.ActiveSheet` | ✓ |
| `application` | `Window.Application` | ✓ |
| `caption` | `Window.Caption` | ✓ |
| `close` | `Window.Close` | ✓ |
| `displayFormulas` | `Window.DisplayFormulas` | ✗ |
| `displayGridlines` | `Window.DisplayGridlines` | ✓ |
| `displayHeadings` | `Window.DisplayHeadings` | ✓ |
| `displayHorizontalScrollBar` | `Window.DisplayHorizontalScrollBar` | ✓ |
| `displayOutline` | `Window.DisplayOutline` | ✓ |
| `displayVerticalScrollBar` | `Window.DisplayVerticalScrollBar` | ✓ |
| `displayWorkbookTabs` | `Window.DisplayWorkbookTabs` | ✓ |
| `displayZeros` | `Window.DisplayZeros` | ✓ |
| `enableResize` | `Window.EnableResize` | ✓ |
| `freezePanes` | `Window.FreezePanes` | ✓ |
| `gridlineColor` | `Window.GridlineColor` | ✓ |
| `gridlineColorIndex` | `Window.GridlineColorIndex` | ✓ |
| `height` | `Window.Height` | ✗ |
| `hwnd` | `Window.Hwnd` | ✗ |
| `index` | `Window.Index` | ✓ |
| `largeScroll` | `Window.LargeScroll` | ✗ |
| `left` | `Window.Left` | ✗ |
| `newWindow` | `Window.NewWindow` | ✗ |
| `parent` | `Window.Parent` | ✓ |
| `pointsToScreenPixelsX` | `Window.PointsToScreenPixelsX` | ✗ |
| `pointsToScreenPixelsY` | `Window.PointsToScreenPixelsY` | ✗ |
| `rangeFromPoint` | `Window.RangeFromPoint` | ✗ |
| `rangeSelection` | `Window.RangeSelection` | ✓ |
| `scrollColumn` | `Window.ScrollColumn` | ✓ |
| `scrollIntoView` | `Window.ScrollIntoView` | ✗ |
| `scrollRow` | `Window.ScrollRow` | ✓ |
| `selectedSheets` | `Window.SelectedSheets` | ✗ |
| `selection` | `Window.Selection` | ✓ |
| `smallScroll` | `Window.SmallScroll` | ✓ |
| `split` | `Window.Split` | ✓ |
| `splitColumn` | `Window.SplitColumn` | ✓ |
| `splitHorizontal` | `Window.SplitHorizontal` | ✓ |
| `splitRow` | `Window.SplitRow` | ✓ |
| `splitVertical` | `Window.SplitVertical` | ✓ |
| `tabRatio` | `Window.TabRatio` | ✓ |
| `top` | `Window.Top` | ✗ |
| `type` | `Window.Type` | ✓ |
| `usableHeight` | `Window.UsableHeight` | ✗ |
| `usableWidth` | `Window.UsableWidth` | ✗ |
| `view` | `Window.View` | ✓ |
| `visible` | `Window.Visible` | ✓ |
| `visibleRange` | `Window.VisibleRange` | ✗ |
| `width` | `Window.Width` | ✗ |
| `windowNumber` | `Window.WindowNumber` | ✓ |
| `windowState` | `Window.WindowState` | ✓ |
| `zoom` | `Window.Zoom` | ✓ |

## Excel.Windows

3 / 5 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `Windows.Application` | ✓ |
| `arrange` | `Windows.Arrange` | ✗ |
| `count` | `Windows.Count` | ✓ |
| `item` | `Windows.Item` | ✓ |
| `parent` | `Windows.Parent` | ✗ |

## Excel.Workbook

32 / 61 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `activate` | `Workbook.Activate` | ✓ |
| `activeChart` | `Workbook.ActiveChart` | ✗ |
| `activeSheet` | `Workbook.ActiveSheet` | ✓ |
| `application` | `Workbook.Application` | ✓ |
| `autoSaveOn` | `Workbook.AutoSaveOn` | ✗ |
| `breakLink` | `Workbook.BreakLink` | ✓ |
| `builtinDocumentProperties` | `Workbook.BuiltinDocumentProperties` | ✗ |
| `changeFileAccess` | `Workbook.ChangeFileAccess` | ✗ |
| `changeLink` | `Workbook.ChangeLink` | ✓ |
| `charts` | `Workbook.Charts` | ✗ |
| `checkCompatibility` | `Workbook.CheckCompatibility` | ✗ |
| `close` | `Workbook.Close` | ✓ |
| `codeName` | `Workbook.CodeName` | ✓ |
| `colors` | `Workbook.Colors` | ✗ |
| `connections` | `Workbook.Connections` | ✗ |
| `customDocumentProperties` | `Workbook.CustomDocumentProperties` | ✗ |
| `date1904` | `Workbook.Date1904` | ✗ |
| `deleteNumberFormat` | `Workbook.DeleteNumberFormat` | ✗ |
| `exportAsFixedFormat` | `Workbook.ExportAsFixedFormat` | ✗ |
| `fileFormat` | `Workbook.FileFormat` | ✓ |
| `followHyperlink` | `Workbook.FollowHyperlink` | ✓ |
| `fullName` | `Workbook.FullName` | ✓ |
| `hasPassword` | `Workbook.HasPassword` | ✗ |
| `hasVBProject` | `Workbook.HasVBProject` | ✗ |
| `iconSets` | `Workbook.IconSets` | ✓ |
| `isAddin` | `Workbook.IsAddin` | ✗ |
| `linkInfo` | `Workbook.LinkInfo` | ✓ |
| `linkSources` | `Workbook.LinkSources` | ✓ |
| `multiUserEditing` | `Workbook.MultiUserEditing` | ✗ |
| `name` | `Workbook.Name` | ✓ |
| `names` | `Workbook.Names` | ✓ |
| `newWindow` | `Workbook.NewWindow` | Excel |
| `parent` | `Workbook.Parent` | ✓ |
| `password` | `Workbook.Password` | ✗ |
| `path` | `Workbook.Path` | ✓ |
| `pivotCaches` | `Workbook.PivotCaches` | ✓ |
| `precisionAsDisplayed` | `Workbook.PrecisionAsDisplayed` | ✗ |
| `printOut` | `Workbook.PrintOut` | ✗ |
| `printPreview` | `Workbook.PrintPreview` | ✗ |
| `protect` | `Workbook.Protect` | ✓ |
| `protectStructure` | `Workbook.ProtectStructure` | ✓ |
| `protectWindows` | `Workbook.ProtectWindows` | ✓ |
| `queries` | `Workbook.Queries` | ✗ |
| `readOnly` | `Workbook.ReadOnly` | ✓ |
| `readOnlyRecommended` | `Workbook.ReadOnlyRecommended` | ✗ |
| `refreshAll` | `Workbook.RefreshAll` | ✓ |
| `resetColors` | `Workbook.ResetColors` | ✗ |
| `runAutoMacros` | `Workbook.RunAutoMacros` | ✗ |
| `save` | `Workbook.Save` | ✓ |
| `saveAs` | `Workbook.SaveAs` | ✓ |
| `saveCopyAs` | `Workbook.SaveCopyAs` | ✓ |
| `saved` | `Workbook.Saved` | ✓ |
| `sheets` | `Workbook.Sheets` | ✓ |
| `styles` | `Workbook.Styles` | ✗ |
| `unprotect` | `Workbook.Unprotect` | ✓ |
| `updateLink` | `Workbook.UpdateLink` | ✓ |
| `updateLinks` | `Workbook.UpdateLinks` | ✗ |
| `vbProject` | `Workbook.VBProject` | ✗ |
| `windows` | `Workbook.Windows` | ✓ |
| `worksheets` | `Workbook.Worksheets` | ✓ |
| `writeReserved` | `Workbook.WriteReserved` | ✗ |

## Excel.Workbooks

5 / 9 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `Workbooks.Add` | ✓ |
| `application` | `Workbooks.Application` | ✗ |
| `close` | `Workbooks.Close` | ✓ |
| `count` | `Workbooks.Count` | ✓ |
| `item` | `Workbooks.Item` | ✓ |
| `open` | `Workbooks.Open` | ✓ |
| `openText` | `Workbooks.OpenText` | ✗ |
| `openXML` | `Workbooks.OpenXML` | ✗ |
| `parent` | `Workbooks.Parent` | ✗ |

## Excel.Worksheet

51 / 66 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `activate` | `Worksheet.Activate` | ✓ |
| `application` | `Worksheet.Application` | ✓ |
| `autoFilter` | `Worksheet.AutoFilter` | ✓ |
| `autoFilterMode` | `Worksheet.AutoFilterMode` | ✓ |
| `calculate` | `Worksheet.Calculate` | ✓ |
| `cells` | `Worksheet.Cells` | ✓ |
| `chartObjects` | `Worksheet.ChartObjects` | ✓ |
| `checkSpelling` | `Worksheet.CheckSpelling` | ✗ |
| `circularReference` | `Worksheet.CircularReference` | ✓ |
| `codeName` | `Worksheet.CodeName` | ✓ |
| `columns` | `Worksheet.Columns` | ✓ |
| `comments` | `Worksheet.Comments` | ✓ |
| `commentsThreaded` | `Worksheet.CommentsThreaded` | ✓ |
| `copy` | `Worksheet.Copy` | ✓ |
| `delete` | `Worksheet.Delete` | ✓ |
| `displayPageBreaks` | `Worksheet.DisplayPageBreaks` | ✗ |
| `enableAutoFilter` | `Worksheet.EnableAutoFilter` | ✗ |
| `enableCalculation` | `Worksheet.EnableCalculation` | ✓ |
| `enableOutlining` | `Worksheet.EnableOutlining` | ✗ |
| `enablePivotTable` | `Worksheet.EnablePivotTable` | ✗ |
| `enableSelection` | `Worksheet.EnableSelection` | ✗ |
| `evaluate` | `Worksheet.Evaluate` | ✓ |
| `exportAsFixedFormat` | `Worksheet.ExportAsFixedFormat` | ✗ |
| `filterMode` | `Worksheet.FilterMode` | ✓ |
| `hPageBreaks` | `Worksheet.HPageBreaks` | ✓ |
| `hyperlinks` | `Worksheet.Hyperlinks` | ✓ |
| `index` | `Worksheet.Index` | ✓ |
| `listObjects` | `Worksheet.ListObjects` | ✓ |
| `move` | `Worksheet.Move` | ✓ |
| `name` | `Worksheet.Name` | ✓ |
| `names` | `Worksheet.Names` | ✓ |
| `next` | `Worksheet.Next` | ✓ |
| `oleObjects` | `Worksheet.OLEObjects` | ✓ |
| `outline` | `Worksheet.Outline` | ✓ |
| `pageSetup` | `Worksheet.PageSetup` | ✓ |
| `parent` | `Worksheet.Parent` | ✓ |
| `paste` | `Worksheet.Paste` | ✓ |
| `pasteSpecial` | `Worksheet.PasteSpecial` | ✓ |
| `pivotTables` | `Worksheet.PivotTables` | ✓ |
| `previous` | `Worksheet.Previous` | ✓ |
| `printOut` | `Worksheet.PrintOut` | ✓ |
| `printPreview` | `Worksheet.PrintPreview` | ✓ |
| `protect` | `Worksheet.Protect` | ✓ |
| `protectContents` | `Worksheet.ProtectContents` | ✓ |
| `protectDrawingObjects` | `Worksheet.ProtectDrawingObjects` | ✗ |
| `protectionMode` | `Worksheet.ProtectionMode` | ✗ |
| `protectScenarios` | `Worksheet.ProtectScenarios` | ✗ |
| `queryTables` | `Worksheet.QueryTables` | ✗ |
| `range` | `Worksheet.Range` | ✓ |
| `resetAllPageBreaks` | `Worksheet.ResetAllPageBreaks` | ✓ |
| `rows` | `Worksheet.Rows` | ✓ |
| `saveAs` | `Worksheet.SaveAs` | ✗ |
| `scrollArea` | `Worksheet.ScrollArea` | ✗ |
| `select` | `Worksheet.Select` | ✓ |
| `setBackgroundPicture` | `Worksheet.SetBackgroundPicture` | ✗ |
| `shapes` | `Worksheet.Shapes` | ✓ |
| `showAllData` | `Worksheet.ShowAllData` | ✓ |
| `sort` | `Worksheet.Sort` | ✓ |
| `standardHeight` | `Worksheet.StandardHeight` | ✗ |
| `standardWidth` | `Worksheet.StandardWidth` | ✓ |
| `tab` | `Worksheet.Tab` | ✓ |
| `type` | `Worksheet.Type` | ✓ |
| `unprotect` | `Worksheet.Unprotect` | ✓ |
| `usedRange` | `Worksheet.UsedRange` | ✓ |
| `visible` | `Worksheet.Visible` | ✓ |
| `vPageBreaks` | `Worksheet.VPageBreaks` | ✓ |

## Excel.WorksheetFunction

103 / 105 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `and` | `WorksheetFunction.And` | ✓ |
| `application` | `WorksheetFunction.Application` | ✗ |
| `asc` | `WorksheetFunction.Asc` | ✓ |
| `average` | `WorksheetFunction.Average` | ✓ |
| `averageIf` | `WorksheetFunction.AverageIf` | ✓ |
| `averageIfs` | `WorksheetFunction.AverageIfs` | ✓ |
| `ceiling` | `WorksheetFunction.Ceiling` | ✓ |
| `choose` | `WorksheetFunction.Choose` | ✓ |
| `clean` | `WorksheetFunction.Clean` | ✓ |
| `combin` | `WorksheetFunction.Combin` | ✓ |
| `concat` | `WorksheetFunction.Concat` | ✓ |
| `count` | `WorksheetFunction.Count` | ✓ |
| `countA` | `WorksheetFunction.CountA` | ✓ |
| `countBlank` | `WorksheetFunction.CountBlank` | ✓ |
| `countIf` | `WorksheetFunction.CountIf` | ✓ |
| `countIfs` | `WorksheetFunction.CountIfs` | ✓ |
| `days360` | `WorksheetFunction.Days360` | ✓ |
| `dbcs` | `WorksheetFunction.Dbcs` | ✓ |
| `degrees` | `WorksheetFunction.Degrees` | ✓ |
| `eDate` | `WorksheetFunction.EDate` | ✓ |
| `eoMonth` | `WorksheetFunction.EoMonth` | ✓ |
| `even` | `WorksheetFunction.Even` | ✓ |
| `fact` | `WorksheetFunction.Fact` | ✓ |
| `filter` | `WorksheetFunction.Filter` | ✓ |
| `find` | `WorksheetFunction.Find` | ✓ |
| `fixed` | `WorksheetFunction.Fixed` | ✓ |
| `floor` | `WorksheetFunction.Floor` | ✓ |
| `frequency` | `WorksheetFunction.Frequency` | ✓ |
| `hLookup` | `WorksheetFunction.HLookup` | ✓ |
| `ifError` | `WorksheetFunction.IfError` | ✓ |
| `ifNa` | `WorksheetFunction.IfNa` | ✓ |
| `index` | `WorksheetFunction.Index` | ✓ |
| `isErr` | `WorksheetFunction.IsErr` | ✓ |
| `isError` | `WorksheetFunction.IsError` | ✓ |
| `isEven` | `WorksheetFunction.IsEven` | ✓ |
| `isFormula` | `WorksheetFunction.IsFormula` | ✓ |
| `isLogical` | `WorksheetFunction.IsLogical` | ✓ |
| `isNA` | `WorksheetFunction.IsNA` | ✓ |
| `isNonText` | `WorksheetFunction.IsNonText` | ✓ |
| `isNumber` | `WorksheetFunction.IsNumber` | ✓ |
| `isOdd` | `WorksheetFunction.IsOdd` | ✓ |
| `isText` | `WorksheetFunction.IsText` | ✓ |
| `large` | `WorksheetFunction.Large` | ✓ |
| `ln` | `WorksheetFunction.Ln` | ✓ |
| `log` | `WorksheetFunction.Log` | ✓ |
| `log10` | `WorksheetFunction.Log10` | ✓ |
| `lookup` | `WorksheetFunction.Lookup` | ✓ |
| `match` | `WorksheetFunction.Match` | ✓ |
| `max` | `WorksheetFunction.Max` | ✓ |
| `median` | `WorksheetFunction.Median` | ✓ |
| `min` | `WorksheetFunction.Min` | ✓ |
| `mInverse` | `WorksheetFunction.MInverse` | ✓ |
| `mMult` | `WorksheetFunction.MMult` | ✓ |
| `mode` | `WorksheetFunction.Mode` | ✓ |
| `mRound` | `WorksheetFunction.MRound` | ✓ |
| `networkDays` | `WorksheetFunction.NetworkDays` | ✓ |
| `odd` | `WorksheetFunction.Odd` | ✓ |
| `or` | `WorksheetFunction.Or` | ✓ |
| `parent` | `WorksheetFunction.Parent` | ✗ |
| `percentile` | `WorksheetFunction.Percentile` | ✓ |
| `phonetic` | `WorksheetFunction.Phonetic` | ✓ |
| `pi` | `WorksheetFunction.Pi` | ✓ |
| `power` | `WorksheetFunction.Power` | ✓ |
| `product` | `WorksheetFunction.Product` | ✓ |
| `proper` | `WorksheetFunction.Proper` | ✓ |
| `quartile` | `WorksheetFunction.Quartile` | ✓ |
| `quotient` | `WorksheetFunction.Quotient` | ✓ |
| `radians` | `WorksheetFunction.Radians` | ✓ |
| `randBetween` | `WorksheetFunction.RandBetween` | ✓ |
| `rank` | `WorksheetFunction.Rank` | ✓ |
| `rank_Eq` | `WorksheetFunction.Rank_Eq` | ✓ |
| `replace` | `WorksheetFunction.Replace` | ✓ |
| `rept` | `WorksheetFunction.Rept` | ✓ |
| `round` | `WorksheetFunction.Round` | ✓ |
| `roundDown` | `WorksheetFunction.RoundDown` | ✓ |
| `roundUp` | `WorksheetFunction.RoundUp` | ✓ |
| `search` | `WorksheetFunction.Search` | ✓ |
| `small` | `WorksheetFunction.Small` | ✓ |
| `sort` | `WorksheetFunction.Sort` | ✓ |
| `stDev` | `WorksheetFunction.StDev` | ✓ |
| `stDev_P` | `WorksheetFunction.StDev_P` | ✓ |
| `stDev_S` | `WorksheetFunction.StDev_S` | ✓ |
| `stDevP` | `WorksheetFunction.StDevP` | ✓ |
| `substitute` | `WorksheetFunction.Substitute` | ✓ |
| `subtotal` | `WorksheetFunction.Subtotal` | ✓ |
| `sum` | `WorksheetFunction.Sum` | ✓ |
| `sumIf` | `WorksheetFunction.SumIf` | ✓ |
| `sumIfs` | `WorksheetFunction.SumIfs` | ✓ |
| `sumProduct` | `WorksheetFunction.SumProduct` | ✓ |
| `sumSq` | `WorksheetFunction.SumSq` | ✓ |
| `text` | `WorksheetFunction.Text` | ✓ |
| `textJoin` | `WorksheetFunction.TextJoin` | ✓ |
| `transpose` | `WorksheetFunction.Transpose` | ✓ |
| `trim` | `WorksheetFunction.Trim` | ✓ |
| `unique` | `WorksheetFunction.Unique` | ✓ |
| `var` | `WorksheetFunction.Var` | ✓ |
| `var_P` | `WorksheetFunction.Var_P` | ✓ |
| `var_S` | `WorksheetFunction.Var_S` | ✓ |
| `varP` | `WorksheetFunction.VarP` | ✓ |
| `vLookup` | `WorksheetFunction.VLookup` | ✓ |
| `weekday` | `WorksheetFunction.Weekday` | ✓ |
| `weekNum` | `WorksheetFunction.WeekNum` | ✓ |
| `workDay` | `WorksheetFunction.WorkDay` | ✓ |
| `xLookup` | `WorksheetFunction.XLookup` | ✓ |
| `xMatch` | `WorksheetFunction.XMatch` | ✓ |

## Office.ColorFormat

1 / 5 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `brightness` | `ColorFormat.Brightness` | ✗ |
| `objectThemeColor` | `ColorFormat.ObjectThemeColor` | ✗ |
| `rgb` | `ColorFormat.RGB` | ✓ |
| `tintAndShade` | `ColorFormat.TintAndShade` | ✗ |
| `type` | `ColorFormat.Type` | ✗ |

## Office.FileDialog

11 / 14 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `allowMultiSelect` | `FileDialog.AllowMultiSelect` | ✓ |
| `application` | `FileDialog.Application` | ✗ |
| `buttonName` | `FileDialog.ButtonName` | ✓ |
| `dialogType` | `FileDialog.DialogType` | ✓ |
| `execute` | `FileDialog.Execute` | ✓ |
| `filterIndex` | `FileDialog.FilterIndex` | ✓ |
| `filters` | `FileDialog.Filters` | ✓ |
| `initialFileName` | `FileDialog.InitialFileName` | ✓ |
| `initialView` | `FileDialog.InitialView` | ✓ |
| `item` | `FileDialog.Item` | ✗ |
| `parent` | `FileDialog.Parent` | ✗ |
| `selectedItems` | `FileDialog.SelectedItems` | ✓ |
| `show` | `FileDialog.Show` | ✓ |
| `title` | `FileDialog.Title` | ✓ |

## Office.FileDialogFilter

2 / 4 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `FileDialogFilter.Application` | ✗ |
| `description` | `FileDialogFilter.Description` | ✓ |
| `extensions` | `FileDialogFilter.Extensions` | ✓ |
| `parent` | `FileDialogFilter.Parent` | ✗ |

## Office.FileDialogFilters

5 / 7 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `add` | `FileDialogFilters.Add` | ✓ |
| `application` | `FileDialogFilters.Application` | ✗ |
| `clear` | `FileDialogFilters.Clear` | ✓ |
| `count` | `FileDialogFilters.Count` | ✓ |
| `delete` | `FileDialogFilters.Delete` | ✓ |
| `item` | `FileDialogFilters.Item` | ✓ |
| `parent` | `FileDialogFilters.Parent` | ✗ |

## Office.FileDialogSelectedItems

2 / 4 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `application` | `FileDialogSelectedItems.Application` | ✗ |
| `count` | `FileDialogSelectedItems.Count` | ✓ |
| `item` | `FileDialogSelectedItems.Item` | ✓ |
| `parent` | `FileDialogSelectedItems.Parent` | ✗ |

## Office.LineFormat

6 / 9 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `backColor` | `LineFormat.BackColor` | ✗ |
| `beginArrowheadStyle` | `LineFormat.BeginArrowheadStyle` | ✓ |
| `dashStyle` | `LineFormat.DashStyle` | ✓ |
| `endArrowheadStyle` | `LineFormat.EndArrowheadStyle` | ✓ |
| `foreColor` | `LineFormat.ForeColor` | ✓ |
| `style` | `LineFormat.Style` | ✗ |
| `transparency` | `LineFormat.Transparency` | ✗ |
| `visible` | `LineFormat.Visible` | ✓ |
| `weight` | `LineFormat.Weight` | ✓ |

## Excel (global)

7 / 8 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `cells` | `Cells` | ✓ |
| `columns` | `Columns` | ✓ |
| `evaluate` | `Evaluate` | ✓ |
| `intersect` | `Intersect` | ✓ |
| `range` | `Range` | ✓ |
| `rows` | `Rows` | ✓ |
| `run` | `Run` | Excel |
| `union` | `Union` | ✓ |

## VBA

132 / 138 個

| メンバー | VBA | 互換レイヤー |
|---|---|---|
| `abs` | `Abs` | ✓ |
| `appActivate` | `AppActivate` | ✓ |
| `array` | `Array` | ✓ |
| `asc` | `Asc` | ✓ |
| `ascW` | `AscW` | ✓ |
| `atn` | `Atn` | ✓ |
| `beep` | `Beep` | ✓ |
| `callByName` | `CallByName` | ✓ |
| `cBool` | `CBool` | ✓ |
| `cByte` | `CByte` | ✓ |
| `cCur` | `CCur` | ✓ |
| `cDate` | `CDate` | ✓ |
| `cDbl` | `CDbl` | ✓ |
| `cDec` | `CDec` | ✓ |
| `chDir` | `ChDir` | ✓ |
| `chDrive` | `ChDrive` | ✓ |
| `choose` | `Choose` | ✓ |
| `chr` | `Chr` | ✓ |
| `chrW` | `ChrW` | ✓ |
| `cInt` | `CInt` | ✓ |
| `cLng` | `CLng` | ✓ |
| `cLngLng` | `CLngLng` | ✓ |
| `cLngPtr` | `CLngPtr` | ✓ |
| `command` | `Command` | ✓ |
| `cos` | `Cos` | ✓ |
| `createObject` | `CreateObject` | ✓ |
| `cSng` | `CSng` | ✓ |
| `cStr` | `CStr` | ✓ |
| `curDir` | `CurDir` | ✓ |
| `cVar` | `CVar` | ✓ |
| `cvDate` | `CVDate` | ✓ |
| `cvErr` | `CVErr` | ✓ |
| `date` | `Date` | ✓ |
| `dateAdd` | `DateAdd` | ✓ |
| `dateDiff` | `DateDiff` | ✓ |
| `datePart` | `DatePart` | ✓ |
| `dateSerial` | `DateSerial` | ✓ |
| `dateValue` | `DateValue` | ✓ |
| `day` | `Day` | ✓ |
| `deleteSetting` | `DeleteSetting` | ✗ |
| `dir` | `Dir` | ✓ |
| `doEvents` | `DoEvents` | ✓ |
| `environ` | `Environ` | ✓ |
| `eof` | `EOF` | ✓ |
| `exp` | `Exp` | ✓ |
| `fileAttr` | `FileAttr` | ✓ |
| `fileCopy` | `FileCopy` | ✓ |
| `fileDateTime` | `FileDateTime` | ✓ |
| `fileLen` | `FileLen` | ✓ |
| `filter` | `Filter` | ✓ |
| `fix` | `Fix` | ✓ |
| `format` | `Format` | ✓ |
| `formatCurrency` | `FormatCurrency` | ✓ |
| `formatDateTime` | `FormatDateTime` | ✓ |
| `formatNumber` | `FormatNumber` | ✓ |
| `formatPercent` | `FormatPercent` | ✓ |
| `freeFile` | `FreeFile` | ✓ |
| `getAttr` | `GetAttr` | ✓ |
| `getObject` | `GetObject` | ✓ |
| `getSetting` | `GetSetting` | ✗ |
| `hex` | `Hex` | ✓ |
| `hour` | `Hour` | ✓ |
| `iIf` | `IIf` | ✓ |
| `inputBox` | `InputBox` | ✓ |
| `inStr` | `InStr` | ✓ |
| `inStrRev` | `InStrRev` | ✓ |
| `int` | `Int` | ✓ |
| `isArray` | `IsArray` | ✓ |
| `isDate` | `IsDate` | ✓ |
| `isEmpty` | `IsEmpty` | ✓ |
| `isError` | `IsError` | ✓ |
| `isMissing` | `IsMissing` | ✓ |
| `isNull` | `IsNull` | ✓ |
| `isNumeric` | `IsNumeric` | ✓ |
| `isObject` | `IsObject` | ✓ |
| `join` | `Join` | ✓ |
| `kill` | `Kill` | ✓ |
| `lBound` | `LBound` | ✓ |
| `lCase` | `LCase` | ✓ |
| `left` | `Left` | ✓ |
| `len` | `Len` | ✓ |
| `lenB` | `LenB` | ✓ |
| `loc` | `Loc` | ✓ |
| `lof` | `LOF` | ✓ |
| `log` | `Log` | ✓ |
| `lTrim` | `LTrim` | ✓ |
| `mid` | `Mid` | ✓ |
| `minute` | `Minute` | ✓ |
| `mkDir` | `MkDir` | ✓ |
| `month` | `Month` | ✓ |
| `monthName` | `MonthName` | ✓ |
| `msgBox` | `MsgBox` | ✓ |
| `now` | `Now` | ✓ |
| `objPtr` | `ObjPtr` | ✗ |
| `oct` | `Oct` | ✓ |
| `partition` | `Partition` | ✓ |
| `qbColor` | `QBColor` | ✓ |
| `randomize` | `Randomize` | ✓ |
| `rate` | `Rate` | ✓ |
| `replace` | `Replace` | ✓ |
| `rgb` | `RGB` | ✓ |
| `right` | `Right` | ✓ |
| `rmDir` | `RmDir` | ✓ |
| `rnd` | `Rnd` | ✓ |
| `round` | `Round` | ✓ |
| `rTrim` | `RTrim` | ✓ |
| `saveSetting` | `SaveSetting` | ✗ |
| `second` | `Second` | ✓ |
| `sendKeys` | `SendKeys` | ✓ |
| `setAttr` | `SetAttr` | ✓ |
| `sgn` | `Sgn` | ✓ |
| `shell` | `Shell` | ✓ |
| `sin` | `Sin` | ✓ |
| `space` | `Space` | ✓ |
| `split` | `Split` | ✓ |
| `sqr` | `Sqr` | ✓ |
| `str` | `Str` | ✓ |
| `strComp` | `StrComp` | ✓ |
| `strConv` | `StrConv` | ✓ |
| `string` | `String` | ✓ |
| `strPtr` | `StrPtr` | ✗ |
| `strReverse` | `StrReverse` | ✓ |
| `Switch` | `Switch` | ✓ |
| `tan` | `Tan` | ✓ |
| `time` | `Time` | ✓ |
| `timer` | `Timer` | ✓ |
| `timeSerial` | `TimeSerial` | ✓ |
| `timeValue` | `TimeValue` | ✓ |
| `trim` | `Trim` | ✓ |
| `typeName` | `TypeName` | ✓ |
| `uBound` | `UBound` | ✓ |
| `uCase` | `UCase` | ✓ |
| `val` | `Val` | ✓ |
| `varPtr` | `VarPtr` | ✗ |
| `varType` | `VarType` | ✓ |
| `weekday` | `Weekday` | ✓ |
| `weekdayName` | `WeekdayName` | ✓ |
| `year` | `Year` | ✓ |
