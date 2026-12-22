using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows.Forms;
using WordClient.Core.Configuration;
using WordClient.Core.Models;
using WordClient.Core.Services;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace WordVstoAddIn
{
    [ComVisible(true)]
    public class Ribbon : Office.IRibbonExtensibility
    {
        private Office.IRibbonUI? _ribbon;

        public Ribbon()
        {
        }

        #region IRibbonExtensibility Members

        public string GetCustomUI(string ribbonID)
        {
            return GetResourceText("WordVstoAddIn.Ribbon.xml");
        }

        #endregion

        #region Ribbon Callbacks

        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            _ribbon = ribbonUI;
            Globals.ThisAddIn?.EnsureUiMarshaller();
        }

        private static string FormatInsertLocation(InsertLocation loc) => loc switch
        {
            InsertLocation.SelectedRange => "выделенный диапазон",
            InsertLocation.EndOfDocument => "конец документа",
            InsertLocation.BookmarkOrContentControl => "закладку / Content Control",
            _ => loc.ToString()
        };

        private static Task RunOnUiAsync(Action action)
        {
            return Globals.ThisAddIn.InvokeOnUiThreadAsync(action);
        }

        private static Task<T> RunOnUiAsync<T>(Func<T> func)
        {
            return Globals.ThisAddIn.InvokeOnUiThreadAsync(func);
        }

        private static async Task ShowErrorOnUiAsync(string message, string title)
        {
            try
            {
                await RunOnUiAsync(() =>
                {
                    MessageBox.Show(message, title, MessageBoxButtons.OK, MessageBoxIcon.Error);
                }).ConfigureAwait(false);
            }
            catch (Exception uiEx)
            {
                ClientLogger.LogError($"Failed to show error dialog '{title}' on STA UI thread.", uiEx);
            }
        }

        /// <summary>
        /// Safely runs an asynchronous Ribbon workflow off Word's STA thread while guaranteeing
        /// no unhandled exceptions escape COM callbacks and STA marshalling is ready.
        /// </summary>
        private static void RunRibbonAsync(string actionName, string errorTitle, string errorPrefix, Func<Task> workflow)
        {
            try
            {
                Globals.ThisAddIn?.EnsureUiMarshaller();
            }
            catch (Exception ex)
            {
                ClientLogger.LogError($"Ribbon {actionName} STA marshaller initialization error", ex);
            }

            _ = Task.Run(async () =>
            {
                try
                {
                    await workflow().ConfigureAwait(false);
                }
                catch (Exception ex)
                {
                    ClientLogger.LogError($"Ribbon {actionName} error", ex);
                    await ShowErrorOnUiAsync($"{errorPrefix}: {ex.Message}", errorTitle).ConfigureAwait(false);
                }
            });
        }

        public void OnAuthenticateClick(Office.IRibbonControl control)
        {
            RunRibbonAsync(
                "Authenticate",
                "Ошибка подключения",
                "Не удалось подключиться к серверу",
                ExecuteAuthenticateAsync);
        }

        private static async Task ExecuteAuthenticateAsync()
        {
            var addInAssembly = Assembly.GetExecutingAssembly();
            var currentCfg = ClientConfig.LoadFromConfiguration(addInAssembly);
            string defaultUser = ClientConfig.SessionUsername ?? "admin";

            var dialogResult = await RunOnUiAsync(() =>
                RibbonDialogs.PromptAuthDialog(
                    currentCfg.ServerUrl,
                    defaultUser,
                    currentCfg.ApiKey,
                    async cp =>
                    {
                        using var cpApi = new ApiClient(currentCfg);
                        return await cpApi.ChangePasswordAsync(cp.Username, cp.CurrentPassword, cp.NewPassword)
                            .ConfigureAwait(false);
                    })).ConfigureAwait(false);

            if (dialogResult == null) return;

            AuthValidateResponse? auth;
            if (dialogResult.UseCredentials)
            {
                using var api = new ApiClient(currentCfg);
                auth = await api.LoginAsync(dialogResult.Username, dialogResult.Password, addInAssembly)
                    .ConfigureAwait(false);
            }
            else
            {
                currentCfg.ApiKey = dialogResult.ApiKey;
                ClientConfig.TryUpdateApiKeyInConfiguration(dialogResult.ApiKey, addInAssembly);
                using var api = new ApiClient(currentCfg);
                auth = await api.ValidateAuthDetailedAsync().ConfigureAwait(false);
            }

            await RunOnUiAsync(() =>
            {
                if (auth != null && auth.Valid)
                {
                    MessageBox.Show(
                        $"Авторизация прошла успешно!\r\n" +
                        $"Сервер: {currentCfg.ServerUrl}\r\n" +
                        $"Пользователь: {auth.FullName ?? auth.User} ({auth.Role ?? "User"})\r\n" +
                        $"Логин: {auth.User}\r\n" +
                        $"Лог клиента: {ClientLogger.LogFilePath}",
                        "Авторизация",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show(
                        $"Ошибка авторизации!\r\nСервер: {currentCfg.ServerUrl}\r\n{auth?.Message ?? "Неверные учётные данные."}",
                        "Ошибка авторизации",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                }
            }).ConfigureAwait(false);
        }

        public void OnLoadDocumentClick(Office.IRibbonControl control)
        {
            RunRibbonAsync(
                "LoadDocument",
                "Ошибка загрузки",
                "Ошибка загрузки документа",
                ExecuteLoadDocumentAsync);
        }

        private static async Task ExecuteLoadDocumentAsync()
        {
            using var api = new ApiClient();
            List<DocumentSummaryDto> docs;
            List<TemplateSummaryDto> templates;

            try
            {
                docs = await api.GetDocumentsAsync().ConfigureAwait(false);
            }
            catch
            {
                docs = new List<DocumentSummaryDto>();
            }

            try
            {
                templates = await api.GetTemplatesAsync().ConfigureAwait(false);
            }
            catch
            {
                templates = new List<TemplateSummaryDto>();
            }

            var pendingLoad = await RunOnUiAsync<(bool IsTemplate, string Id, string? SavePath)?>(() =>
            {
                var selection = RibbonDialogs.PromptLoadDocument(docs, templates, "doc-001");
                if (selection == null) return null;

                using var wordService = new WordDocumentService(Globals.ThisAddIn?.Application);

                if (selection.Mode == LoadSourceMode.LocalDocx)
                {
                    using var openDlg = new OpenFileDialog
                    {
                        Title = "Открыть существующий документ или шаблон Word (.docx, .dotx)",
                        Filter = "Документы и шаблоны Word (*.docx;*.dotx)|*.docx;*.dotx|Все файлы (*.*)|*.*",
                        CheckFileExists = true
                    };

                    if (openDlg.ShowDialog() != DialogResult.OK) return null;

                    Word.Document? openedDoc = null;
                    try
                    {
                        openedDoc = wordService.OpenDocument(openDlg.FileName);
                    }
                    finally
                    {
                        WordDocumentService.ReleaseComObject(openedDoc);
                    }

                    MessageBox.Show(
                        $"Документ «{Path.GetFileName(openDlg.FileName)}» успешно открыт!",
                        "Документ открыт",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                    return null;
                }

                string? savePath = null;
                if (selection.SaveAsDocx)
                {
                    using var saveDlg = new SaveFileDialog
                    {
                        Title = "Сохранить сформированный документ Word",
                        Filter = "Документ Word (*.docx)|*.docx",
                        DefaultExt = "docx",
                        FileName = selection.Mode == LoadSourceMode.ServerTemplate
                            ? $"{selection.Template?.Id ?? "template"}.docx"
                            : $"{selection.DocumentId ?? "doc-001"}.docx"
                    };

                    if (saveDlg.ShowDialog() != DialogResult.OK) return null;
                    savePath = saveDlg.FileName;
                }

                if (selection.Mode == LoadSourceMode.ServerTemplate && selection.Template != null)
                {
                    return (true, selection.Template.Id, savePath);
                }

                if (string.IsNullOrWhiteSpace(selection.DocumentId)) return null;
                return (false, selection.DocumentId!, savePath);
            }).ConfigureAwait(false);

            if (pendingLoad == null) return;

            string? targetSavePath = pendingLoad.Value.SavePath;
            if (pendingLoad.Value.IsTemplate)
            {
                var fullTemplate = await api.GetTemplateAsync(pendingLoad.Value.Id).ConfigureAwait(false);
                if (fullTemplate == null)
                {
                    await RunOnUiAsync(() =>
                    {
                        MessageBox.Show(
                            $"Шаблон «{pendingLoad.Value.Id}» не найден на сервере.",
                            "Шаблон не найден",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning);
                    }).ConfigureAwait(false);
                    return;
                }

                await RunOnUiAsync(() =>
                {
                    using var wordService = new WordDocumentService(Globals.ThisAddIn?.Application);
                    Word.Document? tplDoc = null;
                    try
                    {
                        tplDoc = wordService.GenerateDocumentFromTemplate(fullTemplate, targetSavePath);
                    }
                    finally
                    {
                        WordDocumentService.ReleaseComObject(tplDoc);
                    }

                    MessageBox.Show(
                        $"Шаблон «{fullTemplate.Name}» успешно сформирован в Word!" +
                        (targetSavePath != null ? $"\r\nСохранён в: {targetSavePath}" : string.Empty),
                        "Шаблон загружен",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }).ConfigureAwait(false);
                return;
            }

            var docDto = await api.GetDocumentAsync(pendingLoad.Value.Id).ConfigureAwait(false);

            await RunOnUiAsync(() =>
            {
                using var wordService = new WordDocumentService(Globals.ThisAddIn?.Application);
                Word.Document? createdDoc = null;
                try
                {
                    createdDoc = wordService.GenerateDocumentFromDto(docDto, targetSavePath);
                }
                finally
                {
                    WordDocumentService.ReleaseComObject(createdDoc);
                }

                MessageBox.Show(
                    $"Документ «{docDto.Title}» (ID: {docDto.Id}, v{docDto.Metadata?.Version ?? 1}) успешно загружен с сервера!" +
                    (targetSavePath != null ? $"\r\nСохранён в: {targetSavePath}" : string.Empty),
                    "Документ загружен",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }).ConfigureAwait(false);
        }

        public void OnSendSelectedTextClick(Office.IRibbonControl control)
        {
            RunRibbonAsync(
                "SendSelectedText",
                "Ошибка обработки",
                "Ошибка обработки выделенного текста",
                ExecuteSendSelectedTextAsync);
        }

        private static async Task ExecuteSendSelectedTextAsync()
        {
            string? selectedText = await RunOnUiAsync(() =>
            {
                using var wordService = new WordDocumentService(Globals.ThisAddIn?.Application);
                string text = wordService.GetSelectedText();

                if (string.IsNullOrWhiteSpace(text))
                {
                    MessageBox.Show(
                        "Сначала выделите фрагмент текста в документе Word.",
                        "Текст не выделен",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                    return null;
                }

                return text;
            }).ConfigureAwait(false);

            if (selectedText == null) return;

            using var api = new ApiClient();
            var operations = await api.GetSupportedOperationsAsync().ConfigureAwait(false);

            var options = await RunOnUiAsync(() =>
                RibbonDialogs.PromptProcessingOptions(operations, InsertLocation.SelectedRange))
                .ConfigureAwait(false);
            if (options == null) return;

            string result = await api.ProcessSelectedTextAsync(selectedText, options.Value.Operation)
                .ConfigureAwait(false);

            await RunOnUiAsync(() =>
            {
                using var wordService = new WordDocumentService(Globals.ThisAddIn?.Application);
                wordService.InsertResult(result, options.Value.Location);

                MessageBox.Show(
                    $"Выделенный текст обработан (операция: {options.Value.Operation}) и вставлен в {FormatInsertLocation(options.Value.Location)}!",
                    "Текст обработан",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }).ConfigureAwait(false);
        }

        public void OnSendDocumentClick(Office.IRibbonControl control)
        {
            RunRibbonAsync(
                "SendDocument",
                "Ошибка отправки",
                "Ошибка отправки документа",
                ExecuteSendDocumentAsync);
        }

        private static async Task ExecuteSendDocumentAsync()
        {
            using var api = new ApiClient();
            long maxFileSizeBytes = api.Config.MaxFileSizeBytes;

            var documentInput = await RunOnUiAsync<(WordDocumentFileInfo FileInfo, string DocText)?>(() =>
            {
                using var wordService = new WordDocumentService(Globals.ThisAddIn?.Application);

                var fileInfo = wordService.GetActiveDocumentFileInfo();
                if (fileInfo.FileSizeBytes.HasValue && fileInfo.FileSizeBytes.Value > maxFileSizeBytes)
                {
                    MessageBox.Show(
                        $"Текущий документ «{fileInfo.Name}» ({fileInfo.FileSizeBytes.Value / 1024.0 / 1024.0:F2} МБ) превышает ограничение 100 МБ.",
                        "Превышен размер файла",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return null;
                }

                string docText = wordService.GetDocumentText();
                if (string.IsNullOrWhiteSpace(docText))
                {
                    MessageBox.Show(
                        "Текущий документ пуст.",
                        "Пустой документ",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return null;
                }

                return (fileInfo, docText);
            }).ConfigureAwait(false);

            if (documentInput == null) return;

            var operations = await api.GetSupportedOperationsAsync().ConfigureAwait(false);
            var options = await RunOnUiAsync(() =>
                RibbonDialogs.PromptSendDocumentOptions(operations, InsertLocation.EndOfDocument))
                .ConfigureAwait(false);
            if (options == null) return;

            var response = await api.ProcessDocumentAsync(
                documentInput.Value.FileInfo.Name,
                documentInput.Value.DocText,
                options.Operation).ConfigureAwait(false);

            DocumentDto? extractedDoc = await RunOnUiAsync(() =>
            {
                using var wordService = new WordDocumentService(Globals.ThisAddIn?.Application);
                wordService.InsertResult(
                    $"\r\n--- РЕЗУЛЬТАТ ОБРАБОТКИ СЕРВЕРОМ ({options.Operation}) ---\r\n{response.Result}\r\n---------------------------------",
                    options.Location);

                return options.UploadDocxFile
                    ? wordService.ExtractDocumentStructure()
                    : null;
            }).ConfigureAwait(false);

            string uploadNote = string.Empty;
            if (options.UploadDocxFile && extractedDoc != null)
            {
                var docxBytes = OpenXmlDocumentExporter.ExportToBytes(extractedDoc);

                var baseName = Path.GetFileNameWithoutExtension(documentInput.Value.FileInfo.Name);
                if (string.IsNullOrWhiteSpace(baseName))
                {
                    baseName = $"word_upload_{DateTime.UtcNow:yyyyMMddHHmmss}";
                }

                var uploadFileName = $"{baseName}.docx";
                var uploaded = await api.UploadDocumentBytesAsync(docxBytes, uploadFileName).ConfigureAwait(false);
                uploadNote = $"\r\nФайл .docx загружен на сервер: {uploaded.RelativePath} ({uploaded.SizeBytes} байт).";
            }

            await RunOnUiAsync(() =>
            {
                MessageBox.Show(
                    $"Весь документ обработан (операция: {options.Operation})!\r\nСлов: {response.WordsCount}, абзацев: {response.ParagraphsCount}.\r\nРезультат вставлен в {FormatInsertLocation(options.Location)}.{uploadNote}",
                    "Документ обработан",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }).ConfigureAwait(false);
        }

        public void OnCheckDocumentClick(Office.IRibbonControl control)
        {
            RunRibbonAsync(
                "CheckDocument",
                "Ошибка проверки",
                "Ошибка проверки документа",
                ExecuteCheckDocumentAsync);
        }

        private static async Task ExecuteCheckDocumentAsync()
        {
            var localData = await RunOnUiAsync(() =>
            {
                using var wordService = new WordDocumentService(Globals.ThisAddIn?.Application);
                var localReport = wordService.InspectDocument();
                var docText = wordService.GetDocumentText();
                return (LocalReport: localReport, DocText: docText);
            }).ConfigureAwait(false);

            using var api = new ApiClient();
            var serverCheck = await api.CheckDocumentAsync(new DocumentCheckRequest
            {
                DocumentId = "active-doc",
                Text = localData.DocText,
                TableCount = localData.LocalReport.TableCount
            }).ConfigureAwait(false);

            var localReport = localData.LocalReport;
            var sb = new StringBuilder();
            sb.AppendLine("=== Метаданные документа ===");
            foreach (var kvp in localReport.Metadata)
            {
                string label = kvp.Key switch
                {
                    "Title" => "Заголовок",
                    "Author" => "Автор",
                    "CreationDate" => "Дата создания",
                    _ => kvp.Key
                };
                sb.AppendLine($"• {label}: {kvp.Value}");
            }
            sb.AppendLine();
            sb.AppendLine("=== Статистика Word Interop ===");
            sb.AppendLine($"• Слов: {localReport.WordCount}");
            sb.AppendLine($"• Символов: {localReport.CharacterCount}");
            sb.AppendLine($"• Абзацев: {localReport.ParagraphCount}");
            sb.AppendLine($"• Пустых абзацев: {localReport.EmptyParagraphCount}" +
                          (localReport.EmptyParagraphIndices.Count > 0
                              ? $" ({string.Join(", ", localReport.EmptyParagraphIndices)})"
                              : string.Empty));
            sb.AppendLine($"• Таблиц: {localReport.TableCount}");
            sb.AppendLine($"• Ошибок орфографии: {localReport.SpellingErrorsCount}");
            sb.AppendLine();
            sb.AppendLine("=== Проверка на сервере ===");
            sb.AppendLine(serverCheck.Summary);
            if (serverCheck.Issues != null && serverCheck.Issues.Count > 0)
            {
                sb.AppendLine("Найденные замечания:");
                foreach (var issue in serverCheck.Issues)
                {
                    sb.AppendLine($"  - {issue}");
                }
            }
            else
            {
                sb.AppendLine("Замечаний не обнаружено.");
            }

            string reportText = sb.ToString();

            await RunOnUiAsync(() =>
            {
                RibbonDialogs.ShowInspectionReportDialog(reportText, () =>
                {
                    try
                    {
                        var findReplace = RibbonDialogs.PromptFindReplace();
                        if (findReplace == null) return;

                        using var frWord = new WordDocumentService(Globals.ThisAddIn?.Application);
                        int count = frWord.FindAndReplace(findReplace.Value.FindText, findReplace.Value.ReplaceText);
                        MessageBox.Show(
                            count > 0
                                ? $"Текст «{findReplace.Value.FindText}» заменён на «{findReplace.Value.ReplaceText}» в активном документе."
                                : $"Текст «{findReplace.Value.FindText}» не найден в активном документе.",
                            "Поиск и замена",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        ClientLogger.LogError("Ribbon Inspection FindReplace error", ex);
                        MessageBox.Show(
                            $"Ошибка поиска и замены: {ex.Message}",
                            "Ошибка поиска и замены",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error);
                    }
                });
            }).ConfigureAwait(false);
        }

        public void OnFindReplaceClick(Office.IRibbonControl control)
        {
            try
            {
                Globals.ThisAddIn?.EnsureUiMarshaller();

                var findReplace = RibbonDialogs.PromptFindReplace();
                if (findReplace == null) return;

                using var wordService = new WordDocumentService(Globals.ThisAddIn?.Application);
                int count = wordService.FindAndReplace(findReplace.Value.FindText, findReplace.Value.ReplaceText);
                MessageBox.Show(
                    count > 0
                        ? $"Текст «{findReplace.Value.FindText}» заменён на «{findReplace.Value.ReplaceText}» в активном документе."
                        : $"Текст «{findReplace.Value.FindText}» не найден в активном документе.",
                    "Поиск и замена",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                ClientLogger.LogError("Ribbon FindReplace error", ex);
                MessageBox.Show(
                    $"Ошибка поиска и замены: {ex.Message}",
                    "Ошибка поиска и замены",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        public void OnSaveTemplateClick(Office.IRibbonControl control)
        {
            RunRibbonAsync(
                "SaveTemplate",
                "Ошибка сохранения",
                "Ошибка сохранения шаблона",
                ExecuteSaveTemplateAsync);
        }

        private static async Task ExecuteSaveTemplateAsync()
        {
            using var api = new ApiClient();
            List<TemplateCategoryDto> categories;
            try
            {
                categories = await api.GetCategoriesAsync().ConfigureAwait(false);
            }
            catch
            {
                categories = new List<TemplateCategoryDto>();
            }

            var templateInput = await RunOnUiAsync<((string Name, string Description, int? CategoryId, bool FromFile, bool ExportJson) Options, DocumentDto? ExtractedDoc, string? SourceFilePath)?>(() =>
            {
                string defaultTitle = "Новый шаблон";
                try
                {
                    using var wsPreview = new WordDocumentService(Globals.ThisAddIn?.Application);
                    defaultTitle = Path.GetFileNameWithoutExtension(wsPreview.GetActiveDocumentFileInfo().Name);
                }
                catch { }

                var dialogResult = RibbonDialogs.PromptSaveTemplate($"Шаблон: {defaultTitle}", categories);
                if (dialogResult == null) return null;

                if (dialogResult.Value.FromFile)
                {
                    using var openDlg = new OpenFileDialog
                    {
                        Title = "Выберите файл шаблона Word (.dotx / .docx)",
                        Filter = "Шаблоны и документы Word (*.dotx;*.docx)|*.dotx;*.docx|Все файлы (*.*)|*.*",
                        CheckFileExists = true
                    };
                    if (openDlg.ShowDialog() != DialogResult.OK) return null;
                    return (dialogResult.Value, null, openDlg.FileName);
                }

                using var wordService = new WordDocumentService(Globals.ThisAddIn?.Application);
                var activeDoc = wordService.ExtractDocumentStructure();
                return (dialogResult.Value, activeDoc, null);
            }).ConfigureAwait(false);

            if (templateInput == null) return;

            var options = templateInput.Value.Options;
            DocumentDto extractedDoc = templateInput.Value.ExtractedDoc
                ?? WordDocumentService.ExtractDocumentFromFile(templateInput.Value.SourceFilePath!, overrideTitle: options.Name);

            var templateDto = new TemplateDto
            {
                Id = $"tpl-{DateTime.UtcNow:yyyyMMdd-HHmmss}",
                Name = options.Name,
                Description = options.Description,
                CategoryId = options.CategoryId,
                Content = extractedDoc.Content,
                Settings = extractedDoc.Settings,
                Metadata = extractedDoc.Metadata
            };

            var saved = await api.SaveTemplateAsync(templateDto).ConfigureAwait(false);

            await RunOnUiAsync(() =>
            {
                string jsonExportNote = string.Empty;
                if (options.ExportJson)
                {
                    using var saveJsonDlg = new SaveFileDialog
                    {
                        Title = "Сохранить JSON-шаблон на диск",
                        Filter = "JSON файлы (*.json)|*.json",
                        DefaultExt = "json",
                        FileName = $"{saved.Id}.json"
                    };
                    if (saveJsonDlg.ShowDialog() == DialogResult.OK)
                    {
                        var jsonText = JsonSerializer.Serialize(saved, new JsonSerializerOptions
                        {
                            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
                            WriteIndented = true,
                            Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
                        });
                        File.WriteAllText(saveJsonDlg.FileName, jsonText, Encoding.UTF8);
                        jsonExportNote = $"\r\nJSON сохранён в: {saveJsonDlg.FileName}";
                    }
                }

                int blocksCount = saved.Content.Blocks?.Count ?? 0;
                int stylesCount = saved.Settings.Styles?.Count ?? 0;
                MessageBox.Show(
                    $"Шаблон «{saved.Name}» (ID: {saved.Id}) успешно сохранён!\r\n" +
                    $"JSON на сервере: App_Data/templates/{saved.Id}.json\r\n" +
                    $"Блоков: {blocksCount}, абзацев: {saved.Content.Paragraphs.Count}, таблиц: {saved.Content.Tables.Count}, стилей: {stylesCount}.{jsonExportNote}",
                    "Шаблон сохранён",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }).ConfigureAwait(false);
        }

        #endregion

        #region Helpers

        private static string GetResourceText(string resourceName)
        {
            var asm = Assembly.GetExecutingAssembly();
            string[] resourceNames = asm.GetManifestResourceNames();
            for (int i = 0; i < resourceNames.Length; ++i)
            {
                if (string.Compare(resourceName, resourceNames[i], StringComparison.OrdinalIgnoreCase) == 0)
                {
                    using var stream = asm.GetManifestResourceStream(resourceNames[i]);
                    if (stream != null)
                    {
                        using var textReader = new StreamReader(stream);
                        return textReader.ReadToEnd();
                    }
                }
            }

            // Fallback to reading file directly from disk if not embedded
            var localPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Ribbon.xml");
            if (File.Exists(localPath))
            {
                return File.ReadAllText(localPath);
            }

            return string.Empty;
        }

        #endregion
    }
}
