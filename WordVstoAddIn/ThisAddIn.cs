using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using WordClient.Core.Services;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace WordVstoAddIn
{
    public class ThisAddIn
    {
        private readonly object _marshallerLock = new object();
        private Control? _uiMarshaller;
        private bool _isShutdown;

        public Word.Application Application { get; set; } = null!;

        /// <summary>
        /// Initializes a hidden WinForms Control on Microsoft Word's main STA UI thread and forces creation
        /// of its Win32 Handle so background tasks can reliably marshal UI/COM operations back to STA.
        /// </summary>
        public void InitializeUiMarshaller()
        {
            lock (_marshallerLock)
            {
                if (_isShutdown)
                {
                    return;
                }

                if (_uiMarshaller != null && !_uiMarshaller.IsDisposed && _uiMarshaller.IsHandleCreated)
                {
                    return;
                }

                if (Thread.CurrentThread.GetApartmentState() != ApartmentState.STA)
                {
                    ClientLogger.LogWarning(
                        $"InitializeUiMarshaller called from {Thread.CurrentThread.GetApartmentState()} thread; STA thread is required.");
                    return;
                }

                var marshaller = new Control
                {
                    Visible = false
                };

                // Force HWND creation on the current STA UI thread.
                IntPtr handle = marshaller.Handle;
                if (handle == IntPtr.Zero || !marshaller.IsHandleCreated)
                {
                    ClientLogger.LogWarning("STA UI marshaller control handle was not created.");
                }

                _uiMarshaller = marshaller;
                ClientLogger.LogInfo("STA UI marshaller control initialized on Word main STA thread.");
            }
        }

        /// <summary>
        /// Ensures the STA UI marshaller is initialized when invoked from Word's STA UI thread.
        /// </summary>
        public void EnsureUiMarshaller()
        {
            if (_uiMarshaller != null && !_uiMarshaller.IsDisposed && _uiMarshaller.IsHandleCreated)
            {
                return;
            }

            if (Thread.CurrentThread.GetApartmentState() == ApartmentState.STA)
            {
                InitializeUiMarshaller();
            }
        }

        /// <summary>
        /// Marshals an action onto Word's STA UI thread using the hidden WinForms marshaller control.
        /// </summary>
        public Task InvokeOnUiThreadAsync(Action action)
        {
            if (action == null) throw new ArgumentNullException(nameof(action));

            return InvokeOnUiThreadAsync<object?>(() =>
            {
                action();
                return null;
            });
        }

        /// <summary>
        /// Marshals a function onto Word's STA UI thread using the hidden WinForms marshaller control.
        /// Continuations always run asynchronously off the STA thread so network/background work does not block Word.
        /// </summary>
        public Task<T> InvokeOnUiThreadAsync<T>(Func<T> func)
        {
            if (func == null) throw new ArgumentNullException(nameof(func));

            Control? marshaller;
            lock (_marshallerLock)
            {
                marshaller = _uiMarshaller;
            }

            if (marshaller != null && !marshaller.IsDisposed && marshaller.IsHandleCreated)
            {
                if (!marshaller.InvokeRequired)
                {
                    try
                    {
                        return Task.FromResult(func());
                    }
                    catch (Exception ex)
                    {
                        return Task.FromException<T>(ex);
                    }
                }

                var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
                try
                {
                    marshaller.BeginInvoke(new Action(() =>
                    {
                        try
                        {
                            tcs.TrySetResult(func());
                        }
                        catch (Exception ex)
                        {
                            tcs.TrySetException(ex);
                        }
                    }));
                }
                catch (ObjectDisposedException ex)
                {
                    tcs.TrySetException(ex);
                }
                catch (InvalidOperationException ex)
                {
                    tcs.TrySetException(ex);
                }

                return tcs.Task;
            }

            if (Thread.CurrentThread.GetApartmentState() == ApartmentState.STA)
            {
                try
                {
                    return Task.FromResult(func());
                }
                catch (Exception ex)
                {
                    return Task.FromException<T>(ex);
                }
            }

            return Task.FromException<T>(
                new InvalidOperationException("STA UI marshaller is not initialized or has already been disposed."));
        }

        private void DisposeUiMarshaller()
        {
            Control? marshaller;
            lock (_marshallerLock)
            {
                marshaller = _uiMarshaller;
                _uiMarshaller = null;
            }

            if (marshaller == null || marshaller.IsDisposed)
            {
                return;
            }

            try
            {
                if (marshaller.IsHandleCreated && marshaller.InvokeRequired)
                {
                    marshaller.Invoke(new Action(() => marshaller.Dispose()));
                }
                else
                {
                    marshaller.Dispose();
                }

                ClientLogger.LogInfo("STA UI marshaller control disposed.");
            }
            catch (Exception ex)
            {
                ClientLogger.LogWarning($"Failed to dispose STA UI marshaller control: {ex.Message}");
            }
        }

        public void ThisAddIn_Startup(object sender, EventArgs e)
        {
            EnsureUiMarshaller();
            ClientLogger.LogInfo("Word 2016 VSTO Add-In started.");
        }

        public void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            lock (_marshallerLock)
            {
                if (_isShutdown)
                {
                    return;
                }

                _isShutdown = true;
            }

            ClientLogger.LogInfo("Word 2016 VSTO Add-In shutting down.");

            DisposeUiMarshaller();

            try
            {
                if (Application != null && Marshal.IsComObject(Application))
                {
                    WordDocumentService.ReleaseComObject(Application);
                }
            }
            catch
            {
                // Suppress COM release errors during shutdown
            }
            finally
            {
                // Force Garbage Collection to ensure all COM wrappers are finalized
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
            }
        }

        protected virtual Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new Ribbon();
        }
    }

    public static class Globals
    {
        private static ThisAddIn? _thisAddIn;

        public static ThisAddIn ThisAddIn
        {
            get
            {
                if (_thisAddIn == null)
                {
                    _thisAddIn = new ThisAddIn();
                    _thisAddIn.EnsureUiMarshaller();
                    try
                    {
                        var service = new WordDocumentService();
                        _thisAddIn.Application = service.GetOrCreateApplication();
                    }
                    catch
                    {
                        // Deferred until Word connection
                    }
                }
                return _thisAddIn;
            }
            internal set => _thisAddIn = value;
        }
    }
}
