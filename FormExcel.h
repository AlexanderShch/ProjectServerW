#pragma once

namespace ProjectServerW {

	// Экспорт в Excel вынесен из DataForm, чтобы UI-логика и COM-логика не жили в одном файле.
	public ref class FormExcel abstract sealed
	{
	public:
		ref class ExcelExportJob sealed {
		public:
			System::Data::DataTable^ tableSnapshot;
			System::Data::DataTable^ paramsPhase;
			System::Data::DataTable^ paramsGlobal;
			System::Data::DataTable^ paramsPid;
			System::Data::DataTable^ equipmentAlarms;
			System::String^ saveDirectory;
            System::String^ filePrefix;
			System::DateTime sessionStart;
			System::DateTime sessionEnd;
			int clientPort;
			System::String^ clientIP;
			System::String^ formGuid;
			System::WeakReference^ formRef;
			bool enableButtonOnComplete;
			bool restartAfterExport;
            bool completesCycle;
            System::Guid sessionId;
            bool readyToExport; // Все остальные снимки задания уже подготовлены.
            int pendingProcessResponses; // Снимок передаётся Excel только после заполнения ожидаемых ответов.
		};

		static void EnqueueExport(ExcelExportJob^ job);
		static System::Threading::Mutex^ GetExcelGlobalMutex();
		static bool WaitForAllExports(int timeoutMs);

	private:
		static System::Threading::Mutex^ excelGlobalMutex;
		static System::Collections::Concurrent::ConcurrentQueue<ExcelExportJob^>^ excelExportQueue;
		static System::Collections::Concurrent::ConcurrentQueue<ExcelExportJob^>^ failedExportJobs;
        static System::Threading::AutoResetEvent^ excelExportQueueEvent;
		static System::Threading::Thread^ excelExportWorkerThread;
		static System::Object^ excelExportWorkerSync;
		static bool excelExportWorkerStarted;
		static System::Threading::ManualResetEvent^ excelAllExportsCompletedEvent;
		static int excelActiveExportJobs;

		static FormExcel();
		static void EnsureExcelExportWorker();
		static void ExcelExportWorkerLoop();
		static void ProcessExcelExportJob(ExcelExportJob^ job);
		static System::String^ ResolveExcelSaveDirectory(System::String^ preferredDirectory);
		static void UpdateExcelIdleState();
	};

} // namespace ProjectServerW


