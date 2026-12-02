#pragma once
#include "Commands.h"   // первым: Command, CommandResponse, DefrostParamValue — полные определения до любых заголовков, использующих их в объявлениях
#include "SServer.h"
#include "FormExcel.h"

#include <mutex>
#include <map>						// Для использования std::map - структуры, сохраняющей соответствие ID и ссылки на форму
#include <condition_variable>
#include <queue>
#include <vcclr.h>					// Для использования gcroot

// Количество датчиков: TH дефростера (0-2) + датчики продукта (3, 4) + T корпуса (5) + MB_IO (6)
constexpr uint8_t SQ = 7;

// Пакет телеметрии по контракту с контроллером (как на STM32; на Win — #pragma pack(1))
#pragma pack(push, 1)
typedef struct
{
	uint16_t Time;
	uint8_t SensorQuantity;
	uint8_t SensorType[SQ];
	uint8_t Active[SQ];
	short T[SQ];
	short H[SQ];
	uint8_t ShutdownActive;
	uint16_t RxErrorCnt[SQ];	// ошибки приёма ModBus (таймаут/CRC/FC) по каждому клиенту
} MSGQUEUE_OBJ_t;
#pragma pack(pop)

namespace ProjectServerW {

	using namespace System;
	using namespace System::ComponentModel;
	using namespace System::Collections;
	using namespace System::Windows::Forms;
	using namespace System::Data;
	using namespace System::Drawing;
	using namespace System::Threading;

	/// <summary>
	/// Сводка для DataForm
	/// </summary>
	public ref class DataForm : public System::Windows::Forms::Form
	{
		private:

            // Запрос живёт до ответа или смены соединения. Возраст запроса не влияет на приём.
            ref class ControllerRequest sealed {
            public:
                System::UInt64 id, parentId;
                System::Object^ connection;
                int type, code, group, page, phase;
                cli::array<System::Byte>^ reply;
                System::Threading::ManualResetEvent^ ready;
                System::Guid session;
                System::Collections::Generic::List<System::Data::DataRow^>^ rows;
                System::Collections::Generic::List<FormExcel::ExcelExportJob^>^ exports;
                ControllerRequest() {
                    ready = gcnew System::Threading::ManualResetEvent(false);
                    rows = gcnew System::Collections::Generic::List<System::Data::DataRow^>();
                    exports = gcnew System::Collections::Generic::List<FormExcel::ExcelExportJob^>();
                }
            };
            System::Collections::Generic::Dictionary<System::UInt64, ControllerRequest^>^ controllerRequests;
            System::Collections::Concurrent::ConcurrentQueue<ControllerRequest^>^ processLogReplies;
            int synchronousCommandWaitDepth = 0;
            void CancelControllerRequests();
            void RegisterProcessLogExports(FormExcel::ExcelExportJob^ job,
                System::Collections::Generic::Dictionary<System::Data::DataRow^, System::Data::DataRow^>^ copies);
            void CompleteProcessLogRequest(ControllerRequest^ request);
			// Критично: нужно для корректной остановки/ожидания потока формы, когда форма закрывается сама (например, по таймауту).
			System::String^ formGuid;

			volatile SOCKET clientSocket;  // Сокет клиента
			
		// Очередь/семафор ответов на команды — строго на уровне формы (на уровне устройства).
		// Причина: при нескольких устройствах общий static-буфер приводит к перемешиванию ответов между формами.
		System::Object^ socketStateGate;
		System::Object^ commandConnection;
		private: System::Windows::Forms::Label^ Label_Commands;
		private: System::Windows::Forms::Label^ label_Commands_Info;
		private: System::Windows::Forms::Button^ button_RESET;
	private: System::Windows::Forms::Label^ label_Version;

	private: System::Windows::Forms::Label^ labelVersion;
	private: System::Windows::Forms::TabPage^ tabPage3;
	private: System::Windows::Forms::DataGridView^ dataGridView1;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ Parameter;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ Description1;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ WarmUP;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ Plateau;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ Finish;
	private: System::Windows::Forms::DataGridView^ dataGridView2;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ Parameter2;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ Description;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ Value;
	private: System::Windows::Forms::Button^ buttonWriteParameters;
	private: System::Windows::Forms::Button^ buttonReadParameters;
	private: System::Windows::Forms::Button^ buttonLoadDefrostDefaults;
	private: System::Windows::Forms::TabPage^ plateauSettingsTab;
	private: System::Windows::Forms::DataGridView^ plateauSettingsGrid;
	private: System::Windows::Forms::Label^ plateauSettingsStatus;
	private: System::Windows::Forms::DataGridView^ plateauStateGrid;
	private: System::Windows::Forms::SplitContainer^ plateauStateSplit;
	private: System::Windows::Forms::TextBox^ plateauPidReminder;
	private: System::Windows::Forms::SplitContainer^ plateauSplit;
	private: System::Windows::Forms::GroupBox^ plateauParametersGroup;
	private: System::Windows::Forms::GroupBox^ plateauStateGroup;
	private: System::Windows::Forms::TableLayoutPanel^ plateauParameterToolbar;
	private: System::Windows::Forms::FlowLayoutPanel^ plateauStateToolbar;
	private: System::Windows::Forms::Button^ buttonPlateauInfo;
	private: System::Windows::Forms::Button^ buttonPlateauRead;
	private: System::Windows::Forms::Button^ buttonPlateauApply;
	private: System::Windows::Forms::Button^ buttonPlateauLoad;
	private: System::Windows::Forms::Button^ buttonPlateauRefresh;
	private: System::Windows::Forms::Button^ buttonPlateauGraph;
	private: System::Windows::Forms::ToolTip^ plateauInfoTip;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ plateauParameterColumn;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ plateauDescriptionColumn;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ plateauValueColumn;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ plateauBoundsColumn;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ plateauSignalColumn;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ plateauCurrentColumn;
	private: System::Windows::Forms::DataGridViewTextBoxColumn^ plateauUnitsColumn;
	private: void InitializeParameterColumnWidths();
	private: void InitializePlateauTab();
	private: void ShowPlateauInfo(System::Object^ sender, System::EventArgs^ e);
	private: void ReadPlateauSettings(System::Object^ sender, System::EventArgs^ e);
	private: void LoadPlateauSettings(System::Object^ sender, System::EventArgs^ e);
	private: void LoadPlateauSettingsFromFile(System::String^ filePath);
	private: void PopulatePlateauSettings(cli::array<float>^ values);
	private: System::Data::DataTable^ BuildPlateauParamsSnapshot();
	private: void ApplyPlateauSettings(System::Object^ sender, System::EventArgs^ e);
	private: void ReadPlateauDiagnostics(System::Object^ sender, System::EventArgs^ e);
	private: void UpdatePlateauStateFromLog(System::Data::DataRow^ row);
	private: void UpdatePlateauHeaterStates(System::Data::DataRow^ row);
	private: void ShowPlateauGraph(System::Object^ sender, System::EventArgs^ e);
	private: System::Windows::Forms::Label^ label1;


	private: System::Windows::Forms::Button^ buttonLoadFromFile;

	private: System::Windows::Forms::Label^ label2;






			// Previous tab for tabControl1 (used when leaving tabPage3 to ask save)
			System::Windows::Forms::TabPage^ tabControl1PrevTab;
			bool dataGridView1Dirty;  // true if dataGridView1 was edited and not saved
	private: System::Windows::Forms::Label^ label7;
	private: System::Windows::Forms::Label^ label6;
	private: System::Windows::Forms::Label^ label5;
	private: System::Windows::Forms::Label^ label4;
	private: System::Windows::Forms::Label^ label3;
		   bool dataGridView2Dirty;
	private: System::Windows::Forms::TabPage^ tabPage4;
	private: System::Windows::Forms::DataGridView^ dataGridEquipmentAlarm;
	private: System::Windows::Forms::Button^ buttonCheckAlarm;


		   // True only after both tables (group5->table1 and group6->table2) are loaded from controller.
			bool paramsLoadedFromDevice;
	private: System::Windows::Forms::Label^ label_Defroster_Info;

	private: System::Windows::Forms::Label^ labelDefrosterState;
		   bool startupSequenceCompleted;
		
		public:
			property System::String^ FormGuid {
				System::String^ get() { return formGuid; }
				void set(System::String^ value) { formGuid = value; }
			}

			// Вызывается при переподключении клиента (reuse формы по IP).
			// Важно: запускать только в UI-потоке формы (через BeginInvoke), т.к. внутри есть UI и синхронное ожидание ответа.
			void OnReconnectSendStartupCommands();
			bool ExecuteStartupCommandSequence();
			// Запуск отложенной инициализации после реконнекта (public wrapper for SServer).
			void ScheduleDeferredStartupOnReconnect();
			// Вызов из потока ClientHandler после присвоения ClientSocket: BeginInvoke недопустим до создания handle.
			void RequestDeferredStartupAfterSocketAttached();

			void AttachClientSocket(SOCKET socket, System::Object^ connection);
			System::Object^ GetCommandConnection(SOCKET socket);
			void DetachClientSocket(SOCKET socket);
            System::UInt64 GetExchangeRequestId();
            cli::array<System::Byte>^ NormalizeControllerResponse(cli::array<System::Byte>^ packet);
            bool AcceptControllerPacket(cli::array<System::Byte>^ packet, System::Object^ connection);
            bool PrepareTelemetryAck(System::Object^ connection, bool accepted);

			property SOCKET ClientSocket {
				SOCKET get() { return clientSocket; }
				void set(SOCKET value) {
					// Важно: setter вызывается из разных потоков (recv, telemetry worker, UI).
					// Поэтому здесь нельзя трогать UI (Timer/Close/Invoke). Только фиксируем состояние соединения.
					const SOCKET prev = clientSocket;
					clientSocket = value;
					if (value == INVALID_SOCKET || value != prev) {
						startupSequenceCompleted = false;
					}

					// Если сокет потерян — запоминаем момент, от которого считаем 30 минут ожидания "своего" клиента.
					// Если сокет снова валиден — сбрасываем ожидание.
					if (value == INVALID_SOCKET) {
						if (prev != INVALID_SOCKET) {
							System::Threading::Interlocked::Exchange(disconnectedSinceTicks, System::DateTime::Now.Ticks);
							// Обрыв recv-потока: AddDataToTable больше не вызывается — сброс ПУСК/СТОП только через очередь UI (не блокируем setter).
							try {
								if (IsHandleCreated && !IsDisposed && !Disposing) {
									BeginInvoke(gcnew System::Windows::Forms::MethodInvoker(this, &DataForm::ResetProgramStateAfterLinkLoss));
								}
							}
							catch (...) {}
						}
					}
					else {
						System::Threading::Interlocked::Exchange(disconnectedSinceTicks, 0);
					}
				}
			}

		private:
			System::Data::DataTable^ dataTable;  // Объявление таблицы как члена класса
			// Critical: DataTable is not thread-safe; lock when copying for Excel while UI is appending rows.
			System::Object^ dataTableSync;
			// Строка, накопленная телеметрией; после прихода лога дополняется параметрами и при _Wrk=1 добавляется в таблицу.
			System::Data::DataRow^ pendingRow;
			bool pendingRowWrkBit;  // подтверждённое состояние авторежима для этой строки
			// Critical: explicit lock object for export state.
			System::Object^ excelExportSync;
			// Единый gate конвейера команд: в каждый момент времени только одна команда "send+wait".
			System::Object^ commandPipelineGate;
			// Critical: prevents starting multiple Excel export threads per form (they would only stack up on the global mutex).
			int excelExportInProgress;
			Thread^ excelThread;				 // Объявим объект для работы с Excel в отдельном потоке
			// Critical: tracks last telemetry receipt; used to decide whether to keep the form alive on reconnects.
			DateTime lastTelemetryTime;
			uint16_t lastTelemetryDeviceSeconds; // Why: map device time (seconds since boot) to wall-clock for command audit timestamps.
			bool hasTelemetry;
			bool inactivityCloseRequested;
			DateTime lastCmdInfoProbeTime; // Why: rate-limit automatic GET_CMD_INFO probes.
			bool cmdInfoProbeInProgress;  // Why: avoid recursive probing when GET_CMD_INFO itself times out.
			// Таймер событий не зависит от записи WorkData/EndData и работает также в простое.
            System::Windows::Forms::Timer^ buttonEventsTimer;
            DateTime buttonEventsRequestTime;
            bool buttonEventsPending, buttonEventsUnsupported;
            bool unifiedEvents, eventsAvailable, moreEventsAfterAck;
            bool extendedButtonEvents = false; // Возможность расширенных кодов кнопок из SEND_STATE.
            System::Object^ exchangeGate;
            System::Object^ exchangeConnection;
            int exchangeCode;
            int exchangeType, exchangeGroup, exchangePage, exchangePhase;
            System::UInt64 exchangeRequestId, nextRequestId, telemetrySampleId;
            bool processDataAvailable;
            void RequestProcessLog();
            void DrainProcessLogResponse();
            void BeginControllerExchange(const ::Command& cmd, System::Object^ connection);
        public:
            bool PrepareTelemetryAckForRequest(System::Object^ connection, bool accepted, System::UInt64 requestId);
            void DeliverTelemetry(cli::array<System::Byte>^ packet, int size, int port,
                System::UInt64 socket, System::Object^ connection, System::UInt64 requestId);
        private:
            void AppendControlLogToRow(cli::array<System::Byte>^ packet, int size,
                System::Data::DataRow^ target, bool updateState);
            void OnExchangeTimer(System::Object^ sender, System::EventArgs^ e);
            bool telemetryRequestDeferred = false; // Один отложенный опрос независимо от числа пропущенных тиков.
            void SendDeferredTelemetry();
            System::Windows::Forms::Timer^ exchangeTimer;
            DateTime telemetryRequestTime;
            bool WaitControllerExchange(int budgetMs);
            void HandleBackgroundResponse(cli::array<System::Byte>^ packet, System::UInt64 socket, System::Object^ connection);
            bool controllerRestartVersionPending = false; // GET_VERSION после отката Time
            SOCKET buttonEventsSocket;
            void ResetButtonEventPolling(); // повторная проверка поддержки после перезапуска МК
            void PollButtonEvents(System::Object^ sender, System::EventArgs^ e);
            void HandleButtonEventsResponse(cli::array<System::Byte>^ packet, cli::array<System::Byte>^ wirePacket);
            DateTime lastSensorDiagTime;     // время последнего запроса GET_SENSOR_DIAG
			bool sensorDiagInProgress;       // диагностика ожидает лог, поставлена в UI или отправляется
			bool sensorDiagLogTimedOut;      // разрешает отправку после ограниченного ожидания лога
			System::Windows::Forms::Timer^ sensorDiagLogTimer; // одноразовое ожидание лога перед диагностикой
			bool sensorDiagUnsupported;      // прошивка ответила INVALID_CODE — до переподключения не запрашиваем
			SOCKET lastTelemetrySocket;        // Why: detect reconnects (new TCP socket) and log data collection resume once per reconnect.
			bool reconnectFixationLogPending;  // Why: log "start of data collection after reconnect" on the first valid telemetry packet.
			System::Windows::Forms::Timer^ inactivityTimer;
			// Время, когда форма перешла в режим ожидания переподключения (после потери сокета).
			// Храним ticks для безопасного чтения/записи через Interlocked из разных потоков.
			long long disconnectedSinceTicks;
			// Защита от повторной отправки стартовых команд на одном и том же TCP-сокете.
			SOCKET lastStartupCommandsSocket;
			// Инициализация после RESET: контроллер перезагружается и некоторое время не читает UART4.
			// Поэтому отправляем GET_VERSION + SET_INTERVAL с задержкой и повторами, пока не начнёт отвечать.
			bool postResetInitPending;
			System::DateTime postResetInitDeadline;
			int postResetInitAttempt;
			System::Windows::Forms::Timer^ postResetInitTimer;
			// Однократная подписка на HandleCreated, если SServer назначил сокет до ShowDialog().
			System::EventHandler^ handleCreatedDeferredStartupSubscription;
			// Массив наименований битовых полей для каждого типа сенсора
			// Индекс первого уровня - тип сенсора, второго уровня - номер бита
			ManualResetEvent^ exportCompletedEvent;
			bool exportSuccessful;
			cli::array<String^>^ sensorNames;					// Объявим массив с именами сенсоров
			cli::array<System::Drawing::Color>^ sensorColors;	// Объявим массив с цветом линии сенсора на графике

		private: System::Windows::Forms::TabControl^ tabControl1;
		private: System::Windows::Forms::TabPage^ tabPage1;
		private: System::Windows::Forms::TabPage^ tabPage2;
		private: System::Windows::Forms::Button^ buttonBrowse;

		private: System::Windows::Forms::TextBox^ textBoxExcelDirectory;
		private: System::Windows::Forms::Label^ labelExcelDirectory;
		private: System::String^ excelSavePath;  // Для хранения пути
				System::String^ excelFileName;   // Имя файла для экспорта данных (формируется при первом приёме)
				DateTime dataCollectionStartTime; // Время начала сбора данных
				DateTime dataCollectionEndTime;   // Время окончания сбора данных
	bool firstDataReceived;          // флаг "получен первый пакет данных"
	bool dataExportedToExcel;        // флаг "данные уже были экспортированы в Excel" (для предотвращения дублирующей записи при закрытии формы)
	bool autoRestartPending;         // true: отправлен STOP по автоперезапуску, ждём экспорт и затем START
		DateTime autoRestartStopIssuedTime; // Время отправки STOP для таймаута автоперезапуска
	DateTime lastStopSuccessTime; // Время последнего успешного ответа на СТОП; лог не перезаписывает кнопки в течение 10 с
	bool controllerAutoModeActive; // Сессия STM32 активна до подтверждения завершения.
    bool awaitingCycleCompletion;
    bool telemetryInterrupted;
    DateTime lastDeviceSampleAt;
	bool siemensRecordingActive;     // Siemens: запись телеметрии запущена входом But_Start
	int siemensButStartZeroCount;    // подряд полученные пакеты телеметрии с But_Start=0
	int siemensSessionStartRowIndex; // первая строка текущей сессии в общей таблице
	bool postStopCaptureActive;      // true: продолжаем запись после STOP (вентиляция/подъём ворот/хвост 10 с)
	bool endDataCaptureActive;
    bool endDataCapturePending;
    bool exportingCompletedCycle;
    int completedCycleRowCount;
    System::DateTime completedCycleEnd;
    System::Guid logSessionId;
    System::Guid completedCycleId;
    void FlushPendingLogRow();
    void ApplyConfirmedStart();
    bool QueueCompletedCycle(System::DateTime now, int firstRowIndex, bool restartAfterExport);
    System::DateTime endDataDeadline;
    System::Windows::Forms::Timer^ timerEndData;
    void BeginEndDataCapture(System::DateTime now);
    bool FinishEndDataCapture(System::DateTime now);
    void PrepareNewLogSession(System::DateTime now);
    System::Void timerEndData_Tick(System::Object^ sender, System::EventArgs^ e);
    bool stopExportPending;          // true: STOP подтверждён по _Wrk, ждём окончания _Shd/хвоста перед экспортом
	int shdWrkZeroStableCounts;      // стабильные отсчёты времени устройства с _Shd=0 и _Wrk=0 перед автоэкспортом
	DateTime lastControlLogTime;     // Время последней телеметрии с _Wrk=1; сброс флага при отсутствии такой телеметрии
	int controlLogAbsenceStrikeCount; // Счётчик подряд идущих "пропусков" _Wrk=1 для защиты от ложных срабатываний
	float lastFishCold_C;            // fishCold_C из последнего лога параметров (для сообщения об останове алгоритма)
	bool lastFishCold_C_Valid;       // true: lastFishCold_C получен из лога
	bool lastTelemetryAlrmBit;       // Предыдущее значение бита Alrm из телеметрии (для детекта перехода 0->1)
	System::Windows::Forms::Timer^ controlLogAbsenceTimer; // Таймер: при отсутствии телеметрии с _Wrk=1 сбрасывает controllerAutoModeActive
	System::Windows::Forms::Timer^ sendStateTimer;        // Таймер команды «Отправить состояние» по интервалу измерений
	bool autoRestartInternalUncheck; // Why: one-shot UX unchecks the box; we must not cancel the pending START.
	DateTime lastAutoStartFired;     // защита от повторного START в ту же минуту (таймер 30 с)
	DateTime lastAutoRestartFired;   // защита от повторного STOP/START в ту же минуту
	bool settingsLoading;            // Why: avoid side-effects (timers/log/save) while applying persisted settings.
	bool modeSwitchSyncing;          // предотвращает рекурсию при синхронизации переключателя и таблицы
	bool modeSwitchHasSavedSetting;  // без ключа в старом файле сначала принимаем режим контроллера
	cli::array<System::Byte>^ savedGroup5Payload;
	cli::array<System::Byte>^ savedGroup6Payload;
	bool isFormClosingNow;           // true: форма закрывается, сетевые MessageBox нужно подавлять.
	System::String^ pendingVersion;  // временное хранение версии для обновления UI из другого потока
	private: System::Windows::Forms::Label^ Label_Data;
		private: System::Windows::Forms::Label^ LabelDefroster;
		private: System::Windows::Forms::Label^ T_def_left;
		private: System::Windows::Forms::Label^ T_def_right;
		private: System::Windows::Forms::Label^ T_def_center;
		private: System::Windows::Forms::Label^ T_product_right;
		private: System::Windows::Forms::Label^ T_product_left;
		private: System::Windows::Forms::Label^ LabelProduct;
		private: System::Windows::Forms::Button^ buttonSTOP;
		private: System::Windows::Forms::Button^ buttonSTART;
		private: System::Windows::Forms::Button^ button_CMDINFO;
		private: System::Windows::Forms::Label^ labelSTOP;
		private: System::Windows::Forms::Label^ labelSTART;
		
		// Элементы автозапуска по времени
		private: System::Windows::Forms::CheckBox^ checkBoxAutoStart;
		private: System::Windows::Forms::GroupBox^ groupBoxWrkAlrMode;
		private: System::Windows::Forms::RadioButton^ radioButtonSiemens;
		private: System::Windows::Forms::RadioButton^ radioButtonSTM32;
		private: System::Windows::Forms::DateTimePicker^ dateTimePickerAutoStart;
		private: System::Windows::Forms::Label^ labelAutoStart;
		private: System::Windows::Forms::Timer^ timerAutoStart;
		// Элементы автоперезапуска по времени
		private: System::Windows::Forms::CheckBox^ checkBoxAutoRestart;
		private: System::Windows::Forms::DateTimePicker^ dateTimePickerAutoRestart;
		private: System::Windows::Forms::Label^ labelAutoRestart;
		private: System::Windows::Forms::Timer^ timerAutoRestart;
		// Measurement interval (seconds)
		private: System::Windows::Forms::Label^ labelMeasurementInterval;
		private: System::Windows::Forms::NumericUpDown^ numericUpDownMeasurementInterval;
		private: System::Windows::Forms::Button^ buttonSaveMeasurementInterval;

		private: System::Windows::Forms::DataGridView^ dataGridView;

		public:
			DataForm(void)
			{
				socketStateGate = gcnew System::Object();
                exchangeGate = gcnew System::Object();
                controllerRequests = gcnew System::Collections::Generic::Dictionary<System::UInt64, ControllerRequest^>();
                processLogReplies = gcnew System::Collections::Concurrent::ConcurrentQueue<ControllerRequest^>();
                exchangeCode = -1;
                nextRequestId = System::BitConverter::ToUInt64(System::Guid::NewGuid().ToByteArray(), 0);
                InitializeComponent();
                exchangeTimer = gcnew System::Windows::Forms::Timer(this->components);
                exchangeTimer->Interval = 100;
                exchangeTimer->Tick += gcnew EventHandler(this, &DataForm::OnExchangeTimer);
                exchangeTimer->Start();
				InitializeParameterColumnWidths();
				InitializePlateauTab();
				// Явно: иначе в ClientHandler prevSocket может быть мусором/0 и срабатывает ложный shutdown «drop old socket».
				clientSocket = INVALID_SOCKET;
				GetBitFieldNames();	// Инициализация имен битов (если еще не инициализированы)
				InitializeDataTable();

				// Имена датчиков температуры для столбцов T0..T(SQ-2)
				sensorNames = gcnew cli::array<String^>(SQ - 1) {
					"дефр.Левый",
					"дефр.Правый",
					"дефр.Центр",
					"прод.Лев",
					"прод.Пр",
					"корпус"
				};

				// Цвета кривых для соответствующих датчиков
				sensorColors = gcnew cli::array<System::Drawing::Color>(SQ - 1) {
						System::Drawing::Color::Green,
						System::Drawing::Color::Red,
						System::Drawing::Color::Orange,
						System::Drawing::Color::DarkGreen,
						System::Drawing::Color::Purple,
						System::Drawing::Color::Brown
				};

				// Подписка на события при закрытии формы
				this->FormClosing += gcnew FormClosingEventHandler(this, &DataForm::DataForm_FormClosing);
				this->FormClosed += gcnew FormClosedEventHandler(this, &DataForm::DataForm_FormClosed);
				this->HandleDestroyed += gcnew EventHandler(this, &DataForm::DataForm_HandleDestroyed);
				// Критично: используется для сигнализации завершения экспорта (неблокирующее закрытие).
				exportCompletedEvent = gcnew System::Threading::ManualResetEvent(false);
				// Критично: защищает DataTable от гонок между UI-обновлениями и фоновой копией в Excel.
				dataTableSync = gcnew System::Object();
				pendingRow = nullptr;
				pendingRowWrkBit = false;
				excelExportSync = gcnew System::Object();
				commandPipelineGate = gcnew System::Object();
				excelExportInProgress = 0;
                endDataCaptureActive = false;
                endDataCapturePending = false;
                exportingCompletedCycle = false;
                logSessionId = System::Guid::NewGuid();
                endDataDeadline = DateTime::MinValue;
                timerEndData = gcnew System::Windows::Forms::Timer(this->components);
                timerEndData->Interval = 1000;
                timerEndData->Tick += gcnew System::EventHandler(this, &DataForm::timerEndData_Tick);
				formGuid = nullptr;
				tabControl1PrevTab = nullptr;
				dataGridView1Dirty = false;
				dataGridView2Dirty = false;
				paramsLoadedFromDevice = false;
				startupSequenceCompleted = false;
				// Критично: recv()-поток не должен упираться в SemaphoreFullException при Release().

				hasTelemetry = false;
				inactivityCloseRequested = false;
				lastTelemetryTime = DateTime::MinValue;
				lastTelemetryDeviceSeconds = 0;
				lastCmdInfoProbeTime = DateTime::MinValue;
				cmdInfoProbeInProgress = false;
                buttonEventsRequestTime = DateTime::MinValue;
                buttonEventsPending = false;buttonEventsUnsupported = false;buttonEventsSocket = INVALID_SOCKET;
                buttonEventsTimer = gcnew System::Windows::Forms::Timer(this->components);
                buttonEventsTimer->Interval = 2000;
                buttonEventsTimer->Tick += gcnew EventHandler(this, &DataForm::PollButtonEvents);
                buttonEventsTimer->Start();
                lastSensorDiagTime = DateTime::MinValue;
				sensorDiagInProgress = false;
				sensorDiagLogTimedOut = false;
				sensorDiagLogTimer = gcnew System::Windows::Forms::Timer();
				// Кадр лога занимает около 51 мс при 19200 бод; даём 1 с с запасом на TCP-мост.
				// Таймер UI не блокирует приём; SEND_STATE на время ожидания приостанавливается.
				sensorDiagLogTimer->Interval = 1000;
				sensorDiagLogTimer->Tick += gcnew EventHandler(this, &DataForm::OnSensorDiagLogTimeout);
				sensorDiagUnsupported = false;
				lastTelemetrySocket = INVALID_SOCKET;
				reconnectFixationLogPending = false;
				disconnectedSinceTicks = 0;
				lastStartupCommandsSocket = INVALID_SOCKET;
				postResetInitPending = false;
				postResetInitDeadline = DateTime::MinValue;
				postResetInitAttempt = 0;
				postResetInitTimer = nullptr;
				handleCreatedDeferredStartupSubscription = nullptr;

				// Критично: устройство может быть выключено/включено; если переподключится в пределах 30 минут — продолжаем ту же таблицу.
				// Если телеметрии нет 30 минут — финализируем (экспорт) и закрываем форму.
				inactivityTimer = gcnew System::Windows::Forms::Timer();
				inactivityTimer->Interval = 10 * 1000; // 10 seconds
				inactivityTimer->Tick += gcnew EventHandler(this, &DataForm::OnInactivityTimerTick);
				inactivityTimer->Start();

				// Таймер отсутствия регулярного лога: сброс флага «контроллер в авторежиме» при отсутствии лога
				controlLogAbsenceTimer = gcnew System::Windows::Forms::Timer();
				controlLogAbsenceTimer->Interval = 2000; // 2 с
				controlLogAbsenceTimer->Tick += gcnew EventHandler(this, &DataForm::OnControlLogAbsenceTimerTick);
				controlLogAbsenceTimer->Start();

				sendStateTimer = gcnew System::Windows::Forms::Timer();
				{
					int intervalSec = 10;
					if (numericUpDownMeasurementInterval != nullptr && !numericUpDownMeasurementInterval->IsDisposed)
						intervalSec = System::Decimal::ToInt32(numericUpDownMeasurementInterval->Value);
					sendStateTimer->Interval = Math::Max(1000, intervalSec * 1000);
				}
				sendStateTimer->Tick += gcnew EventHandler(this, &DataForm::OnSendStateTimerTick);
				sendStateTimer->Stop();

			// Инициализируем путь сохранения из текстового поля
			excelSavePath = textBoxExcelDirectory->Text;
	excelFileName = nullptr;
	firstDataReceived = false;
	dataExportedToExcel = false;    // Флаг экспорта данных в Excel
	autoRestartPending = false;
	autoRestartStopIssuedTime = DateTime::MinValue;
		lastStopSuccessTime = DateTime::MinValue;
		controllerAutoModeActive = false;
		siemensRecordingActive = false;
		siemensButStartZeroCount = 0;
		siemensSessionStartRowIndex = 0;
		postStopCaptureActive = false;
		stopExportPending = false;
		shdWrkZeroStableCounts = 0;
		lastControlLogTime = DateTime::MinValue;
		controlLogAbsenceStrikeCount = 0;
		lastFishCold_C_Valid = false;
	lastTelemetryAlrmBit = false;
		controlLogAbsenceTimer = nullptr;
		autoRestartInternalUncheck = false;
	lastAutoStartFired = DateTime::MinValue;
	lastAutoRestartFired = DateTime::MinValue;
	settingsLoading = false;
	modeSwitchSyncing = false;
	modeSwitchHasSavedSetting = false;
	savedGroup5Payload = nullptr;
	savedGroup6Payload = nullptr;
	isFormClosingNow = false;
	pendingVersion = nullptr;       // Временная версия для обновления UI
	// Инициализация порта клиента
	clientPort = 0;

			// Загружаем настройки сразу после инициализации компонентов
			LoadSettings();
			// dataGridView1/2 для параметров алгоритма заполняются только при чтении с контроллера
			// (кнопка "Считать" — buttonReadParameters). ExcelSettings.txt для этих таблиц не используется.

			// Состояние кнопок START/STOP устанавливается при первом приёме данных

		// ===== ОПТИМИЗАЦИЯ ПРОИЗВОДИТЕЛЬНОСТИ DataGridView =====
		// Отключаем автоматический пересчет размеров - это ОЧЕНЬ медленно при большом количестве строк
		dataGridView->AutoSizeColumnsMode = System::Windows::Forms::DataGridViewAutoSizeColumnsMode::None;
		dataGridView->AutoSizeRowsMode = System::Windows::Forms::DataGridViewAutoSizeRowsMode::None;
		
		// Устанавливаем ширину столбцов по умолчанию
		// Пользователь сможет изменить вручную, но не будет автоматического пересчета
		dataGridView->DefaultCellStyle->WrapMode = System::Windows::Forms::DataGridViewTriState::False;
		for each (System::Windows::Forms::DataGridViewColumn^ column in dataGridView->Columns) {
			if (column->Name == "RealTime") {
				column->Width = 60;  // Ширина для столбца времени (HH:mm:ss)
			} else {
				column->Width = 40;  // Ширина для остальных столбцов
			}
		}
		
		// Отключаем визуальные стили для увеличения скорости
		dataGridView->EnableHeadersVisualStyles = false;
		
		// Включаем двойную буферизацию через рефлексию (DoubleBuffered - защищённое свойство)
		System::Reflection::PropertyInfo^ pi = dataGridView->GetType()->GetProperty("DoubleBuffered",
			System::Reflection::BindingFlags::Instance | System::Reflection::BindingFlags::NonPublic);
		if (pi != nullptr) {
			pi->SetValue(dataGridView, true, nullptr);
		}
		
		// Устанавливаем виртуальный режим для больших таблиц (опционально)
		// dataGridView->VirtualMode = true;

		}

		protected:
			/// <summary>
			/// Освободить все используемые ресурсы.
			/// </summary>
			~DataForm()
			{
				// Вызов финализатора через деструктор
				this->!DataForm();

				if (components)
				{
					delete components;
					components = nullptr;
				}
			}

			// Финализатор
			DataForm::!DataForm()
			{
				try {
					// Очищаем все неуправляемые ресурсы
					if (clientSocket != INVALID_SOCKET) {
						closesocket(clientSocket);
						clientSocket = INVALID_SOCKET;
					}

					// Освобождаем COM-объекты
					// Примечание: это должно выполняться в потоке STA
					if (Thread::CurrentThread->GetApartmentState() == ApartmentState::STA) {
						// Освобождаем COM-объекты
					}
				}
				catch (...) {
					// Игнорируем исключения в финализаторе
				}
			}

		private: System::Windows::Forms::MenuStrip^ menuStrip1;
		protected:
		private: System::Windows::Forms::ToolStripMenuItem^ выходToolStripMenuItem;

		private: System::Windows::Forms::Button^ buttonExcel;
private: System::ComponentModel::IContainer^ components;

		private:
			/// <summary>
			/// Обязательная переменная конструктора.
			/// </summary>


	#pragma region Windows Form Designer generated code
			/// <summary>
			/// Требуемый метод для поддержки конструктора — не изменяйте 
			/// содержимое этого метода с помощью редактора кода.
			/// </summary>
			void InitializeComponent(void)
			{
				System::ComponentModel::ComponentResourceManager^ resources = (gcnew System::ComponentModel::ComponentResourceManager(DataForm::typeid));
				this->components = (gcnew System::ComponentModel::Container());
				this->menuStrip1 = (gcnew System::Windows::Forms::MenuStrip());
				this->выходToolStripMenuItem = (gcnew System::Windows::Forms::ToolStripMenuItem());
				this->buttonExcel = (gcnew System::Windows::Forms::Button());
				this->tabControl1 = (gcnew System::Windows::Forms::TabControl());
				this->tabPage1 = (gcnew System::Windows::Forms::TabPage());
				this->label7 = (gcnew System::Windows::Forms::Label());
				this->label6 = (gcnew System::Windows::Forms::Label());
				this->label5 = (gcnew System::Windows::Forms::Label());
				this->label4 = (gcnew System::Windows::Forms::Label());
				this->label3 = (gcnew System::Windows::Forms::Label());
				this->T_product_right = (gcnew System::Windows::Forms::Label());
				this->T_product_left = (gcnew System::Windows::Forms::Label());
				this->LabelProduct = (gcnew System::Windows::Forms::Label());
				this->T_def_right = (gcnew System::Windows::Forms::Label());
				this->T_def_center = (gcnew System::Windows::Forms::Label());
				this->T_def_left = (gcnew System::Windows::Forms::Label());
				this->LabelDefroster = (gcnew System::Windows::Forms::Label());
				this->Label_Data = (gcnew System::Windows::Forms::Label());
				this->dataGridView = (gcnew System::Windows::Forms::DataGridView());
				this->tabPage2 = (gcnew System::Windows::Forms::TabPage());
				this->label_Defroster_Info = (gcnew System::Windows::Forms::Label());
				this->labelDefrosterState = (gcnew System::Windows::Forms::Label());
				this->label_Version = (gcnew System::Windows::Forms::Label());
				this->labelVersion = (gcnew System::Windows::Forms::Label());
				this->button_RESET = (gcnew System::Windows::Forms::Button());
				this->button_CMDINFO = (gcnew System::Windows::Forms::Button());
				this->label_Commands_Info = (gcnew System::Windows::Forms::Label());
				this->Label_Commands = (gcnew System::Windows::Forms::Label());
				this->labelSTOP = (gcnew System::Windows::Forms::Label());
				this->labelSTART = (gcnew System::Windows::Forms::Label());
				this->buttonSTOP = (gcnew System::Windows::Forms::Button());
				this->buttonSTART = (gcnew System::Windows::Forms::Button());
				this->checkBoxAutoStart = (gcnew System::Windows::Forms::CheckBox());
				this->groupBoxWrkAlrMode = (gcnew System::Windows::Forms::GroupBox());
				this->radioButtonSiemens = (gcnew System::Windows::Forms::RadioButton());
				this->radioButtonSTM32 = (gcnew System::Windows::Forms::RadioButton());
				this->dateTimePickerAutoStart = (gcnew System::Windows::Forms::DateTimePicker());
				this->labelAutoStart = (gcnew System::Windows::Forms::Label());
				this->checkBoxAutoRestart = (gcnew System::Windows::Forms::CheckBox());
				this->dateTimePickerAutoRestart = (gcnew System::Windows::Forms::DateTimePicker());
				this->labelAutoRestart = (gcnew System::Windows::Forms::Label());
				this->buttonSaveMeasurementInterval = (gcnew System::Windows::Forms::Button());
				this->numericUpDownMeasurementInterval = (gcnew System::Windows::Forms::NumericUpDown());
				this->labelMeasurementInterval = (gcnew System::Windows::Forms::Label());
				this->buttonBrowse = (gcnew System::Windows::Forms::Button());
				this->textBoxExcelDirectory = (gcnew System::Windows::Forms::TextBox());
				this->labelExcelDirectory = (gcnew System::Windows::Forms::Label());
				this->tabPage3 = (gcnew System::Windows::Forms::TabPage());
				this->buttonLoadFromFile = (gcnew System::Windows::Forms::Button());
				this->label2 = (gcnew System::Windows::Forms::Label());
				this->buttonLoadDefrostDefaults = (gcnew System::Windows::Forms::Button());
				this->buttonWriteParameters = (gcnew System::Windows::Forms::Button());
				this->buttonReadParameters = (gcnew System::Windows::Forms::Button());
				this->label1 = (gcnew System::Windows::Forms::Label());
				this->dataGridView2 = (gcnew System::Windows::Forms::DataGridView());
				this->Parameter2 = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				this->Description = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				this->Value = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				this->dataGridView1 = (gcnew System::Windows::Forms::DataGridView());
				this->Parameter = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				this->Description1 = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				this->WarmUP = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				this->Plateau = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				this->Finish = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				this->tabPage4 = (gcnew System::Windows::Forms::TabPage());
				this->buttonCheckAlarm = (gcnew System::Windows::Forms::Button());
				this->dataGridEquipmentAlarm = (gcnew System::Windows::Forms::DataGridView());
				this->timerAutoStart = (gcnew System::Windows::Forms::Timer(this->components));
				this->timerAutoRestart = (gcnew System::Windows::Forms::Timer(this->components));
				this->plateauSettingsTab = (gcnew System::Windows::Forms::TabPage());
				this->plateauSplit = (gcnew System::Windows::Forms::SplitContainer());
				this->plateauParametersGroup = (gcnew System::Windows::Forms::GroupBox());
				this->plateauStateGroup = (gcnew System::Windows::Forms::GroupBox());
				this->plateauParameterToolbar = (gcnew System::Windows::Forms::TableLayoutPanel());
				this->plateauStateToolbar = (gcnew System::Windows::Forms::FlowLayoutPanel());
				this->buttonPlateauInfo = (gcnew System::Windows::Forms::Button());
				this->buttonPlateauRead = (gcnew System::Windows::Forms::Button());
				this->buttonPlateauApply = (gcnew System::Windows::Forms::Button());
				this->buttonPlateauLoad = (gcnew System::Windows::Forms::Button());
				this->buttonPlateauRefresh = (gcnew System::Windows::Forms::Button());
				this->buttonPlateauGraph = (gcnew System::Windows::Forms::Button());
				this->plateauInfoTip = (gcnew System::Windows::Forms::ToolTip(this->components));
				this->plateauSettingsGrid = (gcnew System::Windows::Forms::DataGridView());
				this->plateauStateGrid = (gcnew System::Windows::Forms::DataGridView());
				this->plateauStateSplit = (gcnew System::Windows::Forms::SplitContainer());
				this->plateauPidReminder = (gcnew System::Windows::Forms::TextBox());
				this->plateauSettingsStatus = (gcnew System::Windows::Forms::Label());
				this->plateauParameterColumn = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				this->plateauDescriptionColumn = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				this->plateauValueColumn = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				this->plateauBoundsColumn = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				this->plateauSignalColumn = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				this->plateauCurrentColumn = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				this->plateauUnitsColumn = (gcnew System::Windows::Forms::DataGridViewTextBoxColumn());
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->plateauSettingsGrid))->BeginInit();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->plateauStateGrid))->BeginInit();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->plateauSplit))->BeginInit();
				this->plateauSettingsTab->SuspendLayout();
				this->plateauSplit->SuspendLayout();
				this->plateauSplit->Panel1->SuspendLayout();
				this->plateauSplit->Panel2->SuspendLayout();
				this->plateauParametersGroup->SuspendLayout();
				this->plateauStateGroup->SuspendLayout();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->plateauStateSplit))->BeginInit();
				this->plateauStateSplit->Panel1->SuspendLayout();
				this->plateauStateSplit->Panel2->SuspendLayout();
				this->plateauStateSplit->SuspendLayout();
				this->plateauParameterToolbar->SuspendLayout();
				this->plateauStateToolbar->SuspendLayout();
				this->menuStrip1->SuspendLayout();
				this->tabControl1->SuspendLayout();
				this->tabPage1->SuspendLayout();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->dataGridView))->BeginInit();
				this->tabPage2->SuspendLayout();
				this->groupBoxWrkAlrMode->SuspendLayout();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->numericUpDownMeasurementInterval))->BeginInit();
				this->tabPage3->SuspendLayout();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->dataGridView2))->BeginInit();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->dataGridView1))->BeginInit();
				this->tabPage4->SuspendLayout();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->dataGridEquipmentAlarm))->BeginInit();
				this->SuspendLayout();
				// 
				// menuStrip1
				// 
				this->menuStrip1->GripMargin = System::Windows::Forms::Padding(2, 2, 0, 2);
				this->menuStrip1->ImageScalingSize = System::Drawing::Size(24, 24);
				this->menuStrip1->Items->AddRange(gcnew cli::array< System::Windows::Forms::ToolStripItem^  >(1) { this->выходToolStripMenuItem });
				this->menuStrip1->Location = System::Drawing::Point(0, 0);
				this->menuStrip1->Name = L"menuStrip1";
				this->menuStrip1->Size = System::Drawing::Size(1766, 33);
				this->menuStrip1->TabIndex = 0;
				this->menuStrip1->Text = L"menuStrip1";
				this->menuStrip1->ItemClicked += gcnew System::Windows::Forms::ToolStripItemClickedEventHandler(this, &DataForm::menuStrip1_ItemClicked);
				// 
				// выходToolStripMenuItem
				// 
				this->выходToolStripMenuItem->Name = L"выходToolStripMenuItem";
				this->выходToolStripMenuItem->Size = System::Drawing::Size(80, 29);
				this->выходToolStripMenuItem->Text = L"Выход";
				this->выходToolStripMenuItem->Click += gcnew System::EventHandler(this, &DataForm::выходToolStripMenuItem_Click);
				// 
				// buttonExcel
				// 
				this->buttonExcel->Location = System::Drawing::Point(12, 6);
				this->buttonExcel->Name = L"buttonExcel";
				this->buttonExcel->Size = System::Drawing::Size(207, 42);
				this->buttonExcel->TabIndex = 5;
				this->buttonExcel->Text = L"Запись в EXCEL";
				this->buttonExcel->UseVisualStyleBackColor = true;
				this->buttonExcel->Click += gcnew System::EventHandler(this, &DataForm::buttonEXCEL_Click);
				// 
				// tabControl1
				// 
				this->tabControl1->Controls->Add(this->tabPage1);
				this->tabControl1->Controls->Add(this->tabPage2);
				this->tabControl1->Controls->Add(this->tabPage3);
				this->tabControl1->Controls->Add(this->tabPage4);
				this->tabControl1->Controls->Add(this->plateauSettingsTab);
				this->tabControl1->Location = System::Drawing::Point(0, 36);
				this->tabControl1->Name = L"tabControl1";
				this->tabControl1->SelectedIndex = 0;
				this->tabControl1->Size = System::Drawing::Size(1733, 852);
				this->tabControl1->TabIndex = 6;
				this->tabControl1->SelectedIndexChanged += gcnew System::EventHandler(this, &DataForm::tabControl1_SelectedIndexChanged);
				// 
				// tabPage1
				// 
				this->tabPage1->AutoScroll = true;
				this->tabPage1->Controls->Add(this->label7);
				this->tabPage1->Controls->Add(this->label6);
				this->tabPage1->Controls->Add(this->label5);
				this->tabPage1->Controls->Add(this->label4);
				this->tabPage1->Controls->Add(this->label3);
				this->tabPage1->Controls->Add(this->T_product_right);
				this->tabPage1->Controls->Add(this->T_product_left);
				this->tabPage1->Controls->Add(this->LabelProduct);
				this->tabPage1->Controls->Add(this->T_def_right);
				this->tabPage1->Controls->Add(this->T_def_center);
				this->tabPage1->Controls->Add(this->T_def_left);
				this->tabPage1->Controls->Add(this->LabelDefroster);
				this->tabPage1->Controls->Add(this->Label_Data);
				this->tabPage1->Controls->Add(this->dataGridView);
				this->tabPage1->Controls->Add(this->buttonExcel);
				this->tabPage1->Location = System::Drawing::Point(4, 29);
				this->tabPage1->Name = L"tabPage1";
				this->tabPage1->Padding = System::Windows::Forms::Padding(3);
				this->tabPage1->Size = System::Drawing::Size(1725, 819);
				this->tabPage1->TabIndex = 0;
				this->tabPage1->Text = L"Данные";
				this->tabPage1->UseVisualStyleBackColor = true;
				// 
				// label7
				// 
				this->label7->AutoSize = true;
				this->label7->Location = System::Drawing::Point(1052, 17);
				this->label7->Name = L"label7";
				this->label7->Size = System::Drawing::Size(43, 20);
				this->label7->TabIndex = 18;
				this->label7->Text = L"Прв:";
				// 
				// label6
				// 
				this->label6->AutoSize = true;
				this->label6->Location = System::Drawing::Point(924, 17);
				this->label6->Name = L"label6";
				this->label6->Size = System::Drawing::Size(43, 20);
				this->label6->TabIndex = 17;
				this->label6->Text = L"Лев:";
				// 
				// label5
				// 
				this->label5->AutoSize = true;
				this->label5->Location = System::Drawing::Point(649, 17);
				this->label5->Name = L"label5";
				this->label5->Size = System::Drawing::Size(43, 20);
				this->label5->TabIndex = 16;
				this->label5->Text = L"Прв:";
				// 
				// label4
				// 
				this->label4->AutoSize = true;
				this->label4->Location = System::Drawing::Point(527, 17);
				this->label4->Name = L"label4";
				this->label4->Size = System::Drawing::Size(25, 20);
				this->label4->TabIndex = 15;
				this->label4->Text = L"Ц:";
				// 
				// label3
				// 
				this->label3->AutoSize = true;
				this->label3->Location = System::Drawing::Point(391, 17);
				this->label3->Name = L"label3";
				this->label3->Size = System::Drawing::Size(43, 20);
				this->label3->TabIndex = 14;
				this->label3->Text = L"Лев:";
				// 
				// T_product_right
				// 
				this->T_product_right->AutoSize = true;
				this->T_product_right->Location = System::Drawing::Point(1101, 17);
				this->T_product_right->Name = L"T_product_right";
				this->T_product_right->Size = System::Drawing::Size(23, 20);
				this->T_product_right->TabIndex = 13;
				this->T_product_right->Text = L"- -";
				this->T_product_right->TextAlign = System::Drawing::ContentAlignment::MiddleCenter;
				// 
				// T_product_left
				// 
				this->T_product_left->AutoSize = true;
				this->T_product_left->Location = System::Drawing::Point(973, 17);
				this->T_product_left->Name = L"T_product_left";
				this->T_product_left->Size = System::Drawing::Size(23, 20);
				this->T_product_left->TabIndex = 13;
				this->T_product_left->Text = L"- -";
				this->T_product_left->TextAlign = System::Drawing::ContentAlignment::MiddleCenter;
				// 
				// LabelProduct
				// 
				this->LabelProduct->AutoSize = true;
				this->LabelProduct->Font = (gcnew System::Drawing::Font(L"Microsoft Sans Serif", 8, System::Drawing::FontStyle::Bold, System::Drawing::GraphicsUnit::Point,
					static_cast<System::Byte>(204)));
				this->LabelProduct->Location = System::Drawing::Point(799, 17);
				this->LabelProduct->Name = L"LabelProduct";
				this->LabelProduct->Size = System::Drawing::Size(103, 20);
				this->LabelProduct->TabIndex = 12;
				this->LabelProduct->Text = L"Т продукта";
				// 
				// T_def_right
				// 
				this->T_def_right->AutoSize = true;
				this->T_def_right->Location = System::Drawing::Point(698, 17);
				this->T_def_right->Name = L"T_def_right";
				this->T_def_right->Size = System::Drawing::Size(23, 20);
				this->T_def_right->TabIndex = 11;
				this->T_def_right->Text = L"- -";
				this->T_def_right->TextAlign = System::Drawing::ContentAlignment::MiddleCenter;
				// 
				// T_def_center
				// 
				this->T_def_center->AutoSize = true;
				this->T_def_center->Location = System::Drawing::Point(558, 17);
				this->T_def_center->Name = L"T_def_center";
				this->T_def_center->Size = System::Drawing::Size(23, 20);
				this->T_def_center->TabIndex = 10;
				this->T_def_center->Text = L"- -";
				this->T_def_center->TextAlign = System::Drawing::ContentAlignment::MiddleCenter;
				// 
				// T_def_left
				// 
				this->T_def_left->AutoSize = true;
				this->T_def_left->Location = System::Drawing::Point(440, 17);
				this->T_def_left->Name = L"T_def_left";
				this->T_def_left->Size = System::Drawing::Size(23, 20);
				this->T_def_left->TabIndex = 9;
				this->T_def_left->Text = L"- -";
				this->T_def_left->TextAlign = System::Drawing::ContentAlignment::MiddleCenter;
				// 
				// LabelDefroster
				// 
				this->LabelDefroster->AutoSize = true;
				this->LabelDefroster->Font = (gcnew System::Drawing::Font(L"Microsoft Sans Serif", 8, System::Drawing::FontStyle::Bold, System::Drawing::GraphicsUnit::Point,
					static_cast<System::Byte>(204)));
				this->LabelDefroster->Location = System::Drawing::Point(254, 17);
				this->LabelDefroster->Name = L"LabelDefroster";
				this->LabelDefroster->Size = System::Drawing::Size(131, 20);
				this->LabelDefroster->TabIndex = 8;
				this->LabelDefroster->Text = L"Т дефростера";
				// 
				// Label_Data
				// 
				this->Label_Data->AutoEllipsis = true;
				this->Label_Data->Location = System::Drawing::Point(8, 51);
				this->Label_Data->Name = L"Label_Data";
				this->Label_Data->Size = System::Drawing::Size(1710, 20);
				this->Label_Data->TabIndex = 7;
				this->Label_Data->Text = L"Данные от клиента...";
				// 
				// dataGridView
				// 
				this->dataGridView->AutoSizeColumnsMode = System::Windows::Forms::DataGridViewAutoSizeColumnsMode::None;
				this->dataGridView->AutoSizeRowsMode = System::Windows::Forms::DataGridViewAutoSizeRowsMode::None;
				this->dataGridView->ColumnHeadersHeightSizeMode = System::Windows::Forms::DataGridViewColumnHeadersHeightSizeMode::AutoSize;
				this->dataGridView->Location = System::Drawing::Point(12, 74);
				this->dataGridView->Name = L"dataGridView";
				this->dataGridView->RightToLeft = System::Windows::Forms::RightToLeft::No;
				this->dataGridView->RowHeadersWidthSizeMode = System::Windows::Forms::DataGridViewRowHeadersWidthSizeMode::DisableResizing;
				this->dataGridView->RowTemplate->Height = 20;
				this->dataGridView->RowTemplate->Resizable = System::Windows::Forms::DataGridViewTriState::True;
				this->dataGridView->Size = System::Drawing::Size(1710, 701);
				this->dataGridView->TabIndex = 6;
				this->dataGridView->CellContentClick += gcnew System::Windows::Forms::DataGridViewCellEventHandler(this, &DataForm::dataGridView_CellContentClick);
				// 
				// tabPage2
				// 
				this->tabPage2->Controls->Add(this->label_Defroster_Info);
				this->tabPage2->Controls->Add(this->labelDefrosterState);
				this->tabPage2->Controls->Add(this->label_Version);
				this->tabPage2->Controls->Add(this->labelVersion);
				this->tabPage2->Controls->Add(this->button_RESET);
				this->tabPage2->Controls->Add(this->button_CMDINFO);
				this->tabPage2->Controls->Add(this->label_Commands_Info);
				this->tabPage2->Controls->Add(this->Label_Commands);
				this->tabPage2->Controls->Add(this->labelSTOP);
				this->tabPage2->Controls->Add(this->labelSTART);
				this->tabPage2->Controls->Add(this->buttonSTOP);
				this->tabPage2->Controls->Add(this->buttonSTART);
				this->tabPage2->Controls->Add(this->checkBoxAutoStart);
				this->tabPage2->Controls->Add(this->groupBoxWrkAlrMode);
				this->tabPage2->Controls->Add(this->dateTimePickerAutoStart);
				this->tabPage2->Controls->Add(this->labelAutoStart);
				this->tabPage2->Controls->Add(this->checkBoxAutoRestart);
				this->tabPage2->Controls->Add(this->dateTimePickerAutoRestart);
				this->tabPage2->Controls->Add(this->labelAutoRestart);
				this->tabPage2->Controls->Add(this->buttonSaveMeasurementInterval);
				this->tabPage2->Controls->Add(this->numericUpDownMeasurementInterval);
				this->tabPage2->Controls->Add(this->labelMeasurementInterval);
				this->tabPage2->Controls->Add(this->buttonBrowse);
				this->tabPage2->Controls->Add(this->textBoxExcelDirectory);
				this->tabPage2->Controls->Add(this->labelExcelDirectory);
				this->tabPage2->Location = System::Drawing::Point(4, 29);
				this->tabPage2->Name = L"tabPage2";
				this->tabPage2->Padding = System::Windows::Forms::Padding(3);
				this->tabPage2->Size = System::Drawing::Size(1725, 819);
				this->tabPage2->TabIndex = 1;
				this->tabPage2->Text = L"Настройки";
				this->tabPage2->UseVisualStyleBackColor = true;
				// 
				// label_Defroster_Info
				// 
				this->label_Defroster_Info->AutoSize = true;
				this->label_Defroster_Info->Location = System::Drawing::Point(339, 122);
				this->label_Defroster_Info->Name = L"label_Defroster_Info";
				this->label_Defroster_Info->Size = System::Drawing::Size(196, 20);
				this->label_Defroster_Info->TabIndex = 18;
				this->label_Defroster_Info->Text = L"Состояние дефростера:";
				// 
				// labelDefrosterState
				// 
				this->labelDefrosterState->AutoSize = true;
				this->labelDefrosterState->Location = System::Drawing::Point(541, 122);
				this->labelDefrosterState->Name = L"labelDefrosterState";
				this->labelDefrosterState->Size = System::Drawing::Size(212, 20);
				this->labelDefrosterState->TabIndex = 17;
				this->labelDefrosterState->Text = L"Команда не отправлялась";
				// 
				// label_Version
				// 
				this->label_Version->AutoSize = true;
				this->label_Version->Location = System::Drawing::Point(234, 276);
				this->label_Version->Name = L"label_Version";
				this->label_Version->Size = System::Drawing::Size(96, 20);
				this->label_Version->TabIndex = 13;
				this->label_Version->Text = L"labelVersion";
				// 
				// labelVersion
				// 
				this->labelVersion->AutoSize = true;
				this->labelVersion->Location = System::Drawing::Point(48, 276);
				this->labelVersion->Name = L"labelVersion";
				this->labelVersion->Size = System::Drawing::Size(172, 20);
				this->labelVersion->TabIndex = 12;
				this->labelVersion->Text = L"Версия контроллера:";
				// 
				// button_RESET
				// 
				this->button_RESET->Location = System::Drawing::Point(48, 316);
				this->button_RESET->Name = L"button_RESET";
				this->button_RESET->RightToLeft = System::Windows::Forms::RightToLeft::Yes;
				this->button_RESET->Size = System::Drawing::Size(91, 33);
				this->button_RESET->TabIndex = 9;
				this->button_RESET->Text = L"СБРОС";
				this->button_RESET->UseVisualStyleBackColor = true;
				this->button_RESET->Click += gcnew System::EventHandler(this, &DataForm::button_RESET_Click);
				// 
				// button_CMDINFO
				// 
				this->button_CMDINFO->Location = System::Drawing::Point(160, 316);
				this->button_CMDINFO->Name = L"button_CMDINFO";
				this->button_CMDINFO->Size = System::Drawing::Size(130, 33);
				this->button_CMDINFO->TabIndex = 15;
				this->button_CMDINFO->Text = L"КОМАНДА";
				this->button_CMDINFO->UseVisualStyleBackColor = true;
				this->button_CMDINFO->Click += gcnew System::EventHandler(this, &DataForm::button_CMDINFO_Click);
				// 
				// label_Commands_Info
				// 
				this->label_Commands_Info->AutoSize = true;
				this->label_Commands_Info->Location = System::Drawing::Point(339, 322);
				this->label_Commands_Info->Name = L"label_Commands_Info";
				this->label_Commands_Info->Size = System::Drawing::Size(196, 20);
				this->label_Commands_Info->TabIndex = 8;
				this->label_Commands_Info->Text = L"Информация о команде:";
				// 
				// Label_Commands
				// 
				this->Label_Commands->AutoSize = true;
				this->Label_Commands->Location = System::Drawing::Point(541, 322);
				this->Label_Commands->Name = L"Label_Commands";
				this->Label_Commands->Size = System::Drawing::Size(212, 20);
				this->Label_Commands->TabIndex = 7;
				this->Label_Commands->Text = L"Команда не отправлялась";
				// 
				// labelSTOP
				// 
				this->labelSTOP->AutoSize = true;
				this->labelSTOP->BackColor = System::Drawing::Color::Snow;
				this->labelSTOP->Location = System::Drawing::Point(145, 122);
				this->labelSTOP->Name = L"labelSTOP";
				this->labelSTOP->Size = System::Drawing::Size(18, 20);
				this->labelSTOP->TabIndex = 6;
				this->labelSTOP->Text = L"0";
				// 
				// labelSTART
				// 
				this->labelSTART->AutoSize = true;
				this->labelSTART->BackColor = System::Drawing::Color::Snow;
				this->labelSTART->Location = System::Drawing::Point(145, 76);
				this->labelSTART->Name = L"labelSTART";
				this->labelSTART->Size = System::Drawing::Size(18, 20);
				this->labelSTART->TabIndex = 5;
				this->labelSTART->Text = L"0";
				// 
				// buttonSTOP
				// 
				this->buttonSTOP->Location = System::Drawing::Point(48, 116);
				this->buttonSTOP->Name = L"buttonSTOP";
				this->buttonSTOP->Size = System::Drawing::Size(91, 33);
				this->buttonSTOP->TabIndex = 4;
				this->buttonSTOP->Text = L"СТОП";
				this->buttonSTOP->UseVisualStyleBackColor = true;
				this->buttonSTOP->Click += gcnew System::EventHandler(this, &DataForm::buttonSTOP_Click);
				// 
				// buttonSTART
				// 
				this->buttonSTART->Location = System::Drawing::Point(48, 69);
				this->buttonSTART->Name = L"buttonSTART";
				this->buttonSTART->Size = System::Drawing::Size(91, 33);
				this->buttonSTART->TabIndex = 3;
				this->buttonSTART->Text = L"ПУСК";
				this->buttonSTART->UseVisualStyleBackColor = true;
				this->buttonSTART->Click += gcnew System::EventHandler(this, &DataForm::buttonSTART_Click);
				// 
				// checkBoxAutoStart
				// 
				this->checkBoxAutoStart->AutoSize = true;
				this->checkBoxAutoStart->Location = System::Drawing::Point(48, 215);
				this->checkBoxAutoStart->Name = L"checkBoxAutoStart";
				this->checkBoxAutoStart->Size = System::Drawing::Size(103, 24);
				this->checkBoxAutoStart->TabIndex = 10;
				this->checkBoxAutoStart->Text = L"Включен";
				this->checkBoxAutoStart->UseVisualStyleBackColor = true;
				this->checkBoxAutoStart->CheckedChanged += gcnew System::EventHandler(this, &DataForm::checkBoxAutoStart_CheckedChanged);
				// 
				// groupBoxWrkAlrMode
				// 
				this->groupBoxWrkAlrMode->Controls->Add(this->radioButtonSiemens);
				this->groupBoxWrkAlrMode->Controls->Add(this->radioButtonSTM32);
				this->groupBoxWrkAlrMode->Location = System::Drawing::Point(850, 187);
				this->groupBoxWrkAlrMode->Name = L"groupBoxWrkAlrMode";
				this->groupBoxWrkAlrMode->Size = System::Drawing::Size(300, 68);
				this->groupBoxWrkAlrMode->TabIndex = 17;
				this->groupBoxWrkAlrMode->TabStop = false;
				this->groupBoxWrkAlrMode->Text = L"Режим работы";
				// 
				// radioButtonSiemens
				// 
				this->radioButtonSiemens->AutoSize = true;
				this->radioButtonSiemens->Location = System::Drawing::Point(20, 28);
				this->radioButtonSiemens->Name = L"radioButtonSiemens";
				this->radioButtonSiemens->Size = System::Drawing::Size(96, 24);
				this->radioButtonSiemens->TabIndex = 0;
				this->radioButtonSiemens->Text = L"Siemens";
				this->radioButtonSiemens->UseVisualStyleBackColor = true;
				this->radioButtonSiemens->CheckedChanged += gcnew System::EventHandler(this, &DataForm::modeRadioButton_CheckedChanged);
				// 
				// radioButtonSTM32
				// 
				this->radioButtonSTM32->AutoSize = true;
				this->radioButtonSTM32->Checked = true;
				this->radioButtonSTM32->Location = System::Drawing::Point(155, 28);
				this->radioButtonSTM32->Name = L"radioButtonSTM32";
				this->radioButtonSTM32->Size = System::Drawing::Size(85, 24);
				this->radioButtonSTM32->TabIndex = 1;
				this->radioButtonSTM32->TabStop = true;
				this->radioButtonSTM32->Text = L"STM32";
				this->radioButtonSTM32->UseVisualStyleBackColor = true;
				this->radioButtonSTM32->CheckedChanged += gcnew System::EventHandler(this, &DataForm::modeRadioButton_CheckedChanged);
				// 
				// dateTimePickerAutoStart
				// 
				this->dateTimePickerAutoStart->CustomFormat = L"HH:mm";
				this->dateTimePickerAutoStart->Format = System::Windows::Forms::DateTimePickerFormat::Custom;
				this->dateTimePickerAutoStart->Location = System::Drawing::Point(160, 215);
				this->dateTimePickerAutoStart->Name = L"dateTimePickerAutoStart";
				this->dateTimePickerAutoStart->ShowUpDown = true;
				this->dateTimePickerAutoStart->Size = System::Drawing::Size(100, 26);
				this->dateTimePickerAutoStart->TabIndex = 11;
				this->dateTimePickerAutoStart->Value = System::DateTime(2025, 11, 12, 19, 29, 7, 631);
				this->dateTimePickerAutoStart->ValueChanged += gcnew System::EventHandler(this, &DataForm::dateTimePickerAutoStart_ValueChanged);
				// 
				// labelAutoStart
				// 
				this->labelAutoStart->AutoSize = true;
				this->labelAutoStart->Location = System::Drawing::Point(48, 185);
				this->labelAutoStart->Name = L"labelAutoStart";
				this->labelAutoStart->Size = System::Drawing::Size(113, 20);
				this->labelAutoStart->TabIndex = 9;
				this->labelAutoStart->Text = L"Автозапуск в:";
				// 
				// checkBoxAutoRestart
				// 
				this->checkBoxAutoRestart->AutoSize = true;
				this->checkBoxAutoRestart->Location = System::Drawing::Point(339, 215);
				this->checkBoxAutoRestart->Name = L"checkBoxAutoRestart";
				this->checkBoxAutoRestart->Size = System::Drawing::Size(103, 24);
				this->checkBoxAutoRestart->TabIndex = 12;
				this->checkBoxAutoRestart->Text = L"Включен";
				this->checkBoxAutoRestart->UseVisualStyleBackColor = true;
				this->checkBoxAutoRestart->CheckedChanged += gcnew System::EventHandler(this, &DataForm::checkBoxAutoRestart_CheckedChanged);
				// 
				// dateTimePickerAutoRestart
				// 
				this->dateTimePickerAutoRestart->CustomFormat = L"HH:mm";
				this->dateTimePickerAutoRestart->Format = System::Windows::Forms::DateTimePickerFormat::Custom;
				this->dateTimePickerAutoRestart->Location = System::Drawing::Point(451, 215);
				this->dateTimePickerAutoRestart->Name = L"dateTimePickerAutoRestart";
				this->dateTimePickerAutoRestart->ShowUpDown = true;
				this->dateTimePickerAutoRestart->Size = System::Drawing::Size(100, 26);
				this->dateTimePickerAutoRestart->TabIndex = 13;
				this->dateTimePickerAutoRestart->ValueChanged += gcnew System::EventHandler(this, &DataForm::dateTimePickerAutoRestart_ValueChanged);
				// 
				// labelAutoRestart
				// 
				this->labelAutoRestart->AutoSize = true;
				this->labelAutoRestart->Location = System::Drawing::Point(339, 185);
				this->labelAutoRestart->Name = L"labelAutoRestart";
				this->labelAutoRestart->Size = System::Drawing::Size(149, 20);
				this->labelAutoRestart->TabIndex = 11;
				this->labelAutoRestart->Text = L"Автоперезапуск в:";
				// 
				// buttonSaveMeasurementInterval
				// 
				this->buttonSaveMeasurementInterval->Location = System::Drawing::Point(720, 213);
				this->buttonSaveMeasurementInterval->Name = L"buttonSaveMeasurementInterval";
				this->buttonSaveMeasurementInterval->Size = System::Drawing::Size(110, 30);
				this->buttonSaveMeasurementInterval->TabIndex = 16;
				this->buttonSaveMeasurementInterval->Text = L"Сохранить";
				this->buttonSaveMeasurementInterval->UseVisualStyleBackColor = true;
				this->buttonSaveMeasurementInterval->Click += gcnew System::EventHandler(this, &DataForm::buttonSaveMeasurementInterval_Click);
				// 
				// numericUpDownMeasurementInterval
				// 
				this->numericUpDownMeasurementInterval->Location = System::Drawing::Point(620, 215);
				this->numericUpDownMeasurementInterval->Maximum = System::Decimal(gcnew cli::array< System::Int32 >(4) { 86400, 0, 0, 0 });
				this->numericUpDownMeasurementInterval->Minimum = System::Decimal(gcnew cli::array< System::Int32 >(4) { 1, 0, 0, 0 });
				this->numericUpDownMeasurementInterval->Name = L"numericUpDownMeasurementInterval";
				this->numericUpDownMeasurementInterval->Size = System::Drawing::Size(90, 26);
				this->numericUpDownMeasurementInterval->TabIndex = 15;
				this->numericUpDownMeasurementInterval->Value = System::Decimal(gcnew cli::array< System::Int32 >(4) { 10, 0, 0, 0 });
				// 
				// labelMeasurementInterval
				// 
				this->labelMeasurementInterval->AutoSize = true;
				this->labelMeasurementInterval->Location = System::Drawing::Point(620, 185);
				this->labelMeasurementInterval->Name = L"labelMeasurementInterval";
				this->labelMeasurementInterval->Size = System::Drawing::Size(190, 20);
				this->labelMeasurementInterval->TabIndex = 14;
				this->labelMeasurementInterval->Text = L"Интервал измерений, с:";
				// 
				// buttonBrowse
				// 
				this->buttonBrowse->Location = System::Drawing::Point(734, 21);
				this->buttonBrowse->Name = L"buttonBrowse";
				this->buttonBrowse->Size = System::Drawing::Size(91, 36);
				this->buttonBrowse->TabIndex = 2;
				this->buttonBrowse->Text = L"Обзор...";
				this->buttonBrowse->UseVisualStyleBackColor = true;
				this->buttonBrowse->Click += gcnew System::EventHandler(this, &DataForm::buttonBrowse_Click);
				// 
				// textBoxExcelDirectory
				// 
				this->textBoxExcelDirectory->Location = System::Drawing::Point(268, 26);
				this->textBoxExcelDirectory->Name = L"textBoxExcelDirectory";
				this->textBoxExcelDirectory->Size = System::Drawing::Size(460, 26);
				this->textBoxExcelDirectory->TabIndex = 1;
				this->textBoxExcelDirectory->Text = L"С:\\SensorData\\";
				this->textBoxExcelDirectory->TextChanged += gcnew System::EventHandler(this, &DataForm::textBoxExcelDirectory_TextChanged);
				// 
				// labelExcelDirectory
				// 
				this->labelExcelDirectory->AutoSize = true;
				this->labelExcelDirectory->Location = System::Drawing::Point(40, 29);
				this->labelExcelDirectory->Name = L"labelExcelDirectory";
				this->labelExcelDirectory->Size = System::Drawing::Size(222, 20);
				this->labelExcelDirectory->TabIndex = 0;
				this->labelExcelDirectory->Text = L"Размещение EXCEL файла:";
				// 
				// tabPage3
				// 
				this->tabPage3->Controls->Add(this->buttonLoadFromFile);
				this->tabPage3->Controls->Add(this->label2);
				this->tabPage3->Controls->Add(this->buttonLoadDefrostDefaults);
				this->tabPage3->Controls->Add(this->buttonWriteParameters);
				this->tabPage3->Controls->Add(this->buttonReadParameters);
				this->tabPage3->Controls->Add(this->label1);
				this->tabPage3->Controls->Add(this->dataGridView2);
				this->tabPage3->Controls->Add(this->dataGridView1);
				this->tabPage3->Location = System::Drawing::Point(4, 29);
				this->tabPage3->Name = L"tabPage3";
				this->tabPage3->Size = System::Drawing::Size(1725, 819);
				this->tabPage3->TabIndex = 2;
				this->tabPage3->Text = L"Параметры";
				this->tabPage3->UseVisualStyleBackColor = true;
				// 
				// buttonLoadFromFile
				// 
				this->buttonLoadFromFile->Location = System::Drawing::Point(964, 8);
				this->buttonLoadFromFile->Name = L"buttonLoadFromFile";
				this->buttonLoadFromFile->Size = System::Drawing::Size(117, 36);
				this->buttonLoadFromFile->TabIndex = 7;
				this->buttonLoadFromFile->Text = L"Загрузить";
				this->buttonLoadFromFile->UseVisualStyleBackColor = true;
				this->buttonLoadFromFile->Click += gcnew System::EventHandler(this, &DataForm::buttonLoadFromFile_Click);
				// 
				// label2
				// 
				this->label2->AutoSize = true;
				this->label2->Location = System::Drawing::Point(809, 16);
				this->label2->Name = L"label2";
				this->label2->Size = System::Drawing::Size(149, 20);
				this->label2->TabIndex = 6;
				this->label2->Text = L"Данные из файла:";
				this->label2->TextAlign = System::Drawing::ContentAlignment::TopCenter;
				// 
				// buttonLoadDefrostDefaults
				// 
				this->buttonLoadDefrostDefaults->Location = System::Drawing::Point(1272, 60);
				this->buttonLoadDefrostDefaults->Name = L"buttonLoadDefrostDefaults";
				this->buttonLoadDefrostDefaults->Size = System::Drawing::Size(117, 36);
				this->buttonLoadDefrostDefaults->TabIndex = 8;
				this->buttonLoadDefrostDefaults->Text = L"Исх.знач.";
				this->buttonLoadDefrostDefaults->UseVisualStyleBackColor = true;
				this->buttonLoadDefrostDefaults->Click += gcnew System::EventHandler(this, &DataForm::buttonLoadDefrostDefaults_Click);
				// 
				// buttonWriteParameters
				// 
				this->buttonWriteParameters->Location = System::Drawing::Point(1118, 60);
				this->buttonWriteParameters->Name = L"buttonWriteParameters";
				this->buttonWriteParameters->Size = System::Drawing::Size(117, 36);
				this->buttonWriteParameters->TabIndex = 5;
				this->buttonWriteParameters->Text = L"Записать";
				this->buttonWriteParameters->UseVisualStyleBackColor = true;
				this->buttonWriteParameters->Click += gcnew System::EventHandler(this, &DataForm::buttonWriteParameters_Click);
				// 
				// buttonReadParameters
				// 
				this->buttonReadParameters->Location = System::Drawing::Point(964, 60);
				this->buttonReadParameters->Name = L"buttonReadParameters";
				this->buttonReadParameters->Size = System::Drawing::Size(117, 36);
				this->buttonReadParameters->TabIndex = 4;
				this->buttonReadParameters->Text = L"Считать";
				this->buttonReadParameters->UseVisualStyleBackColor = true;
				this->buttonReadParameters->Click += gcnew System::EventHandler(this, &DataForm::buttonReadParameters_Click);
				// 
				// label1
				// 
				this->label1->AutoSize = true;
				this->label1->Location = System::Drawing::Point(856, 68);
				this->label1->Name = L"label1";
				this->label1->Size = System::Drawing::Size(102, 20);
				this->label1->TabIndex = 3;
				this->label1->Text = L"Дефростер:";
				// 
				// dataGridView2
				//
				this->dataGridView2->ColumnHeadersHeightSizeMode = System::Windows::Forms::DataGridViewColumnHeadersHeightSizeMode::AutoSize;
				this->dataGridView2->Columns->AddRange(gcnew cli::array< System::Windows::Forms::DataGridViewColumn^  >(3) {
					this->Parameter2,
						this->Description, this->Value
				});
				this->dataGridView2->Location = System::Drawing::Point(23, 8);
				this->dataGridView2->Name = L"dataGridView2";
				this->dataGridView2->RowHeadersVisible = false;
				this->dataGridView2->RowHeadersWidth = 24;
				this->dataGridView2->RowTemplate->Height = 16;
				this->dataGridView2->Size = System::Drawing::Size(773, 794);
				this->dataGridView2->TabIndex = 1;
				this->dataGridView2->CellValueChanged += gcnew System::Windows::Forms::DataGridViewCellEventHandler(this, &DataForm::dataGridView2_CellValueChanged);
				this->dataGridView2->UserAddedRow += gcnew System::Windows::Forms::DataGridViewRowEventHandler(this, &DataForm::dataGridView2_RowChanged);
				this->dataGridView2->UserDeletedRow += gcnew System::Windows::Forms::DataGridViewRowEventHandler(this, &DataForm::dataGridView2_RowChanged);
				// 
				// Parameter2
				// 
				this->Parameter2->AutoSizeMode = System::Windows::Forms::DataGridViewAutoSizeColumnMode::None;
				this->Parameter2->HeaderText = L"Параметр";
				this->Parameter2->MinimumWidth = 8;
				this->Parameter2->Name = L"Parameter2";
				this->Parameter2->Resizable = System::Windows::Forms::DataGridViewTriState::False;
				this->Parameter2->Width = 80;
				// 
				// Description
				// 
				this->Description->AutoSizeMode = System::Windows::Forms::DataGridViewAutoSizeColumnMode::Fill;
				this->Description->HeaderText = L"Описание параметра";
				this->Description->MinimumWidth = 80;
				this->Description->Name = L"Description";
				// 
				// Value
				// 
				this->Value->AutoSizeMode = System::Windows::Forms::DataGridViewAutoSizeColumnMode::None;
				this->Value->HeaderText = L"Величина";
				this->Value->MinimumWidth = 8;
				this->Value->Name = L"Value";
				this->Value->Resizable = System::Windows::Forms::DataGridViewTriState::False;
				this->Value->Width = 72;
				// 
				// dataGridView1
				// 
				this->dataGridView1->ColumnHeadersHeightSizeMode = System::Windows::Forms::DataGridViewColumnHeadersHeightSizeMode::AutoSize;
				this->dataGridView1->Columns->AddRange(gcnew cli::array< System::Windows::Forms::DataGridViewColumn^  >(5) {
					this->Parameter,
						this->Description1, this->WarmUP, this->Plateau, this->Finish
				});
				this->dataGridView1->Location = System::Drawing::Point(811, 115);
				this->dataGridView1->Name = L"dataGridView1";
				this->dataGridView1->RowHeadersVisible = false;
				this->dataGridView1->RowHeadersWidth = 24;
				this->dataGridView1->RowTemplate->Height = 16;
				this->dataGridView1->Size = System::Drawing::Size(911, 358);
				this->dataGridView1->TabIndex = 0;
				this->dataGridView1->CellValueChanged += gcnew System::Windows::Forms::DataGridViewCellEventHandler(this, &DataForm::dataGridView1_CellValueChanged);
				this->dataGridView1->UserAddedRow += gcnew System::Windows::Forms::DataGridViewRowEventHandler(this, &DataForm::dataGridView1_RowChanged);
				this->dataGridView1->UserDeletedRow += gcnew System::Windows::Forms::DataGridViewRowEventHandler(this, &DataForm::dataGridView1_RowChanged);
				// 
				// Parameter
				// 
				this->Parameter->AutoSizeMode = System::Windows::Forms::DataGridViewAutoSizeColumnMode::None;
				this->Parameter->HeaderText = L"Параметр";
				this->Parameter->MinimumWidth = 8;
				this->Parameter->Name = L"Parameter";
				this->Parameter->Resizable = System::Windows::Forms::DataGridViewTriState::False;
				this->Parameter->Width = 64;
				// 
				// Description1
				// 
				this->Description1->AutoSizeMode = System::Windows::Forms::DataGridViewAutoSizeColumnMode::Fill;
				this->Description1->HeaderText = L"Описание параметра";
				this->Description1->MinimumWidth = 80;
				this->Description1->Name = L"Description1";
				// 
				// WarmUP
				// 
				this->WarmUP->AutoSizeMode = System::Windows::Forms::DataGridViewAutoSizeColumnMode::None;
				this->WarmUP->HeaderText = L"Прогрев";
				this->WarmUP->MinimumWidth = 8;
				this->WarmUP->Name = L"WarmUP";
				this->WarmUP->Resizable = System::Windows::Forms::DataGridViewTriState::False;
				this->WarmUP->Width = 48;
				//
				// Plateau
				//
				this->Plateau->AutoSizeMode = System::Windows::Forms::DataGridViewAutoSizeColumnMode::None;
				this->Plateau->HeaderText = L"Плато";
				this->Plateau->MinimumWidth = 8;
				this->Plateau->Name = L"Plateau";
				this->Plateau->Resizable = System::Windows::Forms::DataGridViewTriState::False;
				this->Plateau->Width = 48;
				//
				// Finish
				//
				this->Finish->AutoSizeMode = System::Windows::Forms::DataGridViewAutoSizeColumnMode::None;
				this->Finish->HeaderText = L"Финиш";
				this->Finish->MinimumWidth = 8;
				this->Finish->Name = L"Finish";
				this->Finish->Resizable = System::Windows::Forms::DataGridViewTriState::False;
				this->Finish->Width = 48;
				// 
				// tabPage4
				// 
				this->tabPage4->Controls->Add(this->buttonCheckAlarm);
				this->tabPage4->Controls->Add(this->dataGridEquipmentAlarm);
				this->tabPage4->Location = System::Drawing::Point(4, 29);
				this->tabPage4->Name = L"tabPage4";
				this->tabPage4->Size = System::Drawing::Size(1725, 819);
				this->tabPage4->TabIndex = 3;
				this->tabPage4->Text = L"АВАРИЯ";
				this->tabPage4->UseVisualStyleBackColor = true;
				// 
				// buttonCheckAlarm
				// 
				this->buttonCheckAlarm->Location = System::Drawing::Point(38, 18);
				this->buttonCheckAlarm->Name = L"buttonCheckAlarm";
				this->buttonCheckAlarm->Size = System::Drawing::Size(114, 36);
				this->buttonCheckAlarm->TabIndex = 1;
				this->buttonCheckAlarm->Text = L"Обновить";
				this->buttonCheckAlarm->UseVisualStyleBackColor = true;
				this->buttonCheckAlarm->Click += gcnew System::EventHandler(this, &DataForm::buttonCheckAlarm_Click);
				// 
				// dataGridEquipmentAlarm
				// 
				this->dataGridEquipmentAlarm->ColumnHeadersHeightSizeMode = System::Windows::Forms::DataGridViewColumnHeadersHeightSizeMode::AutoSize;
				this->dataGridEquipmentAlarm->Location = System::Drawing::Point(34, 69);
				this->dataGridEquipmentAlarm->Name = L"dataGridEquipmentAlarm";
				this->dataGridEquipmentAlarm->RowHeadersWidth = 24;
				this->dataGridEquipmentAlarm->RowTemplate->Height = 16;
				this->dataGridEquipmentAlarm->Size = System::Drawing::Size(1132, 388);
				this->dataGridEquipmentAlarm->TabIndex = 0;
				// 
				// ПИД Plateau — designer-owned layout; runtime data is filled separately.
				this->plateauSettingsTab->Name = L"plateauSettingsTab";
				this->plateauSplit->Name = L"plateauSplit";
				this->plateauParametersGroup->Name = L"plateauParametersGroup";
				this->plateauStateGroup->Name = L"plateauStateGroup";
				this->plateauParameterToolbar->Name = L"plateauParameterToolbar";
				this->plateauStateToolbar->Name = L"plateauStateToolbar";
				this->buttonPlateauInfo->Name = L"buttonPlateauInfo";
				this->buttonPlateauRead->Name = L"buttonPlateauRead";
				this->buttonPlateauApply->Name = L"buttonPlateauApply";
				this->buttonPlateauRefresh->Name = L"buttonPlateauRefresh";
				this->buttonPlateauGraph->Name = L"buttonPlateauGraph";
				this->plateauSettingsGrid->Name = L"plateauSettingsGrid";
				this->plateauStateGrid->Name = L"plateauStateGrid";
				this->plateauSettingsStatus->Name = L"plateauSettingsStatus";
				this->plateauParameterColumn->Name = L"plateauParameterColumn";
				this->plateauDescriptionColumn->Name = L"plateauDescriptionColumn";
				this->plateauValueColumn->Name = L"plateauValueColumn";
				this->plateauBoundsColumn->Name = L"plateauBoundsColumn";
				this->plateauSignalColumn->Name = L"plateauSignalColumn";
				this->plateauCurrentColumn->Name = L"plateauCurrentColumn";
				this->plateauUnitsColumn->Name = L"plateauUnitsColumn";
				this->plateauSettingsTab->Text = L"ПИД";
				this->plateauSettingsTab->Padding = System::Windows::Forms::Padding(6);
				this->plateauSettingsTab->UseVisualStyleBackColor = true;
				this->plateauSettingsTab->Size = System::Drawing::Size(1725, 819);
				this->plateauSettingsTab->TabIndex = 4;
				this->plateauSettingsTab->Controls->Add(this->plateauSplit);
				this->plateauSplit->Dock = System::Windows::Forms::DockStyle::Fill;
				this->plateauSplit->Orientation = System::Windows::Forms::Orientation::Vertical;
				this->plateauSplit->Size = System::Drawing::Size(1713, 807);
				this->plateauSplit->SplitterDistance = 1060;
				this->plateauSplit->Panel1MinSize = 450;
				this->plateauSplit->Panel2MinSize = 300;
				this->plateauSplit->Panel1->Controls->Add(this->plateauParametersGroup);
				this->plateauSplit->Panel2->Controls->Add(this->plateauStateGroup);
				this->plateauParametersGroup->Text = L"Параметры";
				this->plateauParametersGroup->Dock = System::Windows::Forms::DockStyle::Fill;
				this->plateauParametersGroup->Padding = System::Windows::Forms::Padding(6);
				this->plateauParametersGroup->Controls->Add(this->plateauSettingsGrid);
				this->plateauParametersGroup->Controls->Add(this->plateauParameterToolbar);
				this->plateauStateGroup->Text = L"Состояние ПИД";
				this->plateauStateGroup->Dock = System::Windows::Forms::DockStyle::Fill;
				this->plateauStateGroup->Padding = System::Windows::Forms::Padding(6);
				this->plateauStateGroup->Controls->Add(this->plateauStateSplit);
				this->plateauStateGroup->Controls->Add(this->plateauStateToolbar);
				this->plateauStateSplit->Name = L"plateauStateSplit";
				this->plateauStateSplit->Dock = System::Windows::Forms::DockStyle::Fill;
				this->plateauStateSplit->Orientation = System::Windows::Forms::Orientation::Horizontal;
				this->plateauStateSplit->Size = System::Drawing::Size(641, 728);
				this->plateauStateSplit->SplitterDistance = 300;
				this->plateauStateSplit->Panel1MinSize = 150;
				this->plateauStateSplit->Panel2MinSize = 120;
				this->plateauStateSplit->Panel1->Controls->Add(this->plateauStateGrid);
				this->plateauStateSplit->Panel2->Controls->Add(this->plateauPidReminder);
				this->plateauPidReminder->Name = L"plateauPidReminder";
				this->plateauPidReminder->Dock = System::Windows::Forms::DockStyle::Fill;
				this->plateauPidReminder->Multiline = true;
				this->plateauPidReminder->ReadOnly = true;
				this->plateauPidReminder->ScrollBars = System::Windows::Forms::ScrollBars::Vertical;
				this->plateauPidReminder->WordWrap = true;
				this->plateauPidReminder->BackColor = System::Drawing::SystemColors::Window;
				this->plateauPidReminder->AccessibleName = L"Памятка по ПИД температуры";
				this->plateauPidReminder->Text = resources->GetString(L"plateauPidReminder.Text");
				this->plateauParameterToolbar->Dock = System::Windows::Forms::DockStyle::Top;
				this->plateauParameterToolbar->Height = 48;
				this->plateauParameterToolbar->ColumnCount = 5;
				this->plateauParameterToolbar->RowCount = 1;
				this->plateauParameterToolbar->ColumnStyles->Add(gcnew System::Windows::Forms::ColumnStyle(System::Windows::Forms::SizeType::Absolute, 36.0F));
				this->plateauParameterToolbar->ColumnStyles->Add(gcnew System::Windows::Forms::ColumnStyle(System::Windows::Forms::SizeType::Absolute, 106.0F));
				this->plateauParameterToolbar->ColumnStyles->Add(gcnew System::Windows::Forms::ColumnStyle(System::Windows::Forms::SizeType::Absolute, 106.0F));
				this->plateauParameterToolbar->ColumnStyles->Add(gcnew System::Windows::Forms::ColumnStyle(System::Windows::Forms::SizeType::Percent, 100.0F));
				this->plateauParameterToolbar->ColumnStyles->Add(gcnew System::Windows::Forms::ColumnStyle(System::Windows::Forms::SizeType::Absolute, 184.0F));
				this->plateauParameterToolbar->RowStyles->Add(gcnew System::Windows::Forms::RowStyle(System::Windows::Forms::SizeType::Percent, 100.0F));
				this->plateauParameterToolbar->Controls->Add(this->buttonPlateauInfo, 0, 0);
				this->plateauParameterToolbar->Controls->Add(this->buttonPlateauRead, 1, 0);
				this->plateauParameterToolbar->Controls->Add(this->buttonPlateauApply, 2, 0);
				this->plateauParameterToolbar->Controls->Add(this->plateauSettingsStatus, 3, 0);
				this->plateauParameterToolbar->Controls->Add(this->buttonPlateauLoad, 4, 0);
				this->plateauSettingsStatus->Dock = System::Windows::Forms::DockStyle::Fill;
				this->plateauSettingsStatus->TextAlign = System::Drawing::ContentAlignment::MiddleLeft;
				this->plateauSettingsStatus->Margin = System::Windows::Forms::Padding(6, 0, 3, 0);
				this->plateauSettingsStatus->Text = L"Не считано. Нужна прошивка с группой 7.";
				this->plateauStateToolbar->Dock = System::Windows::Forms::DockStyle::Top;
				this->plateauStateToolbar->Height = 48;
				this->plateauStateToolbar->WrapContents = false;
				this->plateauStateToolbar->Padding = System::Windows::Forms::Padding(0, 6, 0, 6);
				this->plateauStateToolbar->Controls->Add(this->buttonPlateauRefresh);
				this->plateauStateToolbar->Controls->Add(this->buttonPlateauGraph);
				this->buttonPlateauInfo->Text = L"ⓘ";
				this->buttonPlateauInfo->Size = System::Drawing::Size(30, 30);
				this->buttonPlateauInfo->UseVisualStyleBackColor = true;
				this->buttonPlateauInfo->Anchor = System::Windows::Forms::AnchorStyles::Left;
				this->buttonPlateauInfo->Click += gcnew System::EventHandler(this, &DataForm::ShowPlateauInfo);
				this->buttonPlateauRead->Text = L"Считать";
				this->buttonPlateauRead->Size = System::Drawing::Size(100, 30);
				this->buttonPlateauRead->UseVisualStyleBackColor = true;
				this->buttonPlateauRead->Anchor = System::Windows::Forms::AnchorStyles::Left;
				this->buttonPlateauRead->Click += gcnew System::EventHandler(this, &DataForm::ReadPlateauSettings);
				this->buttonPlateauApply->Text = L"Записать";
				this->buttonPlateauApply->Size = System::Drawing::Size(100, 30);
				this->buttonPlateauApply->UseVisualStyleBackColor = true;
				this->buttonPlateauApply->Anchor = System::Windows::Forms::AnchorStyles::Left;
				this->buttonPlateauApply->Click += gcnew System::EventHandler(this, &DataForm::ApplyPlateauSettings);
				this->buttonPlateauLoad->Name = L"buttonPlateauLoad";
				this->buttonPlateauLoad->Text = L"Данные из файла Загрузить";
				this->buttonPlateauLoad->Size = System::Drawing::Size(178, 30);
				this->buttonPlateauLoad->UseVisualStyleBackColor = true;
				this->buttonPlateauLoad->Anchor = System::Windows::Forms::AnchorStyles::Right;
				this->buttonPlateauLoad->Click += gcnew System::EventHandler(this, &DataForm::LoadPlateauSettings);
				this->buttonPlateauRefresh->Text = L"Обновить";
				this->buttonPlateauRefresh->Size = System::Drawing::Size(110, 30);
				this->buttonPlateauRefresh->UseVisualStyleBackColor = true;
				this->buttonPlateauRefresh->Anchor = System::Windows::Forms::AnchorStyles::Left;
				this->buttonPlateauRefresh->Click += gcnew System::EventHandler(this, &DataForm::ReadPlateauDiagnostics);
				this->buttonPlateauGraph->Text = L"График";
				this->buttonPlateauGraph->Size = System::Drawing::Size(110, 30);
				this->buttonPlateauGraph->UseVisualStyleBackColor = true;
				this->buttonPlateauGraph->Anchor = System::Windows::Forms::AnchorStyles::Left;
				this->buttonPlateauGraph->Click += gcnew System::EventHandler(this, &DataForm::ShowPlateauGraph);
				this->buttonPlateauApply->Enabled = false;
				this->buttonPlateauInfo->AccessibleName = L"Информация";
				this->buttonPlateauInfo->Font = gcnew System::Drawing::Font(L"Segoe UI Symbol", 10.0F);
				this->plateauInfoTip->SetToolTip(this->buttonPlateauInfo, L"Информация");
				this->plateauSettingsGrid->Dock = System::Windows::Forms::DockStyle::Fill;
				this->plateauSettingsGrid->RowHeadersVisible = false;
				this->plateauSettingsGrid->AllowUserToAddRows = false;
				this->plateauSettingsGrid->AllowUserToDeleteRows = false;
				this->plateauSettingsGrid->AutoSizeColumnsMode = System::Windows::Forms::DataGridViewAutoSizeColumnsMode::Fill;
				this->plateauSettingsGrid->ColumnHeadersHeightSizeMode = System::Windows::Forms::DataGridViewColumnHeadersHeightSizeMode::AutoSize;
				this->plateauSettingsGrid->Columns->AddRange(gcnew cli::array<System::Windows::Forms::DataGridViewColumn^>(4) { this->plateauParameterColumn, this->plateauDescriptionColumn, this->plateauValueColumn, this->plateauBoundsColumn });
				this->plateauStateGrid->Dock = System::Windows::Forms::DockStyle::Fill;
				this->plateauStateGrid->RowHeadersVisible = false;
				this->plateauStateGrid->AllowUserToAddRows = false;
				this->plateauStateGrid->AllowUserToDeleteRows = false;
				this->plateauStateGrid->AutoSizeColumnsMode = System::Windows::Forms::DataGridViewAutoSizeColumnsMode::Fill;
				this->plateauStateGrid->ColumnHeadersHeightSizeMode = System::Windows::Forms::DataGridViewColumnHeadersHeightSizeMode::AutoSize;
				this->plateauStateGrid->Columns->AddRange(gcnew cli::array<System::Windows::Forms::DataGridViewColumn^>(3) { this->plateauSignalColumn, this->plateauCurrentColumn, this->plateauUnitsColumn });
				this->plateauStateGrid->ReadOnly = true;
				this->plateauParameterColumn->HeaderText = L"Параметр";
				this->plateauParameterColumn->ReadOnly = true;
				this->plateauParameterColumn->SortMode = System::Windows::Forms::DataGridViewColumnSortMode::NotSortable;
				this->plateauDescriptionColumn->HeaderText = L"Назначение и единицы";
				this->plateauDescriptionColumn->ReadOnly = true;
				this->plateauDescriptionColumn->SortMode = System::Windows::Forms::DataGridViewColumnSortMode::NotSortable;
				this->plateauValueColumn->HeaderText = L"Значение";
				this->plateauValueColumn->ReadOnly = false;
				this->plateauValueColumn->SortMode = System::Windows::Forms::DataGridViewColumnSortMode::NotSortable;
				this->plateauBoundsColumn->HeaderText = L"Допустимый диапазон";
				this->plateauBoundsColumn->ReadOnly = true;
				this->plateauBoundsColumn->SortMode = System::Windows::Forms::DataGridViewColumnSortMode::NotSortable;
				this->plateauSignalColumn->HeaderText = L"Состояние ПИД";
				this->plateauSignalColumn->ReadOnly = true;
				this->plateauSignalColumn->SortMode = System::Windows::Forms::DataGridViewColumnSortMode::NotSortable;
				this->plateauCurrentColumn->HeaderText = L"Значение";
				this->plateauCurrentColumn->ReadOnly = true;
				this->plateauCurrentColumn->SortMode = System::Windows::Forms::DataGridViewColumnSortMode::NotSortable;
				this->plateauUnitsColumn->HeaderText = L"Единицы";
				this->plateauUnitsColumn->ReadOnly = true;
				this->plateauUnitsColumn->SortMode = System::Windows::Forms::DataGridViewColumnSortMode::NotSortable;
				this->plateauDescriptionColumn->FillWeight = 230.0F;
				// timerAutoStart
				// 
				this->timerAutoStart->Interval = 30000;
				this->timerAutoStart->Tick += gcnew System::EventHandler(this, &DataForm::timerAutoStart_Tick);
				// 
				// timerAutoRestart
				// 
				this->timerAutoRestart->Interval = 30000;
				this->timerAutoRestart->Tick += gcnew System::EventHandler(this, &DataForm::timerAutoRestart_Tick);
				// 
				// DataForm
				// 
				this->AutoScaleDimensions = System::Drawing::SizeF(9, 20);
				this->AutoScaleMode = System::Windows::Forms::AutoScaleMode::Font;
				this->AutoScroll = true;
				this->AutoSizeMode = System::Windows::Forms::AutoSizeMode::GrowAndShrink;
				this->ClientSize = System::Drawing::Size(1766, 930);
				this->Controls->Add(this->tabControl1);
				this->Controls->Add(this->menuStrip1);
				this->MainMenuStrip = this->menuStrip1;
				this->Name = L"DataForm";
				this->RightToLeft = System::Windows::Forms::RightToLeft::No;
				this->Text = L"Приём данных";
				this->menuStrip1->ResumeLayout(false);
				this->menuStrip1->PerformLayout();
				this->tabControl1->ResumeLayout(false);
				this->tabPage1->ResumeLayout(false);
				this->tabPage1->PerformLayout();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->dataGridView))->EndInit();
				this->tabPage2->ResumeLayout(false);
				this->tabPage2->PerformLayout();
				this->groupBoxWrkAlrMode->ResumeLayout(false);
				this->groupBoxWrkAlrMode->PerformLayout();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->numericUpDownMeasurementInterval))->EndInit();
				this->tabPage3->ResumeLayout(false);
				this->tabPage3->PerformLayout();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->dataGridView2))->EndInit();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->dataGridView1))->EndInit();
				this->tabPage4->ResumeLayout(false);
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->dataGridEquipmentAlarm))->EndInit();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->plateauSettingsGrid))->EndInit();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->plateauStateGrid))->EndInit();
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->plateauSplit))->EndInit();
				this->plateauParameterToolbar->ResumeLayout(false);
				this->plateauStateToolbar->ResumeLayout(false);
				this->plateauParametersGroup->ResumeLayout(false);
				(cli::safe_cast<System::ComponentModel::ISupportInitialize^>(this->plateauStateSplit))->EndInit();
				this->plateauStateSplit->Panel1->ResumeLayout(false);
				this->plateauStateSplit->Panel2->ResumeLayout(false);
				this->plateauStateSplit->Panel2->PerformLayout();
				this->plateauStateSplit->ResumeLayout(false);
				this->plateauStateGroup->ResumeLayout(false);
				this->plateauSplit->Panel1->ResumeLayout(false);
				this->plateauSplit->Panel2->ResumeLayout(false);
				this->plateauSplit->ResumeLayout(false);
				this->plateauSettingsTab->ResumeLayout(false);
				this->ResumeLayout(false);
				this->PerformLayout();

			}
	#pragma endregion
		private:
			System::Void выходToolStripMenuItem_Click(System::Object^ sender, System::EventArgs^ e);
			System::Void buttonEXCEL_Click(System::Object^ sender, System::EventArgs^ e);
			System::Void buttonBrowse_Click(System::Object^ sender, System::EventArgs^ e);
		private:
			int clientPort; // Порт клиента
			String^ clientIP;   // IP-адрес клиента
		public:
			property int ClientPort{
				int get() { return clientPort; }
				void set(int value) { clientPort = value; }
			}
			property String^ ClientIP{
				String ^ get() { return clientIP; }
				void set(String ^ value) { clientIP = value; }
			}
		public:
			void SetData_TextValue(String^ text) {
				Label_Data->Text = text;
			};
			void SetT_def_left_Value(String^ text) {
				T_def_left->Text = text;
			};
			void SetT_def_right_Value(String^ text) {
				T_def_right->Text = text;
			};
			void SetT_def_center_Value(String^ text) {
				T_def_center->Text = text;
			};
			void SetT_product_left_Value(String^ text) {
				T_product_left->Text = text;
			};
			void SetT_product_right_Value(String^ text) {
				T_product_right->Text = text;
			};
			// Метод для обновления всех значений температуры
			void UpdateAllTemperatureValues(cli::array<double>^ temperatures) {
				if (temperatures->Length >= 5) {
					SetT_def_left_Value(temperatures[0].ToString("F1") + "°C");
					SetT_def_right_Value(temperatures[1].ToString("F1") + "°C");
					SetT_def_center_Value(temperatures[2].ToString("F1") + "°C");
					SetT_product_left_Value(temperatures[3].ToString("F1") + "°C");
					SetT_product_right_Value(temperatures[4].ToString("F1") + "°C");
				}
			};

			static void CreateAndShowDataFormInThread(std::queue<std::wstring>& messageQueue,
				std::mutex& mtx,
				std::condition_variable& cv);
		static void CloseForm(const std::wstring& guid);
		static DataForm^ GetFormByGuid(const std::wstring& guid);
		static std::wstring FindFormByClientIP(String^ clientIP); // найти форму по IP-адресу клиента
		static void DelayedGarbageCollection(Object^ state);
			static void ParseBuffer(const char* buffer, size_t size);

			void InitializeDataTable();
			void ProjectServerW::DataForm::AddDataToTable(const char* buffer, size_t size) {	// запуск AddDataToTable без параметров, используется внутренняя таблица
				// Передаём член класса dataTable
				ProjectServerW::DataForm::AddDataToTable(buffer, size, this->dataTable);
			}
			void ProjectServerW::DataForm::AddDataToTable(const char* buffer, size_t size, System::Data::DataTable^ table);
			void ProjectServerW::DataForm::AddDataToTableThreadSafe(cli::array<System::Byte>^ buffer, int size, int port, System::UInt64 sourceSocket, System::Object^ connection);
			// Парсинг лога (Type 0x01): дополняет pendingRow параметрами; при _Wrk=1 добавляет строку в таблицу.
			void AppendControlLogFromConnection(cli::array<System::Byte>^ packet, int size, System::UInt64 sourceSocket, System::Object^ connection);
            void AppendControlLogToDataRow(cli::array<System::Byte>^ packet, int size);

			static cli::array<cli::array<String^>^>^ GetBitFieldNames() {
				static bool initialized = false;
				static gcroot<cli::array<cli::array<String^>^>^> names = nullptr;

				if (!initialized) {
					InitializeBitFieldNames(names);
					initialized = true;
				}

				return names;
			}

			void EnableButton();
			void OnCompletedCycleSaved(System::Guid sessionId, bool succeeded);
            void OnExcelExportCompleted(System::Guid sessionId, bool enableButtonOnComplete, bool exportSucceeded, bool restartAfterExport);
			bool SendCommand(const ::Command& cmd); // Универсальный метод отправки команды (имя определяется автоматически)
			bool SendCommand(const ::Command& cmd, System::String^ commandName, SOCKET socket, System::Object^ connection);
			bool SendCommand(const ::Command& cmd, System::String^ commandName); // Универсальный метод отправки команды с явным именем
		void SendStartCommand(); // Метод для отправки команды START клиенту
		void SendStopCommand(); // Метод для отправки команды STOP клиенту
		void SendResetCommand(); // Метод для отправки команды RESET клиенту
			void SendCommandInfoRequest(); // Метод для запроса статуса обработки последней команды (device-side audit)
		bool SendVersionRequest(); // Метод для запроса версии прошивки контроллера
		bool SendSetIntervalCommand(int intervalSeconds); // Set measurement interval (seconds)
		// Defrost params API: exchange parameters with defroster (compatible with DefrostControl + CommandReceiver on controller)
		bool SetDefrostParam(uint8_t groupId, uint8_t paramId, const ::DefrostParamValue& value);
		bool GetDefrostParam(uint8_t groupId, uint8_t paramId, ::DefrostParamValue* outValue);
		bool GetDefrostGroup(uint8_t groupId, uint8_t page, uint8_t* outData, uint8_t outCapacity, uint8_t* outLength);
		bool RequestPlateauGroup(const ::Command& cmd, ::CommandResponse& response);
		bool GetAlarmFlags(::AlarmFlagsPayload* outFlags); // Запросить регистры аварий устройств и датчиков
		/** Отправить группу параметров (payload как в GET_DEFROST_GROUP). groupId 5 или 6. */
		bool SetDefrostGroup(uint8_t groupId, const uint8_t* payload, uint8_t payloadLen);
		bool LoadDefrostDefaultsOnController();
		void EnsureEquipmentAlarmGridColumns();
		void PopulateEquipmentAlarmGrid(uint16_t deviceFlags, uint16_t sensorFlags);
		void RefreshAlarmFlagsFromController();
		void ScheduleSensorDiagPoll();   // раз в минуту планирует диагностику после пары телеметрия + лог
		void OnSensorDiagLogTimeout(System::Object^ sender, System::EventArgs^ e);
		void CancelSensorDiagPoll();     // отмена ожидания при разрыве связи, запуске и закрытии
		void PollSensorDiag();           // отправка GET_SENSOR_DIAG без ожидания ответа в UI
		void HandleSensorDiagResponse(cli::array<System::Byte>^ packet); // разбор отдельного ответа диагностики в UI
		void LogSensorDiag(const uint8_t* data, int length);
		void UpdateVersionLabelInternal(); // Вспомогательный метод для обновления label_Version из UI потока
		
		// Методы для обработки ответов от контроллера
			void EnqueueResponse(cli::array<System::Byte>^ response, SOCKET sourceSocket, System::Object^ connection);
			bool ReceiveResponse(::CommandResponse& response, SOCKET socket, System::Object^ connection,
                System::UInt64 requestId, cli::array<System::Byte>^% rawResponse);
			void ProcessResponse(const ::CommandResponse& response); // Обработка полученного ответа
			void RestoreLabelCommandsColor(System::Object^ sender, System::EventArgs^ e); // Восстановление цвета Label_Commands
			bool SendCommandAndWaitResponse(const ::Command& cmd, ::CommandResponse& response, System::String^ commandName); // Отправка команды и ожидание ответа с именем
			bool SendCommandAndWaitResponse(const ::Command& cmd, ::CommandResponse& response); // Отправка команды и ожидание ответа (имя автоматически)
			
			void SetProgramStateUi(bool isRunning);	// Единый метод установки состояния кнопок/ламп ПУСК/СТОП
			/** Вызвать из обработчика лога: переключить в «программа запущена», только если ещё не в состоянии «остановлена» (чтобы запоздалый лог после СТОП не затирал кнопки). */
			void EnsureProgramRunningStateFromLog();
			void OnControlLogAbsenceTimerTick(System::Object^ sender, System::EventArgs^ e);
			void OnSendStateTimerTick(System::Object^ sender, System::EventArgs^ e);
			System::Void DataForm_FormClosed(Object^ sender, FormClosedEventArgs^ e);
			System::Void DataForm_HandleDestroyed(Object^ sender, EventArgs^ e);
		private:
			/** UI ПУСК/СТОП и флаги телеметрии после подтверждённого STOP/RESET. Если был stopExportPending — один раз Excel (StartExcelExportThread), без дубля с телеметрией. */
			void ApplyStopLikeSessionStateReset();
			/** Сброс «авторежим» и кнопок при обрыве TCP или при отсутствии телеметрии (без экспорта Excel). Вызывать с UI-потока либо через BeginInvoke. */
			void ResetProgramStateAfterLinkLoss();
			void ScheduleCommandInfoProbe(System::String^ reason);
			void ExecuteCommandInfoProbe();
			void SchedulePostResetInit();
			void OnPostResetInitTimerTick(System::Object^ sender, System::EventArgs^ e);
			System::Void OnHandleCreatedForDeferredStartup(System::Object^ sender, System::EventArgs^ e);
			void SaveSettings();
			void LoadSettings();
			void SyncModeRowFromSwitch();
			void SyncModeSwitchFromGrid();
			void SelectModeRadioButton(bool stm32Mode);
			bool ApplyServerGroupsAfterConnect();
			void UpdateDirectoryTextBox(String^ path);
			void UpdateModeFlagsFromTelemetry(System::DateTime now, const MSGQUEUE_OBJ_t& data, bool wrkBit, bool shdBit);
            void ResolveModesAndFlushPendingRow(
				System::DateTime now,
				const MSGQUEUE_OBJ_t& data,
				bool& outWrkBit,
				bool& outShdBit,
				int& outDeltaCounts);
			void HandleConnectionSetupOnTelemetry(System::DateTime now);
			void UpdateShutdownExportFlags(
				System::DateTime now,
				bool wrkBit,
				bool shdBit,
				int deltaCounts);
			// Обработчик события закрытия формы
			System::Void DataForm_FormClosing(System::Object^ sender, System::Windows::Forms::FormClosingEventArgs^ e);
			
			// Метод для инициализации наименований битов
			static void InitializeBitFieldNames(gcroot<cli::array<cli::array<String^>^>^>& namesRef);

			void TriggerExcelExport();
			bool StartExcelExportThread(bool isEmergency);
			bool StartExcelExportThread(bool isEmergency, int firstRowIndex, bool includeLastRow, bool allowQueueIfBusy);
			bool StartExcelExportThread(bool isEmergency, int firstRowIndex, bool includeLastRow, bool allowQueueIfBusy, bool restartAfterExport);
			void CompleteAutoRestartAfterExport(System::Guid sessionId);
			void OnInactivityTimerTick(Object^ sender, EventArgs^ e);
		private: System::Void textBoxExcelDirectory_TextChanged(System::Object^ sender, System::EventArgs^ e) {
		}
	private: System::Void dataGridView_CellContentClick(System::Object^ sender, System::Windows::Forms::DataGridViewCellEventArgs^ e) {
	}
	private: System::Void menuStrip1_ItemClicked(System::Object^ sender, System::Windows::Forms::ToolStripItemClickedEventArgs^ e) {
	}
	private: System::Void записьВExcelToolStripMenuItem_Click(System::Object^ sender, System::EventArgs^ e) {
	}
	//private: System::Void label1_Click(System::Object^ sender, System::EventArgs^ e) {
	//}
	//private: System::Void label1_Click_1(System::Object^ sender, System::EventArgs^ e) {
	//}
	private: System::Void buttonSTART_Click(System::Object^ sender, System::EventArgs^ e) {
		// Формируем команду "START" для отправки клиенту
		SendStartCommand();
	}
	private: System::Void buttonSTOP_Click(System::Object^ sender, System::EventArgs^ e) {
		// Формируем команду "STOP" для отправки клиенту
		SendStopCommand();
	}
private: System::Void button_RESET_Click(System::Object^ sender, System::EventArgs^ e) {
	// Формируем команду "RESET" для отправки клиенту
	SendResetCommand();
}
private: System::Void buttonSaveMeasurementInterval_Click(System::Object^ sender, System::EventArgs^ e) {
	int intervalSeconds = System::Decimal::ToInt32(numericUpDownMeasurementInterval->Value);
	SendSetIntervalCommand(intervalSeconds);
	if (sendStateTimer != nullptr)
		sendStateTimer->Interval = Math::Max(1000, intervalSeconds * 1000);
}
private: System::Void button_CMDINFO_Click(System::Object^ sender, System::EventArgs^ e);

// ====================================================================
// Обработчики автозапуска по времени (объявления)
// ====================================================================
	
	private: System::Void checkBoxAutoStart_CheckedChanged(System::Object^ sender, System::EventArgs^ e);
	private: System::Void timerAutoStart_Tick(System::Object^ sender, System::EventArgs^ e);
	private: System::Void RestoreAutoStartColor(System::Object^ sender, System::EventArgs^ e);
	private: System::Void dateTimePickerAutoStart_ValueChanged(System::Object^ sender, System::EventArgs^ e);
	private: System::Void checkBoxAutoRestart_CheckedChanged(System::Object^ sender, System::EventArgs^ e);
	private: System::Void timerAutoRestart_Tick(System::Object^ sender, System::EventArgs^ e);
	private: System::Void RestoreAutoRestartColor(System::Object^ sender, System::EventArgs^ e);
	private: System::Void dateTimePickerAutoRestart_ValueChanged(System::Object^ sender, System::EventArgs^ e);
	private: System::Void tabControl1_SelectedIndexChanged(System::Object^ sender, System::EventArgs^ e);
	private: System::Void buttonLoadFromFile_Click(System::Object^ sender, System::EventArgs^ e);
	private: System::Void buttonSaveToFile_Click(System::Object^ sender, System::EventArgs^ e);
	private: System::Void buttonReadParameters_Click(System::Object^ sender, System::EventArgs^ e);
	private: System::Void AutoReadParametersFromController();
	private: System::Void buttonWriteParameters_Click(System::Object^ sender, System::EventArgs^ e);
	private: System::Void buttonLoadDefrostDefaults_Click(System::Object^ sender, System::EventArgs^ e);
	private: System::Void dataGridView1_CellValueChanged(System::Object^ sender, System::Windows::Forms::DataGridViewCellEventArgs^ e);
	private: System::Void dataGridView1_RowChanged(System::Object^ sender, System::Windows::Forms::DataGridViewRowEventArgs^ e);
	private: System::Void dataGridView2_CellValueChanged(System::Object^ sender, System::Windows::Forms::DataGridViewCellEventArgs^ e);
	private: System::Void modeRadioButton_CheckedChanged(System::Object^ sender, System::EventArgs^ e);
	private: System::Void dataGridView2_RowChanged(System::Object^ sender, System::Windows::Forms::DataGridViewRowEventArgs^ e);
	private: System::Void buttonCheckAlarm_Click(System::Object^ sender, System::EventArgs^ e);
	void LoadDataGridView1Defaults();
	void LoadDataGridView1FromFile();
	void SaveDataGridView1ToFile();
	void LoadDataGridView2Defaults();
	void LoadDataGridView2FromFile();
	void SaveDataGridView2ToFile();
	/** Загрузить параметры в таблицы 1 и 2 из листов Excel (Параметры по фазам, Параметры общие). */
	void LoadParamsFromExcelFile(System::String^ filePath);
	System::Data::DataTable^ BuildPhaseParamsDataTableForExcel();
	System::Data::DataTable^ BuildGlobalParamsDataTableForExcel();
	System::Data::DataTable^ BuildEquipmentAlarmDataTableForExcel();
	/** Заполнить dataGridView1 из payload ответа GET_DEFROST_GROUP(groupId=5). Параметры по фазам (WarmUP, Plateau, Finish). */
	void FillDataGridView1FromGroup5Payload(const uint8_t* payload, uint8_t payloadLen);
	/** Заполнить dataGridView2 из payload ответа GET_DEFROST_GROUP(groupId=6). Общие параметры. */
	void FillDataGridView2FromGroup6Payload(const uint8_t* payload, uint8_t payloadLen);
	
};  // Конец класса DataForm

// Неуправляемый класс для хранения потоков (вне управляемого класса DataForm)
class ThreadStorage {
	public:
		static void StoreThread(const std::wstring& guid, std::thread& thread);
		static void StopThread(const std::wstring& guid);
	private:
		// Функция для определения статической переменной Mutex для потока
		static std::mutex& GetMutex();
		// Функция для определения статической переменной map для потока
		static std::map<std::wstring, std::thread>& GetThreadMap();
	};

}  // Конец namespace ProjectServerW


