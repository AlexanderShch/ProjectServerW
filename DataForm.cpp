#include "CycleTelemetry.h"
#include "DataForm.h"
#include "Chart.h"
#include "FormExcel.h"
#include "Commands.h"               // Command, DefrostParam и обмен с контроллером
#include "SocketSend.h"
#include "PacketQueueProcessor.h"   // per-socket Очередь команд (ACK от контроллера vs ответы в UI)
#include "ReceivedPacketLog.h"
#include <objbase.h>                // для CoCreateGuid — генерация уникального идентификатора окна
#include <string>
#include <cstring>
#include <cstddef>
#include <vcclr.h>  // для gcnew
#include <msclr/marshal_cppstd.h>

// общая логика для всех окон в PI Process
using namespace System::Diagnostics;
using namespace ProjectServerW; // пространство имён приложения
using namespace Microsoft::Office::Interop::Excel;

std::map<std::wstring, gcroot<DataForm^>> formData_Map; // глобальная карта окон formData_Map

namespace
{
    static const short kSensorNoDataMarker = (short)-32768;

    static String^ FormatTelemetryTemperature(short rawValue)
    {
        if (rawValue == kSensorNoDataMarker)
        {
            return "--";
        }
        return (rawValue / 10.0).ToString("F1") + "°C";
    }
}

// Keep font-dependent sizing outside InitializeComponent: the WinForms CodeDOM
// designer cannot parse local scopes/loops in its generated initialization method.
void ProjectServerW::DataForm::InitializeParameterColumnWidths() {
    const int parameterWidth = System::Windows::Forms::TextRenderer::MeasureText(
        L"00000000", dataGridView2->Font).Width;
    Parameter2->MinimumWidth = parameterWidth;
    Parameter2->Width = parameterWidth;
    const int valueWidth = System::Windows::Forms::TextRenderer::MeasureText(
        L"0000000", dataGridView2->Font).Width;
    Value->MinimumWidth = valueWidth;
    Value->Width = valueWidth;
    const int nameWidth = System::Windows::Forms::TextRenderer::MeasureText(
        L"000000", dataGridView1->Font).Width;
    Parameter->MinimumWidth = nameWidth;
    Parameter->Width = nameWidth;
    const int phaseWidth = System::Windows::Forms::TextRenderer::MeasureText(
        L"0000", dataGridView1->Font).Width;
    cli::array<System::Windows::Forms::DataGridViewTextBoxColumn^>^ phaseColumns =
        gcnew cli::array<System::Windows::Forms::DataGridViewTextBoxColumn^> { WarmUP, Plateau, Finish };
    for each (System::Windows::Forms::DataGridViewTextBoxColumn^ column in phaseColumns) {
        column->MinimumWidth = phaseWidth;
        column->Width = phaseWidth;
    }
}

// Пакет лога алгоритма (Type 0x01): сначала отфильтрованные температуры 6 датчиков 0..5 (°C),
// затем текущая фаза + группа 3 — переменные алгоритма (совпадает с ControlLogPayload_t на контроллере).
#pragma pack(push, 1)
typedef struct {
    float T_filt_C[6];
    uint8_t phase;
    float eT_common, heatScale01;
    float uCommon_TEN, trim_TEN, uLeft_TEN, uRight_TEN;
    float leftTen1Duty, leftTen2Duty, rightTen1Duty, rightTen2Duty;
    float w_sup_avg, wErr, injDuty;
    float rate_Cps;
    float fishHot_C, fishCold_C;
    float pidIntegral, pidDerivative, pidFeedforward, pidWaterDuty;
    // Добавлено в конец: первые 105 байт совместимы с прежним форматом лога.
    float pidProportional;
    float supplyAverage_C; // Температура подачи, использованная регулятором.
} ControlLogPayload_t;
static_assert(sizeof(ControlLogPayload_t) == 113, "ControlLogPayload_t size must be 113 bytes");

/* Ответ GET_DEFROST_GROUP(groupId=5): структура совпадает с DefrostLogPhasePayload_t на контроллере. */
namespace { constexpr int DEFROST_PHASE_COUNT_SERVER = 3; }
typedef struct {
    float fishHotMax_C[DEFROST_PHASE_COUNT_SERVER];
    float fishHotRateMax_Cps[DEFROST_PHASE_COUNT_SERVER];
    float fishDeltaMax_C[DEFROST_PHASE_COUNT_SERVER];
    float supplySet_C[DEFROST_PHASE_COUNT_SERVER];
    float supplyMax_C[DEFROST_PHASE_COUNT_SERVER];
    float returnTargetRH_percent[DEFROST_PHASE_COUNT_SERVER];
} DefrostLogPhasePayload_t;
static_assert(sizeof(DefrostLogPhasePayload_t) == DEFROST_GROUP5_PAYLOAD_SIZE,
    "DefrostLogPhasePayload_t size differs from protocol constant");

/* Ответ GET_DEFROST_GROUP(groupId=6): структура совпадает с DefrostLogGlobalPayload_t на контроллере. */
namespace { constexpr int DEFROST_MAX_SENSOR_COUNT_SERVER = 6; }   /* совпадает с DEFROST_MAX_SENSOR_COUNT на контроллере (датчики 0..5) */
typedef struct {
    float leftRightTrimGain;
    float leftRightTrimMaxEq;
    float piKp;
    float piKi;
    float wDeadband_kgkg;
    float injHysteresisRH_percent; /* гистерезис форсунки ±% RH (слот бывш. injGain) */
    uint16_t outDamperTimer_s;
    uint16_t outFanDelay_s;
    uint16_t outHold_s;
    uint16_t tenMinHold_s;
    uint16_t injMinHold_s;
    uint16_t airOnlyPhaseWarmUp_min;
    uint16_t airOnlyPhasePlateau_min;
    uint16_t maxRuntime_min;
    float fishColdTarget_C;          /* целевая мин. Т рыбы °C; при достижении — автоостанов алгоритма */
    uint8_t debugDisableTargetTStop; /* 1 = отладка: отключить автостоп по целевой Т, 0 = автостоп включен */
    uint8_t debugDisableDeviceSwitchCheck; /* 1 = отладка: отключить проверку соответствия входов/выходов, 0 = проверка включена */
    uint8_t useNewWrkAlrAlgorithm; /* 1 = автоматическое управление, 0 = только старые импульсы по СТАРТ/СТОП */
    uint8_t sensorUseInDefrost[DEFROST_MAX_SENSOR_COUNT_SERVER];
    uint8_t forbidHumidityReduceWhileRunning; /* 1 = запрет снижения влажности вытяжкой во время работы */
    float humidityThresholdRH_percent; /* пороговая RH %: работа и продувка */
    uint16_t purgeTimeout_s; /* таймаут продувки, с */
} DefrostLogGlobalPayload_t;
static_assert(sizeof(DefrostLogGlobalPayload_t) == DEFROST_GROUP6_PAYLOAD_SIZE,
    "DefrostLogGlobalPayload_t size differs from protocol constant");
static_assert(offsetof(DefrostLogGlobalPayload_t, useNewWrkAlrAlgorithm) == 46u,
    "Group 6 mode flag offset differs from protocol");
static_assert(offsetof(DefrostLogGlobalPayload_t, forbidHumidityReduceWhileRunning) == 53u,
    "Group 6 forbidHumidityReduceWhileRunning offset differs from protocol");
static_assert(offsetof(DefrostLogGlobalPayload_t, humidityThresholdRH_percent) == 54u,
    "Group 6 humidityThresholdRH_percent offset differs from protocol");
static_assert(offsetof(DefrostLogGlobalPayload_t, purgeTimeout_s) == 58u,
    "Group 6 purgeTimeout_s offset differs from protocol");
static_assert(sizeof(DefrostLogGlobalPayload_t) + 2 <= (MAX_COMMAND_SIZE - 6),
    "GET_DEFROST_GROUP(group6): response payload+header exceeds CommandResponse::data capacity");
#pragma pack(pop)

// Совпадает с форматом пакета в типе MSGQUEUE_OBJ_t на STM32
void ProjectServerW::DataForm::ParseBuffer(const char* buffer, size_t size) {

    MSGQUEUE_OBJ_t data;

    // buffer содержит: [Type][Cmd][Status][DataLen][Data...][CRC16]
    if (size < 4 + sizeof(data) + 2) {
        return; // недостаточно байт для пакета
    }
    memcpy(&data, buffer + 4, sizeof(data));
}

// Обновление внутренних флагов автомата по текущей телеметрии. 
void ProjectServerW::DataForm::UpdateModeFlagsFromTelemetry(
    DateTime now, const MSGQUEUE_OBJ_t& data, bool wrkBit, bool shdBit)
{
    const bool wasActive = controllerAutoModeActive;
    const bool wasShuttingDown = postStopCaptureActive;
    const CycleTelemetry phase = ClassifyCycleTelemetry(
        data.SensorQuantity == SQ && data.SensorType[SQ - 1] == 4 && data.Active[SQ - 1] != 0,
        static_cast<uint16_t>(data.T[SQ - 1]), wrkBit, shdBit);
    if (phase == CycleTelemetry::Shutdown || phase == CycleTelemetry::Working) {
        if (!wasActive || (wasShuttingDown && phase == CycleTelemetry::Working))
            PrepareNewLogSession(now);
        controllerAutoModeActive = true;
        awaitingCycleCompletion = true;
        postStopCaptureActive = shdBit;
        if (shdBit && (!wasShuttingDown || telemetryInterrupted)) {
            labelDefrosterState->Text = L"Идёт завершение цикла. Ожидание подтверждения контроллера.";
        }
        else if (phase == CycleTelemetry::Working) {
            labelDefrosterState->Text = L"Цикл дефростации выполняется.";
        }
    }
    else if (wasActive && phase == CycleTelemetry::IdleGateOpen && awaitingCycleCompletion) {
        controllerAutoModeActive = false;
        awaitingCycleCompletion = false;
        postStopCaptureActive = false;
        stopExportPending = true;
        shdWrkZeroStableCounts = 0;
        lastStopSuccessTime = now;
        String^ message = String::Format(
            L"Цикл дефростации завершён. Полное открытие ворот подтверждено. Подтверждение получено {0:dd.MM.yyyy HH:mm:ss}.", now);
        if (lastFishCold_C_Valid)
            message += String::Format(L" Мин. температура рыбы: {0:F1} °C.", lastFishCold_C);
        labelDefrosterState->Text = message;
        labelDefrosterState->ForeColor = System::Drawing::Color::Blue;
        GlobalLogger::LogMessage("Information: " + message);
    }
    else if (wasActive && telemetryInterrupted && phase == CycleTelemetry::Unconfirmed) {
        labelDefrosterState->Text = L"Связь восстановлена. Ожидание подтверждения завершения цикла.";
    }
    telemetryInterrupted = false;

    // Обновляем UI программы
    if (this->InvokeRequired) {   // Если вызов требуется в другом потоке
        // Вызываем метод SetProgramStateUi в другом потоке
        this->BeginInvoke(gcnew System::Action<bool>(this, &DataForm::SetProgramStateUi), controllerAutoModeActive);    
    }
    else {   // Если вызов не требуется в другом потоке
        // Вызываем метод SetProgramStateUi в текущем потоке
        SetProgramStateUi(controllerAutoModeActive);
    }
}

// Обработка установки соединения при получении телеметрии (например, при подключении устройства).
void ProjectServerW::DataForm::HandleConnectionSetupOnTelemetry(DateTime now)   // Текущее время
{
    if (reconnectFixationLogPending) {   // Если есть запрос на запись в лог при подключении устройства
        reconnectFixationLogPending = false;   // Сбрасываем флаг запроса на запись в лог при подключении устройства
        GlobalLogger::LogMessage(String::Format(
            "Information: Устройство подключено к порту (Port {1}), GUID: {0}",
            (this->ClientIP != nullptr ? this->ClientIP : ""),
            clientPort));
    }

    if (!firstDataReceived) {   // Если первые данные ещё не получены
        firstDataReceived = true;   // Устанавливаем флаг первых данных получены
        dataCollectionStartTime = now;   // Устанавливаем время начала сбора данных
        dataCollectionEndTime = DateTime::MinValue;   // Сбрасываем время окончания сбора данных
        excelFileName = "WorkData_Port" + clientPort.ToString();   // Устанавливаем имя файла Excel
        dataExportedToExcel = false;   // Сбрасываем флаг экспорта данных в Excel
        SetProgramStateUi(false);   // Устанавливаем UI программы в режим неавтоматического алгоритма
    }

    // Таймаут автоперезапуска: если после STOP прошло 20 минут без экспорта — отменяем ожидание.
    if (autoRestartPending && autoRestartStopIssuedTime != DateTime::MinValue) {
        // Если после STOP прошло 20 минут без экспорта — отменяем ожидание.
        TimeSpan waited = now.Subtract(autoRestartStopIssuedTime);   // Вычисляем время ожидания
        const double safetyTimeoutMinutes = 20;   // Таймаут ожидания в минутах
        if (waited.TotalMinutes >= safetyTimeoutMinutes) {   // Если время ожидания >= таймаута
            autoRestartPending = false;   // Сбрасываем флаг автоперезапуска
            autoRestartStopIssuedTime = DateTime::MinValue;   // Сбрасываем время выдачи STOP
        }
    }
    // Если автоперезапуск не запущен, или время ожидания < таймаута, продолжаем ожидание.
}

// Определение режимов по _Wrk/_Shd и установка внутренних флагов автомата.
void ProjectServerW::DataForm::ResolveModesAndFlushPendingRow(
    DateTime now,
    const MSGQUEUE_OBJ_t& data,             // Структура пакета по контракту (совпадает с контроллером) из ParseBuffer
    bool& outWrkBit,                        // Флаг _Wrk
    bool& outShdBit,                        // Флаг _Shd
    int& outDeltaCounts)                    // Дельта времени из UpdateModeFlagsFromTelemetry
{
    // Определение режимов по _Wrk/_Shd и установка внутренних флагов автомата.
    const uint16_t doBits = data.H[SQ - 1];   // Получаем флаги _Wrk/_Shd из структуры пакета
    outWrkBit = unifiedEvents ? processDataAvailable : (doBits & (1u << 14)) != 0;   // Флаг _Wrk
    outShdBit = (data.ShutdownActive != 0);   // Флаг _Shd
    outDeltaCounts = 1;   // Дельта времени
    // Обновляем внутренние флаги автомата
    UpdateModeFlagsFromTelemetry(now, data, outWrkBit, outShdBit);

    // фиксируем старую строку как есть, чтобы не терять телеметрию на переходах _Wrk/_Shd.
    System::Threading::Monitor::Enter(dataTableSync);
    try {
        if (pendingRow != nullptr) {
            bool shouldFlushPending = true;
            try {
                Object^ prevTimeObj = pendingRow["Time"];
                if (prevTimeObj != nullptr && prevTimeObj != System::DBNull::Value) {
                    const uint16_t prevTime = Convert::ToUInt16(prevTimeObj);
                    shouldFlushPending = (prevTime != data.Time);
                }
            }
            catch (...) {
                shouldFlushPending = true;
            }

            if (shouldFlushPending) {
                if (dataGridView != nullptr && !dataGridView->IsDisposed) {
                    dataGridView->SuspendLayout();
                }
                try {
                    dataTable->Rows->Add(pendingRow);
                    dataExportedToExcel = false;
                }
                finally {
                    if (dataGridView != nullptr && !dataGridView->IsDisposed) {
                        dataGridView->ResumeLayout(false);
                    }
                }
                pendingRow = nullptr;
                pendingRowWrkBit = false;
            }
        }
    }
    finally {
        System::Threading::Monitor::Exit(dataTableSync);
    }
}

// Обновление флагов экспорта данных в EXCEL при завершении post-shutdown.
void ProjectServerW::DataForm::UpdateShutdownExportFlags(
    DateTime now,   // Текущее время
    bool wrkBit,   // Флаг _Wrk
    bool shdBit,   // Флаг _Shd
    int deltaCounts)   // Дельта времени
{
    // Если автомат активен, сбрасываем флаг экспорта данных в Excel и счётчик стабильных отсчётов _Shd=0 && _Wrk=0
    if (controllerAutoModeActive) {   // Если автомат активен
        stopExportPending = false;   // Сбрасываем флаг экспорта данных в Excel
        shdWrkZeroStableCounts = 0;   // Сбрасываем счётчик стабильных отсчётов _Shd=0 && _Wrk=0
    }
    else if (stopExportPending) {   // Если флаг экспорта данных в Excel установлен
        if (!postStopCaptureActive && !wrkBit && !shdBit) {   // Если post-shutdown не активен, _Wrk=0 и _Shd=0
            shdWrkZeroStableCounts += deltaCounts;   // Увеличиваем счётчик стабильных отсчётов _Shd=0 && _Wrk=0
        }
        else {   // Если post-shutdown активен, _Wrk=1 или _Shd=1
            shdWrkZeroStableCounts = 0;   // Сбрасываем счётчик стабильных отсчётов _Shd=0 && _Wrk=0
        }

        // Если счётчик стабильных отсчётов _Shd=0 && _Wrk=0 >= 10, запускаем экспорт данных в Excel
        if (shdWrkZeroStableCounts >= 10) {
            if (dataCollectionEndTime == DateTime::MinValue) {   // Если время окончания сбора данных не установлено
                dataCollectionEndTime = now;   // Устанавливаем время окончания сбора данных
            }
            if (!QueueCompletedCycle(now, -1, autoRestartPending)) return;
            stopExportPending = false;   // Сбрасываем флаг экспорта данных в Excel
            shdWrkZeroStableCounts = 0;   // Сбрасываем счётчик стабильных отсчётов _Shd=0 && _Wrk=0
        }
    }
}

bool ProjectServerW::DataForm::QueueCompletedCycle(DateTime now, int firstRowIndex, bool restartAfterExport) {
    if (endDataCaptureActive || endDataCapturePending) return false;
    FlushPendingLogRow();
    dataCollectionEndTime = now;
    exportingCompletedCycle = true;
    bool queued = false;
    try { queued = StartExcelExportThread(true, firstRowIndex, true, true, restartAfterExport); }
    finally { exportingCompletedCycle = false; }
    if (queued) {
        completedCycleRowCount = dataTable->Rows->Count;
        completedCycleId = logSessionId;
        completedCycleEnd = now;
        endDataDeadline = now.AddHours(2);
        endDataCapturePending = true;
        timerEndData->Start();
    }
    return queued;
}

void ProjectServerW::DataForm::OnCompletedCycleSaved(Guid sessionId, bool succeeded) {
    if (InvokeRequired) {
        BeginInvoke(gcnew System::Action<Guid, bool>(this, &DataForm::OnCompletedCycleSaved), sessionId, succeeded);
        return;
    }
    if (!endDataCapturePending || completedCycleId != sessionId || logSessionId != sessionId) return;
    if (succeeded) BeginEndDataCapture(completedCycleEnd);
    else GlobalLogger::LogMessage(L"Error: WorkData не сохранён. Таблица сохранена в памяти; сбор послеостановочных данных продолжается.");
}

// WorkData owns a snapshot; retain incoming tail rows while waiting for SaveAs.
void ProjectServerW::DataForm::BeginEndDataCapture(DateTime now) {
    System::Threading::Monitor::Enter(dataTableSync);
    try {
        FlushPendingLogRow();
        const int firstTailRow = Math::Min(completedCycleRowCount, dataTable->Rows->Count);
        if (firstTailRow > 0) {
            // Сохраняем только строки EndData. Сам объект таблицы остаётся тем же,
            // так как текущий обработчик телеметрии может ещё добавлять в него строки.
            // Rows->Clear сохраняет ещё не добавленную строку этого обработчика.
            System::Data::DataTable^ tail = nullptr;
            if (firstTailRow < dataTable->Rows->Count) {
                tail = dataTable->Clone();
                for (int i = firstTailRow; i < dataTable->Rows->Count; ++i)
                    tail->ImportRow(dataTable->Rows[i]);
            }
            if (tail == nullptr) {
                dataTable->Rows->Clear();
            } else {
                // На время возврата EndData отключаем привязку, сохраняя колонки.
                // Иначе окно обновится после каждой возвращённой строки.
                auto grid = dataGridView;
                const bool bound = grid != nullptr && !grid->IsDisposed && grid->DataSource == dataTable;
                const bool autoGenerate = bound && grid->AutoGenerateColumns;
                try {
                    if (bound) {
                        grid->AutoGenerateColumns = false;
                        grid->DataSource = nullptr;
                    }
                    dataTable->Rows->Clear();
                    for each (System::Data::DataRow^ row in tail->Rows)
                        dataTable->ImportRow(row);
                }
                finally {
                    if (bound && !grid->IsDisposed) {
                        grid->DataSource = dataTable;
                        grid->AutoGenerateColumns = autoGenerate;
                    }
                }
            }
        }
        endDataCapturePending = false;
        siemensSessionStartRowIndex = 0;
        dataCollectionStartTime = now;
        dataCollectionEndTime = DateTime::MinValue;
        endDataDeadline = now.AddHours(2);
        endDataCaptureActive = true;
        dataExportedToExcel = false;
        timerEndData->Start();
    }
    finally { System::Threading::Monitor::Exit(dataTableSync); }
    GlobalLogger::LogMessage(L"Information: Начат сбор EndData на 2 часа после завершения цикла");
}

bool ProjectServerW::DataForm::FinishEndDataCapture(DateTime now) {
    if (endDataCapturePending) BeginEndDataCapture(completedCycleEnd);
    if (!endDataCaptureActive) return true;
    FlushPendingLogRow();
    dataCollectionEndTime = now < endDataDeadline ? now : endDataDeadline;
    if (dataTable->Rows->Count > 0 && !StartExcelExportThread(true, -1, true, true))
        return false;
    endDataCaptureActive = false;
    timerEndData->Stop();
    pendingRow = nullptr;
    pendingRowWrkBit = false;
    dataTable->Rows->Clear();
    siemensSessionStartRowIndex = 0;
    dataExportedToExcel = true;
    return true;
}

void ProjectServerW::DataForm::PrepareNewLogSession(DateTime now) {
    if (InvokeRequired) {
        Invoke(gcnew System::Action<DateTime>(this, &DataForm::PrepareNewLogSession), now);
        return;
    }
    // A new START can arrive before shutdown confirmation has queued WorkData.
    if (!endDataCaptureActive && !endDataCapturePending &&
        (pendingRow != nullptr || dataTable->Rows->Count > 0)) {
        if (!QueueCompletedCycle(now, siemensRecordingActive ? siemensSessionStartRowIndex : -1, false))
            throw gcnew System::InvalidOperationException(L"Не удалось поставить предыдущий WorkData в очередь");
    }
    if (!FinishEndDataCapture(now))
        throw gcnew System::InvalidOperationException(L"Не удалось поставить EndData в очередь экспорта");
    logSessionId = Guid::NewGuid();
    awaitingCycleCompletion = false;
    stopExportPending = false;
    shdWrkZeroStableCounts = 0;
    postStopCaptureActive = false;
    dataCollectionStartTime = now;
    dataCollectionEndTime = DateTime::MinValue;
    dataExportedToExcel = false;
}

void ProjectServerW::DataForm::FlushPendingLogRow() {
    System::Threading::Monitor::Enter(dataTableSync);
    try {
        if (pendingRow != nullptr && pendingRow->RowState == System::Data::DataRowState::Detached) {
            dataTable->Rows->Add(pendingRow);
            dataExportedToExcel = false;
        }
        pendingRow = nullptr;
        pendingRowWrkBit = false;
    }
    finally { System::Threading::Monitor::Exit(dataTableSync); }
}

void ProjectServerW::DataForm::ApplyConfirmedStart() {
    if (InvokeRequired) {
        Invoke(gcnew MethodInvoker(this, &DataForm::ApplyConfirmedStart));
        return;
    }
    // Siemens recording is controlled by But_Start telemetry, not the command ACK.
    if (radioButtonSiemens != nullptr && radioButtonSiemens->Checked) return;
    if (!controllerAutoModeActive) PrepareNewLogSession(DateTime::Now);
    controllerAutoModeActive = true;
    lastControlLogTime = DateTime::Now;
    SetProgramStateUi(true);
}

System::Void ProjectServerW::DataForm::timerEndData_Tick(System::Object^ sender, System::EventArgs^ e) {
    if ((endDataCaptureActive || endDataCapturePending) && DateTime::Now >= endDataDeadline)
        FinishEndDataCapture(endDataDeadline);
}

void ProjectServerW::DataForm::ApplyStopLikeSessionStateReset()
{
    awaitingCycleCompletion = false;
    // Сначала снимаем ожидание экспорта с телеметрии, чтобы не запустить второй экспорт в UpdateShutdownExportFlags.
    const bool flushExcelFromPendingStop = stopExportPending;   // Флаг ожидания экспорта данных в Excel
    if (flushExcelFromPendingStop) {
        stopExportPending = false;   // Сбрасываем флаг ожидания экспорта данных в Excel
        shdWrkZeroStableCounts = 0;   // Сбрасываем счётчик стабильных отсчётов _Shd=0 && _Wrk=0
    }

    if (InvokeRequired) {
        Invoke(gcnew System::Action<bool>(this, &DataForm::SetProgramStateUi), false);   // Вызываем метод SetProgramStateUi в другом потоке
    }
    else {
        SetProgramStateUi(false);   // Вызываем метод SetProgramStateUi в текущем потоке
    }
    controllerAutoModeActive = false;   // Сбрасываем флаг автомата
    lastControlLogTime = DateTime::MinValue;   // Сбрасываем время последнего логирования
    lastStopSuccessTime = DateTime::Now;   // Сбрасываем время последнего успешного останова
    postStopCaptureActive = false;   // Сбрасываем флаг активного post-shutdown

    if (flushExcelFromPendingStop) {
        const DateTime now = DateTime::Now;   // Текущее время
        if (dataCollectionEndTime == DateTime::MinValue) {
            dataCollectionEndTime = now;   // Устанавливаем время окончания сбора данных
        }
        try {
            QueueCompletedCycle(now, -1, autoRestartPending);
        }
        catch (Exception^ ex) {
            GlobalLogger::LogMessage("Ошибка: экспорт в Excel при STOP/RESET (ожидался по stopExportPending): " + ex->ToString());   // Логируем ошибку
        }
    }
}

void ProjectServerW::DataForm::AttachClientSocket(SOCKET socket, System::Object^ connection)
{
    System::Threading::Monitor::Enter(socketStateGate);
    try {
        const SOCKET previous = ClientSocket;
        if (previous != INVALID_SOCKET && previous != socket) {
            shutdown(previous, SD_BOTH);
            GlobalLogger::LogMessage("Information: Reconnect: drop old socket " + ClientIP);
        }
        System::Threading::Monitor::Enter(exchangeGate);
        try {
            exchangeCode = -1;
        } finally { System::Threading::Monitor::Exit(exchangeGate); }
        CancelControllerRequests();
        commandConnection = connection;
        ClientSocket = socket;
    }
    finally {
        System::Threading::Monitor::Exit(socketStateGate);
    }
}

void ProjectServerW::DataForm::DetachClientSocket(SOCKET socket)
{
    System::Threading::Monitor::Enter(socketStateGate);
    try {
        if (ClientSocket == socket) {
            CancelControllerRequests();
            commandConnection = nullptr;
            ClientSocket = INVALID_SOCKET;
        }
    }
    finally {
        System::Threading::Monitor::Exit(socketStateGate);
    }
}

System::Object^ ProjectServerW::DataForm::GetCommandConnection(SOCKET socket)
{
    System::Threading::Monitor::Enter(socketStateGate);
    try {
        return ClientSocket == socket ? commandConnection : nullptr;
    }
    finally {
        System::Threading::Monitor::Exit(socketStateGate);
    }
}

void ProjectServerW::DataForm::ResetProgramStateAfterLinkLoss()
{
    if (this == nullptr || this->IsDisposed || this->Disposing)
        return;

    // Ожидание лога старого соединения не должно отправить диагностику в новый сокет.
    CancelSensorDiagPoll();
    if (telemetryInterrupted) return;
    telemetryInterrupted = true;
    if (controllerAutoModeActive) awaitingCycleCompletion = true;
    shdWrkZeroStableCounts = 0;
    FlushPendingLogRow();
    if (controllerAutoModeActive) {
        labelDefrosterState->Text = L"Нет телеметрии. Ожидание состояния цикла от контроллера.";
        GlobalLogger::LogMessage(labelDefrosterState->Text);
    }
}
// Обработка выхода из программы.
System::Void ProjectServerW::DataForm::выходToolStripMenuItem_Click(System::Object^ sender, System::EventArgs^ e)
{
    try {
        // Завершаем TCP для текущего окна сразу, чтобы recv/командные потоки быстрее вышли.
        if (this->ClientSocket != INVALID_SOCKET) {
            closesocket(this->ClientSocket);
            this->ClientSocket = INVALID_SOCKET;
        }
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Ошибка при закрытии сокета в Выход(DataForm): " + ex->Message);
    }

    try {
        // Нормальный путь завершения формы: сработает FormClosing/FormClosed (экспорт, очистка карты и т.д.).
        if (this->InvokeRequired) {
            this->BeginInvoke(gcnew MethodInvoker(this, &DataForm::Close));
        }
        else {
            this->Close();
        }
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Ошибка при закрытии формы в Выход(DataForm): " + ex->Message);
    }

    return System::Void();
}

// Обработка нажатия кнопки EXCEL.
System::Void ProjectServerW::DataForm::buttonEXCEL_Click(System::Object^ sender, System::EventArgs^ e)
{
    try {
        StartExcelExportThread(false);   // Запускаем экспорт данных в Excel
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Error: Exception in buttonEXCEL_Click: " + ex->ToString());
    }
}

// Запуск потока экспорта данных в EXCEL.
bool ProjectServerW::DataForm::StartExcelExportThread(bool isEmergency) {
    return StartExcelExportThread(isEmergency, -1, false, false);
}

bool ProjectServerW::DataForm::StartExcelExportThread(bool isEmergency, int firstRowIndex, bool includeLastRow, bool allowQueueIfBusy) {
    return StartExcelExportThread(isEmergency, firstRowIndex, includeLastRow, allowQueueIfBusy, false);
}

bool ProjectServerW::DataForm::StartExcelExportThread(bool isEmergency, int firstRowIndex, bool includeLastRow, bool allowQueueIfBusy, bool restartAfterExport) {
    bool registeredExport = false;
    try {
        // Замечание: блок не по потоку — захват монитора в контексте этого потока (UI поток захватывает монитор по кнопке).
        System::Threading::Monitor::Enter(excelExportSync);
        try {
            if (excelExportInProgress != 0 && !allowQueueIfBusy) {
                GlobalLogger::LogMessage("Information: Excel export already pending/in progress (per-form guard)");
                return false;
            }
            ++excelExportInProgress;
            registeredExport = true;
        }
        finally {
            System::Threading::Monitor::Exit(excelExportSync);
        }

        // Отключаем кнопку только для не-аварийного вызова, чтобы при disposed-UI не падать при обращении.
        if (!isEmergency) {
            try {
                if (buttonExcel != nullptr && !buttonExcel->IsDisposed) {
                    buttonExcel->Enabled = false;
                }
            }
            catch (...) {}
        }

        // A pending WorkData SaveAs keeps its prefix in the UI table. Other exports
        // must select only the tail, with EndData metadata, even before its callback.
        const bool exportEndData = endDataCaptureActive || (endDataCapturePending && !exportingCompletedCycle);
        const DateTime exportStart = endDataCapturePending && exportEndData ? completedCycleEnd : dataCollectionStartTime;
        const DateTime exportEnd = exportEndData
            ? (dataCollectionEndTime == DateTime::MinValue || endDataCapturePending
                ? (DateTime::Now < endDataDeadline ? DateTime::Now : endDataDeadline)
                : dataCollectionEndTime)
            : dataCollectionEndTime;
        const Guid exportSessionId = logSessionId;
        if (endDataCapturePending && exportEndData)
            firstRowIndex = Math::Max(firstRowIndex, completedCycleRowCount);
        System::Data::DataTable^ snapshot = nullptr;
        auto snapshotRows = gcnew System::Collections::Generic::Dictionary<DataRow^, DataRow^>();
        System::Threading::Monitor::Enter(dataTableSync);
        try {
            if (firstRowIndex >= 0) {
                snapshot = dataTable->Clone();
                for (int i = firstRowIndex; i < dataTable->Rows->Count; ++i)
                    snapshot->ImportRow(dataTable->Rows[i]);
            }
            else snapshot = dataTable->Copy();
            const int sourceStart = Math::Max(0, firstRowIndex);
            for (int i = 0; i < snapshot->Rows->Count; ++i)
                snapshotRows->Add(dataTable->Rows[sourceStart + i], snapshot->Rows[i]);
        }
        finally {
            System::Threading::Monitor::Exit(dataTableSync);
        }

        // Siemens: текущая сессия уже выделена в snapshot; её последнюю строку сохраняем.
        if (!includeLastRow && !exportEndData && snapshot != nullptr && snapshot->Rows->Count > 0) {
            snapshot->Rows->RemoveAt(snapshot->Rows->Count - 1);
        }

        auto job = gcnew FormExcel::ExcelExportJob();
        job->tableSnapshot = snapshot;
        RegisterProcessLogExports(job, snapshotRows);

        // Создаём задачу экспорта данных в EXCEL
        // Задание уже связано с ожидаемыми ответами до чтения аварийных флагов.
        job->filePrefix = exportEndData ? "EndData" : "WorkData";

        // Снимок параметров для листа «Параметры»
        job->paramsPhase = BuildPhaseParamsDataTableForExcel();
        job->paramsGlobal = BuildGlobalParamsDataTableForExcel();
        if (!exportEndData) job->paramsPid = BuildPlateauParamsSnapshot();
        job->equipmentAlarms = BuildEquipmentAlarmDataTableForExcel();
        job->saveDirectory = excelSavePath;
        job->sessionStart = exportStart;
        job->sessionEnd = exportEnd;
        job->clientPort = clientPort;
        job->clientIP = this->ClientIP;
        job->formGuid = this->FormGuid;
        job->formRef = gcnew System::WeakReference(this);
        job->enableButtonOnComplete = !isEmergency;
        job->restartAfterExport = restartAfterExport;
        job->completesCycle = exportingCompletedCycle;
        job->sessionId = exportSessionId;

        // Перед выгрузкой в Excel обновляем аварийные флаги с контроллера (если соединение доступно).
        // Это гарантирует, что лист «АВАРИЯ» содержит актуальное состояние на момент завершения цикла.
        try {
            if (!isFormClosingNow && ClientSocket != INVALID_SOCKET) {
                AlarmFlagsPayload flags{};
                if (GetAlarmFlags(&flags)) {
                    if (!IsDisposed && !Disposing) {
                        PopulateEquipmentAlarmGrid(flags.deviceAlarmFlags, flags.sensorAlarmFlags);
                        job->equipmentAlarms = BuildEquipmentAlarmDataTableForExcel();
                    }
                }
                else {
                    GlobalLogger::LogMessage("Предупреждение: GET_ALARM_FLAGS перед экспортом в Excel не выполнен, используется текущий снимок таблицы аварий");
                }
            }
        }
        catch (Exception^ ex) {
            GlobalLogger::LogMessage("Предупреждение: не удалось обновить флаги аварий перед экспортом в Excel: " + ex->Message);
        }

        // Помещаем задачу в очередь экспорта данных в EXCEL
        job->readyToExport = true;
        if (job->pendingProcessResponses == 0) ProjectServerW::FormExcel::EnqueueExport(job);
        else GlobalLogger::LogMessage(String::Format(L"Информация: экспорт {0} ожидает ответы параметров процесса: {1}", job->filePrefix, job->pendingProcessResponses));

        // Выводим сообщение в лог
        if (isEmergency) {
            GlobalLogger::LogMessage("Информация: экспорт данных в Excel поставлен в очередь (аварийное фоновое задание)");
        }
        else {
            GlobalLogger::LogMessage("Информация: экспорт данных в Excel поставлен в очередь");
        }

        // Возвращаем true, если экспорт данных в Excel поставлен в очередь
        return true;
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Ошибка: не удалось запустить поток экспорта данных в Excel: " + ex->ToString());
        System::Threading::Monitor::Enter(excelExportSync);
        try {
            if (registeredExport && excelExportInProgress > 0) --excelExportInProgress;
        }
        finally {
            System::Threading::Monitor::Exit(excelExportSync);
        }
        return false;
    }
}

// Обработка завершения экспорта данных в EXCEL.
void ProjectServerW::DataForm::OnExcelExportCompleted(Guid sessionId, bool enableButtonOnComplete, bool exportSucceeded, bool restartAfterExport) {
    // Each queued snapshot has its own completion, even if a newer cycle is running.
    bool allExportsCompleted = false;
    try {
        System::Threading::Monitor::Enter(excelExportSync);
        try {
            if (excelExportInProgress > 0) --excelExportInProgress;
            allExportsCompleted = (excelExportInProgress == 0);
        }
        finally {
            System::Threading::Monitor::Exit(excelExportSync);
        }
    }
    catch (...) {}

    if (this == nullptr || this->IsDisposed || this->Disposing) {
        return;
    }

    if (restartAfterExport && sessionId == logSessionId) {
        if (exportSucceeded) {
            try {
                this->BeginInvoke(gcnew System::Action<Guid>(this, &DataForm::CompleteAutoRestartAfterExport), sessionId);
            }
            catch (Exception^ ex) {
                GlobalLogger::LogMessage("Error: Не удалось запланировать START после экспорта Excel: " + ex->Message);
            }
        }
        else {
            GlobalLogger::LogMessage("Warning: Автоперезапуск: Excel не сохранён, START не отправлен");
        }
    }

    if (allExportsCompleted) {
        try {
            this->BeginInvoke(gcnew MethodInvoker(this, &DataForm::EnableButton));
        }
        catch (Exception^ ex) {
            GlobalLogger::LogMessage("Ошибка: не удалось включить кнопку экспорта данных в Excel: " + ex->ToString());
        }
        catch (...) {
            GlobalLogger::LogMessage("Ошибка: не удалось включить кнопку экспорта данных в Excel (неизвестное исключение)");
        }
    }
}

void ProjectServerW::DataForm::CompleteAutoRestartAfterExport(Guid sessionId) {
    if (sessionId != logSessionId) return;
    if (!autoRestartPending || this->IsDisposed || this->Disposing)
        return;
    if (radioButtonSiemens == nullptr || !radioButtonSiemens->Checked ||
        siemensRecordingActive || buttonSTART == nullptr || !buttonSTART->Enabled ||
        ClientSocket == INVALID_SOCKET) {
        GlobalLogger::LogMessage("Warning: Автоперезапуск: START после экспорта отменён (режим или состояние контроллера изменились)");
        autoRestartPending = false;
        autoRestartStopIssuedTime = DateTime::MinValue;
        return;
    }

    // Снимаем ожидание до отправки: повторный callback не должен послать второй START.
    autoRestartPending = false;
    autoRestartStopIssuedTime = DateTime::MinValue;
    GlobalLogger::LogMessage("Information: Автоперезапуск: Excel сохранён, отправляем START");
    SendStartCommand();
}

// Обработка нажатия кнопки Browse.
System::Void ProjectServerW::DataForm::buttonBrowse_Click(System::Object^ sender, System::EventArgs^ e)
{
    // Выбор папки для сохранения файлов
    FolderBrowserDialog^ folderDialog = gcnew FolderBrowserDialog();

    // Описание диалога
    folderDialog->Description = "Р’С‹Р±РµСЂРёС‚Рµ РїР°РїРєСѓ РґР»СЏ СЃРѕС…СЂР°РЅРµРЅРёСЏ Excel С„Р°Р№Р»РѕРІ";
    folderDialog->ShowNewFolderButton = true;

    // Предзаполнение текущей папки по умолчанию
    if (textBoxExcelDirectory->Text->Length > 0) {
        folderDialog->SelectedPath = textBoxExcelDirectory->Text;
    }

    // Открываем диалог и при OK сохраняем путь
    if (folderDialog->ShowDialog() == System::Windows::Forms::DialogResult::OK) {
        // Записываем выбранную папку в поле
        textBoxExcelDirectory->Text = folderDialog->SelectedPath;

        // Сохраняем выбранный путь
        excelSavePath = folderDialog->SelectedPath;
        // Сохраняем настройки
        SaveSettings();

    }
}
       
// Создание и отображение формы в потоке.
void ProjectServerW::DataForm::CreateAndShowDataFormInThread(std::queue<std::wstring>& messageQueue,
                                                             std::mutex& mtx, 
                                                             std::condition_variable& cv) {
    DataForm^ form = gcnew DataForm();
    GUID guid;
    HRESULT result = CoCreateGuid(&guid);
    if (result == S_OK) {
        // Преобразуем GUID в строку
        wchar_t guidString[40] = { 0 };
        int simb_N = StringFromGUID2(guid, guidString, 40);

        String^ formId = gcnew String(guidString);
        form->FormGuid = formId;

        // Сохраняем форму в карту
        formData_Map[guidString] = form;

        // Кладём GUID в очередь сообщений
        {
            std::lock_guard<std::mutex> lock(mtx);
            messageQueue.push(guidString);
        }
        cv.notify_one();
    }
    form->ShowDialog();

 }

// Закрытие формы по GUID (вызывается при закрытии окна)
void ProjectServerW::DataForm::CloseForm(const std::wstring& guid) {
    // Получаем форму
    ProjectServerW::DataForm^ form = ProjectServerW::DataForm::GetFormByGuid(guid);
    //MessageBox::Show("Ошибка DataForm уже уничтожена!");
    GlobalLogger::LogMessage("Ошибка DataForm уже уничтожена!");

    if (form != nullptr) {
        // Важно: удаляем форму из карты до закрытия, иначе
        // при повторном вызове форма уже уничтожена и обращение к ней даст исключение
        auto it = formData_Map.find(guid);
        if (it != formData_Map.end()) {
            formData_Map.erase(it);
            GlobalLogger::LogMessage("Information: Форма закрыта по кнопке, данные не сохранились");
        }
        
        // Закрываем потокобезопасно, через Invoke
        if (form->InvokeRequired) {
            // Закрываем форму через Invoke
            form->Invoke(gcnew System::Action(form, &ProjectServerW::DataForm::Close));
        }
        else {
            form->Close();
        }
    }
}
        
// Получение формы по GUID
DataForm^ ProjectServerW::DataForm::GetFormByGuid(const std::wstring& guid) {
    auto it = formData_Map.find(guid);
    if (it != formData_Map.end()) {
        DataForm^ form = it->second;

        // Проверяем, что форма жива и не уничтожается
        if (form != nullptr && !form->IsDisposed && !form->Disposing) {
            return form;
        }
        else {
            // Удаляем мёртвую форму из карты, возвращаем nullptr
            formData_Map.erase(it);
            return nullptr;
        }

    }
    return nullptr;
}

// Поиск формы по IP-адресу клиента
std::wstring ProjectServerW::DataForm::FindFormByClientIP(String^ clientIP) {
    // Перебор всех форм в карте
    for (auto it = formData_Map.begin(); it != formData_Map.end(); ++it) {
        DataForm^ form = it->second;
        
        // Проверяем, что форма жива и не уничтожается
        if (form != nullptr && !form->IsDisposed && !form->Disposing) {
            // Сравниваем IP-адрес
            if (form->ClientIP != nullptr && form->ClientIP->Equals(clientIP)) {
                // Нашли форму по IP
                return it->first; // Возвращаем GUID
            }
        }
    }
    // Не нашли форму по IP
    return std::wstring();
}

// Сохранение потока по guid в общую map
void ThreadStorage::StoreThread(const std::wstring& guid, std::thread& thread) {
    std::lock_guard<std::mutex> lock(GetMutex());
    GetThreadMap()[guid] = std::move(thread);
}

// Остановка потока по guid
void ThreadStorage::StopThread(const std::wstring& guid)
{
    std::thread threadToStop;
    {
        std::lock_guard<std::mutex> lock(GetMutex());

        // Достаём поток из map. Не держать mutex при join ниже, иначе возможен deadlock при обращении.
        auto it = GetThreadMap().find(guid);
        if (it == GetThreadMap().end()) {
            return;
        }

        threadToStop = std::move(it->second);
        GetThreadMap().erase(it);
    }

    if (!threadToStop.joinable()) {
        return;
    }

    // Не делаем join здесь — блокировка по join потока. Т.к. создание DataForm идёт в том же UI-потоке
    // (ShowDialog из std::thread). Join из UI-потока приведёт к взаимной блокировке потока.
    threadToStop.detach();
}

// Единственный экземпляр общей карты map для потоков
std::map<std::wstring, std::thread>& ThreadStorage::GetThreadMap() {
    static std::map<std::wstring, std::thread> threadMap;
    return threadMap;
}

// Единственный экземпляр общего Mutex для потоков
std::mutex& ThreadStorage::GetMutex() {
    static std::mutex mtx;
    return mtx;
}

// Вспомогательная функция конвертации строки в std::string (для логов и т.д.), т.к. managed-строка живёт в куче.
static String^ bufferToHex(const char* buffer, size_t length) {
    // Используем std::stringstream для конвертации managed-строки в std::string с кодировкой.
    std::stringstream ss;
    ss << std::hex << std::setfill('0');
    for (int i = 0; i < length; ++i) {
        ss << std::setw(2) << static_cast<unsigned int>(static_cast<unsigned char>(buffer[i])) << " ";
    }
    return gcnew String(ss.str().c_str());
}

/*
*********** Блок таблицы данных *******************
*/

// 1. Инициализация таблицы данных
void ProjectServerW::DataForm::InitializeDataTable() {
    // Создаём таблицу данных
    dataTable = gcnew System::Data::DataTable("SensorData");
 
    dataTable->Columns->Add("RealTime", String::typeid);
    dataTable->Columns->Add("Time", uint16_t::typeid);
    dataTable->Columns->Add("SQ", uint8_t::typeid);

    for (uint8_t i = 0; i < (SQ - 1); i++)
    {
        dataTable->Columns->Add("Typ" + i, uint8_t::typeid);
        dataTable->Columns->Add("Act" + i, uint8_t::typeid);
        dataTable->Columns->Add("T" + i, float::typeid);
        dataTable->Columns->Add("H" + i, float::typeid);
    }

    // Последний столбец без H (только тип/активность)
    dataTable->Columns->Add("Typ" + (SQ - 1), uint8_t::typeid);
    dataTable->Columns->Add("Act" + (SQ - 1), uint8_t::typeid);

    // Накопленные ошибки приёма ModBus по каждому клиенту шины (датчики + модуль ВВ)
    for (uint8_t i = 0; i < SQ; i++)
    {
        dataTable->Columns->Add("RxErr" + i, uint16_t::typeid);
    }

    cli::array<cli::array<String^>^>^ bitNames = GetBitFieldNames();
    if (bitNames[0] != nullptr) {
        // Добавляем в таблицу колонки битовых полей первой группы
        for (int i = 0; i < bitNames[0]->Length; i++)
        {
            dataTable->Columns->Add(bitNames[0][i], uint8_t::typeid);
        }
        // Добавляем в таблицу колонки битовых полей второй группы
        for (int i = 0; i < bitNames[1]->Length; i++)
        {
            dataTable->Columns->Add(bitNames[1][i], uint8_t::typeid);
        }
    }

    // Колонки лога параметров процесса (группа 3): сначала отфильтрованные температуры,
    // затем переменные алгоритма (имена — как в ControlLogPayload_t на контроллере).
    dataTable->Columns->Add("T_filt_0", float::typeid);
    dataTable->Columns->Add("T_filt_1", float::typeid);
    dataTable->Columns->Add("T_filt_2", float::typeid);
    dataTable->Columns->Add("T_filt_3", float::typeid);
    dataTable->Columns->Add("T_filt_4", float::typeid);
    dataTable->Columns->Add("T_filt_5", float::typeid);

    dataTable->Columns->Add("phase", int::typeid);
    dataTable->Columns->Add("eT_common", float::typeid);
    dataTable->Columns->Add("heatScale01", float::typeid);
    dataTable->Columns->Add("uCommon_TEN", float::typeid);
    dataTable->Columns->Add("trim_TEN", float::typeid);
    dataTable->Columns->Add("uLeft_TEN", float::typeid);
    dataTable->Columns->Add("uRight_TEN", float::typeid);
    dataTable->Columns->Add("leftTen1Duty", float::typeid);
    dataTable->Columns->Add("leftTen2Duty", float::typeid);
    dataTable->Columns->Add("rightTen1Duty", float::typeid);
    dataTable->Columns->Add("rightTen2Duty", float::typeid);
    dataTable->Columns->Add("w_sup_avg", float::typeid);
    dataTable->Columns->Add("wErr", float::typeid);
    dataTable->Columns->Add("injDuty", float::typeid);
    dataTable->Columns->Add("rate_Cps", float::typeid);
    dataTable->Columns->Add("fishHot_C", float::typeid);
    dataTable->Columns->Add("fishCold_C", float::typeid);
    dataTable->Columns->Add("T_sup_avg_C", float::typeid);
    dataTable->Columns->Add("PID_P", float::typeid);
    dataTable->Columns->Add("PID_I", float::typeid);
    dataTable->Columns->Add("PID_D", float::typeid);
    dataTable->Columns->Add("PID_FF", float::typeid);
    dataTable->Columns->Add("PID_waterDuty", float::typeid);

    // Fix: на некоторых сборках/сценариях Designer может держать "хвост" колонок (например T_filt_6),
    // даже если DataTable содержит только T_filt_0..T_filt_5. Очищаем и заставляем AutoGenerateColumns
    // пересоздать колонки строго по схеме DataTable.
    if (dataGridView != nullptr) {
        dataGridView->AutoGenerateColumns = true;
        dataGridView->Columns->Clear();
        dataGridView->DataSource = nullptr;
    }
    dataGridView->DataSource = dataTable;
    GlobalLogger::LogMessage("Information: DataGridView привязан к DataTable");
}

// 2. Добавление строки
void ProjectServerW::DataForm::AddDataToTable(const char* buffer, size_t size, System::Data::DataTable^ table) {
    
    MSGQUEUE_OBJ_t data;
    DateTime now = DateTime::Now;   // Текущее время сервера
    String^ data_String{};

    // На вход приходит фрейм от контроллера (без AA55):
    // [Type][Cmd][Status][DataLen][Data...][CRC16]
    // Сам массив Data (MSGQUEUE_OBJ_t) начинается с offset=4.
    if (size < 4 + sizeof(data) + 2) {
        return; // недостаточно байт для пакета
    }
    const uint8_t* raw = reinterpret_cast<const uint8_t*>(buffer);
    const uint8_t dataLenByte = raw[3];
    if ((dataLenByte != sizeof(data) && dataLenByte != sizeof(data)+1) || size < 6u+dataLenByte) {
        // DataLen должен совпадать с размером MSGQUEUE_OBJ_t на сервере.
        return;
    }

    // Всё хорошо, данные в буфере корректны, копируем данные из буфера в структуру data
    memcpy(&data, raw + 4, sizeof(data));

    // Перезапуск контроллера: data.Time (сек с включения МК) не должен резко уменьшаться.
    // Иначе при _Wrk=0 сервер остаётся в controllerAutoModeActive и ветка (active && !wrk) продолжает писать таблицу.
    if (hasTelemetry) {
        const uint16_t prevDeviceSec = lastTelemetryDeviceSeconds;
        if (prevDeviceSec >= 15u) {
            const int dTime = (int)data.Time - (int)prevDeviceSec;
            // Отличаем перезапуск от переполнения 16-битного счётчика за время разрыва.
            const bool wrapPossible = lastDeviceSampleAt != DateTime::MinValue &&
                static_cast<uint16_t>(dTime) <= now.Subtract(lastDeviceSampleAt).TotalSeconds + 8.0;
            if (dTime < -8 && !wrapPossible) {
                GlobalLogger::LogMessage(
                    "Информация: перезапуск контроллера (откат поля Time телеметрии). Сброс авторежима; запись в таблицу без новой команды ПУСК отключена.");
                // Прошивка могла обновиться без закрытия TCP-сокета. Старый
                // INVALID_CODE не должен навсегда отключать журнал кнопок.
                ResetButtonEventPolling();
                controllerRestartVersionPending = true;
                awaitingCycleCompletion = false;
                telemetryInterrupted = false;
                labelDefrosterState->Text = L"Контроллер перезапущен.";
                controllerAutoModeActive = false;
                stopExportPending = false;
                shdWrkZeroStableCounts = 0;
                postStopCaptureActive = false;
                lastControlLogTime = DateTime::MinValue;
                System::Threading::Monitor::Enter(dataTableSync);
                try {
                    pendingRow = nullptr;
                    pendingRowWrkBit = false;
                }
                finally {
                    System::Threading::Monitor::Exit(dataTableSync);
                }
                SetProgramStateUi(false);
            }
        }
    }

    unifiedEvents = dataLenByte == sizeof(data)+1;
    eventsAvailable = unifiedEvents && (raw[4+sizeof(data)] & 1u);
    extendedButtonEvents = unifiedEvents && (raw[4+sizeof(data)] & 4u);
    processDataAvailable = unifiedEvents && (raw[4+sizeof(data)] & 2u);
    data_String = bufferToHex(buffer, size);   // Преобразуем буфер в строку в hex формате
    // Выводим содержимое пакета data_String в поле Label_Data
    DataForm::SetData_TextValue("Текущие данные: " + data_String);

    // Новая строка таблицы
    DataRow^ row = table->NewRow();
    
    // ВРЕМЯ -------------------------------------------------------------
    row["RealTime"] = now.ToString("HH:mm:ss");
    row["Time"] = data.Time;
    // Замечание: время, когда пришла телеметрия с устройства — в секундах с включения устройства.
    lastDeviceSampleAt = now;
    lastTelemetryDeviceSeconds = data.Time;
    
    // ТЕМПЕРАТУРЫ
    row["SQ"] = data.SensorQuantity;
    for (uint8_t i = 0; i < (SQ - 1); i++)
    {
        row["Typ" + i] = data.SensorType[i];
        row["Act" + i] = data.Active[i];
        row["T" + i] = (data.T[i] == kSensorNoDataMarker) ? safe_cast<System::Object^>(DBNull::Value) : safe_cast<System::Object^>(data.T[i] / 10.0);
        row["H" + i] = (data.H[i] == kSensorNoDataMarker) ? safe_cast<System::Object^>(DBNull::Value) : safe_cast<System::Object^>(data.H[i] / 10.0);
    }
    row["Typ" + (SQ - 1)] = data.SensorType[SQ - 1];
    row["Act" + (SQ - 1)] = data.Active[SQ - 1];
    for (uint8_t i = 0; i < SQ; i++)
    {
        row["RxErr" + i] = data.RxErrorCnt[i];
    }
    // Температуры в верхних полях DataForm: для маркера "нет данных" показываем "--".
    SetT_def_left_Value(FormatTelemetryTemperature(data.T[0]));      // Температура испарителя слева (T_def_left)
    SetT_def_right_Value(FormatTelemetryTemperature(data.T[1]));     // Температура испарителя справа (T_def_right)
    SetT_def_center_Value(FormatTelemetryTemperature(data.T[2]));    // Температура испарителя по центру (T_def_center)
    SetT_product_left_Value(FormatTelemetryTemperature(data.T[3]));  // Температура продукта слева (T_product_left)
    SetT_product_right_Value(FormatTelemetryTemperature(data.T[4])); // Температура продукта справа (T_product_right)

    // БИТОВЫЕ ПОЛЯ -------------------------------------------------------------
    cli::array<cli::array<String^>^>^ bitNames = GetBitFieldNames();   // Получаем имена битовых полей из контроллера
    uint16_t bitField;
    
    // Первая группа (Vent1_Left..But_Stop) — входы DI модуля ввода-вывода. В контроллере: Read_Data_2 → T.
    bitField = data.T[SQ - 1];                           // Получаем биты первой группы (Vent1_Left..But_Stop)
    const bool alrmBit = (bitField & (1u << 15)) != 0;   // Флаг аварии
    // Записываем биты первой группы (Vent1_Left..But_Stop) — DI, тот же битовый порядок, что в модуле.
    for (int bit = 0; bit < 16; bit++) {
        bool bitValue = (bitField & (1 << bit)) != 0;   // Получаем значение бита
        row[bitNames[0][bit]] = bitValue;
    }

    // Вторая группа (_V0.._Alr) — выходы DO модуля ввода-вывода. В контроллере: Read_Data_1 → H.
    bitField = data.H[SQ - 1];                           // Получаем биты второй группы (_V0.._Alr)
    // Записываем биты второй группы (DO) + дополнительный флаг post-shutdown.
    // Порядок полей в таблице: _V0.._Cls, _Wrk, _Shd, _Alr.
    for (int bit = 0; bit <= 14; bit++) {
        bool bitValue = (bitField & (1 << bit)) != 0;
        row[bitNames[1][bit]] = bitValue;
    }
    row[bitNames[1][15]] = (data.ShutdownActive != 0) ? 1 : 0;    // _Shd
    row[bitNames[1][16]] = (bitField & (1 << 15)) != 0;            // _Alr
    UpdatePlateauHeaterStates(row); // Feedback also updates outside a running algorithm/control log.
    //--------------------------------------------------------------------

    // Определяем режимы работы и флаги
    const bool siemensMode = (radioButtonSiemens != nullptr && radioButtonSiemens->Checked);
    // 0x8000 для DI может быть корректным словом (But_Stop=1, остальные входы=0),
    // поэтому маркер отсутствия данных здесь не используем: проверяем тип и Active.
    const bool butStartValid = (data.SensorType[SQ - 1] == 4u && data.Active[SQ - 1] != 0u);
    const bool butStartBit = (data.T[SQ - 1] & (1u << 14)) != 0u;
    if ((endDataCaptureActive || endDataCapturePending) && now >= endDataDeadline)
        FinishEndDataCapture(endDataDeadline);
    bool finishSiemensRecordingAfterRow = false;
    bool wrkBit = false;   // Флаг режима работы
    bool shdBit = false;   // Флаг режима shutdown
    int deltaCounts = 1;   // Количество отсчётов
    if (siemensMode) {
        // В режиме Siemens ни импульс _Wrk, ни ответ на серверный ПУСК не управляют записью.
        // Незавершённую строку STM32 фиксируем до определения начала новой сессии.
        if (pendingRow != nullptr) {
            table->Rows->Add(pendingRow);
            pendingRow = nullptr;
            pendingRowWrkBit = false;
            dataExportedToExcel = false;
        }
        controllerAutoModeActive = false;
        stopExportPending = false;
        postStopCaptureActive = false;
        shdWrkZeroStableCounts = 0;
        if (butStartValid && butStartBit) {
            if (!siemensRecordingActive) {
                PrepareNewLogSession(now);
                siemensRecordingActive = true;
                siemensSessionStartRowIndex = table->Rows->Count;
                dataCollectionStartTime = now;
                dataCollectionEndTime = DateTime::MinValue;
                dataExportedToExcel = false;
                GlobalLogger::LogMessage("Информация: Siemens: But_Start=1, начата запись телеметрии");
            }
            siemensButStartZeroCount = 0;
        }
        else if (butStartValid && siemensRecordingActive) {
            ++siemensButStartZeroCount; // считаем пакеты, а не секунды Time или интервал SEND_STATE
            finishSiemensRecordingAfterRow = (siemensButStartZeroCount >= 10);
        }
        else if (!butStartValid) {
            siemensButStartZeroCount = 0; // неизвестное состояние входа разрывает серию нулей
        }
        SetProgramStateUi(siemensRecordingActive);
    }
    else {
        if (siemensRecordingActive) {
            dataCollectionEndTime = now;
            QueueCompletedCycle(now, siemensSessionStartRowIndex, false);
            siemensRecordingActive = false;
            siemensButStartZeroCount = 0;
            GlobalLogger::LogMessage("Информация: Siemens: запись завершена при переключении в STM32");
        }
        ResolveModesAndFlushPendingRow(now, data, wrkBit, shdBit, deltaCounts);   // STM32: прежняя логика _Wrk/_Shd
    }
    
    // Если флаг аварии изменился, обновляем флаги аварий
    if (!lastTelemetryAlrmBit && alrmBit) {
        RefreshAlarmFlagsFromController();   // Обновляем флаги аварий из контроллера
    }
    lastTelemetryAlrmBit = alrmBit;   // Сохраняем флаг аварии
    

    // ЗАПИСЬ СТРОКИ -------------------------------------------------------------
    // - при активном _Wrk ждём пакет лога (дополним pendingRow в AppendControlLogToDataRow),
    // - в окне подтверждения STOP (_Wrk=0, но controllerAutoModeActive ещё true) пишем телеметрию сразу,
    // - в послеостановочном хвосте (_Shd=1) пишем телеметрию сразу,
    // - после _Shd=0 пишем ещё 10 стабильных отсчётов (_Wrk=0 && _Shd=0) до автосохранения.
    bool rowTakenForTableOrPending = false;   // Строка уходит в таблицу или в pending (ведётся запись сессии)
    if (!siemensMode && controllerAutoModeActive && wrkBit) { // Авторежим: ждём пакет лога (дополним pendingRow в AppendControlLogToDataRow)
        // pendingRow — это «текущая незавершённая» строка телеметрии (DataRow^), которая ещё не добавлена в dataTable.
        // pendingRow связывает пару «телеметрия + лог алгоритма» в одну строку и страхует от потери данных при смене секунды.
        rowTakenForTableOrPending = true;                   // Строка уходит в таблицу или в pending (ведётся запись сессии)
        pendingRow = row;                                   // Сохраняем строку в pendingRow
        pendingRowWrkBit = true;                            // Сохраняем флаг режима работы в pendingRowWrkBit
    }
    else if ((siemensMode && siemensRecordingActive) ||
             (!siemensMode && controllerAutoModeActive && !wrkBit) ||
             postStopCaptureActive ||
             (stopExportPending && !wrkBit && !shdBit) || endDataCaptureActive || endDataCapturePending) {   // Если в режиме STOP или послеостановочном хвосте, или в режиме STOP_EXPORT
        rowTakenForTableOrPending = true;
        System::Threading::Monitor::Enter(dataTableSync);   // Захватываем мьютекс для синхронизации доступа к таблице данных
        try {
            if (dataGridView != nullptr && !dataGridView->IsDisposed) {   // Если dataGridView не nullptr и не уничтожена
                // dataGridView->SuspendLayout() — это вызов WinForms: у DataGridView временно отключается пересчёт раскладки и лишние перерисовки, 
                // пока не вызовут ResumeLayout.
                dataGridView->SuspendLayout();              // Приостанавливаем layout (для ускорения добавления строки в таблицу)
            }
            try {   
                dataTable->Rows->Add(row);                  // Добавляем строку без лога алгоритма в таблицу данных
                dataExportedToExcel = false;                // Сбрасываем флаг экспорта данных в Excel (если экспорт был запущен)
            }
            finally {
                if (dataGridView != nullptr && !dataGridView->IsDisposed) {
                    dataGridView->ResumeLayout(false);      // Возобновляем layout
                }
            }
        }
        finally {                                            // Освобождаем мьютекс для синхронизации доступа к таблице данных
            System::Threading::Monitor::Exit(dataTableSync);
        }
        // В этом режиме строка уже зафиксирована в таблице, отложенное ожидание лога не нужно.
        pendingRow = nullptr;
        pendingRowWrkBit = false;
    }
    else {
        // До первого запуска алгоритма (и вне post-shutdown) новые строки в таблицу не пишем.
        // Также не оставляем "висящую" pendingRow, чтобы не было отложенной записи на следующем тике.
        pendingRow = nullptr;
        pendingRowWrkBit = false;
    }
    // Если строка в таблицу не принимается, а UpdateModeFlagsFromTelemetry уже поднял «авторежим» по _Wrk=1,
    // кнопки ПУСК/СТОП остаются в режиме «работа» — приводим UI и флаг к фактическому отсутствию записи.
    if (!rowTakenForTableOrPending) {
        controllerAutoModeActive = false;
        if (this->InvokeRequired) {
            this->BeginInvoke(gcnew System::Action<bool>(this, &DataForm::SetProgramStateUi), false);
        }
        else {
            SetProgramStateUi(false);
        }
    }
    //--------------------------------------------------------------------
    // ОБНОВЛЕНИЕ ФЛАГОВ ЭКСПОРТА ПОСЛЕОСТАНОВОЧНОГО ХВОСТА 
    if (siemensMode) {
        if (finishSiemensRecordingAfterRow) {
            dataCollectionEndTime = now;
            const bool queued = QueueCompletedCycle(now, siemensSessionStartRowIndex, autoRestartPending);
            if (queued) dataExportedToExcel = false;
            else GlobalLogger::LogMessage("Предупреждение: Siemens: не удалось поставить экспорт телеметрии в очередь");
            siemensRecordingActive = false;
            siemensButStartZeroCount = 0;
            SetProgramStateUi(false);
            GlobalLogger::LogMessage("Информация: Siemens: But_Start=0 в 10 отсчётах подряд, запись телеметрии завершена");
        }
    }
    else {
        UpdateShutdownExportFlags(now, wrkBit, shdBit, deltaCounts);
    }
    //--------------------------------------------------------------------
}


// Связка Excel реализована в FormExcel.cpp

// Отложенная сборка мусора
void DataForm::DelayedGarbageCollection(Object^ state) {
    try {
        // Пауза перед сборкой мусора
        //MessageBox::Show("Ошибка Excel не удалось запуститься!");
        GlobalLogger::LogMessage("Information: delayed garbage collection started");
        Thread::Sleep(500);

        // Сборка мусора и ожидание финализаторов
        GC::Collect();
        GC::WaitForPendingFinalizers();
    }
    catch (...) {}
}

void DataForm::EnableButton()
{
    try {
        if (buttonExcel == nullptr || buttonExcel->IsDisposed) {
            return;
        }
        System::Threading::Monitor::Enter(excelExportSync);
        try { buttonExcel->Enabled = (excelExportInProgress == 0); }
        finally { System::Threading::Monitor::Exit(excelExportSync); }
    }
    catch (...) {}
}

// Обработка таймера простоя формы DataForm без связи с устройством
void ProjectServerW::DataForm::OnInactivityTimerTick(Object^ sender, EventArgs^ e) {
    try {
        if (inactivityCloseRequested) {   // Если запрошено закрытие формы
            return;
        }

        DateTime now = DateTime::Now;   // Текущее время

        // 1) Нет связи с устройством "текущего" окна (по IP) уже 30 минут.
        // Условие: если нет связи более 30 минут с момента отключения по этому IP и адресу порта,
        // то форма считается мёртвой по этому IP адресу порта, и "окно" можно закрыть автоматически.
        if (ClientSocket == INVALID_SOCKET && !String::IsNullOrEmpty(ClientIP)) {
            const long long ticks = System::Threading::Interlocked::Read(disconnectedSinceTicks);
            if (ticks != 0) {
                DateTime disconnectedSince(ticks);
                TimeSpan waited = now.Subtract(disconnectedSince);
                if (waited.TotalMinutes >= 30) {
                    GlobalLogger::LogMessage(String::Format(
                        "Information: Нет соединения с устройством {0} {1:F1} мин. Закрытие формы DataForm.",
                        ClientIP,
                        waited.TotalMinutes));

                    // Если телеметрии не было в аварийном экспорте, закрываем форму.
                    if (!hasTelemetry) {
                        this->Close();
                        return;
                    }

                    if (!dataExportedToExcel) {
                        if (dataCollectionEndTime == DateTime::MinValue) dataCollectionEndTime = now;
                        const bool queued = siemensRecordingActive
                            ? StartExcelExportThread(true, siemensSessionStartRowIndex, true, true)
                            : StartExcelExportThread(true);
                        if (!queued) {
                            GlobalLogger::LogMessage("Warning: Не удалось запустить аварийный экспорт; закрытие без сохранения данных.");
                            return;
                        }
                        dataExportedToExcel = true;
                    }

                    inactivityCloseRequested = true;
                    this->Close();
                    return;
                }
            }
        }

        // 2) Проверка по последней телеметрии (если устройство отключилось давно).
        if (!hasTelemetry || lastTelemetryTime == DateTime::MinValue) {
            return;
        }

        TimeSpan idle = now.Subtract(lastTelemetryTime);
        if (idle.TotalMinutes < 30) {
            return;
        }

        // Замечание: фиксируем время окончания цикла сейчас (как при EmergencyData-экспорте).
        if (dataCollectionEndTime == DateTime::MinValue) {
            dataCollectionEndTime = now;
        }

        GlobalLogger::LogMessage(String::Format(
            "Information: Нет телеметрии {0:F1} мин. Закрытие формы DataForm.",
            idle.TotalMinutes));

        if (!dataExportedToExcel) {
            const bool queued = siemensRecordingActive
                ? StartExcelExportThread(true, siemensSessionStartRowIndex, true, true)
                : StartExcelExportThread(true);
            if (!queued) {
                GlobalLogger::LogMessage("Warning: Не удалось запустить аварийный экспорт; закрытие без сохранения данных.");
                return;
            }
            dataExportedToExcel = true;
        }

        inactivityCloseRequested = true;

        // Закрываем форму после аварийного экспорта данных в файл.
        this->Close();
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Error: Exception in OnInactivityTimerTick: " + ex->ToString());
    }
}

// Обработка переподключения устройства
void ProjectServerW::DataForm::OnReconnectSendStartupCommands() {
    try {
        if (this == nullptr || this->IsDisposed || this->Disposing || !this->IsHandleCreated) {   // Если форма уничтожена или уничтожается или не создана
            return;
        }

        if (ClientSocket == INVALID_SOCKET) {   // Если сокет невалидный
            return;
        }

        // Замечание: если сокет переподключился с того же устройства по порту и тот же сокет.
        // Замечание: после сброса устройства сокет мог переподключиться к новому сокету, но порт тот же,
        // поэтому сбрасываем флаг по номеру порта UART4.
        if (lastStartupCommandsSocket == ClientSocket) {
            return;
        }

        if (ExecuteStartupCommandSequence()) {
            lastStartupCommandsSocket = ClientSocket;
            postResetInitPending = false;
        }
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Error: Exception in OnReconnectSendStartupCommands: " + ex->ToString());
    }
    catch (...) {
        GlobalLogger::LogMessage("Error: Unknown exception in OnReconnectSendStartupCommands");
    }
}

// Выполнение последовательности команд запуска устройства
bool ProjectServerW::DataForm::ApplyServerGroupsAfterConnect() {
    if (ClientSocket == INVALID_SOCKET) return false;
    uint8_t raw6[DEFROST_GROUP6_PAYLOAD_SIZE] = {};
    uint8_t len = 0u;
    if (savedGroup6Payload == nullptr || savedGroup6Payload->Length != DEFROST_GROUP6_PAYLOAD_SIZE) {
        len = 0u;
        if (!GetDefrostGroup(6u, 0u, raw6, DEFROST_GROUP6_PAYLOAD_SIZE, &len) || len != DEFROST_GROUP6_PAYLOAD_SIZE) return false;
        savedGroup6Payload = gcnew cli::array<System::Byte>(len);
        for (int i = 0; i < len; ++i) savedGroup6Payload[i] = raw6[i];
    }
    const int modeOffset = (int)offsetof(DefrostLogGlobalPayload_t, useNewWrkAlrAlgorithm);
    if (!modeSwitchHasSavedSetting) {
        // Старый файл настроек: берём режим контроллера, не меняем его молча.
        SelectModeRadioButton(savedGroup6Payload[modeOffset] != 0u);
        modeSwitchHasSavedSetting = true;
    }
    savedGroup6Payload[modeOffset] = radioButtonSTM32->Checked ? 1u : 0u;
    pin_ptr<System::Byte> p6 = &savedGroup6Payload[0];
    if (!SetDefrostGroup(6u, p6, DEFROST_GROUP6_PAYLOAD_SIZE)) return false;

    uint8_t raw5[DEFROST_GROUP5_PAYLOAD_SIZE] = {};
    if (savedGroup5Payload != nullptr && savedGroup5Payload->Length == DEFROST_GROUP5_PAYLOAD_SIZE) {
        pin_ptr<System::Byte> p5 = &savedGroup5Payload[0];
        if (!SetDefrostGroup(5u, p5, DEFROST_GROUP5_PAYLOAD_SIZE)) return false;
    } else {
        // При первом подключении не подменяем неизвестные уставки заводскими значениями.
        len = 0u;
        if (!GetDefrostGroup(5u, 0u, raw5, DEFROST_GROUP5_PAYLOAD_SIZE, &len) || len != DEFROST_GROUP5_PAYLOAD_SIZE) return false;
        savedGroup5Payload = gcnew cli::array<System::Byte>(len);
        for (int i = 0; i < len; ++i) savedGroup5Payload[i] = raw5[i];
        if (!SetDefrostGroup(5u, raw5, DEFROST_GROUP5_PAYLOAD_SIZE)) return false;
    }
    SaveSettings();
    return true;
}

bool ProjectServerW::DataForm::ExecuteStartupCommandSequence() {
    if (ClientSocket == INVALID_SOCKET) {   // Если сокет невалидный, то последовательность команд запуска не выполняется
        startupSequenceCompleted = false;
        return false;
    }

    // Прошивка могла смениться при переподключении: поддержку GET_SENSOR_DIAG проверяем заново.
    CancelSensorDiagPoll();
    sensorDiagUnsupported = false;
    ResetButtonEventPolling();
    lastSensorDiagTime = DateTime::MinValue;

    // ПОЛУЧЕНИЕ ВЕРСИИ УСТРОЙСТВА -------------------------------------------------------------
    GlobalLogger::LogMessage("Отладка: Последовательность запуска: шаг 1/4 GET_VERSION начат");
    const bool okVersion = SendVersionRequest();
    if (okVersion) controllerRestartVersionPending = false;
    if (!okVersion) {
        startupSequenceCompleted = false;
        if (sendStateTimer != nullptr) sendStateTimer->Stop();
        GlobalLogger::LogMessage("Предупреждение: Последовательность запуска прервана на шаге GET_VERSION");
        return false;
    }
    GlobalLogger::LogMessage("Отладка: Последовательность запуска: шаг 1/4 GET_VERSION выполнен");

    // В старых настройках режим не сохранён: выясняем его по контроллеру до выбора
    // порядка запуска. Кэшированные группы не считаем источником режима.
    if (!modeSwitchHasSavedSetting) {
        uint8_t modeGroup[DEFROST_GROUP6_PAYLOAD_SIZE] = {};
        uint8_t modeLen = 0u;
        if (!GetDefrostGroup(6u, 0u, modeGroup, DEFROST_GROUP6_PAYLOAD_SIZE, &modeLen) ||
            modeLen != DEFROST_GROUP6_PAYLOAD_SIZE) {
            startupSequenceCompleted = false;
            if (sendStateTimer != nullptr) sendStateTimer->Stop();
            GlobalLogger::LogMessage("Предупреждение: Не удалось определить режим из группы 6 контроллера");
            return false;
        }
        SelectModeRadioButton(modeGroup[offsetof(DefrostLogGlobalPayload_t, useNewWrkAlrAlgorithm)] != 0u);
        modeSwitchHasSavedSetting = true;
    }
    const bool stm32Mode = radioButtonSTM32->Checked;

    // УСТАНОВКА ИНТЕРВАЛА ИЗМЕРЕНИЙ -------------------------------------------------------------
    int intervalSeconds = 10;
    if (numericUpDownMeasurementInterval != nullptr && !numericUpDownMeasurementInterval->IsDisposed) {
        intervalSeconds = System::Decimal::ToInt32(numericUpDownMeasurementInterval->Value);
    }
    if (!stm32Mode) {
        GlobalLogger::LogMessage(String::Format("Отладка: Siemens: SET_INTERVAL({0}) начат", intervalSeconds));
        if (!SendSetIntervalCommand(intervalSeconds)) {
            startupSequenceCompleted = false;
            if (sendStateTimer != nullptr) sendStateTimer->Stop();
            GlobalLogger::LogMessage("Предупреждение: Последовательность запуска прервана на шаге SET_INTERVAL");
            return false;
        }
        GlobalLogger::LogMessage("Отладка: Siemens: SET_INTERVAL выполнен");
    }

    // Siemens: прежняя последовательность — серверные группы 6/5, затем чтение.
    // STM32: ни одну из групп не записываем, пока не прочтены обе группы EEPROM.
    bool groupsApplied = true;
    if (!stm32Mode) {
        groupsApplied = ApplyServerGroupsAfterConnect();
        if (!groupsApplied)
            GlobalLogger::LogMessage("Предупреждение: группы параметров пока не записаны; повторим попытку, телеметрию продолжаем");
        else
            GlobalLogger::LogMessage("Отладка: Siemens: SET_DEFROST_GROUP(6,5) выполнен");
    }

    // ПОЛУЧЕНИЕ ГРУППЫ ПАРАМЕТРОВ 5 И 6 -------------------------------------------------------------
    GlobalLogger::LogMessage("Отладка: Последовательность запуска: шаг 4/4 GET_DEFROST_GROUP(5,6) начат");
    uint8_t buffer[256];   // Буфер для данных
    const uint8_t kPayloadCapacity = 255;   // Максимальная длина данных
    uint8_t len = 0;   // Длина данных
    bool loaded1 = false;   // Флаг загрузки данных группы 5
    bool loaded2 = false;   // Флаг загрузки данных группы 6

    // ПОЛУЧЕНИЕ ДАННЫХ ГРУППЫ 5 -------------------------------------------------------------
    if (dataGridView1 != nullptr && !dataGridView1->IsDisposed) {   // Если dataGridView1 не уничтожена и не уничтожается
        const bool ok1 = GetDefrostGroup(5, 0, buffer, kPayloadCapacity, &len);   // Получаем данные группы 5
        if (ok1 && len == (uint8_t)sizeof(DefrostLogPhasePayload_t)) {
            FillDataGridView1FromGroup5Payload(buffer, len);   // Заполняем dataGridView1 данными группы 5
            if (stm32Mode) {
                savedGroup5Payload = gcnew cli::array<System::Byte>(len);
                for (int i = 0; i < len; ++i) savedGroup5Payload[i] = buffer[i];
            }
            loaded1 = true;
        }
        else {
            GlobalLogger::LogMessage(String::Format("Предупреждение: Стартовая загрузка группы 5 не выполнена (transport={0}, len={1})", ok1 ? "ok" : "fail", (int)len));
        }
    }
    // ПОЛУЧЕНИЕ ДАННЫХ ГРУППЫ 6 -------------------------------------------------------------
    if (dataGridView2 != nullptr && !dataGridView2->IsDisposed) {   // Если dataGridView2 не уничтожена и не уничтожается
        const bool ok2 = GetDefrostGroup(6, 0, buffer, kPayloadCapacity, &len);   // Получаем данные группы 6
        if (ok2 && len == (uint8_t)sizeof(DefrostLogGlobalPayload_t)) {
            FillDataGridView2FromGroup6Payload(buffer, len);   // Заполняем dataGridView2 данными группы 6
            if (stm32Mode) {
                savedGroup6Payload = gcnew cli::array<System::Byte>(len);
                for (int i = 0; i < len; ++i) savedGroup6Payload[i] = buffer[i];
            }
            loaded2 = true;
        }
        else {
            GlobalLogger::LogMessage(String::Format("Предупреждение: Стартовая загрузка группы 6 не выполнена (transport={0}, len={1})", ok2 ? "ok" : "fail", (int)len));
        }
    }

    // ОПРЕДЕЛЕНИЕ ФЛАГА ВЫПОЛНЕНИЯ ПОСЛЕОСТАНОВОЧНОЙ ПОСЛЕДОВАТЕЛЬНОСТИ -------------------------------------------------------------
    paramsLoadedFromDevice = (loaded1 && loaded2);
    startupSequenceCompleted = (paramsLoadedFromDevice && groupsApplied);
    if (!paramsLoadedFromDevice) {
        if (sendStateTimer != nullptr) sendStateTimer->Stop();
        GlobalLogger::LogMessage("Предупреждение: Последовательность запуска прервана на шаге GET_DEFROST_GROUP(5,6)");
        return false;
    }

    if (stm32Mode) {
        // Группа 7 только читается. Её отсутствие не отменяет запуск и не
        // запускает повтор всей последовательности 5/6/7.
        ReadPlateauSettings(nullptr, nullptr);
        // Меняем только флаг режима, используя только что считанные EEPROM-уставки.
        // После записи сверяем результат, чтобы не считать запуск завершённым при отказе.
        const int modeOffset = (int)offsetof(DefrostLogGlobalPayload_t, useNewWrkAlrAlgorithm);
        if (savedGroup6Payload[modeOffset] != 1u) {
            uint8_t updatedGroup6[DEFROST_GROUP6_PAYLOAD_SIZE] = {};
            for (int i = 0; i < DEFROST_GROUP6_PAYLOAD_SIZE; ++i)
                updatedGroup6[i] = savedGroup6Payload[i];
            updatedGroup6[modeOffset] = 1u;
            uint8_t verifiedGroup6[DEFROST_GROUP6_PAYLOAD_SIZE] = {};
            uint8_t verifiedLen = 0u;
            if (!SetDefrostGroup(6u, updatedGroup6, DEFROST_GROUP6_PAYLOAD_SIZE) ||
                !GetDefrostGroup(6u, 0u, verifiedGroup6, DEFROST_GROUP6_PAYLOAD_SIZE, &verifiedLen) ||
                verifiedLen != DEFROST_GROUP6_PAYLOAD_SIZE || verifiedGroup6[modeOffset] != 1u) {
                groupsApplied = false;
                GlobalLogger::LogMessage("Предупреждение: STM32: не удалось подтвердить запись флага режима; повторим после подключения");
            } else {
                for (int i = 0; i < DEFROST_GROUP6_PAYLOAD_SIZE; ++i)
                    savedGroup6Payload[i] = verifiedGroup6[i];
                FillDataGridView2FromGroup6Payload(verifiedGroup6, verifiedLen);
            }
        }
        SaveSettings();
        GlobalLogger::LogMessage(String::Format("Отладка: STM32: группы 5/6 считаны из контроллера до записи; SET_INTERVAL({0}) начат", intervalSeconds));
        if (!SendSetIntervalCommand(intervalSeconds)) {
            startupSequenceCompleted = false;
            if (sendStateTimer != nullptr) sendStateTimer->Stop();
            GlobalLogger::LogMessage("Предупреждение: Последовательность запуска прервана на шаге SET_INTERVAL");
            return false;
        }
    }
    startupSequenceCompleted = groupsApplied;

    // ЗАПУСК ТАЙМЕРА СОСТОЯНИЯ -------------------------------------------------------------   
    if (sendStateTimer != nullptr) {
        sendStateTimer->Start();
    }
    if (!groupsApplied) return false; // таймер повторит запись; SEND_STATE уже работает
    GlobalLogger::LogMessage(stm32Mode
        ? "Информация: STM32: запуск выполнен (GET_VERSION -> GET_DEFROST_GROUP[5,6] -> чтение группы 7 -> SET_INTERVAL; серверные уставки не записаны)"
        : "Информация: Siemens: запуск выполнен (GET_VERSION -> SET_INTERVAL -> SET_DEFROST_GROUP[6,5] -> GET_DEFROST_GROUP[5,6])");
    return true;
}

// Запланировать отложенный запуск после переподключения устройства
void ProjectServerW::DataForm::ScheduleDeferredStartupOnReconnect() {
    SchedulePostResetInit();
}

// Вызов из SServer после присвоения ClientIP/ClientSocket (поток ClientHandler).
void ProjectServerW::DataForm::RequestDeferredStartupAfterSocketAttached() {
    if (this == nullptr || this->IsDisposed || this->Disposing) {
        return;
    }
    System::String^ ipForLog = (this->ClientIP != nullptr ? this->ClientIP : L"?");
    GlobalLogger::LogMessage(String::Format(L"Information: Deferred startup scheduled for {0}", ipForLog));

    if (this->IsHandleCreated) {
        try {
            this->BeginInvoke(gcnew System::Windows::Forms::MethodInvoker(this, &DataForm::ScheduleDeferredStartupOnReconnect));
            return;
        }
        catch (System::InvalidOperationException^ ex) {
            GlobalLogger::LogMessage(String::Format(
                L"Warning: BeginInvoke(ScheduleDeferredStartupOnReconnect) failed, deferring to HandleCreated: {0}",
                ex->Message));
        }
    }

    if (handleCreatedDeferredStartupSubscription != nullptr) {
        return;
    }
    handleCreatedDeferredStartupSubscription = gcnew System::EventHandler(this, &DataForm::OnHandleCreatedForDeferredStartup);
    this->HandleCreated += handleCreatedDeferredStartupSubscription;
    GlobalLogger::LogMessage(
        L"Information: Стартовая последовательность будет запланирована после создания окна DataForm (HandleCreated).");
}

System::Void ProjectServerW::DataForm::OnHandleCreatedForDeferredStartup(System::Object^ sender, System::EventArgs^ e) {
    if (handleCreatedDeferredStartupSubscription != nullptr) {
        try {
            this->HandleCreated -= handleCreatedDeferredStartupSubscription;
        }
        catch (...) {}
        handleCreatedDeferredStartupSubscription = nullptr;
    }
    if (this->IsDisposed || this->Disposing) {
        return;
    }
    // Событие HandleCreated — на UI-потоке владельца формы; таймеры и SchedulePostResetInit безопасны напрямую.
    ScheduleDeferredStartupOnReconnect();
}

// Запланировать отложенный запуск после переподключения устройства
void ProjectServerW::DataForm::SchedulePostResetInit() {
    if (this == nullptr || this->IsDisposed || this->Disposing) {   // Если форма уничтожена или уничтожается или не создана
        return;
    }

    postResetInitPending = true;   // Флаг запланированного отложенного запуска
    postResetInitAttempt = 0;
    postResetInitDeadline = DateTime::Now.AddSeconds(60);   // Срок выполнения отложенного запуска

    // Замечание: т.к. устройство могло получить RESET от контроллера, сбрасываем признак отправленных команд/параметров.
    lastStartupCommandsSocket = INVALID_SOCKET;   // Сбрасываем признак отправленных команд/параметров

    if (postResetInitTimer == nullptr) {
        postResetInitTimer = gcnew System::Windows::Forms::Timer();   // Создаём таймер для отложенного запуска
        postResetInitTimer->Tick += gcnew EventHandler(this, &DataForm::OnPostResetInitTimerTick);
    }

    postResetInitTimer->Stop();   // Останавливаем таймер для отложенного запуска
    // После RESET контроллер уже через ~1 с шлёт телеметрию, поэтому не тянем время: первая попытка через 1 с.
    postResetInitTimer->Interval = 1000;
    postResetInitTimer->Start();   // Запускаем таймер для отложенного запуска
}

// Обработка таймера отложенного запуска после переподключения устройства
void ProjectServerW::DataForm::OnPostResetInitTimerTick(System::Object^ sender, System::EventArgs^ e) {
    try {
        if (postResetInitTimer != nullptr) {   // Если таймер для отложенного запуска существует
            postResetInitTimer->Stop();
        }

        if (!postResetInitPending) {   // Если отложенный запуск не запланирован
            return;
        }

        // ПРОВЕРКА ФОРМЫ -------------------------------------------------------------
        if (this == nullptr || this->IsDisposed || this->Disposing || !this->IsHandleCreated) {
            postResetInitPending = false;   // Сбрасываем флаг запланированного отложенного запуска
            return;
        }

        // ПРОВЕРКА СРОКА ВЫПОЛНЕНИЯ ОТЛОЖЕННОГО ЗАПУСКА -------------------------------------------------------------
        DateTime now = DateTime::Now;
        if (postResetInitDeadline != DateTime::MinValue && now >= postResetInitDeadline) {
            postResetInitPending = false;
            return;
        }

        // ПРОВЕРКА СОЕДИНЕНИЯ TCP -------------------------------------------------------------
        if (ClientSocket == INVALID_SOCKET) {
            // Нет соединения TCP (ожидание установки соединения сокет ещё/повтор).
            if (postResetInitTimer != nullptr) {
                postResetInitTimer->Interval = 2000;
                postResetInitTimer->Start();
            }
            return;
        }

        // ПРОВЕРКА ПОПЫТОК ВЫПОЛНЕНИЯ ОТЛОЖЕННОГО ЗАПУСКА -------------------------------------------------------------
        postResetInitAttempt++;   // Увеличиваем счётчик попыток выполнения отложенного запуска

        if (ExecuteStartupCommandSequence()) {   // Выполняем последовательность команд запуска устройства
            postResetInitPending = false;   // Сбрасываем флаг запланированного отложенного запуска
            lastStartupCommandsSocket = ClientSocket;   // Сохраняем сокет для отправки команд/параметров
            return;
        }

        // ПОВТОР ЧЕРЕЗ ТАЙМЕР; ОЖИДАНИЕ ОТВЕТА ПО ПОРТУ UART ДОЛЬШЕ, ЧЕМ TCP. -------------------------------------------------------------
        if (postResetInitTimer != nullptr) {
            postResetInitTimer->Interval = 5000;
            postResetInitTimer->Start();
        }
    }
    // ОБРАБОТКА ИСКЛЮЧЕНИЙ -------------------------------------------------------------
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Ошибка: Исключение в OnPostResetInitTimerTick: " + ex->ToString());
    }
    catch (...) {
        GlobalLogger::LogMessage("Ошибка: Неизвестное исключение в OnPostResetInitTimerTick");
    }
}

/* Добавление данных в таблицу в потоке приёмника SServer::ClientHandler
* Потоки ClientHandler (приёмник данных) и DataForm (сохранение данных в таблицу) создаются для каждого нового Socket клиента, 
* это разные потоки, поэтому данные добавляются в таблицу из потока приёмника в поток формы через Invoke.
* Эта функция — потокобезопасный входной шлюз для добавления телеметрии в таблицу формы.
* По сути: это “обёртка” между фоновым приёмом данных и UI-таблицей, чтобы данные добавлялись корректно и без гонок потоков.
*/
// ID передаётся вместе с кадром через UI-очередь, а не берётся из последнего отправленного запроса.
void ProjectServerW::DataForm::DeliverTelemetry(cli::array<Byte>^ packet, int size, int port,
    UInt64 socket, Object^ connection, UInt64 requestId) {
    if (GetCommandConnection(static_cast<SOCKET>(socket)) != connection) {
        LogDiscardedPacket("telemetry from inactive connection before UI delivery", ClientIP, packet);
        return;
    }
    // Два разных запроса могут вернуть один и тот же такт МК. Их строки всё равно самостоятельны.
    FlushPendingLogRow();
    telemetrySampleId = requestId;
    AddDataToTableThreadSafe(packet, size, port, socket, connection);
}

void ProjectServerW::DataForm::AddDataToTableThreadSafe(cli::array<System::Byte>^ buffer, int size, int port, System::UInt64 sourceSocket, System::Object^ connection) {
    const SOCKET currentSocket = static_cast<SOCKET>(sourceSocket);
    if (connection == nullptr || GetCommandConnection(currentSocket) != connection) {
        LogDiscardedPacket("telemetry from inactive connection at UI delivery", ClientIP, buffer);
        return;
    }
    // Вызов приходит из потока приёмника, выполняется через Invoke
    // Важно! Данные, пришедшие в UI, обрабатываются в контексте формы, обновляем данные в UI!
    // Устанавливаем порт клиента в контексте DataForm
    this->clientPort = port;

    // Блокировка управляемого массива в неуправляемой памяти (pin_ptr для передачи в native-код)
    pin_ptr<Byte> pinnedBuffer = &buffer[0];   // Блокируем массив байт в неуправляемой памяти
    char* rawBuffer = reinterpret_cast<char*>(pinnedBuffer);   // Преобразуем массив байт в строку

    try {
        if (this == nullptr || this->IsDisposed || this->Disposing) {   // Если форма уничтожена или уничтожается или не создана
            LogDiscardedPacket("telemetry receiver form closed", ClientIP, buffer);
            return;
        }
        if (dataGridView == nullptr || dataGridView->IsDisposed) {   // Если dataGridView не существует или уничтожена
            LogDiscardedPacket("telemetry table unavailable", ClientIP, buffer);
            return;
        }

        DateTime telemetryTime = DateTime::Now;   // Время приёма данных
        if (hasTelemetry && lastTelemetrySocket != INVALID_SOCKET && currentSocket != INVALID_SOCKET &&
            currentSocket != lastTelemetrySocket) {   
            // Если есть телеметрия и сокет невалидный или текущий сокет не равен последнему сокету телеметрии
            // Замечание: переподключение после отключения в SServer. Когда сокет переподключился к другому
            // "текущему устройству" по новому сокету отображаем сообщение о переподключении TCP-соединения.
            reconnectFixationLogPending = true;   // Устанавливаем флаг ожидания переподключения
        }

        telemetryRequestTime = DateTime::MinValue;
        hasTelemetry = true;   // Устанавливаем флаг наличия телеметрии
        lastTelemetryTime = telemetryTime;   // Сохраняем время последнего приёма телеметрии
        lastTelemetrySocket = currentSocket;   // Сохраняем сокет последнего приёма телеметрии
        HandleConnectionSetupOnTelemetry(telemetryTime);   // Обработка установки соединения на телеметрию

        // Обновляем время начала цикла (новая сессия сбора данных) при первом приёме после переподключения.
        // Это время потом используется как «Start» в имени/метаданных Excel-экспорта для текущего цикла данных.
        if (dataCollectionStartTime == DateTime::MinValue) {   // Если время начала цикла не установлено
            dataCollectionStartTime = telemetryTime;   // Устанавливаем время начала цикла
        }

        dataGridView->SuspendLayout();   // Приостанавливаем обновление таблицы
        // Зачем: нужна, чтобы временно отключить перерасчёт/перерисовку UI таблицы на время пачки операций с таблицей.
        try {
            // Замечание: вызов Add в Snapshot потоке уже потокобезопасен.
            // Входим в синхронизатор таблицы
            // Это обычный объект-замок (System::Object^), который используется как mutex/lock для доступа к dataTable.
            System::Threading::Monitor::Enter(dataTableSync);   
            // Входим в блок синхронизации
            try {
                // Добавление в таблицу выполняется в UI-потоке формы DataForm для конкретного соединения
                AddDataToTable(rawBuffer, size, dataTable);   // Добавляем данные в таблицу
            }
            finally {
                System::Threading::Monitor::Exit(dataTableSync);   // Выходим из синхронизатора таблицы
            }
        }
        finally {
            dataGridView->ResumeLayout(false);   // Возобновляем обновление таблицы
        }
        RequestProcessLog();
        ScheduleSensorDiagPoll();
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Ошибка: Исключение в AddDataToTableThreadSafe: " + ex->ToString());
    }

}

// ЛОГ ПАРАМЕТРОВ (ГРУППА 3) И ДОБАВЛЕНИЕ ЛОГА В СТРОКУ ДАННЫХ -------------------------------------------------------------
// Парсинг лога параметров (группа 3) и добавление лога в строку данных: дополняет накопленную строку
// телеметрии параметрами лога и добавляет эту строку в таблицу (только при приходе лога, авто-режим).
void ProjectServerW::DataForm::AppendControlLogFromConnection(cli::array<System::Byte>^ packet, int size, System::UInt64 sourceSocket, System::Object^ connection) {
    if (connection == nullptr || GetCommandConnection(static_cast<SOCKET>(sourceSocket)) != connection) {
        LogDiscardedPacket("control log from inactive connection at UI delivery", ClientIP, packet);
        return;
    }
    AppendControlLogToDataRow(packet, size);
}

void ProjectServerW::DataForm::AppendControlLogToDataRow(cli::array<System::Byte>^ packet, int size) {
    AppendControlLogToRow(packet, size, nullptr, true);
}

// Обновляем именно строку контекста запроса. Поздний лог не затрагивает pendingRow другого отсчёта.
void ProjectServerW::DataForm::AppendControlLogToRow(cli::array<Byte>^ packet, int size, DataRow^ target, bool updateState) {
    const int expectedPayloadSize = (int)sizeof(ControlLogPayload_t);   // Ожидаемый размер полезной нагрузки
    // Входной массив содержит: [Type][Cmd][Status][DataLen][Data...][CRC16]
    const int minPacketSize = 4 + 89 + 2;   // accept legacy prefix as well as extended log
    if (packet == nullptr || size < minPacketSize) {   // Если пакет отсутствует или размер меньше минимального размера пакета
        GlobalLogger::LogMessage(String::Format(
            "Предупреждение: AppendControlLogToDataRow: пакет отсутствует или размер {0} < {1}", size, minPacketSize));   // Лог ошибки
        return;
    }
    const int dataLenByte = (int)packet[3];
    if ((dataLenByte != expectedPayloadSize && dataLenByte != 109 && dataLenByte != 105 && dataLenByte != 89) || size < 4 + dataLenByte + 2) {
        GlobalLogger::LogMessage(String::Format(
            "Предупреждение: AppendControlLogToDataRow: байт DataLen {0} != sizeof(ControlLogPayload_t)={1}, пакет отбрасывается", dataLenByte, expectedPayloadSize));   // Лог ошибки
        return;
    }

    // Блокировка управляемого массива в неуправляемой памяти (pin_ptr для передачи в native-код)
    pin_ptr<System::Byte> pinned = &packet[0];   // Блокируем массив байт в неуправляемой памяти
    const uint8_t* raw = reinterpret_cast<const uint8_t*>(pinned);   // Преобразуем массив байт в строку
    ControlLogPayload_t pl = {};
    memcpy(&pl, raw + 4, dataLenByte); // strict 89/105/109/113 above; missing extension stays absent in table
    if (updateState) {
        lastFishCold_C = pl.fishCold_C;
        lastFishCold_C_Valid = true;
    }

    // Дополняем накопленную строку телеметрии (pendingRow) параметрами лога; при _Wrk=1 добавляем строку в таблицу.
    // Входим в синхронизатор таблицы
    // Это обычный объект-замок (System::Object^), который используется как mutex/lock для доступа к dataTable.
    System::Threading::Monitor::Enter(dataTableSync);
    try {
        if (dataTable == nullptr) {   // Если таблица не существует
            GlobalLogger::LogMessage("Warning: AppendControlLogToDataRow: dataTable == nullptr");
            return;
        }
        // Получаем строку для обновления
        DataRow^ rowToUpdate = target == nullptr ? pendingRow : target;
        const bool ownsPending = rowToUpdate == pendingRow;
        const bool shouldAddToTable = ownsPending && pendingRowWrkBit;
        if (ownsPending) {
            pendingRow = nullptr;
            pendingRowWrkBit = false;
        }

        if (rowToUpdate == nullptr) {   // Если строка для обновления не существует
            // Лог пришёл без телеметрии: создаём строку только с логом.
            rowToUpdate = dataTable->NewRow();   // Создаём новую строку
            for (int c = 0; c < dataTable->Columns->Count; c++) {
                rowToUpdate[c] = System::DBNull::Value;   // Заполняем строку пустыми значениями
            }
        }
        // Заполняем параметрами из лога
        rowToUpdate["T_filt_0"] = pl.T_filt_C[0];
        rowToUpdate["T_filt_1"] = pl.T_filt_C[1];
        rowToUpdate["T_filt_2"] = pl.T_filt_C[2];
        rowToUpdate["T_filt_3"] = pl.T_filt_C[3];
        rowToUpdate["T_filt_4"] = pl.T_filt_C[4];
        rowToUpdate["T_filt_5"] = pl.T_filt_C[5];

        rowToUpdate["phase"] = (int)pl.phase;
        rowToUpdate["eT_common"] = pl.eT_common;
        rowToUpdate["heatScale01"] = pl.heatScale01;
        rowToUpdate["uCommon_TEN"] = pl.uCommon_TEN;
        rowToUpdate["trim_TEN"] = pl.trim_TEN;
        rowToUpdate["uLeft_TEN"] = pl.uLeft_TEN;
        rowToUpdate["uRight_TEN"] = pl.uRight_TEN;
        rowToUpdate["leftTen1Duty"] = pl.leftTen1Duty;
        rowToUpdate["leftTen2Duty"] = pl.leftTen2Duty;
        rowToUpdate["rightTen1Duty"] = pl.rightTen1Duty;
        rowToUpdate["rightTen2Duty"] = pl.rightTen2Duty;
        rowToUpdate["w_sup_avg"] = pl.w_sup_avg;
        rowToUpdate["wErr"] = pl.wErr;
        rowToUpdate["injDuty"] = pl.injDuty;
        rowToUpdate["rate_Cps"] = pl.rate_Cps;
        rowToUpdate["fishHot_C"] = pl.fishHot_C;
        rowToUpdate["fishCold_C"] = pl.fishCold_C;
        // В старых форматах отсутствующее P не заменяем вымышленным нулём.
        rowToUpdate["T_sup_avg_C"] = dataLenByte==expectedPayloadSize ? safe_cast<Object^>(pl.supplyAverage_C) : DBNull::Value;
        rowToUpdate["PID_P"] = dataLenByte>=109 ? safe_cast<Object^>(pl.pidProportional) : DBNull::Value;
        if (dataLenByte >= 105) {
            rowToUpdate["PID_I"] = pl.pidIntegral;
            rowToUpdate["PID_D"] = pl.pidDerivative;
            rowToUpdate["PID_FF"] = pl.pidFeedforward;
            rowToUpdate["PID_waterDuty"] = pl.pidWaterDuty;
        } else {
            rowToUpdate["PID_I"] = DBNull::Value;
            rowToUpdate["PID_D"] = DBNull::Value;
            rowToUpdate["PID_FF"] = DBNull::Value;
            rowToUpdate["PID_waterDuty"] = DBNull::Value;
        }
        if (updateState) UpdatePlateauStateFromLog(rowToUpdate);

        // Если флаг добавления строки в таблицу установлен, добавляем строку в таблицу
        if (shouldAddToTable) {
            if (dataGridView != nullptr && !dataGridView->IsDisposed) {   // Если dataGridView существует И НЕ уничтожена
                dataGridView->SuspendLayout();   // Приостанавливаем обновление таблицы
            }
            try {
                dataTable->Rows->Add(rowToUpdate);   // Добавляем строку в таблицу
                dataExportedToExcel = false;   // Сбрасываем флаг экспорта данных в Excel
            }
            finally {
                if (dataGridView != nullptr && !dataGridView->IsDisposed) {   // Если dataGridView существует И НЕ уничтожена
                    dataGridView->ResumeLayout(false);   // Возобновляем обновление таблицы
                }
            }
        }
    }
    // Выходим из синхронизатора таблицы
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Error: AppendControlLogToDataRow exception: " + ex->ToString());   // Лог ошибки
    }
    finally {
        System::Threading::Monitor::Exit(dataTableSync);   // Выходим из синхронизатора таблицы
    }
    // Кадр лога уже полностью принят и разобран. Освобождаем ожидание и отправляем
    // минутную диагностику только теперь; вызов остаётся в UI и не ждёт её ответа.
    if (sensorDiagInProgress && sensorDiagLogTimer->Enabled) {
        sensorDiagLogTimer->Stop();
        PollSensorDiag();
    }
}

/*
********************** Блок сохранения настроек в файл Excel **********************
*/

void ProjectServerW::DataForm::SaveSettings() {
    try {
        // Получаем путь к папке настроек
        // Сохраняем настройки, куда писать экспорт
        String^ appPath = System::IO::Path::GetDirectoryName(System::Windows::Forms::Application::ExecutablePath);
        String^ settingsPath = System::IO::Path::Combine(appPath, "ExcelSettings.txt");

        System::IO::StreamWriter^ writer = gcnew System::IO::StreamWriter(settingsPath);
        // Строка 1 — путь к "папке" экспорта Excel для сохранения данных.
        writer->WriteLine(textBoxExcelDirectory->Text);

        // Чек-бокс и время автозапуска пишутся при каждом изменении и ещё раз при закрытии формы.
        System::Globalization::CultureInfo^ inv = System::Globalization::CultureInfo::InvariantCulture;
        writer->WriteLine("AutoStartEnabled=" + (checkBoxAutoStart->Checked ? "1" : "0"));
        writer->WriteLine("AutoStartTime=" + dateTimePickerAutoStart->Value.ToString("HH:mm", inv));
        writer->WriteLine("AutoRestartEnabled=" + (checkBoxAutoRestart->Checked ? "1" : "0"));
        writer->WriteLine("AutoRestartTime=" + dateTimePickerAutoRestart->Value.ToString("HH:mm", inv));
        int intervalSeconds = 10;
        if (numericUpDownMeasurementInterval != nullptr && !numericUpDownMeasurementInterval->IsDisposed) {
            intervalSeconds = System::Decimal::ToInt32(numericUpDownMeasurementInterval->Value);
        }
        // Why: keep settings file portable and stable across locale changes.
        writer->WriteLine("MeasurementIntervalSeconds=" +
            intervalSeconds.ToString(System::Globalization::CultureInfo::InvariantCulture));
		if (modeSwitchHasSavedSetting && radioButtonSTM32 != nullptr)
			writer->WriteLine("UseNewWrkAlrAlgorithm=" + (radioButtonSTM32->Checked ? "1" : "0"));
		if (savedGroup5Payload != nullptr && savedGroup5Payload->Length == DEFROST_GROUP5_PAYLOAD_SIZE)
			writer->WriteLine("DefrostGroup5=" + System::Convert::ToBase64String(savedGroup5Payload));
		if (savedGroup6Payload != nullptr && savedGroup6Payload->Length == DEFROST_GROUP6_PAYLOAD_SIZE)
			writer->WriteLine("DefrostGroup6=" + System::Convert::ToBase64String(savedGroup6Payload));

        // Закрываем файл
        writer->Close();
    }
    catch (Exception^ ex) {
        // Ошибка при записи настроек в файл
        MessageBox::Show("Не удалось сохранить настройки в файл: " + ex->Message);
        GlobalLogger::LogMessage("Не удалось сохранить настройки в файл: " + ex->Message);
    }
}

void ProjectServerW::DataForm::LoadSettings() {
    try {
        settingsLoading = true;
        // Загружаем настройки из файла
        String^ appPath = System::IO::Path::GetDirectoryName(System::Windows::Forms::Application::ExecutablePath);
        String^ settingsPath = System::IO::Path::Combine(appPath, "ExcelSettings.txt");
        if (System::IO::File::Exists(settingsPath)) {
            cli::array<String^>^ lines = System::IO::File::ReadAllLines(settingsPath);
            if (lines != nullptr && lines->Length > 0) {
                String^ path = lines[0];
                if (path != nullptr && path->Length > 0) {
                    textBoxExcelDirectory->Text = path;
                    excelSavePath = path;
                }
            }

            // Сначала читаем ключи, затем применяем время и только потом чек-боксы:
            // иначе лог/таймер автозапуска возьмёт дизайнерское время 19:29 вместо сохранённого.
            bool hasAutoStartEnabled = false;
            bool autoStartEnabled = false;
            bool hasAutoRestartEnabled = false;
            bool autoRestartEnabled = false;
            bool hasAutoStartTime = false;
            bool hasAutoRestartTime = false;
			bool hasModeSetting = false;
			bool modeSetting = true;
            DateTime autoStartTime;
            DateTime autoRestartTime;

            for (int i = 1; i < lines->Length; i++) {
                String^ line = lines[i];
                if (String::IsNullOrWhiteSpace(line)) {
                    continue;
                }
                int eq = line->IndexOf('=');
                if (eq <= 0 || eq >= line->Length - 1) {
                    continue;
                }

                String^ key = line->Substring(0, eq)->Trim();
                String^ value = line->Substring(eq + 1)->Trim();

                if (key->Equals("AutoStartEnabled", StringComparison::OrdinalIgnoreCase)) {
                    hasAutoStartEnabled = true;
                    autoStartEnabled = (value == "1" || value->Equals("true", StringComparison::OrdinalIgnoreCase));
                }
                else if (key->Equals("AutoStartTime", StringComparison::OrdinalIgnoreCase)) {
                    DateTime t;
                    if (DateTime::TryParseExact(
                            value, "HH:mm",
                            System::Globalization::CultureInfo::InvariantCulture,
                            System::Globalization::DateTimeStyles::None, t)) {
                        hasAutoStartTime = true;
                        autoStartTime = t;
                    }
                    else {
                        GlobalLogger::LogMessage("Warning: не удалось разобрать AutoStartTime=" + value);
                    }
                }
                else if (key->Equals("AutoRestartEnabled", StringComparison::OrdinalIgnoreCase)) {
                    hasAutoRestartEnabled = true;
                    autoRestartEnabled = (value == "1" || value->Equals("true", StringComparison::OrdinalIgnoreCase));
                }
                else if (key->Equals("AutoRestartTime", StringComparison::OrdinalIgnoreCase)) {
                    DateTime t;
                    if (DateTime::TryParseExact(
                            value, "HH:mm",
                            System::Globalization::CultureInfo::InvariantCulture,
                            System::Globalization::DateTimeStyles::None, t)) {
                        hasAutoRestartTime = true;
                        autoRestartTime = t;
                    }
                    else {
                        GlobalLogger::LogMessage("Warning: не удалось разобрать AutoRestartTime=" + value);
                    }
                }
                else if (key->Equals("MeasurementIntervalSeconds", StringComparison::OrdinalIgnoreCase)) {
                    int parsed = 0;
                    if (Int32::TryParse(value, System::Globalization::NumberStyles::Integer,
                        System::Globalization::CultureInfo::InvariantCulture, parsed)) {
                        if (numericUpDownMeasurementInterval != nullptr && !numericUpDownMeasurementInterval->IsDisposed) {
                            int minVal = System::Decimal::ToInt32(numericUpDownMeasurementInterval->Minimum);
                            int maxVal = System::Decimal::ToInt32(numericUpDownMeasurementInterval->Maximum);
                            if (parsed < minVal) parsed = minVal;
                            if (parsed > maxVal) parsed = maxVal;
                            numericUpDownMeasurementInterval->Value = System::Decimal(parsed);
                            if (sendStateTimer != nullptr)
                                sendStateTimer->Interval = Math::Max(1000, parsed * 1000);
                        }
                    }
                }
				else if (key->Equals("UseNewWrkAlrAlgorithm", StringComparison::OrdinalIgnoreCase)) {
					if (value == "0" || value == "1") {
						hasModeSetting = true;
						modeSetting = (value == "1");
					} else GlobalLogger::LogMessage("Warning: недопустимое UseNewWrkAlrAlgorithm=" + value);
				}
				else if (key->Equals("DefrostGroup5", StringComparison::OrdinalIgnoreCase)) {
					try {
						cli::array<System::Byte>^ bytes = System::Convert::FromBase64String(value);
						if (bytes->Length == DEFROST_GROUP5_PAYLOAD_SIZE) savedGroup5Payload = bytes;
						else GlobalLogger::LogMessage("Warning: размер сохранённой группы 5 неверен");
					} catch (System::FormatException^) { GlobalLogger::LogMessage("Warning: неверный формат сохранённой группы 5"); }
				}
				else if (key->Equals("DefrostGroup6", StringComparison::OrdinalIgnoreCase)) {
					try {
						cli::array<System::Byte>^ bytes = System::Convert::FromBase64String(value);
						if (bytes->Length == DEFROST_GROUP6_PAYLOAD_SIZE) savedGroup6Payload = bytes;
						else GlobalLogger::LogMessage("Warning: размер сохранённой группы 6 неверен");
					} catch (System::FormatException^) { GlobalLogger::LogMessage("Warning: неверный формат сохранённой группы 6"); }
				}
            }
			if (hasModeSetting && radioButtonSTM32 != nullptr) {
				modeSwitchHasSavedSetting = true;
				SelectModeRadioButton(modeSetting);
			}

            if (hasAutoStartTime && dateTimePickerAutoStart != nullptr && !dateTimePickerAutoStart->IsDisposed) {
                DateTime baseDate = dateTimePickerAutoStart->Value;
                dateTimePickerAutoStart->Value = DateTime(baseDate.Year, baseDate.Month, baseDate.Day,
                    autoStartTime.Hour, autoStartTime.Minute, 0);
            }
            if (hasAutoRestartTime && dateTimePickerAutoRestart != nullptr && !dateTimePickerAutoRestart->IsDisposed) {
                DateTime baseDate = dateTimePickerAutoRestart->Value;
                dateTimePickerAutoRestart->Value = DateTime(baseDate.Year, baseDate.Month, baseDate.Day,
                    autoRestartTime.Hour, autoRestartTime.Minute, 0);
            }
            if (hasAutoStartEnabled && checkBoxAutoStart != nullptr && !checkBoxAutoStart->IsDisposed) {
                checkBoxAutoStart->Checked = autoStartEnabled;
            }
            if (hasAutoRestartEnabled && checkBoxAutoRestart != nullptr && !checkBoxAutoRestart->IsDisposed) {
                checkBoxAutoRestart->Checked = autoRestartEnabled;
            }
        }
    }
    catch (Exception^ ex) {
        // Ошибка при загрузке настроек
        MessageBox::Show("Не удалось загрузить настройки: " + ex->Message);
        GlobalLogger::LogMessage("Не удалось загрузить настройки: " + ex->Message);
    }
    finally {
        settingsLoading = false;
    }
}

// Загрузка сохранённых настроек папки экспорта при открытии EXCEL
void ProjectServerW::DataForm::UpdateDirectoryTextBox(String^ path) {
    if (textBoxExcelDirectory != nullptr && !textBoxExcelDirectory->IsDisposed) {
        textBoxExcelDirectory->Text = path;
    }
}

// Описания строк dataGridView1 (параметры по фазам). wide-строки: см. комментарий к kGroup6Rows.
struct PhaseRowDesc { const char* name; const wchar_t* desc; };
static const PhaseRowDesc kPhaseRowDescs[] = {
    {"fishHotMax_C", L"Макс. темп. самой тёплой точки рыбы, °C (нагрев снижается за 0.6 °C до предела и отключается на нём)"},
    {"fishHotRateMax_Cpm", L"Макс. скорость нагрева самой тёплой точки рыбы, °C/мин (при превышении 3 раза подряд мощность снижается)"},
    {"fishDeltaMax_C", L"Макс. разница темп. тёплой и холодной точек рыбы, °C (при превышении нагрев отключается)"},
    {"supplySet_C", L"Уставка темп. воздуха подачи, °C (поддерживается ПИ-регулятором)"},
    {"supplyMax_C", L"Макс. темп. воздуха подачи, °C (при превышении на любом датчике нагрев отключается)"},
    {"returnTargetRH_percent", L"Целевая влажность воздуха, % RH (по ней включается форсунка)"},
};

static String^ PhaseRowDescription(String^ name) {
    if (name == nullptr) return "";
    String^ p = name->Trim();
    for (int i = 0; i < (int)(sizeof(kPhaseRowDescs) / sizeof(kPhaseRowDescs[0])); i++) {
        if (p->Equals(gcnew String(kPhaseRowDescs[i].name), StringComparison::OrdinalIgnoreCase))
            return gcnew String(kPhaseRowDescs[i].desc);
    }
    return "";
}

/** Строка dataGridView1: Parameter, Description (по имени), WarmUP, Plateau, Finish. */
static void AddPhaseGridRow(DataGridView^ grid, String^ name, String^ warm, String^ plat, String^ fin) {
    cli::array<Object^>^ row = gcnew cli::array<Object^>(5);
    row[0] = name;
    row[1] = PhaseRowDescription(name);
    row[2] = warm;
    row[3] = plat;
    row[4] = fin;
    grid->Rows->Add(row);
}

/** Описания по имени параметра — после загрузки старых файлов без столбца описания и после переименования строк. */
static void RefreshPhaseGridDescriptions(DataGridView^ grid) {
    if (grid == nullptr || grid->IsDisposed) return;
    for (int r = 0; r < grid->Rows->Count; r++) {
        DataGridViewRow^ row = grid->Rows[r];
        if (row->IsNewRow) continue;
        Object^ nameObj = row->Cells["Parameter"]->Value;
        row->Cells["Description1"]->Value = PhaseRowDescription(nameObj != nullptr ? nameObj->ToString() : nullptr);
    }
}

// Default table: Parameter -> (WarmUp, Plateau, Finish) from attached spec. Each Default goes into column matching Phase.
void ProjectServerW::DataForm::LoadDataGridView1Defaults() {
    if (dataGridView1 == nullptr || dataGridView1->IsDisposed) return;
    dataGridView1->Rows->Clear();
    AddPhaseGridRow(dataGridView1, "fishHotMax_C", "20", "20", "20");
    AddPhaseGridRow(dataGridView1, "supplySet_C", "30", "26", "22");
    AddPhaseGridRow(dataGridView1, "supplyMax_C", "35", "30", "26");
    AddPhaseGridRow(dataGridView1, "fishDeltaMax_C", "6", "5", "4");
    AddPhaseGridRow(dataGridView1, "fishHotRateMax_Cpm", "1.2", "0.9", "0.6");
    AddPhaseGridRow(dataGridView1, "returnTargetRH_percent", "85", "92", "85");
}

// Default table: Parameter2, Description, Value from attached config parameters.
void ProjectServerW::DataForm::LoadDataGridView2Defaults() {
    if (dataGridView2 == nullptr || dataGridView2->IsDisposed) return;
    dataGridView2->Rows->Clear();
    /* Датчики */
    dataGridView2->Rows->Add("Sensor0 use in defrost", L"Использовать датчик 0 в алгоритме", "1");
    dataGridView2->Rows->Add("Sensor1 use in defrost", L"Использовать датчик 1 в алгоритме", "1");
    dataGridView2->Rows->Add("Sensor2 use in defrost", L"Использовать датчик 2 в алгоритме", "1");
    dataGridView2->Rows->Add("Sensor3 use in defrost", L"Использовать датчик 3 в алгоритме", "1");
    dataGridView2->Rows->Add("Sensor4 use in defrost", L"Использовать датчик 4 в алгоритме", "1");
    dataGridView2->Rows->Add("Sensor5 use in defrost", L"Использовать датчик 5 в алгоритме", "1");
    /* Нагрев / баланс */
    dataGridView2->Rows->Add("leftRightTrimGain", L"Подстройка нагрева на 1 °C разницы", "0.08");
    dataGridView2->Rows->Add("leftRightTrimMaxEq", L"Макс. эквивалент подстройки нагрева", "0.6");
    dataGridView2->Rows->Add("tenMinHold_s", L"Мин. время удержания ТЭНа между переключениями, сек.", "10");
    /* Влажность: форсунка, вытяжка, продувка */
    dataGridView2->Rows->Add("wDeadband_kgkg", L"Зона нечувствительности по влажности (вытяжка), кг/кг", "0.0008");
    dataGridView2->Rows->Add("forbidHumidityReduceWhileRunning", L"Запретить снижение влажности во время работы (1=запрещено)", "1");
    dataGridView2->Rows->Add("humidityThresholdRH_percent", L"Порог RH %: вытяжка (снижение влажности) и конец продувки", "50");
    dataGridView2->Rows->Add("purgeTimeout_s", L"Тайм-аут продувки, сек.", "300");
    dataGridView2->Rows->Add("outDamperTimer_s", L"Время движения заслонки, сек.", "10");
    dataGridView2->Rows->Add("outFanDelay_s", L"Задержка на срабатывание концевика заслонки, сек.", "5");
    dataGridView2->Rows->Add("outHold_s", L"Мин. время удержания вентилятора между переключениями, сек.", "15");
    /* Только воздух */
    dataGridView2->Rows->Add("airOnlyPhaseWarmUp_min", L"Только воздух: длительность фазы прогрева, мин.", "10");
    dataGridView2->Rows->Add("airOnlyPhasePlateau_min", L"Только воздух: конец плато от старта, мин. Если не больше прогрева — длительность плато.", "30");
    dataGridView2->Rows->Add("maxRuntime_min", L"Только воздух: конец процесса от старта, мин. Если не больше прогрева — длительность финиша.", "120");
    /* Цель / отладка / режим */
    dataGridView2->Rows->Add("fishColdTarget_C", L"Целевая мин. темп. рыбы °C (автостоп при достижении)", "6");
    dataGridView2->Rows->Add("debugDisableTargetTStop", L"Отладка: отключить автостоп по fishColdTarget_C (0/1)", "0");
    dataGridView2->Rows->Add("debugDisableDeviceSwitchCheck", L"Отладка: отключить проверку переключения DO→DI (0/1)", "0");
    dataGridView2->Rows->Add("useNewWrkAlrAlgorithm", "1=STM32, 0=Siemens", "1");
}

// Имена параметров группы 5 (LOG_PHASE): порядок полей в DefrostLogPhasePayload_t.
// Лимит скорости в таблице — °C/мин; контроллер хранит и принимает °C/с.
static const char* const kGroup5ParamNames[] = {
    "fishHotMax_C", "fishHotRateMax_Cpm", "fishDeltaMax_C", "supplySet_C", "supplyMax_C", "returnTargetRH_percent"
};
static const float kSecondsPerMinute = 60.0f;

/** Индекс поля группы 5 по имени строки таблицы; -1 — неизвестное имя.
 *  outPerSecond = true для старого имени fishHotRateMax_Cps (значения уже в °C/с). */
static int Group5FieldIndexByName(String^ name, bool% outPerSecond) {
    outPerSecond = false;
    if (name == nullptr) return -1;
    String^ p = name->Trim();
    if (p->Equals("fishHotRateMax_Cps", StringComparison::OrdinalIgnoreCase)) {
        outPerSecond = true;
        return 1;
    }
    for (int i = 0; i < 6; i++) {
        if (p->Equals(gcnew String(kGroup5ParamNames[i]), StringComparison::OrdinalIgnoreCase)) return i;
    }
    return -1;
}

/** Старое имя fishHotRateMax_Cps (°C/с) в таблице заменить на fishHotRateMax_Cpm (°C/мин). */
static void ConvertLegacyRateRowsToPerMinute(DataGridView^ grid) {
    if (grid == nullptr || grid->IsDisposed) return;
    System::Globalization::CultureInfo^ inv = System::Globalization::CultureInfo::InvariantCulture;
    for (int r = 0; r < grid->Rows->Count; r++) {
        DataGridViewRow^ row = grid->Rows[r];
        if (row->IsNewRow) continue;
        Object^ nameObj = row->Cells["Parameter"]->Value;
        if (nameObj == nullptr || !nameObj->ToString()->Trim()->Equals("fishHotRateMax_Cps", StringComparison::OrdinalIgnoreCase)) continue;
        row->Cells["Parameter"]->Value = gcnew String(kGroup5ParamNames[1]);
        for (int ph = 0; ph < 3; ph++) {
            String^ colName = (ph == 0) ? "WarmUP" : (ph == 1) ? "Plateau" : "Finish";
            Object^ v = row->Cells[colName]->Value;
            String^ s = v != nullptr ? v->ToString()->Trim()->Replace(",", ".") : "";
            float f = 0.0f;
            if (Single::TryParse(s, System::Globalization::NumberStyles::Float, inv, f))
                row->Cells[colName]->Value = (f * kSecondsPerMinute).ToString(inv);
        }
    }
}

/** Заполнить payload группы 5 из dataGridView1. Строки ищутся по имени параметра, а не по номеру:
 *  порядок строк в таблице по умолчанию, в Excel и в файле настроек не совпадает с порядком полей. */
static bool BuildPhasePayloadFromGrid1(DataGridView^ grid, DefrostLogPhasePayload_t* outPayload) {
    if (grid == nullptr || grid->IsDisposed || outPayload == nullptr) return false;
    memset(outPayload, 0, sizeof(DefrostLogPhasePayload_t));
    System::Globalization::CultureInfo^ inv = System::Globalization::CultureInfo::InvariantCulture;
    bool found[6] = { false, false, false, false, false, false };
    for (int r = 0; r < grid->Rows->Count; r++) {
        DataGridViewRow^ row = grid->Rows[r];
        if (row->IsNewRow) continue;
        bool perSecond = false;
        const int field = Group5FieldIndexByName(row->Cells["Parameter"]->Value != nullptr
            ? row->Cells["Parameter"]->Value->ToString() : nullptr, perSecond);
        if (field < 0) continue;
        found[field] = true;
        for (int ph = 0; ph < 3; ph++) {
            String^ colName = (ph == 0) ? "WarmUP" : (ph == 1) ? "Plateau" : "Finish";
            Object^ v = row->Cells[colName]->Value;
            String^ s = v != nullptr ? v->ToString()->Trim()->Replace(",", ".") : "";
            float f = 0.0f;
            Single::TryParse(s, System::Globalization::NumberStyles::Float, inv, f);
            if (field == 0) outPayload->fishHotMax_C[ph] = f;
            else if (field == 1) outPayload->fishHotRateMax_Cps[ph] = perSecond ? f : (f / kSecondsPerMinute);
            else if (field == 2) outPayload->fishDeltaMax_C[ph] = f;
            else if (field == 3) outPayload->supplySet_C[ph] = f;
            else if (field == 4) outPayload->supplyMax_C[ph] = f;
            else if (field == 5) outPayload->returnTargetRH_percent[ph] = f;
        }
    }
    for (int i = 0; i < 6; i++) {
        if (!found[i]) {
            GlobalLogger::LogMessage("Warning: Group5: в таблице нет строки " + gcnew String(kGroup5ParamNames[i]) + ", запись отменена.");
            return false;
        }
    }
    return true;
}

void ProjectServerW::DataForm::FillDataGridView1FromGroup5Payload(const uint8_t* payload, uint8_t payloadLen) {
    if (dataGridView1 == nullptr || dataGridView1->IsDisposed || payload == nullptr) return;
    const size_t expectedSize = sizeof(DefrostLogPhasePayload_t);
    if ((size_t)payloadLen != expectedSize) {
        GlobalLogger::LogMessage(String::Format(
            "Warning: Group5 payload length mismatch: got {0}, expected exactly {1}. Packet rejected; previous table values kept.",
            (int)payloadLen, (int)expectedSize));
        return;
    }
    dataGridView1->Rows->Clear();
    DefrostLogPhasePayload_t s;
    memcpy(&s, payload, expectedSize);
    const float* phaseRows[6] = {
        s.fishHotMax_C, s.fishHotRateMax_Cps, s.fishDeltaMax_C,
        s.supplySet_C, s.supplyMax_C, s.returnTargetRH_percent
    };
    System::Globalization::CultureInfo^ inv = System::Globalization::CultureInfo::InvariantCulture;
    for (int row = 0; row < 6; row++) {
        // Лимит скорости приходит в °C/с, в таблице показываем °C/мин.
        const float scale = (row == 1) ? kSecondsPerMinute : 1.0f;
        AddPhaseGridRow(dataGridView1, gcnew System::String(kGroup5ParamNames[row]),
            (phaseRows[row][0] * scale).ToString(inv),
            (phaseRows[row][1] * scale).ToString(inv),
            (phaseRows[row][2] * scale).ToString(inv));
    }
    dataGridView1Dirty = false;
}

// Имена и описания для группы 6: порядок строк = порядок в таблице (не порядок полей payload).
// desc — wide-строки: при /utf-8 узкий const char* в System::String даёт кракозябры на CP1251.
struct Group6Row { const char* name; const wchar_t* desc; };
static const Group6Row kGroup6Rows[] = {
    /* Нагрев / баланс */
    {"leftRightTrimGain", L"Подстройка нагрева на 1 °C разницы"},
    {"leftRightTrimMaxEq", L"Макс. эквивалент подстройки нагрева"},
    {"piKp", L"ПИ: пропорциональный коэфф. (темп. подачи)"},
    {"piKi", L"ПИ: интегральный коэфф. (темп. подачи)"},
    {"tenMinHold_s", L"Мин. время удержания ТЭНа между переключениями, сек."},
    /* Влажность: форсунка, вытяжка, продувка */
    {"injHysteresisRH_percent", L"Гистерезис включения форсунок, контроль влажности, +/- %"},
    {"injMinHold_s", L"Длительность импульса впрыска (после импульса пауза 90 с), сек."},
    {"wDeadband_kgkg", L"Зона нечувствительности по влажности (вытяжка), кг/кг"},
    {"forbidHumidityReduceWhileRunning", L"Запретить снижение влажности во время работы (1=запрещено)"},
    {"humidityThresholdRH_percent", L"Порог RH %: вытяжка (снижение влажности) и конец продувки"},
    {"purgeTimeout_s", L"Тайм-аут продувки, сек."},
    {"outDamperTimer_s", L"Время движения заслонки, сек."},
    {"outFanDelay_s", L"Задержка на срабатывание концевика заслонки, сек."},
    {"outHold_s", L"Мин. время удержания вентилятора между переключениями, сек."},
    /* Только воздух */
    {"airOnlyPhaseWarmUp_min", L"Только воздух: длительность фазы прогрева, мин."},
    {"airOnlyPhasePlateau_min", L"Только воздух: конец плато от старта, мин. Если не больше прогрева — длительность плато."},
    {"maxRuntime_min", L"Только воздух: конец процесса от старта, мин. Если не больше прогрева — длительность финиша."},
    /* Цель / отладка / режим */
    {"fishColdTarget_C", L"Целевая мин. темп. рыбы °C (автостоп при достижении)"},
    {"debugDisableTargetTStop", L"Отладка: отключить автостоп по fishColdTarget_C (0/1)"},
    {"debugDisableDeviceSwitchCheck", L"Отладка: отключить проверку переключения DO→DI (0/1)"},
    {"useNewWrkAlrAlgorithm", L"1=STM32, 0=Siemens"}
};

static const wchar_t* FindGroup6Desc(const char* name) {
    for (int i = 0; i < (int)(sizeof(kGroup6Rows) / sizeof(kGroup6Rows[0])); ++i) {
        if (strcmp(kGroup6Rows[i].name, name) == 0) return kGroup6Rows[i].desc;
    }
    return L"";
}

/** Заполнить payload группы 6 из dataGridView2 по имени параметра (Parameter2). */
static bool BuildGlobalPayloadFromGrid2(DataGridView^ grid, DefrostLogGlobalPayload_t* outPayload) {
    if (grid == nullptr || grid->IsDisposed || outPayload == nullptr) return false;
    memset(outPayload, 0, sizeof(DefrostLogGlobalPayload_t));
    bool modeRowFound = false;
    System::Globalization::CultureInfo^ inv = System::Globalization::CultureInfo::InvariantCulture;
    for (int r = 0; r < grid->Rows->Count; r++) {
        DataGridViewRow^ row = grid->Rows[r];
        if (row->IsNewRow) continue;
        Object^ nameObj = row->Cells["Parameter2"]->Value;
        Object^ valueObj = row->Cells["Value"]->Value;
        String^ name = nameObj != nullptr ? nameObj->ToString()->Trim() : "";
        String^ valueStr = valueObj != nullptr ? valueObj->ToString()->Trim()->Replace(",", ".") : "";
        if (String::IsNullOrEmpty(name)) continue;
        if (name->Equals("leftRightTrimGain", StringComparison::OrdinalIgnoreCase)) { float f; if (Single::TryParse(valueStr, System::Globalization::NumberStyles::Float, inv, f)) outPayload->leftRightTrimGain = f; continue; }
        if (name->Equals("leftRightTrimMaxEq", StringComparison::OrdinalIgnoreCase)) { float f; if (Single::TryParse(valueStr, System::Globalization::NumberStyles::Float, inv, f)) outPayload->leftRightTrimMaxEq = f; continue; }
        if (name->Equals("piKp", StringComparison::OrdinalIgnoreCase)) { float f; if (Single::TryParse(valueStr, System::Globalization::NumberStyles::Float, inv, f)) outPayload->piKp = f; continue; }
        if (name->Equals("piKi", StringComparison::OrdinalIgnoreCase)) { float f; if (Single::TryParse(valueStr, System::Globalization::NumberStyles::Float, inv, f)) outPayload->piKi = f; continue; }
        if (name->Equals("wDeadband_kgkg", StringComparison::OrdinalIgnoreCase)) { float f; if (Single::TryParse(valueStr, System::Globalization::NumberStyles::Float, inv, f)) outPayload->wDeadband_kgkg = f; continue; }
        /* injGain — устаревшее имя слота; значение >50 трактуется на контроллере как старый gain → 3 % */
        if (name->Equals("injHysteresisRH_percent", StringComparison::OrdinalIgnoreCase) ||
            name->Equals("injGain", StringComparison::OrdinalIgnoreCase)) {
            float f; if (Single::TryParse(valueStr, System::Globalization::NumberStyles::Float, inv, f)) outPayload->injHysteresisRH_percent = f;
            continue;
        }
        if (name->Equals("outDamperTimer_s", StringComparison::OrdinalIgnoreCase)) { unsigned int u; if (UInt32::TryParse(valueStr, u)) outPayload->outDamperTimer_s = (uint16_t)(u & 0xFFFF); continue; }
        if (name->Equals("outFanDelay_s", StringComparison::OrdinalIgnoreCase)) { unsigned int u; if (UInt32::TryParse(valueStr, u)) outPayload->outFanDelay_s = (uint16_t)(u & 0xFFFF); continue; }
        if (name->Equals("outHold_s", StringComparison::OrdinalIgnoreCase)) { unsigned int u; if (UInt32::TryParse(valueStr, u)) outPayload->outHold_s = (uint16_t)(u & 0xFFFF); continue; }
        if (name->Equals("tenMinHold_s", StringComparison::OrdinalIgnoreCase)) { unsigned int u; if (UInt32::TryParse(valueStr, u)) outPayload->tenMinHold_s = (uint16_t)(u & 0xFFFF); continue; }
        if (name->Equals("injMinHold_s", StringComparison::OrdinalIgnoreCase)) { unsigned int u; if (UInt32::TryParse(valueStr, u)) outPayload->injMinHold_s = (uint16_t)(u & 0xFFFF); continue; }
        if (name->Equals("airOnlyPhaseWarmUp_min", StringComparison::OrdinalIgnoreCase)) { unsigned int u; if (UInt32::TryParse(valueStr, u)) outPayload->airOnlyPhaseWarmUp_min = (uint16_t)(u & 0xFFFF); continue; }
        if (name->Equals("airOnlyPhasePlateau_min", StringComparison::OrdinalIgnoreCase)) { unsigned int u; if (UInt32::TryParse(valueStr, u)) outPayload->airOnlyPhasePlateau_min = (uint16_t)(u & 0xFFFF); continue; }
        if (name->Equals("maxRuntime_min", StringComparison::OrdinalIgnoreCase)) { unsigned int u; if (UInt32::TryParse(valueStr, u)) outPayload->maxRuntime_min = (uint16_t)(u & 0xFFFF); continue; }
        if (name->Equals("fishColdTarget_C", StringComparison::OrdinalIgnoreCase)) { float f; if (Single::TryParse(valueStr, System::Globalization::NumberStyles::Float, inv, f)) outPayload->fishColdTarget_C = f; continue; }
        if (name->Equals("debugDisableTargetTStop", StringComparison::OrdinalIgnoreCase)) { unsigned int u; if (UInt32::TryParse(valueStr, u)) outPayload->debugDisableTargetTStop = (uint8_t)(u & 0xFF); continue; }
        if (name->Equals("debugDisableDeviceSwitchCheck", StringComparison::OrdinalIgnoreCase)) { unsigned int u; if (UInt32::TryParse(valueStr, u)) outPayload->debugDisableDeviceSwitchCheck = (uint8_t)(u & 0xFF); continue; }
        if (name->Equals("useNewWrkAlrAlgorithm", StringComparison::OrdinalIgnoreCase)) {
            if (modeRowFound || (valueStr != "0" && valueStr != "1")) return false;
            modeRowFound = true;
            outPayload->useNewWrkAlrAlgorithm = (valueStr == "1") ? 1u : 0u;
            continue;
        }
        if (name->Equals("forbidHumidityReduceWhileRunning", StringComparison::OrdinalIgnoreCase)) {
            unsigned int u; if (UInt32::TryParse(valueStr, u)) outPayload->forbidHumidityReduceWhileRunning = (uint8_t)((u != 0u) ? 1u : 0u);
            continue;
        }
        if (name->Equals("humidityThresholdRH_percent", StringComparison::OrdinalIgnoreCase)) {
            float f; if (Single::TryParse(valueStr, System::Globalization::NumberStyles::Float, inv, f)) outPayload->humidityThresholdRH_percent = f;
            continue;
        }
        if (name->Equals("purgeTimeout_s", StringComparison::OrdinalIgnoreCase)) {
            unsigned int u; if (UInt32::TryParse(valueStr, u)) outPayload->purgeTimeout_s = (uint16_t)(u & 0xFFFF);
            continue;
        }
        for (int i = 0; i <= 5; i++) {
            String^ sensorName = System::String::Format("Sensor{0} use in defrost", i);
            if (name->Equals(sensorName, StringComparison::OrdinalIgnoreCase)) {
                unsigned int u; if (UInt32::TryParse(valueStr, u)) outPayload->sensorUseInDefrost[i] = (uint8_t)(u & 0xFF);
                break;
            }
        }
    }
    return modeRowFound;
}

void ProjectServerW::DataForm::SelectModeRadioButton(bool stm32Mode) {
    if (radioButtonSTM32 == nullptr || radioButtonSiemens == nullptr) return;
    const bool wasSyncing = modeSwitchSyncing;
    modeSwitchSyncing = true;
    if (stm32Mode) radioButtonSTM32->Checked = true;
    else radioButtonSiemens->Checked = true;
    modeSwitchSyncing = wasSyncing;
}

void ProjectServerW::DataForm::SyncModeRowFromSwitch() {
    if (!modeSwitchHasSavedSetting || dataGridView2 == nullptr || dataGridView2->IsDisposed) return;
    bool hasRows = false;
    System::Windows::Forms::DataGridViewRow^ modeRow = nullptr;
    for (int r = 0; r < dataGridView2->Rows->Count; ++r) {
        auto row = dataGridView2->Rows[r];
        if (row->IsNewRow) continue;
        hasRows = true;
        Object^ nameObj = row->Cells["Parameter2"]->Value;
        if (nameObj != nullptr && nameObj->ToString()->Trim()->Equals("useNewWrkAlrAlgorithm", StringComparison::OrdinalIgnoreCase)) {
            modeRow = row;
            break;
        }
    }
    if (!hasRows) return; // одна строка флага не должна превращаться в пакет с нулевыми уставками
    modeSwitchSyncing = true;
    String^ value = radioButtonSTM32->Checked ? "1" : "0";
    if (modeRow != nullptr) modeRow->Cells["Value"]->Value = value;
    else dataGridView2->Rows->Add("useNewWrkAlrAlgorithm", "1=STM32, 0=Siemens", value);
    modeSwitchSyncing = false;
}

void ProjectServerW::DataForm::SyncModeSwitchFromGrid() {
    if (modeSwitchSyncing || dataGridView2 == nullptr || dataGridView2->IsDisposed) return;
    for (int r = 0; r < dataGridView2->Rows->Count; ++r) {
        auto row = dataGridView2->Rows[r];
        if (row->IsNewRow) continue;
        Object^ nameObj = row->Cells["Parameter2"]->Value;
        if (nameObj == nullptr || !nameObj->ToString()->Trim()->Equals("useNewWrkAlrAlgorithm", StringComparison::OrdinalIgnoreCase)) continue;
        Object^ valueObj = row->Cells["Value"]->Value;
        String^ value = (valueObj != nullptr) ? valueObj->ToString()->Trim() : "";
        if (value != "0" && value != "1") return; // запись группы 6 отдельно отклонит неверное значение
        SelectModeRadioButton(value == "1");
        modeSwitchHasSavedSetting = true;
        if (savedGroup6Payload != nullptr && savedGroup6Payload->Length == DEFROST_GROUP6_PAYLOAD_SIZE)
            savedGroup6Payload[offsetof(DefrostLogGlobalPayload_t, useNewWrkAlrAlgorithm)] = (value == "1") ? 1u : 0u;
        if (!settingsLoading) SaveSettings();
        return;
    }
}

System::Void ProjectServerW::DataForm::modeRadioButton_CheckedChanged(System::Object^ sender, System::EventArgs^ e) {
    System::Windows::Forms::RadioButton^ selected = dynamic_cast<System::Windows::Forms::RadioButton^>(sender);
    if (settingsLoading || modeSwitchSyncing || selected == nullptr || !selected->Checked) return;
    modeSwitchHasSavedSetting = true;
    SyncModeRowFromSwitch();
    if (savedGroup6Payload != nullptr && savedGroup6Payload->Length == DEFROST_GROUP6_PAYLOAD_SIZE)
        savedGroup6Payload[offsetof(DefrostLogGlobalPayload_t, useNewWrkAlrAlgorithm)] = radioButtonSTM32->Checked ? 1u : 0u;
    SaveSettings();
    // При установленной связи переключатель применяет режим сразу; при отказе запись повторится после подключения.
    if (ClientSocket != INVALID_SOCKET && startupSequenceCompleted) {
        uint8_t raw[DEFROST_GROUP6_PAYLOAD_SIZE] = {};
        uint8_t len = 0u;
        // Переключатель меняет только флаг в актуальной группе контроллера.
        const bool readOk = GetDefrostGroup(6u, 0u, raw, DEFROST_GROUP6_PAYLOAD_SIZE, &len) &&
            len == DEFROST_GROUP6_PAYLOAD_SIZE;
        if (readOk) {
            raw[offsetof(DefrostLogGlobalPayload_t, useNewWrkAlrAlgorithm)] =
                radioButtonSTM32->Checked ? 1u : 0u;
        }
        if (!readOk || !SetDefrostGroup(6u, raw, DEFROST_GROUP6_PAYLOAD_SIZE)) {
            GlobalLogger::LogMessage("Warning: режим не записан в контроллер; не удалось прочитать группу 6 или контроллер отклонил запись");
            if (Label_Commands != nullptr && !Label_Commands->IsDisposed) {
                Label_Commands->Text = "Режим сохранён на сервере, но не записан в контроллер";
                Label_Commands->ForeColor = System::Drawing::Color::Orange;
            }
        } else {
            savedGroup6Payload = gcnew cli::array<System::Byte>(len);
            for (int i = 0; i < len; ++i) savedGroup6Payload[i] = raw[i];
            SaveSettings();
        }
    }
}

void ProjectServerW::DataForm::FillDataGridView2FromGroup6Payload(const uint8_t* payload, uint8_t payloadLen) {
    if (dataGridView2 == nullptr || dataGridView2->IsDisposed || payload == nullptr) return;
    const size_t expectedSize = sizeof(DefrostLogGlobalPayload_t);
    if ((size_t)payloadLen != expectedSize) {
        GlobalLogger::LogMessage(String::Format(
            "Warning: Group6 payload length mismatch: got {0}, expected exactly {1}. Packet rejected; previous table values kept.",
            (int)payloadLen, (int)expectedSize));
        return;
    }
    modeSwitchSyncing = true;
    dataGridView2->Rows->Clear();
    DefrostLogGlobalPayload_t s;
    memcpy(&s, payload, expectedSize);
    System::Globalization::CultureInfo^ inv = System::Globalization::CultureInfo::InvariantCulture;
    /* Порядок строк: датчики → нагрев → влажность/вытяжка → только воздух → цель/отладка */
    for (int i = 0; i <= 5; i++) {
        dataGridView2->Rows->Add(
            System::String::Format("Sensor{0} use in defrost", i),
            System::String::Format(L"Использовать датчик {0} в алгоритме", i),
            System::Convert::ToString((int)s.sensorUseInDefrost[i]));
    }
    dataGridView2->Rows->Add(gcnew System::String("leftRightTrimGain"), gcnew System::String(FindGroup6Desc("leftRightTrimGain")), s.leftRightTrimGain.ToString(inv));
    dataGridView2->Rows->Add(gcnew System::String("leftRightTrimMaxEq"), gcnew System::String(FindGroup6Desc("leftRightTrimMaxEq")), s.leftRightTrimMaxEq.ToString(inv));
    dataGridView2->Rows->Add(gcnew System::String("tenMinHold_s"), gcnew System::String(FindGroup6Desc("tenMinHold_s")), System::Convert::ToString((int)s.tenMinHold_s));
    dataGridView2->Rows->Add(gcnew System::String("wDeadband_kgkg"), gcnew System::String(FindGroup6Desc("wDeadband_kgkg")), s.wDeadband_kgkg.ToString(inv));
    dataGridView2->Rows->Add(gcnew System::String("forbidHumidityReduceWhileRunning"), gcnew System::String(FindGroup6Desc("forbidHumidityReduceWhileRunning")), System::Convert::ToString((int)s.forbidHumidityReduceWhileRunning));
    dataGridView2->Rows->Add(gcnew System::String("humidityThresholdRH_percent"), gcnew System::String(FindGroup6Desc("humidityThresholdRH_percent")), s.humidityThresholdRH_percent.ToString(inv));
    dataGridView2->Rows->Add(gcnew System::String("purgeTimeout_s"), gcnew System::String(FindGroup6Desc("purgeTimeout_s")), System::Convert::ToString((int)s.purgeTimeout_s));
    dataGridView2->Rows->Add(gcnew System::String("outDamperTimer_s"), gcnew System::String(FindGroup6Desc("outDamperTimer_s")), System::Convert::ToString((int)s.outDamperTimer_s));
    dataGridView2->Rows->Add(gcnew System::String("outFanDelay_s"), gcnew System::String(FindGroup6Desc("outFanDelay_s")), System::Convert::ToString((int)s.outFanDelay_s));
    dataGridView2->Rows->Add(gcnew System::String("outHold_s"), gcnew System::String(FindGroup6Desc("outHold_s")), System::Convert::ToString((int)s.outHold_s));
    dataGridView2->Rows->Add(gcnew System::String("airOnlyPhaseWarmUp_min"), gcnew System::String(FindGroup6Desc("airOnlyPhaseWarmUp_min")), System::Convert::ToString((int)s.airOnlyPhaseWarmUp_min));
    dataGridView2->Rows->Add(gcnew System::String("airOnlyPhasePlateau_min"), gcnew System::String(FindGroup6Desc("airOnlyPhasePlateau_min")), System::Convert::ToString((int)s.airOnlyPhasePlateau_min));
    dataGridView2->Rows->Add(gcnew System::String("maxRuntime_min"), gcnew System::String(FindGroup6Desc("maxRuntime_min")), System::Convert::ToString((int)s.maxRuntime_min));
    dataGridView2->Rows->Add(gcnew System::String("fishColdTarget_C"), gcnew System::String(FindGroup6Desc("fishColdTarget_C")), s.fishColdTarget_C.ToString(inv));
    dataGridView2->Rows->Add(gcnew System::String("debugDisableTargetTStop"), gcnew System::String(FindGroup6Desc("debugDisableTargetTStop")), System::Convert::ToString((int)s.debugDisableTargetTStop));
    dataGridView2->Rows->Add(gcnew System::String("debugDisableDeviceSwitchCheck"), gcnew System::String(FindGroup6Desc("debugDisableDeviceSwitchCheck")), System::Convert::ToString((int)s.debugDisableDeviceSwitchCheck));
    dataGridView2->Rows->Add(gcnew System::String("useNewWrkAlrAlgorithm"), gcnew System::String(FindGroup6Desc("useNewWrkAlrAlgorithm")), System::Convert::ToString((int)s.useNewWrkAlrAlgorithm));
    modeSwitchSyncing = false;
    if (modeSwitchHasSavedSetting) SyncModeRowFromSwitch();
    else SyncModeSwitchFromGrid();
    dataGridView2Dirty = false;
}

void ProjectServerW::DataForm::LoadDataGridView2FromFile() {
    if (dataGridView2 == nullptr || dataGridView2->IsDisposed) return;
    try {
        String^ appPath = System::IO::Path::GetDirectoryName(System::Windows::Forms::Application::ExecutablePath);
        String^ settingsPath = System::IO::Path::Combine(appPath, "ExcelSettings.txt");
        if (!System::IO::File::Exists(settingsPath)) {
            LoadDataGridView2Defaults();
            dataGridView2Dirty = false;
            return;
        }
        cli::array<String^>^ lines = System::IO::File::ReadAllLines(settingsPath);
        bool inSection = false;
        dataGridView2->Rows->Clear();
        for (int i = 0; i < lines->Length; i++) {
            String^ line = lines[i]->Trim();
            if (line->Equals("[DataGridView2]", StringComparison::OrdinalIgnoreCase)) {
                inSection = true;
                continue;
            }
            if (inSection) {
                if (line->StartsWith("[")) break;
                if (String::IsNullOrEmpty(line)) continue;
                cli::array<String^>^ parts = line->Split('\t');
                if (parts->Length >= 3) {
                    dataGridView2->Rows->Add(parts[0]->Trim(), parts[1]->Trim(), parts[2]->Trim());
                }
            }
        }
        // Важно: DataGridView обычно содержит placeholder "new row",
        // поэтому Rows->Count может быть > 0, даже если реальных данных нет.
        bool hasNonNewRows = false;
        for (int r = 0; r < dataGridView2->Rows->Count; r++) {
            if (!dataGridView2->Rows[r]->IsNewRow) { hasNonNewRows = true; break; }
        }
        if (!hasNonNewRows) LoadDataGridView2Defaults();
    }
    catch (Exception^) {
        LoadDataGridView2Defaults();
    }
    dataGridView2Dirty = false;
}

void ProjectServerW::DataForm::SaveDataGridView2ToFile() {
    // Параметры больше не сохраняются в ExcelSettings.txt.
    // Текущее состояние таблицы параметров попадает в лист \"Параметры\" Excel при экспорте данных.
    dataGridView2Dirty = false;
}

void ProjectServerW::DataForm::LoadDataGridView1FromFile() {
    if (dataGridView1 == nullptr || dataGridView1->IsDisposed) return;
    try {
        String^ appPath = System::IO::Path::GetDirectoryName(System::Windows::Forms::Application::ExecutablePath);
        String^ settingsPath = System::IO::Path::Combine(appPath, "ExcelSettings.txt");
        if (!System::IO::File::Exists(settingsPath)) {
            LoadDataGridView1Defaults();
            return;
        }
        cli::array<String^>^ lines = System::IO::File::ReadAllLines(settingsPath);
        bool inSection = false;
        dataGridView1->Rows->Clear();
        for (int i = 0; i < lines->Length; i++) {
            String^ line = lines[i]->Trim();
            if (line->Equals("[DataGridView1]", StringComparison::OrdinalIgnoreCase)) {
                inSection = true;
                continue;
            }
            if (inSection) {
                if (line->StartsWith("[")) break;
                if (String::IsNullOrEmpty(line)) continue;
                cli::array<String^>^ parts = line->Split('\t');
                // Старый формат: имя и 3 фазы; описание подставляется по имени.
                if (parts->Length >= 5) {
                    AddPhaseGridRow(dataGridView1, parts[0]->Trim(), parts[2]->Trim(), parts[3]->Trim(), parts[4]->Trim());
                }
                else if (parts->Length >= 4) {
                    AddPhaseGridRow(dataGridView1, parts[0]->Trim(), parts[1]->Trim(), parts[2]->Trim(), parts[3]->Trim());
                }
            }
        }
        // Важно: DataGridView обычно содержит placeholder "new row",
        // поэтому Rows->Count может быть > 0, даже если реальных данных нет.
        bool hasNonNewRows = false;
        for (int r = 0; r < dataGridView1->Rows->Count; r++) {
            if (!dataGridView1->Rows[r]->IsNewRow) { hasNonNewRows = true; break; }
        }
        if (!hasNonNewRows) LoadDataGridView1Defaults();
        else {
            ConvertLegacyRateRowsToPerMinute(dataGridView1);
            RefreshPhaseGridDescriptions(dataGridView1);
        }
    }
    catch (Exception^) {
        LoadDataGridView1Defaults();
    }
    dataGridView1Dirty = false;
}

void ProjectServerW::DataForm::SaveDataGridView1ToFile() {
    // Параметры больше не сохраняются в ExcelSettings.txt.
    // Текущее состояние таблицы параметров попадает в лист \"Параметры\" Excel при экспорте данных.
    dataGridView1Dirty = false;
}

System::Data::DataTable^ ProjectServerW::DataForm::BuildPhaseParamsDataTableForExcel() {
    System::Data::DataTable^ t = gcnew System::Data::DataTable("PhaseParams");
    t->Columns->Add("Parameter", System::String::typeid);
    t->Columns->Add("Description", System::String::typeid);
    t->Columns->Add("WarmUP", System::String::typeid);
    t->Columns->Add("Plateau", System::String::typeid);
    t->Columns->Add("Finish", System::String::typeid);
    if (dataGridView1 != nullptr && !dataGridView1->IsDisposed) {
        for (int r = 0; r < dataGridView1->Rows->Count; r++) {
            System::Windows::Forms::DataGridViewRow^ row = dataGridView1->Rows[r];
            if (row->IsNewRow) continue;
            System::Data::DataRow^ dr = t->NewRow();
            dr[0] = row->Cells["Parameter"]->Value;
            dr[1] = row->Cells["Description1"]->Value;
            dr[2] = row->Cells["WarmUP"]->Value;
            dr[3] = row->Cells["Plateau"]->Value;
            dr[4] = row->Cells["Finish"]->Value;
            t->Rows->Add(dr);
        }
    }
    return t;
}

System::Data::DataTable^ ProjectServerW::DataForm::BuildGlobalParamsDataTableForExcel() {
    System::Data::DataTable^ t = gcnew System::Data::DataTable("GlobalParams");
    t->Columns->Add("Parameter", System::String::typeid);
    t->Columns->Add("Description", System::String::typeid);
    t->Columns->Add("Value", System::String::typeid);
    if (dataGridView2 != nullptr && !dataGridView2->IsDisposed) {
        for (int r = 0; r < dataGridView2->Rows->Count; r++) {
            System::Windows::Forms::DataGridViewRow^ row = dataGridView2->Rows[r];
            if (row->IsNewRow) continue;
            System::Data::DataRow^ dr = t->NewRow();
            dr[0] = row->Cells["Parameter2"]->Value;
            dr[1] = row->Cells["Description"]->Value;
            dr[2] = row->Cells["Value"]->Value;
            t->Rows->Add(dr);
        }
    }
    return t;
}

System::Data::DataTable^ ProjectServerW::DataForm::BuildEquipmentAlarmDataTableForExcel() {
    System::Data::DataTable^ t = gcnew System::Data::DataTable("EquipmentAlarms");
    t->Columns->Add("Оборудование", System::String::typeid);
    t->Columns->Add("Описание аварии", System::String::typeid);

    if (dataGridEquipmentAlarm == nullptr || dataGridEquipmentAlarm->IsDisposed) {
        return t;
    }

    for (int r = 0; r < dataGridEquipmentAlarm->Rows->Count; r++) {
        System::Windows::Forms::DataGridViewRow^ row = dataGridEquipmentAlarm->Rows[r];
        if (row->IsNewRow) continue;

        String^ equipment = (row->Cells->Count > 0 && row->Cells[0]->Value != nullptr)
            ? System::Convert::ToString(row->Cells[0]->Value)
            : "";
        String^ description = (row->Cells->Count > 1 && row->Cells[1]->Value != nullptr)
            ? System::Convert::ToString(row->Cells[1]->Value)
            : "";

        if (String::IsNullOrWhiteSpace(equipment)) continue;
        if (equipment->Equals("Нет активных аварий")) continue;

        System::Data::DataRow^ dr = t->NewRow();
        dr[0] = equipment;
        dr[1] = description;
        t->Rows->Add(dr);
    }

    return t;
}

void ProjectServerW::DataForm::RefreshAlarmFlagsFromController() {
    try {
        if (ClientSocket == INVALID_SOCKET) {
            return;
        }
        AlarmFlagsPayload flags{};
        if (GetAlarmFlags(&flags)) {
            PopulateEquipmentAlarmGrid(flags.deviceAlarmFlags, flags.sensorAlarmFlags);
        }
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Warning: RefreshAlarmFlagsFromController failed: " + ex->Message);
    }
}

// При переходе с вкладки параметров (tabPage3) не спрашиваем про сохранение.
// Раньше при входе на tabPage3 таблицы перечитывались из файла, из-за чего значения,
// загруженные с контроллера по кнопке «Чтение параметров», терялись при переключении вкладок.
// Теперь таблицы живут в памяти формы и не очищаются при переходах между вкладками.
System::Void ProjectServerW::DataForm::tabControl1_SelectedIndexChanged(System::Object^ sender, System::EventArgs^ e) {
    TabControl^ tc = safe_cast<TabControl^>(sender);

    // Авточтение параметров по вкладке отключено:
    // чтение выполняется в общем порядке один раз после установки периода опроса при соединении.

    if (tabControl1PrevTab == tabPage3 && tc->SelectedTab != tabPage3) {
        // После выхода с вкладки считаем текущее состояние базовым (без незаписанных изменений).
        dataGridView1Dirty = false;
        dataGridView2Dirty = false;
    }
    if (tc->SelectedTab == tabPage4) {
        RefreshAlarmFlagsFromController();
    }
    tabControl1PrevTab = tc->SelectedTab;
}

System::Void ProjectServerW::DataForm::dataGridView1_CellValueChanged(System::Object^ sender, System::Windows::Forms::DataGridViewCellEventArgs^ e) {
    if (e->RowIndex >= 0 && !dataGridView1->Rows[e->RowIndex]->IsNewRow)
        dataGridView1Dirty = true;
}

System::Void ProjectServerW::DataForm::dataGridView1_RowChanged(System::Object^ sender, System::Windows::Forms::DataGridViewRowEventArgs^ e) {
    dataGridView1Dirty = true;
}

System::Void ProjectServerW::DataForm::dataGridView2_CellValueChanged(System::Object^ sender, System::Windows::Forms::DataGridViewCellEventArgs^ e) {
    if (e->RowIndex >= 0 && dataGridView2 != nullptr && !dataGridView2->IsDisposed && e->RowIndex < dataGridView2->Rows->Count && !dataGridView2->Rows[e->RowIndex]->IsNewRow) {
        dataGridView2Dirty = true;
        if (!modeSwitchSyncing) SyncModeSwitchFromGrid();
    }
}

System::Void ProjectServerW::DataForm::dataGridView2_RowChanged(System::Object^ sender, System::Windows::Forms::DataGridViewRowEventArgs^ e) {
    dataGridView2Dirty = true;
}

System::Void ProjectServerW::DataForm::buttonCheckAlarm_Click(System::Object^ sender, System::EventArgs^ e) {
    RefreshAlarmFlagsFromController();
}

// Преобразование имени параметра (колонка Parameter2) в идентификаторы: groupId, paramId, тип значения (1=U8, 2=U16, 3=F32).
static bool GetDefrostParamId(System::String^ paramName, uint8_t% outGroupId, uint8_t% outParamId, uint8_t% outValueType) {
    if (paramName == nullptr) return false;
    String^ p = paramName->Trim();
    if (String::IsNullOrEmpty(p)) return false;
    // Группы: 1=SENSORS, 2=TEMPERATURE, 3=HUMIDITY, 4=PWM (как в DefrostControl.h)
    if (p->StartsWith("Sensor", StringComparison::OrdinalIgnoreCase) && p->Contains("use in defrost")) {
        int i = -1; if (p->Length >= 7) Int32::TryParse(p->Substring(6, 1), i);
        if (i >= 0 && i <= 5) { outGroupId = 1; outParamId = (uint8_t)i; outValueType = DefrostParamType::U8; return true; }
    }
    if (p->Equals("leftRightTrimGain", StringComparison::OrdinalIgnoreCase)) { outGroupId = 2; outParamId = 15; outValueType = DefrostParamType::F32; return true; }
    if (p->Equals("leftRightTrimMaxEq", StringComparison::OrdinalIgnoreCase)) { outGroupId = 2; outParamId = 16; outValueType = DefrostParamType::F32; return true; }
    if (p->Equals("piKp", StringComparison::OrdinalIgnoreCase)) { outGroupId = 2; outParamId = 17; outValueType = DefrostParamType::F32; return true; }
    if (p->Equals("piKi", StringComparison::OrdinalIgnoreCase)) { outGroupId = 2; outParamId = 18; outValueType = DefrostParamType::F32; return true; }
    if (p->Equals("wDeadband_kgkg", StringComparison::OrdinalIgnoreCase)) { outGroupId = 3; outParamId = 3; outValueType = DefrostParamType::F32; return true; }
    if (p->Equals("injHysteresisRH_percent", StringComparison::OrdinalIgnoreCase) ||
        p->Equals("injGain", StringComparison::OrdinalIgnoreCase)) {
        outGroupId = 3; outParamId = 6; outValueType = DefrostParamType::F32; return true;
    }
    if (p->Equals("outDamperTimer_s", StringComparison::OrdinalIgnoreCase)) { outGroupId = 3; outParamId = 4; outValueType = DefrostParamType::U16; return true; }
    if (p->Equals("outFanDelay_s", StringComparison::OrdinalIgnoreCase)) { outGroupId = 3; outParamId = 5; outValueType = DefrostParamType::U16; return true; }
    if (p->Equals("tenMinHold_s", StringComparison::OrdinalIgnoreCase)) { outGroupId = 4; outParamId = 0; outValueType = DefrostParamType::U16; return true; }
    if (p->Equals("injMinHold_s", StringComparison::OrdinalIgnoreCase)) { outGroupId = 4; outParamId = 1; outValueType = DefrostParamType::U16; return true; }
    if (p->Equals("outHold_s", StringComparison::OrdinalIgnoreCase)) { outGroupId = 4; outParamId = 2; outValueType = DefrostParamType::U16; return true; }
    if (p->Equals("airOnlyPhaseWarmUp_min", StringComparison::OrdinalIgnoreCase)) { outGroupId = 4; outParamId = 3; outValueType = DefrostParamType::U16; return true; }
    if (p->Equals("airOnlyPhasePlateau_min", StringComparison::OrdinalIgnoreCase)) { outGroupId = 4; outParamId = 4; outValueType = DefrostParamType::U16; return true; }
    if (p->Equals("maxRuntime_min", StringComparison::OrdinalIgnoreCase)) { outGroupId = 4; outParamId = 5; outValueType = DefrostParamType::U16; return true; }
    return false;
}

// dataGridView1: Parameter + phase (0=WarmUP, 1=Plateau, 2=Finish) -> groupId, paramId. DefrostControl TEMPERATURE 0-14, HUMIDITY 0-2.
static bool GetDefrostParamIdGrid1(System::String^ paramName, int phaseIndex, uint8_t% outGroupId, uint8_t% outParamId) {
    if (paramName == nullptr || phaseIndex < 0 || phaseIndex > 2) return false;
    String^ p = paramName->Trim();
    if (String::IsNullOrEmpty(p)) return false;
    uint8_t ph = (uint8_t)phaseIndex;
    if (p->Equals("fishHotMax_C", StringComparison::OrdinalIgnoreCase)) { outGroupId = 2; outParamId = ph; return true; }
    if (p->Equals("supplySet_C", StringComparison::OrdinalIgnoreCase)) { outGroupId = 2; outParamId = (uint8_t)(3 + ph); return true; }
    if (p->Equals("supplyMax_C", StringComparison::OrdinalIgnoreCase)) { outGroupId = 2; outParamId = (uint8_t)(6 + ph); return true; }
    if (p->Equals("fishDeltaMax_C", StringComparison::OrdinalIgnoreCase)) { outGroupId = 2; outParamId = (uint8_t)(9 + ph); return true; }
    if (p->Equals("fishHotRateMax_Cps", StringComparison::OrdinalIgnoreCase)) { outGroupId = 2; outParamId = (uint8_t)(12 + ph); return true; }
    if (p->Equals("returnTargetRH_percent", StringComparison::OrdinalIgnoreCase)) { outGroupId = 3; outParamId = ph; return true; }
    return false;
}

System::Void ProjectServerW::DataForm::buttonLoadFromFile_Click(System::Object^ sender, System::EventArgs^ e) {
    OpenFileDialog^ openDialog = gcnew OpenFileDialog();
    openDialog->Title = "Выберите файл данных (WorkData_...xlsx)";
    openDialog->Filter = "Файлы Excel (*.xlsx)|*.xlsx|Все файлы (*.*)|*.*";
    openDialog->DefaultExt = "xlsx";
    openDialog->RestoreDirectory = true;
    if (textBoxExcelDirectory != nullptr && !textBoxExcelDirectory->IsDisposed && textBoxExcelDirectory->Text->Length > 0) {
        openDialog->InitialDirectory = textBoxExcelDirectory->Text;
    }
    if (openDialog->ShowDialog() != System::Windows::Forms::DialogResult::OK)
        return;
    LoadParamsFromExcelFile(openDialog->FileName);
}

void ProjectServerW::DataForm::LoadParamsFromExcelFile(System::String^ filePath) {
    if (System::String::IsNullOrEmpty(filePath) || !System::IO::File::Exists(filePath)) {
        MessageBox::Show("Файл не выбран или не существует.", "Загрузка параметров");
        return;
    }
    if ((dataGridView1 == nullptr || dataGridView1->IsDisposed) && (dataGridView2 == nullptr || dataGridView2->IsDisposed)) {
        MessageBox::Show("Таблицы параметров недоступны.", "Загрузка параметров");
        return;
    }
    bool mutexAcquired = false;
    try {
        System::Threading::Mutex^ excelMutex = FormExcel::GetExcelGlobalMutex();
        mutexAcquired = excelMutex->WaitOne(15000);
        if (!mutexAcquired) {
            MessageBox::Show("Не удалось получить доступ к Excel (таймаут). Закройте другие операции с Excel и повторите.", "Загрузка параметров");
            return;
        }
        Microsoft::Office::Interop::Excel::Application^ app = gcnew Microsoft::Office::Interop::Excel::ApplicationClass();
        app->Visible = false;
        app->DisplayAlerts = false;
        System::Object^ missing = System::Type::Missing;
        Microsoft::Office::Interop::Excel::Workbook^ wb = nullptr;
        try {
            // Workbooks.Open имеет 15 параметров; в C++/CLI нужно передать все (остальные — Type::Missing)
            wb = app->Workbooks->Open(
                filePath,
                missing, missing, missing, missing, missing, missing, missing,
                missing, missing, missing, missing, missing, missing, missing);
            Microsoft::Office::Interop::Excel::Sheets^ sheets = wb->Worksheets;
            bool foundPhase = false, foundGlobal = false;
            for (int s = 1; s <= sheets->Count; s++) {
                Microsoft::Office::Interop::Excel::Worksheet^ sh = safe_cast<Microsoft::Office::Interop::Excel::Worksheet^>(sheets->Item[s]);
                System::String^ name = safe_cast<System::String^>(sh->Name);
                if (name != nullptr && name->Equals("Параметры по фазам", System::StringComparison::OrdinalIgnoreCase) &&
                    dataGridView1 != nullptr && !dataGridView1->IsDisposed) {
                    foundPhase = true;
                    dataGridView1->Rows->Clear();
                    Microsoft::Office::Interop::Excel::Range^ used = sh->UsedRange;
                    int lastRow = used->Rows->Count;
                    // Старые файлы: Parameter, WarmUP, Plateau, Finish; новые — со столбцом Description вторым.
                    bool hasDescCol = false;
                    try {
                        System::Object^ h2 = safe_cast<Microsoft::Office::Interop::Excel::Range^>(sh->Cells[1, 2])->Value2;
                        hasDescCol = (h2 != nullptr) && h2->ToString()->Trim()->Equals("Description", System::StringComparison::OrdinalIgnoreCase);
                    }
                    catch (...) { hasDescCol = false; }
                    const int colCount = hasDescCol ? 5 : 4;
                    for (int r = 2; r <= lastRow; r++) {
                        cli::array<String^>^ cells = gcnew cli::array<String^>(colCount);
                        for (int c = 1; c <= colCount; c++) {
                            try {
                                Microsoft::Office::Interop::Excel::Range^ cell = safe_cast<Microsoft::Office::Interop::Excel::Range^>(sh->Cells[r, c]);
                                System::Object^ val = cell->Value2;
                                cells[c - 1] = (val != nullptr) ? val->ToString() : "";
                            }
                            catch (...) { cells[c - 1] = ""; }
                        }
                        const int v0 = hasDescCol ? 2 : 1;
                        AddPhaseGridRow(dataGridView1, cells[0], cells[v0], cells[v0 + 1], cells[v0 + 2]);
                    }
                    ConvertLegacyRateRowsToPerMinute(dataGridView1);
                    RefreshPhaseGridDescriptions(dataGridView1);
                    dataGridView1Dirty = false;
                }
                else if (name != nullptr && name->Equals("Параметры общие", System::StringComparison::OrdinalIgnoreCase) &&
                    dataGridView2 != nullptr && !dataGridView2->IsDisposed) {
                    foundGlobal = true;
                    dataGridView2->Rows->Clear();
                    Microsoft::Office::Interop::Excel::Range^ used = sh->UsedRange;
                    int lastRow = used->Rows->Count;
                    for (int r = 2; r <= lastRow; r++) {
                        cli::array<Object^>^ rowData = gcnew cli::array<Object^>(3);
                        for (int c = 1; c <= 3; c++) {
                            try {
                                Microsoft::Office::Interop::Excel::Range^ cell = safe_cast<Microsoft::Office::Interop::Excel::Range^>(sh->Cells[r, c]);
                                System::Object^ val = cell->Value2;
                                rowData[c - 1] = (val != nullptr) ? val->ToString() : "";
                            }
                            catch (...) { rowData[c - 1] = ""; }
                        }
                        dataGridView2->Rows->Add(rowData);
                    }
                    dataGridView2Dirty = false;
                }
                System::Runtime::InteropServices::Marshal::ReleaseComObject(sh);
            }
            if (!foundPhase && !foundGlobal) {
                MessageBox::Show("В выбранном файле не найдены листы «Параметры по фазам» и «Параметры общие».", "Загрузка параметров");
            }
            wb->Close(false, missing, missing);
            System::Runtime::InteropServices::Marshal::ReleaseComObject(wb);
        }
        catch (System::Exception^ ex) {
            MessageBox::Show("Ошибка при чтении файла: " + ex->Message, "Загрузка параметров");
            if (wb != nullptr) {
                try { wb->Close(false, missing, missing); } catch (...) {}
                try { System::Runtime::InteropServices::Marshal::ReleaseComObject(wb); } catch (...) {}
            }
        }
        app->Quit();
        System::Runtime::InteropServices::Marshal::ReleaseComObject(app);
    }
    catch (System::Exception^ ex) {
        MessageBox::Show("Ошибка: " + ex->Message, "Загрузка параметров");
        GlobalLogger::LogMessage("Error: LoadParamsFromExcelFile: " + ex->ToString());
    }
    finally {
        if (mutexAcquired && FormExcel::GetExcelGlobalMutex() != nullptr) {
            try { FormExcel::GetExcelGlobalMutex()->ReleaseMutex(); } catch (...) {}
        }
    }
    if (Label_Commands != nullptr && !Label_Commands->IsDisposed) {
        Label_Commands->Text = "Параметры загружены из файла";
        Label_Commands->ForeColor = System::Drawing::Color::DarkGreen;
    }
    SyncModeRowFromSwitch();
}

System::Void ProjectServerW::DataForm::buttonSaveToFile_Click(System::Object^ sender, System::EventArgs^ e) {
    SaveDataGridView1ToFile();
    SaveDataGridView2ToFile();
}

System::Void ProjectServerW::DataForm::AutoReadParametersFromController() {
    // Вспомогательный колбэк без параметров для MethodInvoker:
    // вызывает стандартный обработчик чтения параметров.
    buttonReadParameters_Click(nullptr, nullptr);
}

System::Void ProjectServerW::DataForm::buttonReadParameters_Click(System::Object^ sender, System::EventArgs^ e) {
    try {
        if ((dataGridView1 == nullptr || dataGridView1->IsDisposed) && (dataGridView2 == nullptr || dataGridView2->IsDisposed)) {
            MessageBox::Show("Таблицы параметров недоступны. Закройте и снова откройте вкладку \"Параметры\" или перезапустите приложение.", "Считать параметры");
            return;
        }
        if (ClientSocket == INVALID_SOCKET) {
            MessageBox::Show("Нет соединения с устройством. Подключитесь к устройству.");
            if (Label_Commands != nullptr && !Label_Commands->IsDisposed) {
                Label_Commands->Text = "Соединение с устройством: нет соединения";
                Label_Commands->ForeColor = System::Drawing::Color::Orange;
            }
            return;
        }
        uint8_t buffer[256];
        const uint8_t kPayloadCapacity = 255; // максимум для uint8_t, буфер 256 байт
        uint8_t len = 0;
        bool ok1 = false, ok2 = false;
        bool loaded1 = false, loaded2 = false;
        // Запросить лог по группе 5 (параметры по фазам) и загрузить в dataGridView1
        if (dataGridView1 != nullptr && !dataGridView1->IsDisposed) {
            ok1 = GetDefrostGroup(5, 0, buffer, kPayloadCapacity, &len);
            if (ok1 && len == (uint8_t)sizeof(DefrostLogPhasePayload_t)) {
                FillDataGridView1FromGroup5Payload(buffer, len);
                savedGroup5Payload = gcnew cli::array<System::Byte>(len);
                for (int i = 0; i < len; ++i) savedGroup5Payload[i] = buffer[i];
                loaded1 = true;
            } else if (ok1) {
                GlobalLogger::LogMessage(String::Format(
                    "Warning: Group5 read succeeded but payload length mismatched: {0} bytes (expected exactly {1})",
                    (int)len, (int)sizeof(DefrostLogPhasePayload_t)));
            }
        }
        // Запросить лог по группе 6 (общие параметры) и загрузить в dataGridView2
        if (dataGridView2 != nullptr && !dataGridView2->IsDisposed) {
            ok2 = GetDefrostGroup(6, 0, buffer, kPayloadCapacity, &len);
            if (ok2 && len == (uint8_t)sizeof(DefrostLogGlobalPayload_t)) {
                FillDataGridView2FromGroup6Payload(buffer, len);
                savedGroup6Payload = gcnew cli::array<System::Byte>(len);
                for (int i = 0; i < len; ++i) savedGroup6Payload[i] = buffer[i];
                if (modeSwitchHasSavedSetting)
                    savedGroup6Payload[offsetof(DefrostLogGlobalPayload_t, useNewWrkAlrAlgorithm)] = radioButtonSTM32->Checked ? 1u : 0u;
                loaded2 = true;
            } else if (ok2) {
                GlobalLogger::LogMessage(String::Format(
                    "Warning: Group6 read succeeded but payload length mismatched: {0} bytes (expected exactly {1})",
                    (int)len, (int)sizeof(DefrostLogGlobalPayload_t)));
            }
        }
        if (Label_Commands != nullptr && !Label_Commands->IsDisposed) {
            if (loaded1 && loaded2) {
                Label_Commands->Text = "Параметры загружены с устройства (группа 5 → таблица 1, группа 6 → таблица 2)";
                Label_Commands->ForeColor = System::Drawing::Color::DarkGreen;
            }
            else if (loaded1 || loaded2) {
                Label_Commands->Text = "Часть параметров загружена с устройства (группа 5/6). Проверьте обе таблицы.";
                Label_Commands->ForeColor = System::Drawing::Color::Orange;
            }
            else {
                Label_Commands->Text = "Не удалось получить параметры с устройства";
                Label_Commands->ForeColor = System::Drawing::Color::Red;
            }
        }
        // Mark that we have successfully loaded both tables from controller.
        // If only one group loaded, keep paramsLoadedFromDevice=false to allow another auto-read
        // on the next entry to the "Параметры" tab (if the remaining table is still empty).
        paramsLoadedFromDevice = (loaded1 && loaded2);
        if (loaded1 || loaded2) SaveSettings();
        GlobalLogger::LogMessage(String::Format(
            "Information: Read params from defroster: group5 transport={0}, group6 transport={1}, group5 loaded={2}, group6 loaded={3}",
            ok1 ? "OK" : "fail",
            ok2 ? "OK" : "fail",
            loaded1 ? "yes" : "no",
            loaded2 ? "yes" : "no"));
    }
    catch (Exception^ ex) {
        String^ msg = "Ошибка при считывании параметров: " + (ex->Message != nullptr ? ex->Message : "");
        MessageBox::Show(msg, "Считать параметры", MessageBoxButtons::OK, MessageBoxIcon::Warning);
        GlobalLogger::LogMessage("Error: buttonReadParameters_Click: " + msg);
        if (Label_Commands != nullptr && !Label_Commands->IsDisposed) {
            Label_Commands->Text = "Ошибка при считывании параметров";
            Label_Commands->ForeColor = System::Drawing::Color::Red;
        }
    }
}

System::Void ProjectServerW::DataForm::buttonLoadDefrostDefaults_Click(System::Object^ sender, System::EventArgs^ e) {
    try {
        if (ClientSocket == INVALID_SOCKET) {
            MessageBox::Show("Нет соединения с устройством. Подключитесь к устройству.");
            return;
        }
        const System::Windows::Forms::DialogResult answer = MessageBox::Show(
            "Загрузить на контроллер заводские параметры дефростации?\n"
            "Текущие значения в EEPROM будут перезаписаны. Будет выбран режим STM32.",
            "Параметры по умолчанию",
            MessageBoxButtons::YesNo,
            MessageBoxIcon::Question);
        if (answer != System::Windows::Forms::DialogResult::Yes) {
            return;
        }
        if (!LoadDefrostDefaultsOnController()) {
            MessageBox::Show(
                "Не удалось загрузить параметры по умолчанию на контроллер.\n"
                "Проверьте связь и версию прошивки (нужна >= 2.7.0).\n"
                "Подробности — в логе сервера.",
                "Параметры по умолчанию",
                MessageBoxButtons::OK,
                MessageBoxIcon::Warning);
            if (Label_Commands != nullptr && !Label_Commands->IsDisposed) {
                Label_Commands->Text = "Ошибка загрузки параметров по умолчанию";
                Label_Commands->ForeColor = System::Drawing::Color::Red;
            }
            return;
        }
        if (Label_Commands != nullptr && !Label_Commands->IsDisposed) {
            Label_Commands->Text = "Заводские параметры дефростации загружены на контроллер";
            Label_Commands->ForeColor = System::Drawing::Color::DarkGreen;
        }
        GlobalLogger::LogMessage("Information: LOAD_DEFROST_DEFAULTS выполнена успешно");
        SelectModeRadioButton(true); // заводской параметр контроллера
        modeSwitchHasSavedSetting = true;
        buttonReadParameters_Click(nullptr, nullptr);
    }
    catch (Exception^ ex) {
        String^ msg = "Ошибка при загрузке параметров по умолчанию: " + (ex->Message != nullptr ? ex->Message : "");
        MessageBox::Show(msg, "Параметры по умолчанию", MessageBoxButtons::OK, MessageBoxIcon::Warning);
        GlobalLogger::LogMessage("Error: buttonLoadDefrostDefaults_Click: " + msg);
    }
}

System::Void ProjectServerW::DataForm::buttonWriteParameters_Click(System::Object^ sender, System::EventArgs^ e) {
    if ((dataGridView1 == nullptr || dataGridView1->IsDisposed) && (dataGridView2 == nullptr || dataGridView2->IsDisposed)) return;
    if (ClientSocket == INVALID_SOCKET) {
        MessageBox::Show("Нет соединения с устройством. Подключитесь к устройству.");
        if (Label_Commands != nullptr && !Label_Commands->IsDisposed) {
            Label_Commands->Text = "Запись в устройство: нет соединения";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
        }
        return;
    }
    // Проверка: если обе таблицы параметров пусты (нет ни одной строки с данными), не отправлять команды.
    int dataRows1 = 0, dataRows2 = 0;
    if (dataGridView1 != nullptr && !dataGridView1->IsDisposed) {
        for (int r = 0; r < dataGridView1->Rows->Count; r++)
            if (!dataGridView1->Rows[r]->IsNewRow) dataRows1++;
    }
    if (dataGridView2 != nullptr && !dataGridView2->IsDisposed) {
        for (int r = 0; r < dataGridView2->Rows->Count; r++)
            if (!dataGridView2->Rows[r]->IsNewRow) dataRows2++;
    }
    if (dataRows1 == 0 && dataRows2 == 0) {
        MessageBox::Show("Таблицы параметров пусты. Заполните таблицы или загрузите параметры из файла.", "Запись параметров");
        if (Label_Commands != nullptr && !Label_Commands->IsDisposed) {
            Label_Commands->Text = "Запись в устройство: нечего записывать (таблицы пусты)";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
        }
        return;
    }
    bool ok5 = false, ok6 = false;
    if (dataRows1 > 0 && dataGridView1 != nullptr && !dataGridView1->IsDisposed) {
        DefrostLogPhasePayload_t payload5;
        if (BuildPhasePayloadFromGrid1(dataGridView1, &payload5)) {
            ok5 = SetDefrostGroup(5, (const uint8_t*)&payload5, (uint8_t)sizeof(DefrostLogPhasePayload_t));
            if (ok5) {
                savedGroup5Payload = gcnew cli::array<System::Byte>(DEFROST_GROUP5_PAYLOAD_SIZE);
                System::Runtime::InteropServices::Marshal::Copy(IntPtr(&payload5), savedGroup5Payload, 0, (int)DEFROST_GROUP5_PAYLOAD_SIZE);
            }
        }
    }
    if (dataRows2 > 0 && dataGridView2 != nullptr && !dataGridView2->IsDisposed) {
        DefrostLogGlobalPayload_t payload6;
        if (BuildGlobalPayloadFromGrid2(dataGridView2, &payload6)) {
            ok6 = SetDefrostGroup(6, (const uint8_t*)&payload6, (uint8_t)sizeof(DefrostLogGlobalPayload_t));
            if (ok6) {
                savedGroup6Payload = gcnew cli::array<System::Byte>(DEFROST_GROUP6_PAYLOAD_SIZE);
                System::Runtime::InteropServices::Marshal::Copy(IntPtr(&payload6), savedGroup6Payload, 0, (int)DEFROST_GROUP6_PAYLOAD_SIZE);
            }
        } else {
            MessageBox::Show("Для записи группы 6 требуется строка useNewWrkAlrAlgorithm со значением 0 или 1.", "Параметры");
        }
    }
    if (ok5 || ok6) SaveSettings();
    if (Label_Commands != nullptr && !Label_Commands->IsDisposed) {
        if (ok5 && ok6) {
            Label_Commands->Text = "Запись в устройство: группы 5 и 6 записаны";
            Label_Commands->ForeColor = System::Drawing::Color::DarkGreen;
        } else if (ok5 || ok6) {
            Label_Commands->Text = String::Format("Запись в устройство: группа 5 = {0}, группа 6 = {1}", ok5 ? "OK" : "ошибка", ok6 ? "OK" : "ошибка");
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
        } else {
            Label_Commands->Text = "Запись в устройство: ошибка отправки групп параметров";
            Label_Commands->ForeColor = System::Drawing::Color::Red;
        }
    }
    GlobalLogger::LogMessage(String::Format("Information: Wrote defrost params by group: group5={0}, group6={1}", ok5 ? "OK" : "fail", ok6 ? "OK" : "fail"));
}

//*******************************************************************************************
// Инициализация имён битовых полей для таблицы данных
void ProjectServerW::DataForm::InitializeBitFieldNames(gcroot<cli::array<cli::array<String^>^>^>& namesRef) {
    namesRef = gcnew cli::array<cli::array<String^>^>(10);

    // Первая группа битов (входы DI, порядок как в DI_DFR_REGISTERS_t контроллера)
    namesRef[0] = gcnew cli::array<String^>(16) {
        "Vent1_Left", "Vent2_Left", "Vent1_Right", "Vent2_Right", // IN0..IN3
        "Ten1_Left", "Ten2_Left", "Ten1_Right", "Ten2_Right",     // IN4..IN7
        "Vent_Out",  // IN8: вытяжной вентилятор работает
        "Air_Open",  // IN9: заслонка открыта
        "Air_Close", // IN10: заслонка закрыта
        "Gate_Alarm",// IN11: авария ворот
        "Gate_Close",// IN12: ворота закрыты (концевик)
        "Gate_Open", // IN13: ворота открыты (концевик)
        "But_Start", // IN14: кнопка ПУСК
        "But_Stop",  // IN15: кнопка СТОП
        
    };

    // Вторая группа битов (управление устройствами)
    namesRef[1] = gcnew cli::array<String^>(17) {
        "_V0", "_V1", "_V2", "_V3", // Вентиляторы статус 1..4 включить
        "_H0", "_H1", "_H2", "_H3", // Тэны (нагрев) 1..4 включить
        "_Out",     // Вентилятор вытяжки включить
        "_Inj",     // Инжектор включить
        "_Flp",     // Заслонку открыть 
        "_Opn",     // Подъём ворот
        "_Dbl",     // Разблокировать ручное управление воротами
        "_Cls",     // Опускание ворот
        "_Wrk",     // Устройство в режиме работы автоматического цикла (зелёная лампа ПУСК)
        "_Shd",     // Процесс post-shutdown (завершение после STOP)
        "_Alr"      // Красная лампа АВАРИЯ
    };

    // Остальные группы при необходимости расширяются
}

////******************** Обработка закрытия формы ***************************************
System::Void ProjectServerW::DataForm::DataForm_FormClosing(System::Object^ sender, System::Windows::Forms::FormClosingEventArgs^ e) {
    try {
        isFormClosingNow = true;
        CancelControllerRequests();
        DrainProcessLogResponse();
        timerEndData->Stop();
        if (endDataCaptureActive || endDataCapturePending) FinishEndDataCapture(DateTime::Now);
        CancelSensorDiagPoll();
        // На случай, если последнее изменение чек-бокса/времени не успели записать в файл.
        SaveSettings();
        // Проверяем, есть ли данные в таблице и не были ли они уже экспортированы
        if (dataTable != nullptr && dataTable->Rows->Count > 0) {
            
            // Условие: если данные уже выгружены в Excel
            if (dataExportedToExcel) {
                // Данные за цикл экспортированы — нет предупреждения
                GlobalLogger::LogMessage("Information: Данные за цикл экспортированы в Excel, закрытие формы без предупреждения");
            }
            else {
                // Данные за цикл не экспортированы. Запускаем экспорт из-за закрытия формы, выгружаем в файл перед закрытием.
                // Имя файла типа "EmergencyData" экспорт при закрытии.
                if (excelFileName == nullptr) {
                    DateTime now = DateTime::Now;
                    if (dataCollectionStartTime == DateTime::MinValue) {
                        dataCollectionStartTime = now;
                    }
                    if (dataCollectionEndTime == DateTime::MinValue) {
                        dataCollectionEndTime = now;
                    }
                    excelFileName = "WorkData_Port" + clientPort.ToString();
                }

                // Аварийный экспорт при закрытии
                GlobalLogger::LogMessage("Information: \u042D\u043A\u0441\u043F\u043E\u0440\u0442\u0438\u0440\u0443\u0435\u043C \u0434\u0430\u043D\u043D\u044B\u0435 \u0432 Excel \u043F\u0440\u0438 \u0437\u0430\u043A\u0440\u044B\u0442\u0438\u0438 \u0444\u043E\u0440\u043C\u044B... " + excelFileName);

                // В Siemens сохраняем только текущую сессию, включая последнюю принятую строку.
                if (siemensRecordingActive && dataCollectionEndTime == DateTime::MinValue)
                    dataCollectionEndTime = DateTime::Now;
                if (siemensRecordingActive)
                    StartExcelExportThread(true, siemensSessionStartRowIndex, true, true);
                else
                    StartExcelExportThread(true);
                
                // При закрытии формы — аварийный экспорт
                // для сохранения данных перед закрытием
                GlobalLogger::LogMessage("Information: Форма закрывается, данные в Excel экспортируются перед закрытием формы");
            }
        }
        
        // Разрешаем закрытие формы
        e->Cancel = false;
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Ошибка при записи параметров в устройство: " + ex->Message);
        // При ошибке всё равно разрешаем закрытие формы
        e->Cancel = false;
    }
}

// Обработчик события закрытия формы
System::Void DataForm::DataForm_FormClosed(Object^ sender, FormClosedEventArgs^ e)
{
    // Удаляем форму из карты (если ещё не удалена)
    // Форма могла быть закрыта кнопкой и удалена в CloseForm()
    bool formFoundInMap = false;
    for (auto it = formData_Map.begin(); it != formData_Map.end(); ++it) {
        // Получаем указатель формы из gcroot
        ProjectServerW::DataForm^ formPtr = it->second;

        // Проверяем, это наша форма
        if (formPtr == this) {
            // Удаляем форму из карты, возвращаем nullptr
            formData_Map.erase(it);
            formFoundInMap = true;
            GlobalLogger::LogMessage("Information: Форма удалена из карты в FormClosed");
            break;
        }
    }
    
    if (!formFoundInMap) {
        GlobalLogger::LogMessage(gcnew String(L"Information: \u0424\u043E\u0440\u043C\u0430 \u0443\u0436\u0435 \u0431\u044B\u043B\u0430 \u0443\u0434\u0430\u043B\u0435\u043D\u0430 \u0438\u0437 \u043A\u0430\u0440\u0442\u044B \u0440\u0430\u043D\u0435\u0435"));
    }

    if (handleCreatedDeferredStartupSubscription != nullptr) {
        try {
            this->HandleCreated -= handleCreatedDeferredStartupSubscription;
        }
        catch (...) {}
        handleCreatedDeferredStartupSubscription = nullptr;
    }

    // Закрываем сокет клиента (если ещё не закрыт в обработчике "Выход").
    if (this->ClientSocket != INVALID_SOCKET) {
        closesocket(this->ClientSocket);
        this->ClientSocket = INVALID_SOCKET;
    }

    // Замечание: сокет управляемый код (managed), при закрытии формы. Не вызывать native-код после этого в деструкторе/финализаторе.
    try {
        if (this->FormGuid != nullptr && this->FormGuid->Length > 0) {
            msclr::interop::marshal_context ctx;
            std::wstring guidW = ctx.marshal_as<std::wstring>(this->FormGuid);
            ThreadStorage::StopThread(guidW);
        }
    }
    catch (...) {}
}

// Инициализация последовательного порта
System::Void DataForm::DataForm_HandleDestroyed(Object^ sender, EventArgs^ e)
{
    this->FormClosing -= gcnew FormClosingEventHandler(this, &DataForm::DataForm_FormClosing);
    this->FormClosed -= gcnew FormClosedEventHandler(this, &DataForm::DataForm_FormClosed);
    this->HandleDestroyed -= gcnew EventHandler(this, &DataForm::DataForm_HandleDestroyed);

    if (inactivityTimer != nullptr) {
        try {
            inactivityTimer->Stop();
            inactivityTimer->Tick -= gcnew EventHandler(this, &DataForm::OnInactivityTimerTick);
        }
        catch (...) {}
        inactivityTimer = nullptr;
    }
    if (buttonEventsTimer != nullptr) {
        buttonEventsTimer->Stop();
        delete buttonEventsTimer;
        buttonEventsTimer = nullptr;
    }
    if (sensorDiagLogTimer != nullptr) {
        CancelSensorDiagPoll();
        sensorDiagLogTimer->Tick -= gcnew EventHandler(this, &DataForm::OnSensorDiagLogTimeout);
        delete sensorDiagLogTimer;
        sensorDiagLogTimer = nullptr;
    }
    if (controlLogAbsenceTimer != nullptr) {
        try {
            controlLogAbsenceTimer->Stop();
            controlLogAbsenceTimer->Tick -= gcnew EventHandler(this, &DataForm::OnControlLogAbsenceTimerTick);
        }
        catch (...) {}
        controlLogAbsenceTimer = nullptr;
    }
    if (sendStateTimer != nullptr) {
        try {
            sendStateTimer->Stop();
            sendStateTimer->Tick -= gcnew EventHandler(this, &DataForm::OnSendStateTimerTick);
        }
        catch (...) {}
        sendStateTimer = nullptr;
    }

}

// Отправка команды дефроста на устройство (реализация в CommandsDefroster.cpp)

// Единый метод установки состояния ПУСК/СТОП (кнопки и лампы).
void ProjectServerW::DataForm::SetProgramStateUi(bool isRunning)
{
    if (buttonSTART == nullptr || buttonSTOP == nullptr || labelSTART == nullptr || labelSTOP == nullptr)
        return;
    // В Siemens работа подтверждается входом But_Start. После перехода в 0
    // состояние сохраняется до 10 подряд принятых нулевых отсчётов и завершения записи.
    // Ответы на серверные START/STOP не должны переключать кнопки раньше телеметрии.
    if (radioButtonSiemens != nullptr && radioButtonSiemens->Checked)
        isRunning = siemensRecordingActive;
    // Не дёргаем Refresh, если состояние кнопок уже соответствует (частые пакеты телеметрии вне записи в таблицу).
    if (isRunning) {
        if (!buttonSTART->Enabled && buttonSTOP->Enabled)
            return;
    }
    else {
        if (buttonSTART->Enabled && !buttonSTOP->Enabled)
            return;
    }
    if (isRunning) {
        buttonSTART->Enabled = false;
        labelSTART->BackColor = System::Drawing::Color::Lime;
        labelSTART->Text = "1";
        buttonSTOP->Enabled = true;
        labelSTOP->BackColor = System::Drawing::Color::Red;
        labelSTOP->Text = "0";
    }
    else {
        buttonSTART->Enabled = true;
        labelSTART->BackColor = System::Drawing::Color::Red;
        labelSTART->Text = "0";
        buttonSTOP->Enabled = false;
        labelSTOP->BackColor = System::Drawing::Color::Lime;
        labelSTOP->Text = "1";
    }
}

void ProjectServerW::DataForm::EnsureProgramRunningStateFromLog()
{
    // Лог параметров идёт только при работе в автоматическом режиме — выставляем «программа запущена».
    // Не перезаписывать только если недавно (10 с) получен ответ на СТОП — запоздалый лог не должен затирать кнопки.
    if (buttonSTART == nullptr || buttonSTOP == nullptr)
        return;
    if (buttonSTART->Enabled && !buttonSTOP->Enabled) {
        if (lastStopSuccessTime != DateTime::MinValue) {
            TimeSpan elapsed = DateTime::Now.Subtract(lastStopSuccessTime);
            if (elapsed.TotalSeconds < 10.0)
                return;
        }
    }
    SetProgramStateUi(true);
}

void ProjectServerW::DataForm::OnControlLogAbsenceTimerTick(System::Object^ sender, System::EventArgs^ e)
{
    try {
        // Отсутствие пакетов само по себе не завершает цикл.
        if (!controllerAutoModeActive || lastControlLogTime == DateTime::MinValue) {
            controlLogAbsenceStrikeCount = 0;
            return;
        }
        TimeSpan elapsed = DateTime::Now.Subtract(lastControlLogTime);
        // Таймаут отсутствия телеметрии с _Wrk=1 = интервал измерений (с вкладки «Настройки») + 1 с
        int intervalSec = 10;
        if (numericUpDownMeasurementInterval != nullptr && !numericUpDownMeasurementInterval->IsDisposed)
            intervalSec = System::Decimal::ToInt32(numericUpDownMeasurementInterval->Value);
        double absenceThresholdSec = (double)intervalSec + 1.0;
        if (elapsed.TotalSeconds < absenceThresholdSec) {
            controlLogAbsenceStrikeCount = 0;
            return;
        }
        // Оставляем только диагностический счётчик пропусков _Wrk=1.
        controlLogAbsenceStrikeCount++;
        return;
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Error: Exception in OnControlLogAbsenceTimerTick: " + ex->ToString());
    }
}

void ProjectServerW::DataForm::OnSendStateTimerTick(System::Object^ sender, System::EventArgs^ e)
{
    try {
        // Не начинаем новый цикл телеметрии между DATA_OK и ожидаемым логом:
        // иначе очередной pendingRow заменит строку, ради которой ждём диагностику.
        // Пропущенный тик повторяем после ответа или тайм-аута, не дожидаясь нового периода.
        telemetryRequestDeferred = true;
        if (!InvokeRequired) DrainProcessLogResponse();
        if (synchronousCommandWaitDepth > 0 || sensorDiagInProgress || !WaitControllerExchange(0)) return;
        // Единый обмен выше включает ответы событий и обе части телеметрии.
        if (ClientSocket == INVALID_SOCKET)
            return;
        if (!startupSequenceCompleted)
            return;
        // TCP ещё открыт, но телеметрия не приходит (сброс МК, зависание, обрыв без закрытия сокета) —
        // иначе AddDataToTable не вызывается и кнопки остаются в режиме «автомат».
        if (hasTelemetry && lastTelemetryTime != DateTime::MinValue && controllerAutoModeActive) {
            int intervalSec = 10;
            if (numericUpDownMeasurementInterval != nullptr && !numericUpDownMeasurementInterval->IsDisposed) {
                intervalSec = System::Math::Max(1, System::Decimal::ToInt32(numericUpDownMeasurementInterval->Value));
            }
            double stallThresholdSec = (double)intervalSec * 2.0 + 10.0;
            if (stallThresholdSec < 20.0)
                stallThresholdSec = 20.0;
            if (DateTime::Now.Subtract(lastTelemetryTime).TotalSeconds >= stallThresholdSec) {
                ResetProgramStateAfterLinkLoss();
            }
        }
        if (!System::Threading::Monitor::TryEnter(commandPipelineGate))
            return;
        try {
        if (!WaitControllerExchange(0)) return; // Recheck after acquiring the command gate.
        const SOCKET socket = ClientSocket;
        Object^ connection = GetCommandConnection(socket);
        if (connection == nullptr || !startupSequenceCompleted) return;
        Command cmd = CreateRequestCommandSendState();
        uint8_t buffer[MAX_COMMAND_SIZE];
        size_t commandLength = BuildCommandBuffer(cmd, buffer, sizeof(buffer));
        if (commandLength == 0)
            return;
        System::Object^ recvGate = PacketQueueProcessor::GetReceivingGate(socket);
        System::Threading::Monitor::Enter(recvGate);
        try {
            System::Object^ sendGate = PacketQueueProcessor::GetSendGate(socket);
            System::Threading::Monitor::Enter(sendGate);
            try {
                if (GetCommandConnection(socket) != connection) return;
                BeginControllerExchange(cmd, connection);
                commandLength = BuildRequestBuffer(cmd, exchangeRequestId, buffer, sizeof(buffer));
                if (!commandLength) return;
                const bool sent = SocketTransport::SendAll(socket, reinterpret_cast<const char*>(buffer),
                    static_cast<int>(commandLength));
                if (sent) {
                    telemetryRequestTime = DateTime::Now;
                    telemetryRequestDeferred = false;
                }
                if (!sent)
                    GlobalLogger::LogMessage("Warning: SEND_STATE send failed");
            }
            finally {
                System::Threading::Monitor::Exit(sendGate);
            }
        }
        finally {
            System::Threading::Monitor::Exit(recvGate);
        }
        }
        finally {
            System::Threading::Monitor::Exit(commandPipelineGate);
        }
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Error: Exception in OnSendStateTimerTick: " + ex->ToString());
    }
}

//  ===========================================================================
// Экспорт данных таблицы в Excel (аварийный экспорт)
//  ===========================================================================

// Запрос версии прошивки с устройства
void ProjectServerW::DataForm::TriggerExcelExport() {
    if (this->InvokeRequired) {
        try {
            this->BeginInvoke(gcnew MethodInvoker(this, &DataForm::TriggerExcelExport));
        }
        catch (Exception^ ex) {
            GlobalLogger::LogMessage("Error invoking TriggerExcelExport: " + ex->Message);
        }
        return;
    }
    
    try {
        StartExcelExportThread(false);
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Error in TriggerExcelExport: " + ex->Message);
    }
}

//  ===========================================================================
// Отправка команды интервала на устройство
//  ===========================================================================

// Вызов команды START на устройство
System::Void ProjectServerW::DataForm::checkBoxAutoStart_CheckedChanged(System::Object^ sender, System::EventArgs^ e) {
    // Включение/выключение автозапуска
    if (checkBoxAutoStart->Checked) {
        // Запуск таймера
        timerAutoStart->Start();
        GlobalLogger::LogMessage(String::Format(
            "Information: Автозапуск установлен на {0}",
            dateTimePickerAutoStart->Value.ToString("HH:mm")));
        
        // Включаем элементы (метка зелёная, выбор времени доступен)
        labelAutoStart->ForeColor = System::Drawing::Color::Green;
        dateTimePickerAutoStart->Enabled = true;
    }
    else {
        // Остановка таймера
        timerAutoStart->Stop();
        GlobalLogger::LogMessage("Information: Автозапуск отключён");
        
        // Выключение элементов
        labelAutoStart->ForeColor = System::Drawing::SystemColors::ControlText;
    }
    // Сохраняем сразу при изменении, иначе после перезапуска программы чек-бокс теряется
    // (время уже писалось из dateTimePickerAutoStart_ValueChanged).
    if (!settingsLoading) {
        SaveSettings();
    }
}

// Таймер автозапуска по времени
System::Void ProjectServerW::DataForm::timerAutoStart_Tick(System::Object^ sender, System::EventArgs^ e) {
    if (!checkBoxAutoStart->Checked) {
        return;
    }

    DateTime now = DateTime::Now;
    DateTime targetTime = dateTimePickerAutoStart->Value;

    if (now.Hour != targetTime.Hour || now.Minute != targetTime.Minute) {
        return;
    }
    // Таймер 30 с: без защёлки команда уйдёт дважды в ту же минуту.
    if (lastAutoStartFired.Date == now.Date &&
        lastAutoStartFired.Hour == now.Hour &&
        lastAutoStartFired.Minute == now.Minute) {
        return;
    }
    lastAutoStartFired = now;

    GlobalLogger::LogMessage(String::Format(
        "Information: Автозапуск сработал в {0} (целевое: {1})",
        now.ToString("HH:mm:ss"),
        targetTime.ToString("HH:mm")));

    if (buttonSTART->Enabled) {
        labelAutoStart->ForeColor = System::Drawing::Color::Blue;
        Label_Commands->Text = "[Ожидание] Выполняется команда остановки...";
        Label_Commands->ForeColor = System::Drawing::Color::Blue;
        GlobalLogger::LogMessage(Label_Commands->Text);

        CommandResponse startResp{};
        Command startCmd = CreateControlCommand(CmdProgControl::START);
        bool startOk = SendCommandAndWaitResponse(startCmd, startResp, "START");

        if (!startOk && startResp.status == CmdStatus::TIMEOUT) {
            GlobalLogger::LogMessage("Warning: Автозапуск: START не подтверждён (нет ответа от устройства)");
            Label_Commands->Text = "[Ожидание] START не подтверждён...";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
            GlobalLogger::LogMessage(Label_Commands->Text);
        }
        else if (!startOk) {
            GlobalLogger::LogMessage("Warning: Автозапуск: START не выполнен (ошибка связи/таймаут)");
            Label_Commands->Text = "[!] Ошибка: START не отправлен";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
            GlobalLogger::LogMessage(Label_Commands->Text);
        }

        System::Windows::Forms::Timer^ colorTimer = gcnew System::Windows::Forms::Timer();
        colorTimer->Interval = 3000;
        colorTimer->Tick += gcnew EventHandler(this, &DataForm::RestoreAutoStartColor);
        colorTimer->Start();
    }
    else {
        GlobalLogger::LogMessage("Warning: Автозапуск не выполнен — кнопка недоступна");
        Label_Commands->Text = "[!] Таймаут операции - проверьте подключение";
        Label_Commands->ForeColor = System::Drawing::Color::Orange;
        GlobalLogger::LogMessage(Label_Commands->Text);
    }
}

// Восстановление цвета метки автозапуска
System::Void ProjectServerW::DataForm::RestoreAutoStartColor(System::Object^ sender, System::EventArgs^ e) {
    try {
        System::Windows::Forms::Timer^ timer = safe_cast<System::Windows::Forms::Timer^>(sender);
        timer->Stop();
        timer->Tick -= gcnew EventHandler(this, &DataForm::RestoreAutoStartColor);

        labelAutoStart->ForeColor = checkBoxAutoStart->Checked
            ? System::Drawing::Color::Green
            : System::Drawing::SystemColors::ControlText;
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Error in RestoreAutoStartColor: " + ex->Message);
    }
}

//  ===========================================================================
// Отправка команды автоперезапуска по времени
//  ===========================================================================

System::Void ProjectServerW::DataForm::checkBoxAutoRestart_CheckedChanged(System::Object^ sender, System::EventArgs^ e) {
    if (checkBoxAutoRestart->Checked) {
        timerAutoRestart->Start();
        GlobalLogger::LogMessage(String::Format(
            "Information: Автоперезапуск установлен на {0}",
            dateTimePickerAutoRestart->Value.ToString("HH:mm")));

        labelAutoRestart->ForeColor = System::Drawing::Color::Green;
    }
    else {
        timerAutoRestart->Stop();
        if (autoRestartInternalUncheck) {
            autoRestartInternalUncheck = false;
        }
        else {
            autoRestartPending = false;
        }
        GlobalLogger::LogMessage(gcnew String(L"Information: \u0410\u0432\u0442\u043E\u043F\u0435\u0440\u0435\u0437\u0430\u043F\u0443\u0441\u043A \u043E\u0442\u043A\u043B\u044E\u0447\u0451\u043D"));

        labelAutoRestart->ForeColor = System::Drawing::SystemColors::ControlText;
    }
    if (!settingsLoading) {
        SaveSettings();
    }
}

System::Void ProjectServerW::DataForm::dateTimePickerAutoStart_ValueChanged(System::Object^ sender, System::EventArgs^ e) {
    if (!settingsLoading) {
        SaveSettings();
    }
}

System::Void ProjectServerW::DataForm::dateTimePickerAutoRestart_ValueChanged(System::Object^ sender, System::EventArgs^ e) {
    if (!settingsLoading) {
        SaveSettings();
    }
}

System::Void ProjectServerW::DataForm::timerAutoRestart_Tick(System::Object^ sender, System::EventArgs^ e) {
    if (!checkBoxAutoRestart->Checked) {
        return;
    }

    DateTime now = DateTime::Now;
    DateTime targetTime = dateTimePickerAutoRestart->Value;

    if (now.Hour != targetTime.Hour || now.Minute != targetTime.Minute) {
        return;
    }
    if (lastAutoRestartFired.Date == now.Date &&
        lastAutoRestartFired.Hour == now.Hour &&
        lastAutoRestartFired.Minute == now.Minute) {
        return;
    }
    lastAutoRestartFired = now;

    GlobalLogger::LogMessage(String::Format(
        "Information: Автоперезапуск сработал в {0} (целевое: {1})",
        now.ToString("HH:mm:ss"),
        targetTime.ToString("HH:mm")));

    // Если ни STOP ни START недоступны (устройство отключено), то "автоперезапуск" отменяется.
    if (!buttonSTOP->Enabled && !buttonSTART->Enabled) {
        GlobalLogger::LogMessage(gcnew String(L"Warning: \u0410\u0432\u0442\u043E\u043F\u0435\u0440\u0435\u0437\u0430\u043F\u0443\u0441\u043A: \u0443\u0441\u0442\u0440\u043E\u0439\u0441\u0442\u0432\u043E \u043E\u0442\u043A\u043B\u044E\u0447\u0435\u043D\u043E (\u043D\u0435\u0442 \u0441\u0432\u044F\u0437\u0438), \u043E\u0442\u043C\u0435\u043D\u0430..."));
        return;
    }

    labelAutoRestart->ForeColor = System::Drawing::Color::Blue;

    if (buttonSTOP->Enabled) {
        Label_Commands->Text = "[Выполняется] Отправлена команда STOP...";
        Label_Commands->ForeColor = System::Drawing::Color::Blue;
        GlobalLogger::LogMessage(Label_Commands->Text);

        CommandResponse stopResp{};
        Command stopCmd = CreateControlCommand(CmdProgControl::STOP);
        bool stopOk = SendCommandAndWaitResponse(stopCmd, stopResp, "STOP");

        if (stopOk) {
            autoRestartPending = true;
            autoRestartStopIssuedTime = DateTime::Now;
            Label_Commands->Text = "[Выполняется] STOP отправлена, ожидание экспорта данных...";
            Label_Commands->ForeColor = System::Drawing::Color::Blue;
            GlobalLogger::LogMessage(Label_Commands->Text);
        }
        else if (stopResp.status == CmdStatus::TIMEOUT) {
            autoRestartPending = true;
            autoRestartStopIssuedTime = DateTime::Now;
            GlobalLogger::LogMessage(gcnew String(L"Warning: \u0410\u0432\u0442\u043E\u043F\u0435\u0440\u0435\u0437\u0430\u043F\u0443\u0441\u043A: STOP \u043D\u0435 \u043F\u043E\u0434\u0442\u0432\u0435\u0440\u0436\u0434\u0451\u043D (\u043D\u0435\u0442 \u043E\u0442\u0432\u0435\u0442\u0430)"));
            Label_Commands->Text = "[Выполняется] STOP не подтверждён, ожидание...";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
            GlobalLogger::LogMessage(Label_Commands->Text);
        }
        else {
            autoRestartPending = false;
            autoRestartStopIssuedTime = DateTime::MinValue;
            GlobalLogger::LogMessage(gcnew String(L"Warning: \u0410\u0432\u0442\u043E\u043F\u0435\u0440\u0435\u0437\u0430\u043F\u0443\u0441\u043A: STOP \u043D\u0435 \u0432\u044B\u043F\u043E\u043B\u043D\u0435\u043D (\u043E\u0448\u0438\u0431\u043A\u0430 \u0441\u0432\u044F\u0437\u0438/\u0442\u0430\u0439\u043C\u0430\u0443\u0442)"));
            Label_Commands->Text = "[!] Ошибка выполнения: STOP не отправлен";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
            GlobalLogger::LogMessage(Label_Commands->Text);
        }
        // Чек-бокс не сбрасываем: расписание ежедневное, как у автозапуска.
    }
    else if (buttonSTART->Enabled) {
        // Устройство уже остановлено в этот момент — отправляем START.
        Label_Commands->Text = "[Выполняется] Ожидание отключения, отправка START...";
        Label_Commands->ForeColor = System::Drawing::Color::Blue;
        GlobalLogger::LogMessage(Label_Commands->Text);

        CommandResponse startResp{};
        Command startCmd = CreateControlCommand(CmdProgControl::START);
        bool startOk = SendCommandAndWaitResponse(startCmd, startResp, "START");

        if (startOk) {
            Label_Commands->Text = "[Выполняется] START отправлен";
            Label_Commands->ForeColor = System::Drawing::Color::Blue;
            GlobalLogger::LogMessage(Label_Commands->Text);
        }
        else if (startResp.status == CmdStatus::TIMEOUT) {
            GlobalLogger::LogMessage(gcnew String(L"Warning: \u0410\u0432\u0442\u043E\u043F\u0435\u0440\u0435\u0437\u0430\u043F\u0443\u0441\u043A: START \u043D\u0435 \u043F\u043E\u0434\u0442\u0432\u0435\u0440\u0436\u0434\u0451\u043D (\u043D\u0435\u0442 \u043E\u0442\u0432\u0435\u0442\u0430)"));
            Label_Commands->Text = "[Выполняется] START не подтверждён...";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
            GlobalLogger::LogMessage(Label_Commands->Text);
        }
        else {
            GlobalLogger::LogMessage(gcnew String(L"Warning: \u0410\u0432\u0442\u043E\u043F\u0435\u0440\u0435\u0437\u0430\u043F\u0443\u0441\u043A: START \u043D\u0435 \u0432\u044B\u043F\u043E\u043B\u043D\u0435\u043D (\u043E\u0448\u0438\u0431\u043A\u0430 \u0441\u0432\u044F\u0437\u0438/\u0442\u0430\u0439\u043C\u0430\u0443\u0442)"));
            Label_Commands->Text = "[!] Ошибка выполнения: START не отправлен";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
            GlobalLogger::LogMessage(Label_Commands->Text);
        }
        // Чек-бокс не сбрасываем: расписание ежедневное, как у автозапуска.
    }

    // Восстановление цвета метки автоперезапуска через 3 сек, как для "автозапуска".
    System::Windows::Forms::Timer^ colorTimer = gcnew System::Windows::Forms::Timer();
    colorTimer->Interval = 3000;
    colorTimer->Tick += gcnew EventHandler(this, &DataForm::RestoreAutoRestartColor);
    colorTimer->Start();
}

System::Void ProjectServerW::DataForm::RestoreAutoRestartColor(System::Object^ sender, System::EventArgs^ e) {
    try {
        System::Windows::Forms::Timer^ timer = safe_cast<System::Windows::Forms::Timer^>(sender);
        timer->Stop();
        timer->Tick -= gcnew EventHandler(this, &DataForm::RestoreAutoRestartColor);
        labelAutoRestart->ForeColor = checkBoxAutoRestart->Checked
            ? System::Drawing::Color::Green
            : System::Drawing::SystemColors::ControlText;
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Error in RestoreAutoRestartColor: " + ex->Message);
    }
}

// Отправка команды старта дефроста (реализация в CommandsDefroster.cpp)


