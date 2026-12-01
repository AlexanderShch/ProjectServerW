#include "DataForm.h"
#include "Commands.h"
#include "PacketQueueProcessor.h"
#include "ReceivedPacketLog.h"
#include "SocketSend.h"

using namespace System;
using namespace System::Windows::Forms;
using namespace ProjectServerW;

/*
********************** методы для работы с командами управления дефростером **********************
*/

// Перегруженный метод - автоматическое определение имени команды
bool ProjectServerW::DataForm::SendCommand(const Command& cmd) {
    // Получаем имя команды автоматически
    const char* cmdName = GetCommandName(cmd);
    String^ commandName = gcnew String(cmdName);

    // Вызываем основной метод
    return SendCommand(cmd, commandName);
}

// Универсальный метод для отправки команды клиенту с явным именем
bool ProjectServerW::DataForm::SendCommand(const Command& cmd, String^ commandName) {
    const SOCKET socket = clientSocket;
    return SendCommand(cmd, commandName, socket, GetCommandConnection(socket));
}

bool ProjectServerW::DataForm::SendCommand(const Command& cmd, String^ commandName, SOCKET socket, Object^ connection) {
    try {
        const bool background = cmd.commandType == CmdType::REQUEST &&
            (IsEventCommand(cmd.commandCode) || cmd.commandCode == CmdRequest::GET_SENSOR_DIAG || cmd.commandCode == CmdRequest::GET_PROCESS_LOG);
        if (!WaitControllerExchange(background ? 0 : 2000)) return false;
        if (!InvokeRequired) DrainProcessLogResponse();
        const bool suppressUiErrors =
            isFormClosingNow || this->Disposing || this->IsDisposed ||
            (cmd.commandType==CmdType::REQUEST &&
             IsEventCommand(cmd.commandCode));
        // Проверяем, что сокет клиента валиден
        if (connection == nullptr || GetCommandConnection(socket) != connection) {
            if (!suppressUiErrors) {
                MessageBox::Show("Нет активного соединения с клиентом!");
            }
            GlobalLogger::LogMessage("Error: Не могу отправить команду " + commandName +
                ", нет активного соединения с клиентом!");
            return false;
        }

        // Формируем буфер команды
        uint8_t buffer[MAX_COMMAND_SIZE];
        size_t commandLength = BuildCommandBuffer(cmd, buffer, sizeof(buffer));

        if (commandLength == 0) {
            String^ errorMsg = "Ошибка формирования команды " + commandName;
            if (!suppressUiErrors) {
                MessageBox::Show(errorMsg);
            }
            GlobalLogger::LogMessage("Error: " + errorMsg);
            return false;
        }

        int bytesSent = SOCKET_ERROR;
        // Полудуплекс: не отправлять команду, пока recv()-поток обрабатывает принятые данные. 
        // Шина с одним мастером (сервером) — после приёма сразу можно отправлять.
        System::Object^ recvGate = PacketQueueProcessor::GetReceivingGate(socket);
        System::Threading::Monitor::Enter(recvGate);
        try {
            // Сериализуем send() на сокет, чтобы байтовые потоки не перемешивались с ACK телеметрии.
            System::Object^ sendGate = PacketQueueProcessor::GetSendGate(socket);
            System::Threading::Monitor::Enter(sendGate);
            try {
                if (GetCommandConnection(socket) != connection) return false;
                // Лог должен освободить канал до следующего секундного опроса.
                const int timeoutMs = cmd.commandType == CmdType::REQUEST &&
                    cmd.commandCode == CmdRequest::GET_PROCESS_LOG ? 300 : 1000;
                BeginControllerExchange(cmd, connection, timeoutMs);
                commandLength = BuildRequestBuffer(cmd, exchangeRequestId, buffer, sizeof(buffer));
                if (!commandLength) return false;
                bytesSent = SocketTransport::SendAll(socket, reinterpret_cast<const char*>(buffer),
                    static_cast<int>(commandLength)) ? static_cast<int>(commandLength) : SOCKET_ERROR;
            }
            finally {
                System::Threading::Monitor::Exit(sendGate);
            }
        }
        finally {
            System::Threading::Monitor::Exit(recvGate);
        }

        if (bytesSent == SOCKET_ERROR) {
            int error = WSAGetLastError();
            String^ errorMsg = "Ошибка отправки команды " + commandName + ": " + error.ToString();
            if (!suppressUiErrors) {
                MessageBox::Show(errorMsg);
            }
            GlobalLogger::LogMessage("Error: " + errorMsg);
            return false;
        }
        else if (bytesSent == commandLength) {
            // Команда успешно отправлена
            if (!background) {
                Label_Commands->Text = "Команда " + commandName + " отправлена клиенту";
                GlobalLogger::LogMessage("Information: Команда " + commandName + " отправлена клиенту");
            }
            return true;
        }
        else {
            // Отправлено меньше байт, чем ожидалось
            String^ errorMsg = "Отправлено только " + bytesSent.ToString() + " из " +
                commandLength.ToString() + " байт для команды " + commandName;
            if (!suppressUiErrors) {
                MessageBox::Show(errorMsg);
            }
            GlobalLogger::LogMessage("Error: Частичная отправка команды " +
                commandName + ": " + errorMsg);
            return false;
        }
    }
    catch (Exception^ ex) {
        String^ errorMsg = "Исключение при отправке команды " + commandName + ": " + ex->Message;
        if (!(isFormClosingNow || this->Disposing || this->IsDisposed)) {
            MessageBox::Show(errorMsg);
        }
        GlobalLogger::LogMessage("Error: " + errorMsg);
        return false;
    }
}

// Метод для отправки команды START клиенту
void ProjectServerW::DataForm::SendStartCommand() {
    // Создаем команду START
    Command cmd = CreateControlCommand(CmdProgControl::START);
    CommandResponse response;

    // Отправляем команду и ждем ответ
    if (SendCommandAndWaitResponse(cmd, response)) {
        // Команда успешно выполнена на контроллере; обновление кнопок обязательно в UI-потоке и до выхода
        if (this->InvokeRequired) {
            this->Invoke(gcnew System::Action<bool>(this, &DataForm::SetProgramStateUi), true);
        }
        else {
            SetProgramStateUi(true);
        }
        // Синхронизируем состояние "авторежим активен" сразу после подтверждения START,
        // чтобы детект останова по _Wrk/таймауту не зависел только от следующего пакета телеметрии.
        if ((radioButtonSiemens == nullptr || !radioButtonSiemens->Checked) && !controllerAutoModeActive) {
            if (InvokeRequired)
                Invoke(gcnew System::Action<DateTime>(this, &DataForm::PrepareNewLogSession), DateTime::Now);
            else
                PrepareNewLogSession(DateTime::Now);
        }
        controllerAutoModeActive = true;
        lastControlLogTime = DateTime::Now;
        Label_Commands->Text = "[OK] Программа запущена";
        Label_Commands->ForeColor = System::Drawing::Color::Green;
        if (labelDefrosterState != nullptr && !labelDefrosterState->IsDisposed) {
            labelDefrosterState->Text = String::Format(
                "Команда START успешно выполнена контроллером. Время: {0:dd.MM.yyyy HH:mm:ss}",
                DateTime::Now);
            labelDefrosterState->ForeColor = System::Drawing::Color::DarkGreen;
        }
        GlobalLogger::LogMessage("Information: Команда START успешно выполнена контроллером");

        // Восстанавливаем цвет через 3 секунды с помощью таймера
        System::Windows::Forms::Timer^ colorTimer = gcnew System::Windows::Forms::Timer();
        colorTimer->Interval = 3000;
        colorTimer->Tick += gcnew EventHandler(this, &DataForm::RestoreLabelCommandsColor);
        colorTimer->Start();
    }
    else {
        // Ошибка выполнения команды - детали уже обработаны в ProcessResponse
        GlobalLogger::LogMessage(String::Format(
            "Error: Команда START не выполнена. Статус: 0x{0:X2} ({1})",
            response.status, gcnew String(GetStatusName(response.status))));

        // Дополнительная обработка специфичных ошибок для START
        switch (response.status) {
        case CmdStatus::EXECUTION_ERROR:
            // Возможно, программа уже запущена или контроллер не готов
            Label_Commands->Text = "[!] Невозможно запустить программу. Проверьте состояние контроллера";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
            break;

        case CmdStatus::TIMEOUT:
            // Контроллер не успел выполнить запуск
            Label_Commands->Text = "[!] Таймаут запуска программы";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
            break;

        default:
            // Другие ошибки уже отображены в ProcessResponse
            break;
        }
    }
}

// Метод для отправки команды STOP клиенту
void ProjectServerW::DataForm::SendStopCommand() {
    // Создаем команду STOP
    Command cmd = CreateControlCommand(CmdProgControl::STOP);
    CommandResponse response;

    // Отправляем команду и ждем ответ
    if (SendCommandAndWaitResponse(cmd, response)) {
        if (radioButtonSiemens != nullptr && radioButtonSiemens->Checked) ApplyStopLikeSessionStateReset();
        Label_Commands->Text = "[OK] Команда STOP принята";   // обновляем текст кнопки
        Label_Commands->ForeColor = System::Drawing::Color::Green;   // обновляем цвет кнопки
        if (controllerAutoModeActive && labelDefrosterState != nullptr && !labelDefrosterState->IsDisposed) {   // если лейбл состояния дефростера существует и не уничтожен
            labelDefrosterState->Text = String::Format(   // обновляем текст лейбла состояния дефростера
                "Команда STOP принята контроллером. Время: {0:dd.MM.yyyy HH:mm:ss}",
                DateTime::Now);
            labelDefrosterState->ForeColor = System::Drawing::Color::Blue;   // обновляем цвет лейбла состояния дефростера
        }
        GlobalLogger::LogMessage("Information: Команда STOP принята контроллером");   // логируем успешное выполнение команды

        // Excel после СТОП не запускаем: экспорт выполняется по окончании фиксации сессии на телеметрии
        // (условие 10× _Wrk=0 и _Shd=0 в AddDataToTable), либо вручную кнопкой / при закрытии формы.

        // Восстанавливаем цвет через 3 секунды с помощью таймера
        System::Windows::Forms::Timer^ colorTimer = gcnew System::Windows::Forms::Timer();
        colorTimer->Interval = 3000;
        colorTimer->Tick += gcnew EventHandler(this, &DataForm::RestoreLabelCommandsColor);
        colorTimer->Start();
    }
    else {
        // Ошибка выполнения команды - детали уже обработаны в ProcessResponse
        GlobalLogger::LogMessage(String::Format(
            "Error: Команда STOP не выполнена. Статус: 0x{0:X2} ({1})",
            response.status, gcnew String(GetStatusName(response.status))));

        // Дополнительная обработка специфичных ошибок для STOP
        switch (response.status) {
        case CmdStatus::EXECUTION_ERROR:
            // Возможно, программа уже остановлена или контроллер не готов
            Label_Commands->Text = "[!] Невозможно остановить программу. Проверьте состояние контроллера";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
            break;

        case CmdStatus::TIMEOUT:
            // Контроллер не успел выполнить остановку
            Label_Commands->Text = "[!] Таймаут остановки программы";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
            break;

        default:
            // Другие ошибки уже отображены в ProcessResponse
            break;
        }
    }
}

// Метод для отправки команды RESET клиенту
void ProjectServerW::DataForm::SendResetCommand() {
    // Создаем команду RESET
    Command cmd = CreateControlCommand(CmdProgControl::RESET);
    CommandResponse response;
    startupSequenceCompleted = false;
    if (sendStateTimer != nullptr) {
        sendStateTimer->Stop();
    }

    // Отправляем команду и ждем ответ
    if (SendCommandAndWaitResponse(cmd, response)) {
        ApplyStopLikeSessionStateReset();
        Label_Commands->Text = "[OK] Контроллер сброшен";
        Label_Commands->ForeColor = System::Drawing::Color::Blue;
        GlobalLogger::LogMessage("Information: Команда RESET успешно выполнена контроллером");

        // Важно: после RESET контроллер перезагружается и некоторое время не читает UART4.
        // Поэтому планируем отложенную отправку GET_VERSION и SET_INTERVAL с повторами.
        SchedulePostResetInit();

        // Восстанавливаем цвет через 3 секунды с помощью таймера
        System::Windows::Forms::Timer^ colorTimer = gcnew System::Windows::Forms::Timer();
        colorTimer->Interval = 3000;
        colorTimer->Tick += gcnew EventHandler(this, &DataForm::RestoreLabelCommandsColor);
        colorTimer->Start();
    }
    else {
        // Ошибка выполнения команды - детали уже обработаны в ProcessResponse
        GlobalLogger::LogMessage(String::Format(
            "Error: Команда RESET не выполнена. Статус: 0x{0:X2} ({1})",
            response.status, gcnew String(GetStatusName(response.status))));

        // Дополнительная обработка специфичных ошибок для RESET
        switch (response.status) {
        case CmdStatus::EXECUTION_ERROR:
            // Контроллер не может выполнить сброс
            Label_Commands->Text = "[!] Невозможно выполнить сброс контроллера";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
            break;

        case CmdStatus::TIMEOUT:
            // Ждём подтверждение RESET: без ACK повторный стартап не запускаем.
            if (Label_Commands != nullptr && !Label_Commands->IsDisposed) {
                Label_Commands->Text = "[!] RESET не подтверждён контроллером";
                Label_Commands->ForeColor = System::Drawing::Color::Orange;
            }
            break;

        default:
            // Другие ошибки уже отображены в ProcessResponse
            break;
        }
    }
}

// Метод для запроса версии прошивки контроллера
bool ProjectServerW::DataForm::SendVersionRequest() {
    // Создаем команду GET_VERSION
    Command cmd;
    cmd.commandType = CmdType::REQUEST;
    cmd.commandCode = CmdRequest::GET_VERSION;
    cmd.dataLength = 0;

    CommandResponse response;

    // Отправляем команду и ждем ответ
    if (SendCommandAndWaitResponse(cmd, response)) {
        // Команда успешно выполнена контроллером
        if (response.dataLength > 0) {
            // Извлекаем строку версии из ответа
            String^ version = gcnew String(
                reinterpret_cast<const char*>(response.data),
                0, static_cast<int>(response.dataLength),
                System::Text::Encoding::ASCII);

            // Обновляем label_Version на форме (поточно-безопасно)
            pendingVersion = version; // Сохраняем версию во временное поле
            if (label_Version != nullptr && !label_Version->IsDisposed) {
                if (label_Version->InvokeRequired) {
                    label_Version->BeginInvoke(gcnew System::Windows::Forms::MethodInvoker(
                        this, &DataForm::UpdateVersionLabelInternal));
                }
                else {
                    label_Version->Text = version;
                }
            }

            Label_Commands->Text = "Версия прошивки получена: " + version;
            Label_Commands->ForeColor = System::Drawing::Color::Green;
            GlobalLogger::LogMessage("Information: Версия прошивки контроллера: " + version);
            return true;
        }
        else {
            Label_Commands->Text = "Версия получена, но данные пусты";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
            return false;
        }

        // Восстанавливаем цвет через 3 секунды в обратном таймере
        System::Windows::Forms::Timer^ colorTimer = gcnew System::Windows::Forms::Timer();
        colorTimer->Interval = 3000;
        colorTimer->Tick += gcnew EventHandler(this, &DataForm::RestoreLabelCommandsColor);
        colorTimer->Start();
    }
    else {
        // Ошибка выполнения команды
        GlobalLogger::LogMessage(String::Format(
            "Error: Команда GET_VERSION не выполнена. Статус: 0x{0:X2} ({1})",
            response.status, gcnew String(GetStatusName(response.status))));

        Label_Commands->Text = "[!] Не удалось получить версию прошивки";
        Label_Commands->ForeColor = System::Drawing::Color::Red;
        return false;
    }
}

bool ProjectServerW::DataForm::SendSetIntervalCommand(int intervalSeconds) {
    // Why: persist the chosen interval even when the controller is temporarily offline.
    SaveSettings();

    if (intervalSeconds <= 0) {
        Label_Commands->Text = "[!] Интервал должен быть больше 0";
        Label_Commands->ForeColor = System::Drawing::Color::Orange;
        return false;
    }

    // Why: firmware expects uint16 payload for SET_INTERVAL (2 bytes), not int32.
    if (intervalSeconds > 65535) {
        intervalSeconds = 65535;
    }
    const uint16_t intervalU16 = static_cast<uint16_t>(intervalSeconds);
    Command cmd = CreateConfigCommandU16(CmdConfig::SET_INTERVAL, intervalU16);
    CommandResponse response;

    if (SendCommandAndWaitResponse(cmd, response, "SET_INTERVAL")) {
        Label_Commands->Text = String::Format("[OK] Интервал измерений: {0} с", intervalSeconds);
        Label_Commands->ForeColor = System::Drawing::Color::Green;
        GlobalLogger::LogMessage(Label_Commands->Text);

        System::Windows::Forms::Timer^ colorTimer = gcnew System::Windows::Forms::Timer();
        colorTimer->Interval = 3000;
        colorTimer->Tick += gcnew EventHandler(this, &DataForm::RestoreLabelCommandsColor);
        colorTimer->Start();
        return true;
    }
    return false;
}

// Defrost params API (compatible with DefrostControl + CommandReceiver on controller)
bool ProjectServerW::DataForm::SetDefrostParam(uint8_t groupId, uint8_t paramId, const DefrostParamValue& value) {
    if (clientSocket == INVALID_SOCKET) return false;
    if (value.valueType != DefrostParamType::U8 && value.valueType != DefrostParamType::U16 && value.valueType != DefrostParamType::F32) return false;
    Command cmd = CreateConfigCommandDefrostSetParam(groupId, paramId, value);
    if (cmd.dataLength == 0) return false;
    CommandResponse response;
    return SendCommandAndWaitResponse(cmd, response, "SET_DEFROST_PARAM") && response.status == CmdStatus::OK;
}

bool ProjectServerW::DataForm::GetDefrostParam(uint8_t groupId, uint8_t paramId, DefrostParamValue* outValue) {
    if (clientSocket == INVALID_SOCKET || outValue == nullptr) return false;
    Command cmd = CreateRequestCommandDefrostGetParam(groupId, paramId);
    CommandResponse response;
    if (!SendCommandAndWaitResponse(cmd, response, "GET_DEFROST_PARAM") || response.status != CmdStatus::OK) return false;
    return ParseDefrostParamResponse(response, nullptr, nullptr, outValue);
}

// Группа 7 необязательна на старых прошивках. Один бюджет покрывает весь
// обмен, включая TCP-отправку. Если линия занята, текущую попытку пропускаем.
bool ProjectServerW::DataForm::RequestPlateauGroup(const Command& cmd, CommandResponse& response) {
    using System::Threading::Monitor;
    constexpr ULONGLONG budgetMs = 950; // запас до 1 с на округление таймеров Windows
    const ULONGLONG deadline = GetTickCount64() + budgetMs;
    const SOCKET socket = clientSocket;
    if (socket == INVALID_SOCKET || !Monitor::TryEnter(commandPipelineGate)) return false;
    try {
        if (!WaitControllerExchange(static_cast<int>(budgetMs))) return false;
        Object^ connection = GetCommandConnection(socket);
        if (connection == nullptr) return false;
        uint8_t buffer[MAX_COMMAND_SIZE];
        int length = static_cast<int>(BuildCommandBuffer(cmd, buffer, sizeof(buffer)));
        if (length == 0) return false;
        Object^ receiveGate = PacketQueueProcessor::GetReceivingGate(socket);
        Object^ sendGate = PacketQueueProcessor::GetSendGate(socket);
        if (!Monitor::TryEnter(receiveGate)) return false;
        try {
            if (!Monitor::TryEnter(sendGate)) return false;
            try {
                if (GetCommandConnection(socket) != connection) return false;
                DWORD originalTimeout = 0;
                int optionSize = sizeof(originalTimeout);
                if (getsockopt(socket, SOL_SOCKET, SO_SNDTIMEO,
                    reinterpret_cast<char*>(&originalTimeout), &optionSize) == SOCKET_ERROR) return false;

                BeginControllerExchange(cmd, connection, static_cast<int>(deadline - GetTickCount64()));
                length = static_cast<int>(BuildRequestBuffer(cmd, exchangeRequestId, buffer, sizeof(buffer)));
                if (!length) return false;
                int sentTotal = 0;
                while (sentTotal < length) {
                    const ULONGLONG now = GetTickCount64();
                    if (now >= deadline) break;
                    const DWORD timeout = static_cast<DWORD>(deadline - now);
                    if (setsockopt(socket, SOL_SOCKET, SO_SNDTIMEO,
                        reinterpret_cast<const char*>(&timeout), sizeof(timeout)) == SOCKET_ERROR) break;
                    const int sent = send(socket, reinterpret_cast<const char*>(buffer) + sentTotal, length - sentTotal, 0);
                    if (sent <= 0) break;
                    sentTotal += sent;
                }
                const bool restored = setsockopt(socket, SOL_SOCKET, SO_SNDTIMEO,
                    reinterpret_cast<const char*>(&originalTimeout), sizeof(originalTimeout)) != SOCKET_ERROR;
                // Незавершённый кадр нельзя продолжить кадром следующей команды.
                if (!restored || (sentTotal > 0 && sentTotal < length)) shutdown(socket, SD_BOTH);
                if (!restored || sentTotal != length) return false;
            } finally { Monitor::Exit(sendGate); }
        } finally { Monitor::Exit(receiveGate); }

        while (GetCommandConnection(socket) == connection) {
            const ULONGLONG now = GetTickCount64();
            if (now >= deadline) break;
            CommandResponse candidate{};
            cli::array<System::Byte>^ rawCandidate = nullptr;
            if (!ReceiveResponse(candidate, socket, connection, static_cast<int>(deadline - now), rawCandidate)) continue;
            if (GetTickCount64() >= deadline) break;
            if (candidate.commandType != cmd.commandType || candidate.commandCode != cmd.commandCode) continue;
            if (candidate.status != CmdStatus::OK) return false;
            // Поздний ответ группы 5/6 имеет тот же код команды, но другую группу.
            if (!MatchesDefrostGroupResponse(cmd, candidate)) continue;
            response = candidate;
            return true;
        }
    } finally { Monitor::Exit(commandPipelineGate); }
    return false;
}

bool ProjectServerW::DataForm::GetDefrostGroup(uint8_t groupId, uint8_t page, uint8_t* outData, uint8_t outCapacity, uint8_t* outLength) {
    if (clientSocket == INVALID_SOCKET || outData == nullptr || outLength == nullptr) return false;
    Command cmd = CreateRequestCommandDefrostGetGroup(groupId, page);
    CommandResponse response;
    const bool received = groupId == 7u ? RequestPlateauGroup(cmd, response)
        : SendCommandAndWaitResponse(cmd, response, "GET_DEFROST_GROUP");
    if (!received || response.status != CmdStatus::OK) return false;
    if (response.dataLength < 2) return false;
    uint8_t payloadLen = (uint8_t)(response.dataLength - 2);
    const uint8_t expectedPayloadLen =
        (groupId == 5u) ? DEFROST_GROUP5_PAYLOAD_SIZE :
        (groupId == 6u) ? DEFROST_GROUP6_PAYLOAD_SIZE :
        (groupId == 7u) ? 80u : (groupId == 8u) ? 21u : 0u;
    if (expectedPayloadLen != 0u && payloadLen != expectedPayloadLen) {
        GlobalLogger::LogMessage(String::Format(
            "Warning: GET_DEFROST_GROUP({0}) payload rejected: got {1} bytes, expected exactly {2}",
            (int)groupId, (int)payloadLen, (int)expectedPayloadLen));
        return false;
    }
    if (payloadLen > outCapacity) return false;
    memcpy(outData, &response.data[2], payloadLen);
    *outLength = payloadLen;
    return true;
}

bool ProjectServerW::DataForm::GetAlarmFlags(AlarmFlagsPayload* outFlags) {
    if (clientSocket == INVALID_SOCKET || outFlags == nullptr) return false;
    Command cmd = CreateRequestCommandGetAlarmFlags();
    CommandResponse response;
    if (!SendCommandAndWaitResponse(cmd, response, "GET_ALARM_FLAGS") || response.status != CmdStatus::OK) return false;
    return ParseAlarmFlagsResponse(response, outFlags);
}

void ProjectServerW::DataForm::ScheduleSensorDiagPoll() {
    if (unifiedEvents || buttonEventsPending || !WaitControllerExchange(0) || sensorDiagUnsupported || sensorDiagInProgress || !startupSequenceCompleted) return;
    if (clientSocket == INVALID_SOCKET) return;
    DateTime now = DateTime::Now;
    if (lastSensorDiagTime == DateTime::MinValue) {
        lastSensorDiagTime = now;
        return;
    }
    if (now.Subtract(lastSensorDiagTime).TotalSeconds < 60.0) return;
    sensorDiagInProgress = true;
    sensorDiagLogTimedOut = false;
    try {
        // Продолжаем в UI без ожидания ответа; PollSensorDiag сначала дождётся лога алгоритма.
        this->BeginInvoke(gcnew MethodInvoker(this, &DataForm::PollSensorDiag));
    }
    catch (Exception^ ex) {
        sensorDiagInProgress = false;
        GlobalLogger::LogMessage("Warning: ScheduleSensorDiagPoll failed: " + ex->Message);
    }
}

/*
 * Отменяет запланированную диагностику и одноразовый таймер в UI-потоке.
 * Параметров и результата нет. Уже поставленный BeginInvoke станет пустой операцией.
 * Вызывается перед запуском нового соединения, при потере связи и закрытии формы.
 */
void ProjectServerW::DataForm::CancelSensorDiagPoll() {
    if (sensorDiagLogTimer != nullptr) sensorDiagLogTimer->Stop();
    sensorDiagInProgress = false;
    sensorDiagLogTimedOut = false;
}

/*
 * Завершает ожидание потерянного лога через 1 с. sender/e — стандартные параметры Timer.Tick.
 * Таймер одноразовый: останавливаем до отправки. Флаг таймаута разрешает диагностику,
 * даже если pendingRow ещё не дополнена логом; её данные остаются без подстановок.
 */
void ProjectServerW::DataForm::OnSensorDiagLogTimeout(System::Object^ sender, System::EventArgs^ e) {
    sensorDiagLogTimer->Stop();
    if (!sensorDiagInProgress) return;
    sensorDiagLogTimedOut = true;
    PollSensorDiag();
}

/*
 * Отправляет GET_SENSOR_DIAG из UI-потока без ожидания ответа; параметров и результата нет.
 * commandPipelineGate согласует отправку с обычными командами. Если он занят другим
 * потоком, запрос пропускается: фоновая диагностика не должна задерживать телеметрию.
 * Пришедший ответ отдельно маршрутизируется в HandleSensorDiagResponse.
 */
void ProjectServerW::DataForm::PollSensorDiag() {
    // Все входы выполняются в UI: продолжение после телеметрии, приём лога и Timer.Tick.
    // До DATA_OK контроллер ещё не отправлял лог. Поэтому очередь TCP/sendGate сама по себе
    // не защищает RS-485: не занимаем линию диагностикой, пока строка ждёт этот лог.
    if (!sensorDiagInProgress) return; // отложенный вызов отменён при смене соединения
    if (isFormClosingNow || IsDisposed || Disposing || !startupSequenceCompleted ||
        clientSocket == INVALID_SOCKET || sensorDiagUnsupported || unifiedEvents) {
        CancelSensorDiagPoll();
        return;
    }
    if (pendingRowWrkBit && !sensorDiagLogTimedOut) {
        if (!sensorDiagLogTimer->Enabled) sensorDiagLogTimer->Start();
        return; // флаг занятости сохраняем до получения лога либо одноразового таймаута
    }
    try {
        // UI также добавляет строки телеметрии и выполняет таймер SEND_STATE.
        // Поэтому здесь нельзя синхронно ждать диагностический ответ.
        if (!System::Threading::Monitor::TryEnter(commandPipelineGate)) return;
        try {
            // Отсчитываем минуту до следующей попытки, в том числе при ошибке отправки,
            // чтобы недоступный контроллер не вызывал непрерывный поток запросов.
            lastSensorDiagTime = DateTime::Now;
            Command cmd = CreateRequestCommandGetSensorDiag();
            SendCommand(cmd, "GET_SENSOR_DIAG");
        }
        finally { System::Threading::Monitor::Exit(commandPipelineGate); }
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Warning: PollSensorDiag failed: " + ex->Message);
    }
    // Ответ диагностики по-прежнему приходит асинхронно; блокирующего ожидания нет.
    // При занятом commandPipelineGate следующая телеметрия повторит планирование.
    finally { CancelSensorDiagPoll(); }
}

/*
 * Обрабатывает диагностический ответ в UI-потоке через BeginInvoke.
 * packet — внутренний кадр ответа без префикса AA 55, включая заголовок и CRC.
 * Метод ничего не возвращает: корректный ответ передаёт журналированию, которое
 * записывает только интервалы со сбоями. INVALID_CODE отключает дальнейший опрос
 * до сброса состояния при переподключении. Некорректный кадр не используется.
 */
void ProjectServerW::DataForm::HandleSensorDiagResponse(cli::array<System::Byte>^ packet) {
    if (IsDisposed || Disposing || packet == nullptr || packet->Length == 0) return;
    // На время разбора фиксируем управляемый массив: сборщик мусора не должен
    // перемещать его, пока ParseResponseBuffer читает данные через обычный указатель.
    pin_ptr<System::Byte> pinned = &packet[0];
    CommandResponse response{};
    if (!ParseResponseBuffer(reinterpret_cast<const uint8_t*>(pinned),
                             static_cast<size_t>(packet->Length), response)) return;
    if (response.status == CmdStatus::OK) {
        LogSensorDiag(response.data, response.dataLength);
    }
    else if (response.status == CmdStatus::INVALID_CODE) {
        sensorDiagUnsupported = true;
        GlobalLogger::LogMessage("Warning: GET_SENSOR_DIAG is unsupported by controller");
    }
}

void ProjectServerW::DataForm::LogSensorDiag(const uint8_t* data, int length) {
    if (data == nullptr || length != SENSOR_DIAG_PAYLOAD_SIZE) {
        GlobalLogger::LogMessage(String::Format(
            "Warning: GET_SENSOR_DIAG: длина ответа {0}, ожидалось {1}", length, (int)SENSOR_DIAG_PAYLOAD_SIZE));
        return;
    }
    static const wchar_t* const kCatNames[SENSOR_DIAG_CAT_COUNT] = {
        L"нет ответа", L"поздний ответ", L"оборван кадр", L"ошибка UART",
        L"короткий кадр", L"CRC", L"чужой адрес/код", L"сбой передачи"
    };
    uint16_t periodSec = 0;
    memcpy(&periodSec, data, 2);
    const uint8_t* dev = data + 2;
    const uint8_t* snap = dev + SENSOR_DIAG_DEVICE_COUNT * (SENSOR_DIAG_CAT_COUNT + 2);

    System::Text::StringBuilder^ sb = gcnew System::Text::StringBuilder();
    bool anyFail = false;
    for (int i = 0; i < SENSOR_DIAG_DEVICE_COUNT; ++i) {
        const uint8_t* d = dev + i * (SENSOR_DIAG_CAT_COUNT + 2);
        const uint8_t ok = d[SENSOR_DIAG_CAT_COUNT];
        const uint8_t maxLatOk = d[SENSOR_DIAG_CAT_COUNT + 1];
        String^ name = (i == SENSOR_DIAG_DEVICE_COUNT - 1) ? "IO" : ("T" + i.ToString());
        System::Text::StringBuilder^ fails = gcnew System::Text::StringBuilder();
        for (int c = 0; c < SENSOR_DIAG_CAT_COUNT; ++c) {
            if (d[c] == 0) continue;
            if (fails->Length > 0) fails->Append(", ");
            fails->Append(gcnew String(kCatNames[c]))->Append(" ")->Append(d[c]);
        }
        if (fails->Length > 0) anyFail = true;
        sb->AppendFormat("\n  {0}: ok {1}, макс. задержка {2} мс{3}", name, ok, maxLatOk,
            (fails->Length > 0) ? ("; сбои: " + fails->ToString()) : "");
    }
    if (!anyFail) return;

    const uint8_t snapIndex = snap[0];
    if (snapIndex < SENSOR_DIAG_DEVICE_COUNT) {
        const uint8_t snapCat = snap[1];
        const uint8_t snapLen = snap[2];
        String^ name = (snapIndex == SENSOR_DIAG_DEVICE_COUNT - 1) ? "IO" : ("T" + ((int)snapIndex).ToString());
        String^ catName = (snapCat < SENSOR_DIAG_CAT_COUNT) ? gcnew String(kCatNames[snapCat]) : snapCat.ToString();
        const int shown = System::Math::Min((int)snapLen, (int)SENSOR_DIAG_SNAPSHOT_BYTES);
        System::Text::StringBuilder^ hex = gcnew System::Text::StringBuilder();
        for (int b = 0; b < shown; ++b) {
            if (b != 0) hex->Append(" ");
            hex->Append(snap[5 + b].ToString("X2"));
        }
        sb->AppendFormat("\n  Последний сбой: {0}, {1}, принято {2} байт, UART ErrorCode 0x{3:X2}, задержка {4} мс, кадр: {5}",
            name, catName, snapLen, snap[3], snap[4], (shown > 0) ? hex->ToString() : "-");
    }
    GlobalLogger::LogMessage(String::Format("Диагностика приёма датчиков за {0} с:", periodSec) + sb->ToString());
}

void ProjectServerW::DataForm::EnsureEquipmentAlarmGridColumns() {
    if (dataGridEquipmentAlarm == nullptr || dataGridEquipmentAlarm->IsDisposed) return;
    if (dataGridEquipmentAlarm->Columns->Count > 0) return;

    dataGridEquipmentAlarm->Columns->Add("EquipmentName", "Оборудование");
    dataGridEquipmentAlarm->Columns->Add("AlarmDescription", "Описание аварии");
    dataGridEquipmentAlarm->AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode::Fill;
    dataGridEquipmentAlarm->AllowUserToAddRows = false;
    dataGridEquipmentAlarm->ReadOnly = true;
}

void ProjectServerW::DataForm::PopulateEquipmentAlarmGrid(uint16_t deviceFlags, uint16_t sensorFlags) {
    if (dataGridEquipmentAlarm == nullptr || dataGridEquipmentAlarm->IsDisposed) return;
    EnsureEquipmentAlarmGridColumns();
    dataGridEquipmentAlarm->Rows->Clear();

    // Биты 0..8: контролируемые устройства в Device_AlarmFlags.
    cli::array<String^>^ deviceNames = gcnew cli::array<String^> {
        "Вентилятор левый 1", "Вентилятор левый 2",
        "Вентилятор правый 1", "Вентилятор правый 2",
        "ТЭН левый 1", "ТЭН левый 2",
        "ТЭН правый 1", "ТЭН правый 2",
        "Вытяжной вентилятор"
    };
    for (int bit = 0; bit < deviceNames->Length; bit++) {
        if ((deviceFlags & (1u << bit)) != 0) {
            dataGridEquipmentAlarm->Rows->Add(
                deviceNames[bit],
                "Нет подтверждения включения (рассогласование выход/вход).");
        }
    }

    // Специальные биты аварии ворот в Device_AlarmFlags.
    // bit9  - программная авария ворот (нет сигнала концевика в течение 15 секунд движения),
    // bit10 - аппаратная авария ворот (активен вход Gate_Alarm модуля IO).
    if ((deviceFlags & (1u << 9)) != 0) {
        dataGridEquipmentAlarm->Rows->Add(
            "Ворота",
            "Программная авария: нет сигнала концевика за 15 секунд движения.");
    }
    if ((deviceFlags & (1u << 10)) != 0) {
        dataGridEquipmentAlarm->Rows->Add(
            "Ворота",
            "Аппаратная авария: активен вход Gate_Alarm модуля ввода-вывода.");
    }
    if ((deviceFlags & (1u << 11)) != 0) {
        dataGridEquipmentAlarm->Rows->Add(
            "Заслонка вытяжки",
            "Нет подтверждения конечного положения Air_Close за 180 секунд.");
    }

    // Device_AlarmFlags бит 13/14: T-переход вверх — выпадение датчика продукта из изделия.
    if ((deviceFlags & (1u << 13)) != 0) {
        dataGridEquipmentAlarm->Rows->Add(
            "Датчик T продукт левый",
            "Выпадение датчика из продукта.");
    }
    if ((deviceFlags & (1u << 14)) != 0) {
        dataGridEquipmentAlarm->Rows->Add(
            "Датчик T продукт правый",
            "Выпадение датчика из продукта.");
    }

    // Биты 0..6: аварии температурных каналов и IO-модуля в Sensor_AlarmFlags.
    cli::array<String^>^ sensorNames = gcnew cli::array<String^> {
        "Датчик T дефрост левый",
        "Датчик T дефрост правый",
        "Датчик T дефрост центр",
        "Датчик T продукт левый",
        "Датчик T продукт правый",
        "Датчик T корпус",
        "Модуль ввода-вывода"
    };
    for (int bit = 0; bit < sensorNames->Length; bit++) {
        if ((sensorFlags & (1u << bit)) != 0) {
            dataGridEquipmentAlarm->Rows->Add(
                sensorNames[bit],
                "Зафиксирована авария датчика (избыточные выбросы/помехи).");
        }
    }

    // Sensor_AlarmFlags бит 8/9: T-переход вниз датчиков продукта 3/4 (установка в продукт).
    if ((sensorFlags & (1u << 8)) != 0) {
        dataGridEquipmentAlarm->Rows->Add(
            "Датчик T продукт левый",
            "Авария датчика по T-переходу вниз.");
    }
    if ((sensorFlags & (1u << 9)) != 0) {
        dataGridEquipmentAlarm->Rows->Add(
            "Датчик T продукт правый",
            "Авария датчика по T-переходу вниз.");
    }

    if (dataGridEquipmentAlarm->Rows->Count == 0) {
        dataGridEquipmentAlarm->Rows->Add("Нет активных аварий", "-");
    }
}

bool ProjectServerW::DataForm::SetDefrostGroup(uint8_t groupId, const uint8_t* payload, uint8_t payloadLen) {
    if (clientSocket == INVALID_SOCKET || payload == nullptr) return false;
    Command cmd = CreateConfigCommandSetDefrostGroup(groupId, payload, payloadLen);
    if (cmd.dataLength == 0) return false;
    CommandResponse response;
    const bool ok = SendCommandAndWaitResponse(cmd, response, "SET_DEFROST_GROUP");
    if (!ok || response.status != CmdStatus::OK) {
        // Детальный лог только для групп, которые реально пишем из UI.
        if (groupId == 5 || groupId == 6) {
            const char* statusName = GetStatusName(response.status);
            GlobalLogger::LogMessage(String::Format(
                "Ошибка при приёме ответа SET_DEFROST_GROUP(group={0}): status=0x{1:X2} ({2}), payloadLen={3}",
                groupId,
                response.status,
                gcnew String(statusName),
                response.dataLength));
        }
        return false;
    }

    if ((groupId == 5 || groupId == 6) && response.dataLength != 0) {
        GlobalLogger::LogMessage(String::Format(
            "Предупреждение: SET_DEFROST_GROUP(group={0}) вернул неожиданный payloadLen={1} при status=OK",
            groupId,
            response.dataLength));
    }
    return true;
}

bool ProjectServerW::DataForm::LoadDefrostDefaultsOnController() {
    if (clientSocket == INVALID_SOCKET) return false;
    Command cmd = CreateConfigCommand(CmdConfig::LOAD_DEFROST_DEFAULTS);
    CommandResponse response;
    const bool ok = SendCommandAndWaitResponse(cmd, response, "LOAD_DEFROST_DEFAULTS");
    if (!ok || response.status != CmdStatus::OK) {
        const char* statusName = GetStatusName(response.status);
        GlobalLogger::LogMessage(String::Format(
            "Ошибка LOAD_DEFROST_DEFAULTS: ok={0}, status=0x{1:X2} ({2}). "
            "Нужна прошивка контроллера >= 2.7.0.",
            ok ? "true" : "false",
            response.status,
            gcnew String(statusName)));
        return false;
    }
    return true;
}

void ProjectServerW::DataForm::SendCommandInfoRequest() {
    // Почему: это аудит обработки команд, а не "состояние устройства" (телеметрия).
    // Ожидается, что прошивка запоминает последнюю принятую команду и отдаёт её по этому запросу.
    Command cmd = CreateRequestCommand(CmdRequest::GET_CMD_INFO);
    CommandResponse response;

    const DateTime requestTime = DateTime::Now;
    bool received = false;

    // Делаем пару попыток: прошивка может быть занята сразу после переподключения/старта.
    for (int attempt = 0; attempt < 2; attempt++) {
        if (SendCommandAndWaitResponse(cmd, response, "GET_CMD_INFO")) {
            received = true;
            break;
        }
        if (response.status != CmdStatus::TIMEOUT) {
            break;
        }
    }

    if (received) {
        return;
    }

    const bool telemetryRecent = hasTelemetry && lastTelemetryTime != DateTime::MinValue &&
        DateTime::Now.Subtract(lastTelemetryTime).TotalSeconds < 5;

    if (telemetryRecent) {
        GlobalLogger::LogMessage("Warning: GET_CMD_INFO: no response, but telemetry is still arriving (firmware may not be ready to answer yet)");
        if (Label_Commands != nullptr && !Label_Commands->IsDisposed) {
            Label_Commands->Text = "[!] GET_CMD_INFO: нет ответа, но телеметрия идёт (прошивка может быть не готова)";
            Label_Commands->ForeColor = System::Drawing::Color::Orange;
        }
        return;
    }

    TimeSpan waited = DateTime::Now.Subtract(requestTime);
    GlobalLogger::LogMessage(String::Format(
        "Warning: GET_CMD_INFO: no response for {0:F1}s; device may be OFF and the connection can be breaking",
        waited.TotalSeconds));
    if (Label_Commands != nullptr && !Label_Commands->IsDisposed) {
        Label_Commands->Text = "[!] GET_CMD_INFO: нет ответа (возможно устройство выключено)";
        Label_Commands->ForeColor = System::Drawing::Color::Orange;
    }
}

void ProjectServerW::DataForm::ScheduleCommandInfoProbe(System::String^ reason) {
    // Почему: если ответ отброшен или истёк таймаут — спрашиваем устройство, что оно приняло/обработало последним.
    // Защищаемся от рекурсии и засорения лога.
    try {
        if (this == nullptr || this->IsDisposed || this->Disposing || !this->IsHandleCreated) {
            return;
        }

        if (cmdInfoProbeInProgress) {
            return;
        }

        DateTime now = DateTime::Now;
        if (lastCmdInfoProbeTime != DateTime::MinValue) {
            TimeSpan since = now.Subtract(lastCmdInfoProbeTime);
            if (since.TotalSeconds < 2) {
                return;
            }
        }
        lastCmdInfoProbeTime = now;

        GlobalLogger::LogMessage("Information: Scheduling GET_CMD_INFO probe. Reason: " + (reason != nullptr ? reason : ""));

        if (this->InvokeRequired) {
            this->BeginInvoke(gcnew MethodInvoker(this, &DataForm::ExecuteCommandInfoProbe));
        }
        else {
            ExecuteCommandInfoProbe();
        }
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Error: Exception in ScheduleCommandInfoProbe: " + ex->Message);
    }
}

void ProjectServerW::DataForm::ExecuteCommandInfoProbe() {
    // Почему: выполняем probe в UI-потоке; внутри синхронное ожидание ответа на команду.
    if (cmdInfoProbeInProgress) {
        return;
    }

    cmdInfoProbeInProgress = true;
    try {
        SendCommandInfoRequest();
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Error: Exception in ExecuteCommandInfoProbe: " + ex->ToString());
    }
    finally {
        cmdInfoProbeInProgress = false;
    }
}

// Вспомогательный метод для обновления label_Version из UI потока
void ProjectServerW::DataForm::UpdateVersionLabelInternal() {
    if (label_Version != nullptr && !label_Version->IsDisposed) {
        label_Version->Text = pendingVersion;
    }
}

// Обработка полученного ответа
void ProjectServerW::DataForm::ProcessResponse(const CommandResponse& response) {
    try {
        // Получаем имя команды и статус
        const char* statusName = GetStatusName(response.status);
        const wchar_t* statusDescription = GetStatusDescription(response.status);
        Command responseCmd{};
        responseCmd.commandType = response.commandType;
        responseCmd.commandCode = response.commandCode;
        const char* responseCmdName = GetCommandName(responseCmd);
        const char* responseCmdTypeName = GetCommandTypeName(response.commandType);

        // Формируем сообщение о результате выполнения команды
        String^ message;

        if (response.status == CmdStatus::OK) {
            if (response.commandType == CmdType::PROG_CONTROL && response.commandCode == CmdProgControl::START)
                ApplyConfirmedStart();
            message = String::Format(
                "[OK] Команда Type=0x{0:X2} ({1}), Code=0x{2:X2} ({3}) успешно выполнена"
                "\nСтатус: 0x{4:X2} ({5}) - {6}",
                response.commandType, gcnew String(responseCmdTypeName),
                response.commandCode, gcnew String(responseCmdName),
                response.status, gcnew String(statusName), gcnew String(statusDescription));

            // Если есть данные в ответе (для команд REQUEST)
            if (response.dataLength > 0) {
                // Обрабатываем данные в зависимости от типа команды
                if (response.commandType == CmdType::REQUEST) {
                    switch (response.commandCode) {
                    case CmdRequest::GET_CMD_INFO: {
                        // Ожидаемый payload (контракт прошивки):
                        // [0] lastCmdType (uint8)
                        // [1] lastCmdCode (uint8)
                        // [2..3] lastCmdDeviceTimeSeconds (uint16, те же единицы, что и telemetry MSGQUEUE_OBJ_t.Time)
                        // [4] ackSent (uint8, 0/1)
                        // [5] lastCmdStatus (uint8, CmdStatus)
                        if (response.dataLength >= 6) {
                            const uint8_t lastCmdType = response.data[0];
                            const uint8_t lastCmdCode = response.data[1];
                            uint16_t lastCmdSeconds = 0;
                            memcpy(&lastCmdSeconds, &response.data[2], 2);
                            const uint8_t ackSent = response.data[4];
                            const uint8_t lastCmdStatus = response.data[5];
                            Command lastCmd{};
                            lastCmd.commandType = lastCmdType;
                            lastCmd.commandCode = lastCmdCode;
                            const char* lastCmdName = GetCommandName(lastCmd);
                            const char* lastCmdTypeName = GetCommandTypeName(lastCmdType);
                            const char* lastStatusName = GetStatusName(lastCmdStatus);
                            const wchar_t* lastStatusDescription = GetStatusDescription(lastCmdStatus);

                            // Почему: время устройства относительное; привязываем к реальному времени по последней метке телеметрии.
                            // Это оценка; предполагается, что телеметрия и обработчик команд используют одну временную базу.
                            DateTime approxWallTime = DateTime::MinValue;
                            if (hasTelemetry && lastTelemetryTime != DateTime::MinValue) {
                                uint16_t cur = lastTelemetryDeviceSeconds;
                                uint16_t prev = lastCmdSeconds;
                                int delta = static_cast<int>(cur) - static_cast<int>(prev);
                                if (delta < 0) {
                                    // Обрабатываем переполнение uint16 (счётчик секунд устройства).
                                    delta += 65536;
                                }
                                approxWallTime = lastTelemetryTime.Subtract(TimeSpan::FromSeconds(delta));
                            }

                            message += String::Format(
                                "\nПоследняя команда (устройство): Type=0x{0:X2} ({1}), Code=0x{2:X2} ({3})"
                                "\nВремя устройства: {4} сек"
                                "\nACK отправлен: {5}"
                                "\nСтатус обработки: 0x{6:X2} ({7}) - {8}",
                                lastCmdType, gcnew String(lastCmdTypeName),
                                lastCmdCode, gcnew String(lastCmdName),
                                lastCmdSeconds,
                                (ackSent != 0 ? "ДА" : "НЕТ"),
                                lastCmdStatus, gcnew String(lastStatusName), gcnew String(lastStatusDescription));

                            if (approxWallTime != DateTime::MinValue) {
                                message += "\nПримерное реальное время приёма: " + approxWallTime.ToString("yyyy-MM-dd HH:mm:ss");
                            }
                        }
                        else {
                            message += "\nGET_CMD_INFO: недостаточно данных ответа";
                        }
                        break;
                    }
                    case CmdRequest::GET_VERSION: {
                        // Получаем версию (строка)
                        String^ version = gcnew String(
                            reinterpret_cast<const char*>(response.data),
                            0, static_cast<int>(response.dataLength), System::Text::Encoding::ASCII);
                        message += "\nВерсия прошивки: " + version;
                        break;
                    }
                    case CmdRequest::GET_ALARM_FLAGS: {
                        AlarmFlagsPayload flags{};
                        if (ParseAlarmFlagsResponse(response, &flags)) {
                            PopulateEquipmentAlarmGrid(flags.deviceAlarmFlags, flags.sensorAlarmFlags);
                            message += String::Format(
                                "\nАварийные регистры:"
                                "\n  Устройства: 0x{0:X4}"
                                "\n  Датчики: 0x{1:X4}",
                                flags.deviceAlarmFlags,
                                flags.sensorAlarmFlags);
                        }
                        else {
                            message += "\nGET_ALARM_FLAGS: некорректная длина ответа";
                        }
                        break;
                    }
                    }
                }
            }

            // Отображаем успешный результат
            Label_Commands->Text = message;
            GlobalLogger::LogMessage(message);
        }
        else {
            // ===== ОБРАБОТКА ОШИБОК =====

            // Формируем детальное сообщение об ошибке
            message = String::Format(
                "[ОШИБКА] ОШИБКА выполнения команды\n\n"
                "Команда:\n"
                "  Тип: 0x{0:X2}\n"
                "  Код: 0x{1:X2}\n\n"
                "Статус ошибки:\n"
                "  Код: 0x{2:X2} ({3})\n\n"
                "Описание:\n"
                "  {4}",
                response.commandType,
                response.commandCode,
                response.status,
                gcnew String(statusName),
                gcnew String(statusDescription));

            // Добавляем специфичные для ошибки рекомендации
            String^ recommendation = "";
            switch (response.status) {
            case CmdStatus::CRC_ERROR:
                recommendation = "\n\nРекомендация:\n"
                    "  • Проверьте качество соединения\n"
                    "  • Проверьте экранирование кабеля\n"
                    "  • Уменьшите скорость передачи данных";
                break;

            case CmdStatus::INVALID_TYPE:
            case CmdStatus::INVALID_CODE:
                recommendation = "\n\nРекомендация:\n"
                    "  • Обновите прошивку контроллера\n"
                    "  • Проверьте совместимость версий\n"
                    "  • Убедитесь, что команда поддерживается";
                break;

            case CmdStatus::INVALID_LENGTH:
                recommendation = "\n\nРекомендация:\n"
                    "  • Проверьте параметры команды\n"
                    "  • Команда может требовать другой набор данных";
                break;

            case CmdStatus::EXECUTION_ERROR:
                recommendation = "\n\nРекомендация:\n"
                    "  • Проверьте текущее состояние контроллера\n"
                    "  • Команда может быть недоступна в текущем режиме\n"
                    "  • Проверьте наличие необходимых условий для выполнения\n"
                    "  • Попробуйте выполнить команду позже";
                break;

            case CmdStatus::TIMEOUT:
                recommendation = "\n\nРекомендация:\n"
                    "  • Команда требует длительного выполнения\n"
                    "  • Увеличьте таймаут ожидания\n"
                    "  • Проверьте, не занят ли контроллер другой операцией";
                break;

            case CmdStatus::UNKNOWN_ERROR:
                recommendation = "\n\nРекомендация:\n"
                    "  • Перезагрузите контроллер\n"
                    "  • Проверьте журнал ошибок контроллера\n"
                    "  • Обратитесь в техническую поддержку";
                break;
            }

            message += recommendation;

            // Отображаем сообщение об ошибке
            Label_Commands->Text = "[ОШИБКА] " + gcnew String(statusDescription);
            Label_Commands->ForeColor = System::Drawing::Color::Red;

            MessageBox::Show(message, "Ошибка выполнения команды",
                MessageBoxButtons::OK, MessageBoxIcon::Error);
            GlobalLogger::LogMessage(message);

            // Восстанавливаем цвет текста через 3 секунды с помощью таймера
            System::Windows::Forms::Timer^ colorTimer = gcnew System::Windows::Forms::Timer();
            colorTimer->Interval = 3000;
            colorTimer->Tick += gcnew EventHandler(this, &DataForm::RestoreLabelCommandsColor);
            colorTimer->Start();
        }
    }
    catch (Exception^ ex) {
        String^ errorMsg = "Исключение в ProcessResponse: " + ex->Message;
        MessageBox::Show(errorMsg, "Критическая ошибка",
            MessageBoxButtons::OK, MessageBoxIcon::Error);
        GlobalLogger::LogMessage(errorMsg);
    }
}

// Восстановление цвета Label_Commands (вызывается таймером)
void ProjectServerW::DataForm::RestoreLabelCommandsColor(System::Object^ sender, System::EventArgs^ e) {
    try {
        // Останавливаем таймер
        System::Windows::Forms::Timer^ timer = safe_cast<System::Windows::Forms::Timer^>(sender);
        timer->Stop();
        timer->Tick -= gcnew EventHandler(this, &DataForm::RestoreLabelCommandsColor);

        // Восстанавливаем цвет
        Label_Commands->ForeColor = System::Drawing::SystemColors::ControlText;
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Error in RestoreLabelCommandsColor: " + ex->Message);
    }
}

// Отправка команды и ожидание ответа
bool ProjectServerW::DataForm::SendCommandAndWaitResponse(
    const Command& cmd, CommandResponse& response, System::String^ commandName) {

    try {
        System::Threading::Monitor::Enter(commandPipelineGate);   // Входим в мьютекс синхронизации команд
        try {
            const SOCKET socket = clientSocket;
            response.commandType = cmd.commandType;
            response.commandCode = cmd.commandCode;
            response.status = CmdStatus::EXECUTION_ERROR;
            response.dataLength = 0;
            Object^ connection = GetCommandConnection(socket);
            if (commandName == nullptr) commandName = gcnew String(GetCommandName(cmd));
            if (connection == nullptr || !SendCommand(cmd, commandName, socket, connection)) {
                GlobalLogger::LogMessage("Ошибка: Не удалось отправить команду");   // Логируем ошибку
                return false;
            }

            // Ждём ответ с совпадающим Type/Code. Кадры из очереди, не относящиеся к текущей команде (в т.ч. запоздалые
            // ответы после таймаута предыдущей сессии), отбрасываются с логом — в очередь не возвращаются.
            // Таймаут ожидания ответа на команду.
            // Для GET_DEFROST_GROUP нужен больший таймаут из-за объёма ответа.
            const int defaultTimeoutMs = 1000;
            const bool isGetDefrostGroup =
                (cmd.commandType == CmdType::REQUEST && cmd.commandCode == CmdRequest::GET_DEFROST_GROUP);
            const bool isGetAlarmFlags =
                (cmd.commandType == CmdType::REQUEST && cmd.commandCode == CmdRequest::GET_ALARM_FLAGS);
            const bool isSetDefrostGroup =
                (cmd.commandType == CmdType::CONFIGURATION && cmd.commandCode == CmdConfig::SET_DEFROST_GROUP);
            // ACK после синхронной записи EEPROM (~130 байт по I2C) — 100 мс мало.
            const bool isLoadDefrostDefaults =
                (cmd.commandType == CmdType::CONFIGURATION && cmd.commandCode == CmdConfig::LOAD_DEFROST_DEFAULTS);
            const bool isProgControl = (cmd.commandType == CmdType::PROG_CONTROL);
            // Фоновый ежеминутный запрос: разбирает и логирует вызывающий, общий ProcessResponse не нужен.
            const bool isSensorDiag =
                (cmd.commandType == CmdType::REQUEST && (cmd.commandCode == CmdRequest::GET_SENSOR_DIAG || IsEventCommand(cmd.commandCode)));
            // На переподключении GET_VERSION и SET_INTERVAL проходят через тот же мост,
            // что и запросы параметров. Даём им тот же бюджет ответа.
            const bool isStartupCommand =
                (cmd.commandType == CmdType::REQUEST && cmd.commandCode == CmdRequest::GET_VERSION) ||
                (cmd.commandType == CmdType::CONFIGURATION && cmd.commandCode == CmdConfig::SET_INTERVAL);
            const int totalTimeoutMs =
                (isStartupCommand || isGetDefrostGroup || isGetAlarmFlags || isSetDefrostGroup || isLoadDefrostDefaults || isSensorDiag) ? 1000 :
                (isProgControl ? 1000 : defaultTimeoutMs);
            const ULONGLONG deadline = GetTickCount64() + totalTimeoutMs;
            while (true) {
                if (GetCommandConnection(socket) != connection) {
                    GlobalLogger::LogMessage("Предупреждение: Соединение сменилось во время ожидания ответа на " + commandName);
                    return false;
                }
                const ULONGLONG now = GetTickCount64();
                if (now >= deadline) {
                    response.status = CmdStatus::TIMEOUT;
                    GlobalLogger::LogMessage(String::Format(   // Логируем ошибку
                        "Ошибка: Не получен ответ от контроллера (Type=0x{0:X2}, Code=0x{1:X2}, timeoutMs={2})",
                        cmd.commandType, cmd.commandCode, totalTimeoutMs));   // Логируем ошибку
                    return false;   // Возвращаем false
                }

                CommandResponse candidate{};   // Полученный ответ будет в этой переменной
                cli::array<System::Byte>^ rawCandidate = nullptr; // Массив байтов для хранения ответа
                if (!ReceiveResponse(candidate, socket, connection, static_cast<int>(deadline - now), rawCandidate)) { // Получаем ответ от контроллера
                    continue;   // Продолжаем ждать ответ
                }

                if (candidate.commandType != cmd.commandType || candidate.commandCode != cmd.commandCode) { // Если ответ не соответствует команде (тип или код)
                    String^ hex = "";   // Строка в шестнадцатеричном формате
                    if (rawCandidate != nullptr && rawCandidate->Length > 0) {
                        System::Text::StringBuilder^ sb = gcnew System::Text::StringBuilder(rawCandidate->Length * 3);   // Создаём StringBuilder для хранения шестнадцатеричного представления
                        for (int i = 0; i < rawCandidate->Length; i++) {
                            if (i != 0) sb->Append(" ");   // Добавляем пробел между байтами
                            sb->Append(rawCandidate[i].ToString("X2"));   // Добавляем байт в шестнадцатеричном формате
                        }
                        hex = sb->ToString();   // Преобразуем StringBuilder в строку
                    }
                    GlobalLogger::LogMessage(String::Format(
                        "Предупреждение: Отброшен ответ, не подходящий текущей команде (ожидалось Type=0x{0:X2}, Code=0x{1:X2}; получено Type=0x{2:X2}, Code=0x{3:X2}; Raw={4})",
                        cmd.commandType, cmd.commandCode, candidate.commandType, candidate.commandCode, hex));
                    continue;   // Продолжаем ждать нужный ответ
                }

                if (isGetDefrostGroup && candidate.status == CmdStatus::OK &&
                    !MatchesDefrostGroupResponse(cmd, candidate)) {
                    GlobalLogger::LogMessage(String::Format(
                        "Предупреждение: Отброшен ответ GET_DEFROST_GROUP без ожидаемой группы {0} и страницы {1}",
                        (int)cmd.data[0], (int)cmd.data[1]));
                    continue;
                }

                response = candidate;   // Устанавливаем полученный ответ
                break;
            }

        }
        finally {
            System::Threading::Monitor::Exit(commandPipelineGate);
        }
        // UI callbacks can Invoke onto a thread which itself needs this gate.
        // The network transaction is complete before touching UI/session state.
        const bool isSensorDiagResponse =
            (cmd.commandType == CmdType::REQUEST && (cmd.commandCode == CmdRequest::GET_SENSOR_DIAG || IsEventCommand(cmd.commandCode)));
        if (!isSensorDiagResponse) ProcessResponse(response);
        return (response.status == CmdStatus::OK);

    }
    catch (Exception^ ex) {
        String^ errorMsg = "Exception in SendCommandAndWaitResponse: " + ex->Message;
        MessageBox::Show(errorMsg);
        GlobalLogger::LogMessage(errorMsg);
        return false;
    }
}

// Перегрузка SendCommandAndWaitResponse без указания имени команды
bool ProjectServerW::DataForm::SendCommandAndWaitResponse(
    const Command& cmd, CommandResponse& response) {
    return SendCommandAndWaitResponse(cmd, response, nullptr);
}

System::Void ProjectServerW::DataForm::button_CMDINFO_Click(System::Object^ sender, System::EventArgs^ e) {
    try {
        SendCommandInfoRequest();
    }
    catch (Exception^ ex) {
        GlobalLogger::LogMessage("Error: Exception in button_CMDINFO_Click: " + ex->ToString());
    }
}


#include "PlateauSettings.inl"

// Сбрасывает только транспортное состояние опроса; очередь контроллера и ключи
// уже записанных событий не затрагиваются. Вызывается из UI при рестарте МК.
void ProjectServerW::DataForm::ResetButtonEventPolling() {
    if (buttonEventsUnsupported)
        GlobalLogger::LogMessage(L"Информация: перезапуск контроллера; повторно проверяем поддержку очереди физических кнопок");
    buttonEventsUnsupported=false;buttonEventsPending=false;
    moreEventsAfterAck=false;eventsAvailable=false;unifiedEvents=false;
    extendedButtonEvents = false;
    buttonEventsRequestTime=DateTime::MinValue;
}

/* Опрос очереди не блокирует UI и пропускается при занятой командной линии.
 * Таймаут снимает ожидание, но не удаляет события из RAM контроллера. */
void ProjectServerW::DataForm::PollButtonEvents(Object^,EventArgs^) {
    if (isFormClosingNow || IsDisposed || Disposing || !startupSequenceCompleted ||
        clientSocket==INVALID_SOCKET) return;
    if (buttonEventsSocket!=clientSocket) {
        buttonEventsSocket=clientSocket;buttonEventsUnsupported=false;buttonEventsPending=false;
    }
    if (sensorDiagInProgress || pendingRowWrkBit || !WaitControllerExchange(0)) return;
    if (!controllerRestartVersionPending && sendStateTimer != nullptr && hasTelemetry && lastTelemetryTime != DateTime::MinValue &&
        DateTime::Now.Subtract(lastTelemetryTime).TotalMilliseconds >= sendStateTimer->Interval) return;
    if (telemetryRequestTime != DateTime::MinValue &&
        DateTime::Now.Subtract(telemetryRequestTime).TotalMilliseconds < 1000) return;
    if (!controllerRestartVersionPending) {
        if (!hasTelemetry) return;
        if (unifiedEvents && !eventsAvailable) return;
        if (!unifiedEvents && (buttonEventsUnsupported ||
            DateTime::Now.Subtract(buttonEventsRequestTime).TotalSeconds < 30)) return;
    }
    if (!unifiedEvents && hasTelemetry && DateTime::Now.Subtract(lastTelemetryTime).TotalMilliseconds<700) return;
    if (buttonEventsPending) {
        if (DateTime::Now.Subtract(buttonEventsRequestTime).TotalSeconds < 2) return;
        buttonEventsPending = false;
        if (unifiedEvents) {
            // Отдаём канал очередному SEND_STATE. Его флаг снова разрешит чтение
            // даже при серии повреждённых ответов GET_EVENT/ACK_EVENT.
            eventsAvailable = false;
            return;
        }
    }
    if (!System::Threading::Monitor::TryEnter(commandPipelineGate)) return;
    try {
        // Читаем версию вне обработки телеметрии, когда завершён обмен логом.
        // Штатный GET_VERSION сам пишет версию в log.txt при успешном ответе.
        if (controllerRestartVersionPending) {
            controllerRestartVersionPending = false;
            SendVersionRequest();
            return;
        }
        Command cmd=CreateRequestCommand(unifiedEvents ? CmdRequest::GET_EVENT : CmdRequest::GET_BUTTON_EVENTS);cmd.dataLength=16;
        // Новый кандидат в каждом запросе: если МК перезагрузился без смены
        // TCP-сокета, новая очередь получит новый ключ и номера не столкнутся.
        auto proposedSession=Guid::NewGuid().ToByteArray();
        for(int i=0;i<16;++i)cmd.data[i]=proposedSession[i];
        // Расширенный запрос разрешён только после объявления поддержки контроллером.
        if (unifiedEvents && extendedButtonEvents) {
            cmd.data[16] = 1u;
            cmd.dataLength = 17u;
        }
        buttonEventsPending=SendCommand(cmd, unifiedEvents ? "GET_EVENT" : "GET_BUTTON_EVENTS");
        buttonEventsRequestTime=DateTime::Now;
    } finally {System::Threading::Monitor::Exit(commandPipelineGate);}
}

// Разбираем только уже проверенный по CRC ответ. Смещения совпадают с SensorEventDetail.
static uint32_t EventWord(const uint8_t* bytes) {
    uint32_t value;
    memcpy(&value,bytes,sizeof(value));
    return value;
}

static String^ DescribeSensorEvent(uint8_t kind, const uint8_t* info) {
    String^ sensor = info[0]==6 ? "IO" : String::Format("T{0}",(int)info[0]);
    String^ source = String::Format(L"{0} (адрес 0x{1:X2}, функция 0x{2:X2})",sensor,(int)info[1],(int)info[2]);
    if (kind==4)
        return String::Format(L"{0}: связь восстановлена, неудачных попыток {1}, длительность {2} с",
            source,EventWord(info+10),EventWord(info+14));
    auto reasons = gcnew cli::array<String^>{L"нет ответа",L"поздний ответ",L"незавершённый кадр",L"ошибка UART",
        L"короткий кадр",L"ошибка CRC",L"ошибка формата",L"ошибка обмена",L"чужой адрес",L"неверная функция",
        L"неверный ByteCount",L"лишние байты",L"исключение Modbus",L"неверное эхо записи"};
    auto bytes = gcnew cli::array<Byte>(info[7]);
    for (int i=0;i<bytes->Length;++i) bytes[i]=info[18+i];
    return String::Format(L"{0}: {1}, принято {2} из {3} байт, время {4} мс, UART 0x{5:X2}, кадр {6}",
        source,reasons[info[3]],(int)info[5],(int)info[4],(int)(info[8]+256*info[9]),(int)info[6],
        bytes->Length ? BitConverter::ToString(bytes) : "-");
}

/* Проверяет весь пакет до записи. Только успешно записанный префикс подтверждается;
 * повторный ответ и потерянный ACK безопасны благодаря постоянным ключам в log.txt. */
void ProjectServerW::DataForm::HandleButtonEventsResponse(cli::array<Byte>^ packet, cli::array<Byte>^ wirePacket) {
    if (wirePacket == nullptr) wirePacket = packet;
    if (isFormClosingNow || IsDisposed || Disposing || packet==nullptr || packet->Length==0) {
        LogDiscardedPacket("event response unavailable for processing", ClientIP, wirePacket);
        return;
    }
    pin_ptr<Byte> pinned=&packet[0];CommandResponse response{};
    if (!ParseResponseBuffer(reinterpret_cast<const uint8_t*>(pinned),packet->Length,response)) {
        LogDiscardedPacket("cannot parse event response", ClientIP, wirePacket);
        return;
    }
    if (response.commandCode==CmdRequest::ACK_EVENT) {
        buttonEventsPending=false;
        if (response.status==CmdStatus::OK) {
            // Следующее событие читаем только после новой телеметрии с флагом.
            eventsAvailable=false;
        }
        return;
    }
    if (response.commandCode==CmdRequest::GET_EVENT) {
        buttonEventsPending=false;
        const auto* data=response.data;
        const unsigned len=response.dataLength;
        if (response.status!=CmdStatus::OK) return;
        if (len<25 || data[24]>16) {
            LogDiscardedPacket("invalid event header or queue length", ClientIP, wirePacket);
            return;
        }
        if (!data[24]) {
            if (len==25) eventsAvailable=false;
            else LogDiscardedPacket("unexpected data in empty event queue response", ClientIP, wirePacket);
            return;
        }
        if (len<34) {
            LogDiscardedPacket("incomplete event record", ClientIP, wirePacket);
            return;
        }
        const uint8_t kind=data[33];
        // Код 5 — кнопка СТОП с причиной. Дополнительных полей диагностики у неё нет.
        const bool purgeInterrupted = kind == 5u;
        const bool button = kind <= 2u || purgeInterrupted;
        if (kind < 1u || kind > 5u || len != (button ? 34u : 61u)) {
            LogDiscardedPacket(String::Format("invalid event type or length (kind={0}, payload={1})", kind, len), ClientIP, wirePacket);
            return;
        }
        const uint8_t* info=data+34;
        if (!button && (info[0]>=7 || info[7]>9 || info[7]>info[5] || (kind==3 && info[3]>=14))) {
            LogDiscardedPacket("invalid sensor event fields", ClientIP, wirePacket);
            return;
        }
        const uint32_t seq=EventWord(data+25);
        if (!seq) {
            LogDiscardedPacket("zero event sequence number", ClientIP, wirePacket);
            return;
        }
        auto session=gcnew cli::array<Byte>(16);
        for (int i=0;i<16;++i) session[i]=data[i];
        String^ id=Guid(session).ToString("N");
        for (int i=0;i<2;++i) {
            const uint32_t lost=EventWord(data+16+4*i);
            if (lost && !GlobalLogger::TryLogButtonEvent(String::Format("[ButtonEvent:{0}:lost{1}:{2}]",id,i,lost),
                String::Format(L"Контроллер {0}: переполнение очереди, потери {1} с запуска: {2}",ClientIP,i ? L"диагностики" : L"кнопок",lost))) return;
        }
        String^ description = kind<=2 ? (kind==1 ? L"обработал нажатие физической кнопки СТАРТ" : L"обработал нажатие физической кнопки СТОП") : DescribeSensorEvent(kind,info);
        if (purgeInterrupted)
            description = L"обработал нажатие физической кнопки СТОП (продувка прервана)";
        if (!GlobalLogger::TryLogButtonEvent(String::Format("[ButtonEvent:{0}:{1}]",id,seq),
            String::Format(L"Контроллер {0}: {1}; время контроллера {2} с, событие №{3}",ClientIP,description,EventWord(data+29),seq))) return;
        if (!System::Threading::Monitor::TryEnter(commandPipelineGate)) return;
        try {
            Command ack=CreateRequestCommand(CmdRequest::ACK_EVENT);
            ack.dataLength=20;
            memcpy(ack.data,data,16);
            memcpy(ack.data+16,&seq,4);
            moreEventsAfterAck=data[24]>1;
            eventsAvailable=true; // при потере ACK повторяет чтение по таймеру
            buttonEventsPending=SendCommand(ack,"ACK_EVENT");
            buttonEventsRequestTime=DateTime::Now;
        } finally {System::Threading::Monitor::Exit(commandPipelineGate);}
        return;
    }
    if (response.commandCode==CmdRequest::ACK_BUTTON_EVENTS) return;
    buttonEventsPending=false;
    if (response.status==CmdStatus::INVALID_CODE) {
        if (!buttonEventsUnsupported)
            GlobalLogger::LogMessage(L"Предупреждение: контроллер не поддерживает очередь физических кнопок (GET_BUTTON_EVENTS). Проверка при перезапуске или новом соединении");
        buttonEventsUnsupported=true;return;
    }
    if (response.status!=CmdStatus::OK) return;
    if (response.dataLength<21) {
        LogDiscardedPacket("incomplete button event header", ClientIP, wirePacket);
        return;
    }
    if (buttonEventsUnsupported)
        GlobalLogger::LogMessage(L"Информация: контроллер поддерживает очередь физических кнопок; регистрация событий возобновлена");
    buttonEventsUnsupported=false;
    const int count=response.data[20];
    if (count>10 || response.dataLength!=21+9*count) {
        LogDiscardedPacket("invalid button event count or payload length", ClientIP, wirePacket);
        return;
    }
    for(int i=0;i<count;++i) {
        const uint8_t* event=response.data+21+9*i;
        uint32_t sequence,previous=0;memcpy(&sequence,event,4);
        if (i>0)memcpy(&previous,event-9,4);
        if ((event[8]!=1 && event[8]!=2) || sequence==0 || (i>0 && sequence<=previous)) {
            LogDiscardedPacket("invalid button code or event sequence order", ClientIP, wirePacket);
            return;
        }
    }
    auto session=gcnew cli::array<Byte>(16);
    for(int i=0;i<16;++i)session[i]=response.data[i];
    String^ id=Guid(session).ToString("N");
    uint32_t overflow;memcpy(&overflow,response.data+16,4);
    if (overflow && !GlobalLogger::TryLogButtonEvent(
        String::Format("[ButtonEvent:{0}:overflow:{1}]",id,overflow),
        String::Format(L"Ошибка: переполнение очереди кнопок контроллера {0}; потеряно событий: {1}",ClientIP,overflow))) return;
    uint32_t last=0;
    for(int i=0;i<count;++i) {
        const uint8_t* event=response.data+21+9*i;
        uint32_t sequence,seconds;memcpy(&sequence,event,4);memcpy(&seconds,event+4,4);
        String^ key=String::Format("[ButtonEvent:{0}:{1}]",id,sequence);
        String^ text=String::Format(L"Информация: контроллер {1} обработал нажатие физической кнопки {0}; время контроллера: {2} с; событие №{3}",
            event[8]==1?L"СТАРТ":L"СТОП",ClientIP,seconds,sequence);
        if (!GlobalLogger::TryLogButtonEvent(key,text)) break;
        last=sequence;
    }
    if (!last || clientSocket==INVALID_SOCKET) return;
    if (!System::Threading::Monitor::TryEnter(commandPipelineGate)) return;
    try {
        Command ack=CreateRequestCommand(CmdRequest::ACK_BUTTON_EVENTS);ack.dataLength=20;
        memcpy(ack.data,response.data,16);memcpy(ack.data+16,&last,4);
        SendCommand(ack,"ACK_BUTTON_EVENTS");
    } finally {System::Threading::Monitor::Exit(commandPipelineGate);}
}

// Ожидание завершается recv-потоком: UI не нужен для освобождения канала.
bool ProjectServerW::DataForm::WaitControllerExchange(int budgetMs) {
    const ULONGLONG waitDeadline = GetTickCount64() + Math::Max(0, budgetMs);
    while (true) {
        int remaining;
        System::Threading::Monitor::Enter(exchangeGate);
        try {
            if (exchangeCode < 0) return true;
            const ULONGLONG now = GetTickCount64();
            if (now >= exchangeDeadline) {
                GlobalLogger::LogMessage(String::Format(
                    "Warning: Exchange timeout Type=0x{0:X2}, Code=0x{1:X2}, phase={2}, requestId={3:X16}; waiting stopped",
                    exchangeType, exchangeCode, exchangePhase, exchangeRequestId));
                exchangeCode = -1;
                exchangePhase = 0;
                exchangeReady->Set();
                return true;
            }
            if (now >= waitDeadline) return false;
            remaining = static_cast<int>(Math::Min(exchangeDeadline, waitDeadline) - now);
        } finally { System::Threading::Monitor::Exit(exchangeGate); }
        exchangeReady->WaitOne(remaining);
    }
}

void ProjectServerW::DataForm::BeginControllerExchange(const Command& cmd, Object^ connection, int timeoutMs) {
    System::Threading::Monitor::Enter(exchangeGate);
    try {
        exchangeRequestId = ++nextRequestId;
        if (exchangeRequestId == 0) exchangeRequestId = ++nextRequestId;
        exchangeConnection = connection;
        exchangeCode = cmd.commandCode;
        exchangeType = cmd.commandType;
        exchangeGroup = cmd.dataLength > 0 ? cmd.data[0] : -1;
        exchangePage = cmd.dataLength > 1 ? cmd.data[1] : -1;
        exchangePhase = (cmd.commandType == CmdType::REQUEST && cmd.commandCode == CmdRequest::SEND_STATE) ? 2 : 1;
        exchangeDeadline = GetTickCount64() + Math::Max(1, timeoutMs);
        exchangeReady->Reset();
    } finally { System::Threading::Monitor::Exit(exchangeGate); }
}

bool ProjectServerW::DataForm::AcceptControllerPacket(cli::array<Byte>^ packet, Object^ connection) {
    if (packet == nullptr || packet->Length < 6) {
        LogDiscardedPacket("response shorter than header and CRC", ClientIP, packet);
        return false;
    }
    auto wirePacket = packet;
    uint8_t plain[MAX_COMMAND_SIZE]; size_t plainSize = 0; uint64_t requestId = 0;
    pin_ptr<Byte> wire = &packet[0];
    if (!UnwrapResponseBuffer(wire, packet->Length, requestId, plain, plainSize)) {
        LogDiscardedPacket("invalid request ID, frame length or CRC", ClientIP, wirePacket);
        return false;
    }
    packet = NormalizeControllerResponse(packet);
    WaitControllerExchange(0); // A late packet cannot extend the deadline.
    System::Threading::Monitor::Enter(exchangeGate);
    try {
        bool matches = connection == exchangeConnection && exchangeCode >= 0 && requestId == exchangeRequestId;
        matches = matches && exchangePhase != 3 && packet[0] == exchangeType && packet[1] == exchangeCode;
        if (matches && exchangePhase == 1 && packet[2] == CmdStatus::OK &&
            exchangeType == CmdType::REQUEST &&
            (exchangeCode == CmdRequest::GET_DEFROST_GROUP || exchangeCode == CmdRequest::GET_DEFROST_PARAM))
            matches = packet[3] >= 2 && packet[4] == exchangeGroup && packet[5] == exchangePage;
        if (!matches) {
            LogDiscardedPacket(String::Format(
                "unsolicited, late or mismatched response (expected Type={0}, Code={1}, phase={2}, requestId={3:X16}, group={4}, page={5})",
                exchangeType, exchangeCode, exchangePhase, exchangeRequestId, exchangeGroup, exchangePage),
                ClientIP, wirePacket);
            return false;
        }
        pin_ptr<Byte> bytes = &packet[0];
        CommandResponse parsed{};
        if (!ParseResponseBuffer(reinterpret_cast<const uint8_t*>(bytes), packet->Length, parsed)) {
            LogDiscardedPacket("cannot parse normalized response", ClientIP, wirePacket);
            return false;
        }
        if (parsed.status != CmdStatus::OK)
            GlobalLogger::LogMessage(String::Format("Warning: Controller response error Type=0x{0:X2}, Code=0x{1:X2}, status=0x{2:X2}",
                parsed.commandType, parsed.commandCode, parsed.status));
        if (exchangePhase == 2 && parsed.status == CmdStatus::OK) {
            if (parsed.dataLength != 60 && parsed.dataLength != 61) {
                LogDiscardedPacket("unexpected telemetry payload length (expected 60 or 61)", ClientIP, wirePacket);
                return false;
            }
            telemetrySampleId = requestId;
            exchangePhase = 3; // Worker must send DATA_OK before any other command.
            return true;
        }
        if (exchangeType == CmdType::REQUEST && exchangeCode == CmdRequest::GET_PROCESS_LOG &&
            parsed.status == CmdStatus::OK && parsed.dataLength != 113) {
            LogDiscardedPacket(String::Format("unexpected GET_PROCESS_LOG payload length (actual={0}, expected=113)",
                parsed.dataLength), ClientIP, wirePacket);
            return false;
        }
        if (exchangeType == CmdType::REQUEST && exchangeCode == CmdRequest::GET_PROCESS_LOG) processLogReply = wirePacket;
        exchangeCode = -1;
        exchangePhase = 0;
        exchangeReady->Set();
        // Продолжение выполняется в UI, где можно сначала дописать лог в его строку.
        if (IsHandleCreated && !IsDisposed && !Disposing)
            BeginInvoke(gcnew MethodInvoker(this, &DataForm::SendDeferredTelemetry));
        return true;
    } finally { System::Threading::Monitor::Exit(exchangeGate); }
}

bool ProjectServerW::DataForm::PrepareTelemetryAck(Object^ connection, bool accepted) {
    System::Threading::Monitor::Enter(exchangeGate);
    try {
        if (exchangeConnection != connection || exchangeCode != CmdRequest::SEND_STATE ||
            (exchangePhase != 3 && !(exchangePhase == 2 && !accepted)) || GetTickCount64() >= exchangeDeadline) return false;
        if (!accepted) { exchangePhase = 2; return true; }
        exchangeCode = -1;
        exchangePhase = 0;
        exchangeReady->Set();
        return true;
    } finally { System::Threading::Monitor::Exit(exchangeGate); }
}

void ProjectServerW::DataForm::OnExchangeTimer(Object^, EventArgs^) {
    // Проверка раз в 100 мс обслуживает также тайм-аут, когда ответа вообще нет.
    if (WaitControllerExchange(0)) SendDeferredTelemetry();
}

// Повторяет только действительно пропущенный опрос, сохраняя один запрос в работе.
void ProjectServerW::DataForm::SendDeferredTelemetry() {
    if (!telemetryRequestDeferred) return;
    if (isFormClosingNow || IsDisposed || Disposing || sendStateTimer == nullptr ||
        !sendStateTimer->Enabled || !startupSequenceCompleted || ClientSocket == INVALID_SOCKET) {
        telemetryRequestDeferred = false;
        return;
    }
    OnSendStateTimerTick(nullptr, EventArgs::Empty);
}

void ProjectServerW::DataForm::HandleBackgroundResponse(cli::array<Byte>^ packet, System::UInt64 socket, Object^ connection) {
    if (connection == nullptr || GetCommandConnection(static_cast<SOCKET>(socket)) != connection) {
        LogDiscardedPacket("background response from inactive connection", ClientIP, packet);
        return;
    }
    auto wirePacket = packet;
    if ((packet[0] & 0x80u) != 0) packet = NormalizeControllerResponse(packet);
    if (packet[1] == CmdRequest::GET_SENSOR_DIAG) HandleSensorDiagResponse(packet);
    else HandleButtonEventsResponse(packet, wirePacket);
}

System::UInt64 ProjectServerW::DataForm::GetExchangeRequestId() {
    System::Threading::Monitor::Enter(exchangeGate);
    try { return exchangeRequestId; }
    finally { System::Threading::Monitor::Exit(exchangeGate); }
}
cli::array<Byte>^ ProjectServerW::DataForm::NormalizeControllerResponse(cli::array<Byte>^ packet) {
    uint8_t plain[MAX_COMMAND_SIZE]; size_t length = 0; uint64_t id;
    pin_ptr<Byte> wire = &packet[0];
    if (!UnwrapResponseBuffer(wire, packet->Length, id, plain, length)) return nullptr;
    auto result = gcnew cli::array<Byte>(static_cast<int>(length));
    for (int i = 0; i < result->Length; ++i) result[i] = plain[i];
    return result;
}

void ProjectServerW::DataForm::RequestProcessLog() {
    if (!processDataAvailable || pendingRow == nullptr || !startupSequenceCompleted || !WaitControllerExchange(0)) return;
    if (!System::Threading::Monitor::TryEnter(commandPipelineGate)) return;
    try {
        processLogRow = pendingRow;
        processLogSession = logSessionId;
        Command cmd = CreateRequestCommand(CmdRequest::GET_PROCESS_LOG);
        cmd.dataLength = 8;
        const uint64_t parentId = telemetrySampleId;
        memcpy(cmd.data, &parentId, 8);
        SendCommand(cmd, "GET_PROCESS_LOG");
    } finally { System::Threading::Monitor::Exit(commandPipelineGate); }
}

void ProjectServerW::DataForm::DrainProcessLogResponse() {
    cli::array<Byte>^ packet = nullptr;
    System::Threading::Monitor::Enter(exchangeGate);
    try { packet = processLogReply; processLogReply = nullptr; }
    finally { System::Threading::Monitor::Exit(exchangeGate); }
    if (packet == nullptr || packet[2] != CmdStatus::OK) return;
    if (processLogRow == nullptr || processLogRow != pendingRow || processLogSession != logSessionId) {
        LogDiscardedPacket("process log telemetry row or session no longer matches", ClientIP, packet);
        return;
    }
    packet = NormalizeControllerResponse(packet);
    packet[0] = 0; packet[1] = 1; // Existing table decoder consumes the logical process payload.
    pin_ptr<Byte> bytes = &packet[0];
    const uint16_t crc = CalculateCommandCRC(bytes, packet->Length - 2);
    packet[packet->Length - 2] = static_cast<Byte>(crc);
    packet[packet->Length - 1] = static_cast<Byte>(crc >> 8);
    AppendControlLogToDataRow(packet, packet->Length);
    processLogRow = nullptr;
}
