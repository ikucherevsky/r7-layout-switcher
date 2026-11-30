// Technical scenarios for the naturally paginated typing benchmark.
const scenarios = [
  ['доступ к резервному узлу', 'DNS', 'Rerun the network checks before you reopen the connection.', 'доступность узла и время ответа'],
  ['выдача ключей оператору', 'SSH', 'Verify the public key and keep the private key offline.', 'срок действия ключа и имя владельца'],
  ['обновление шлюза', 'API', 'Publish the change only after the health checks pass.', 'версию шлюза и номер запроса'],
  ['резервное копирование базы', 'SQL', 'Restore the backup on a separate host and compare the row counts.', 'размер архива и количество записей'],
  ['контроль сертификатов', 'TLS', 'Confirm that the certificate chain matches the expected authority.', 'дату окончания и издателя сертификата'],
  ['маршрут до филиала', 'VPN', 'Check the route from both networks before restarting the tunnel.', 'адрес шлюза и время установления связи'],
  ['доставка уведомлений', 'SMTP', 'Send a test message and record the status returned by the relay.', 'адрес получателя и код ответа'],
  ['очередь обработки событий', 'MQTT', 'Pause the consumer and inspect the messages that are still pending.', 'длину очереди и время самого старого события'],
  ['проверка контрольной суммы', 'SHA256', 'Compare the checksum with the value in the release manifest.', 'имя файла и контрольную сумму'],
  ['учёт виртуальных серверов', 'VM', 'Check the allocation before you assign more memory to the guest.', 'номер сервера и объём выделенной памяти'],
  ['контроль службы времени', 'NTP', 'Measure the clock offset twice and confirm the selected time source.', 'расхождение часов и имя сервера'],
  ['выгрузка отчёта', 'CSV', 'Open the exported file and verify the order of the columns.', 'число строк и время экспорта'],
  ['сверка прав доступа', 'LDAP', 'Review the effective permissions using a temporary account.', 'группу пользователя и срок доступа'],
  ['вход с дополнительным фактором', 'MFA', 'Keep the old recovery codes available until the new factor works.', 'идентификатор учётной записи и дату проверки'],
  ['настройка прокси', 'HTTPS', 'Check the response headers without printing authentication tokens.', 'маршрут запроса и имя узла'],
  ['контроль дисковой подсистемы', 'SSD', 'Read the disk health report before starting the write test.', 'модель носителя и число ошибок чтения'],
  ['сбор метрик нагрузки', 'CPU', 'Collect several samples and compare them with the previous window.', 'загрузку процессора и интервал измерения'],
  ['проверка поставки', 'SBOM', 'Read the component list and flag every unexpected dependency.', 'версию компонента и источник поставки'],
  ['восстановление объекта', 'UUID', 'Locate the object by its identifier and confirm its owner.', 'владельца объекта и время восстановления'],
  ['выгрузка журнала аудита', 'JSON', 'Validate the schema before you attach the log to the incident.', 'тип события и номер записи'],
  ['проверка дежурного регламента', 'SLA', 'Record the start of the incident and the time of recovery.', 'момент сбоя и фактическое время восстановления'],
  ['передача журнала', 'SFTP', 'Verify the remote directory and check the size after the transfer.', 'путь назначения и размер выгрузки'],
  ['изоляция сегмента сети', 'VLAN', 'Apply the rule to the intended segment and test the fallback route.', 'номер сегмента и имя коммутатора'],
  ['анализ состояния сервиса', 'KPI', 'Summarize the failed requests and confirm the figures with the owner.', 'число ошибок и долю успешных запросов'],
  ['описание интерфейса', 'SDK', 'Update the examples and verify compatibility with the old client.', 'версию клиента и перечень изменений'],
  ['проверка сетевых адресов', 'IPv6', 'Compare the addresses and remove entries that point to retired hosts.', 'адрес узла и длину префикса'],
  ['контроль безопасности', 'SIEM', 'Review the alerts and retain the evidence for the audit.', 'период наблюдения и уровень события'],
  ['защита сетевого доступа', 'ACL', 'Keep the existing rules available while testing access from the new subnet.', 'порядок правил и диапазон адресов'],
  ['перевыпуск токена', 'OAuth', 'Revoke the temporary grant after the client confirms the new token.', 'время выдачи и срок действия токена'],
  ['поиск медленных ответов', 'HTTP', 'Compare the logs from the gateway and the application server.', 'код ответа и длительность запроса'],
  ['сверка сборок', 'CI', 'Inspect the build log and verify the revision before tagging the release.', 'номер сборки и идентификатор ревизии'],
  ['приёмка рабочего места', 'USB', 'Test the device using the approved image and document the result.', 'модель устройства и версию образа'],
];

const workflow = [
  'Open the runbook and check the current status.',
  'Keep the previous configuration until the verification is complete.',
  'Send the result to the team and attach the request ID.',
  'Check the log for repeated errors before changing the configuration.',
  'Read the status page and compare the results with the baseline.',
  'Review the evidence and record the outcome in the incident report.',
];

export default scenarios.flatMap(([subject, protocol, instruction, evidence], index) => [
  'Раздел ' + (index + 1) + '. ' + subject[0].toUpperCase() + subject.slice(1) + '.',
  'Перед началом проверь ' + protocol + ' и запиши ' + evidence + '. В журнале QA укажи дату начала и имя инженера. '
    + instruction + ' Затем сравни результат с предыдущим замером и отметь отклонения в отчёте. Сначала убедись, что наблюдение повторяется при тех же входных данных и относится именно к проверяемому узлу.',
  'Открой карточку CRM и сверяй информацию с журналом изменений. ' + workflow[index % workflow.length]
    + ' Если требуется подтверждение, отправь в ИБ номер заявки и описание риска. Результат сохрани в PDF, а данные измерений приложи в CSV. Если показания расходятся, запусти контрольный запрос через API и укажи время каждого ответа.',
  'Перед передачей дежурному проверь, что в записи есть ' + evidence
    + '. Оставь пометку Ready for review и приложи идентификатор UUID. Если проверка завершилась неудачно, сохрани вывод и верни прежнюю настройку. После подтверждения обнови SLA и запиши итог в ежедневный отчёт.',
]);
