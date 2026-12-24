// ==UserScript==
// @name         Delete arshin records
// @namespace    http://tampermonkey.net/
// @version      0.1.12
// @description  Tool for unlimited record deletion in arshin lk
// @author       KReal
// @match        https://fgis.gost.ru/fundmetrology/cm/lk/calibrations/published*
// @icon         https://www.google.com/s2/favicons?sz=64&domain=gost.ru
// @updateURL    https://raw.githubusercontent.com/KorostelevKirill/delete_arshin_records/master/main.js
// @downloadURL  https://raw.githubusercontent.com/KorostelevKirill/delete_arshin_records/master/main.js
// @grant        GM_xmlhttpRequest
// ==/UserScript==

(async function () {
    'use strict';

    let authToken

    (function () {
        const originalOpen = XMLHttpRequest.prototype.open;
        const originalSend = XMLHttpRequest.prototype.send;

        XMLHttpRequest.prototype.open = function (method, url, ...args) {
            this._url = url;
            this._method = method;

            return originalOpen.call(this, method, url, ...args);
        };

        XMLHttpRequest.prototype.send = function (body) {
            this.addEventListener('load', function () {
                // Все заголовки ответа
                const headers = this.getAllResponseHeaders();


                //  console.log('Response headers:', headers);

                // Получение конкретного заголовка
                const auth = this.getResponseHeader('authorization')
                if (auth) authToken = auth
            });

            return originalSend.call(this, body);
        };
    })();

    // подключение стилей
    const style = document.createElement('style');
    style.textContent = `
    #deleteRecordsUi{
            position: fixed;
            bottom: 20px;
            right: 20px;
            z-index: 10000;
            width: 370px;
            height: 250px;
            border-radius: .25rem;
            background-color: white;
            color: white;
            border: none;
            box-shadow: 0 4px 8px rgba(0, 0, 0, 0.3);
            font-size: 24px;
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
            font-family: Arial, sans-serif;
    }

    #buttonGroup{
    display: flex;
            align-items: center;
            justify-content: space-around;

    }
   #buttonGroup > * {
        margin: 0.25rem
}

    #sectionTitle{
    color: black;
        text-align: -webkit-center;


    }
        .temperbtn {
            width: 6rem;
            height: 3rem;
            border-radius: .25rem;
            background-color: #ce0000;
            color: white;
            border: none;
            cursor: pointer;
            box-shadow: 0 4px 8px rgba(0, 0, 0, 0.3);
            font-size: 24px;
            transition: all 0.3s ease;
            font-family: Arial, sans-serif;
        }

        .deleteBtn:hover {
            background-color: #a00000;
            transform: scale(1.1);
        }
        .xlsxbtn:hover {
            background-color: #026902;
            transform: scale(1.1);
        }

        .temperbtn:active {
            transform: scale(0.95);
        }

        .temperbtn.loading {
            opacity: 0.7;
            cursor: not-allowed;
        }
        .xlsxbtn{
         background-color: #028202;
        }
        .inputbasic{
           width: 90%;
           margin-top: 1rem;
        }
    `;
    document.head.appendChild(style)
    // подключение стилей

    // Подключение интерфейса
    const section = document.createElement('section')
    section.id = 'deleteRecordsUi'
    section.style.cssText = `
            margin-top: 1rem;
            margin-bottom: 1rem;
        `;

    const button_group = document.createElement('buttonGroup')
    button_group.id = 'buttonGroup'

    const load_excel_button = document.createElement('button');
    load_excel_button.id = 'loadExcelButton'
    load_excel_button.title = 'Загрузить excel'
    load_excel_button.innerHTML = '𝄜'
    load_excel_button.classList.add('temperbtn')
    load_excel_button.classList.add('xlsxbtn')

    const test_button = document.createElement('button');
    test_button.id = 'testButton'
    test_button.title = 'Запустить тест'
    test_button.innerHTML = 'тест'
    test_button.classList.add('temperbtn')
    test_button.classList.add('xlsxbtn')


    // Поле выбора файла
    const file_input = document.createElement('input');
    file_input.type = 'file';
    file_input.accept = '.xlsx, .xls';
    file_input.style.cssText = `
            margin-top: 1rem;
            width: 90%;
            padding: 8px;
        `;

    const delete_reason_input = document.createElement('input');
    delete_reason_input.type = 'text'
    delete_reason_input.id = 'deleteReasonInput'
    delete_reason_input.placeholder = 'Причина удаления'
    delete_reason_input.classList.add('inputbasic')


    const record_num_input = document.createElement('input');
    record_num_input.type = 'text'
    record_num_input.id = 'recordNumInput'
    record_num_input.placeholder = 'Номера записей ч/з пробел'
    record_num_input.classList.add('inputbasic')


    const delete_records_button = document.createElement('button');
    delete_records_button.id = 'deleteButton';
    delete_records_button.title = 'Выполнить скрипт';
    delete_records_button.innerHTML = '🗑';
    delete_records_button.classList.add('temperbtn')
    delete_records_button.classList.add('deleteBtn')

    const header = document.createElement('h5')
    header.id = 'sectionTitle'
    header.innerText = 'Скрипт для удаления записей'

    document.body.appendChild(section);
    section.appendChild(header)
    section.appendChild(record_num_input)
    section.appendChild(delete_reason_input)
    section.appendChild(button_group)
    button_group.appendChild(delete_records_button)
    button_group.appendChild(test_button)
    // Подключение интерфейса

    // обрабочтик событий на кнопках
    test_button.addEventListener('click', function () {
        test()
    })

    delete_records_button.addEventListener('click', function () {
        try {
            // Добавляем класс loading на время выполнения
            delete_records_button.classList.add('loading');
            delete_records_button.disabled = true;

            // Выполняем основной скрипт
            executeMainScript();

            // Убираем loading через короткую задержку
            setTimeout(() => {
                delete_records_button.classList.remove('loading');
                delete_records_button.disabled = false;
            }, 300);

        } catch (error) {
            console.error('Ошибка выполнения скрипта:', error);
            alert('Произошла ошибка: ' + error.message);
            delete_records_button.classList.remove('loading');
            delete_records_button.disabled = false;
        }
    });
    // обрабочтик событий на кнопках

    const orgId = '1025'

    const DELAY_BETWEEN_REQUESTS = 500
    //const rows = urlParams.get('rows') || ""

    function getGlobalIdsFromTable() {
        const selector = 'table tbody tr.selected'
        const selectedRows = document.querySelectorAll(selector)
        let certNums = []
        for (const row of selectedRows) {
            const certNum = row.childNodes[row.childElementCount].innerText
            certNums.push(certNum)
        }
        return certNums
    }

    async function getRecords() {
        const rows = 9999
        const year = 2026
        const urlParams = new URLSearchParams(window.location.search)
        const startDate = urlParams.get('verificationDateBegin')
        const endDate = urlParams.get('verificationDateEnd')
        const url = `https://fgis.gost.ru/fundmetrology/cm/lk/api/rgsprepvriview/${orgId}?status=PUBLISHED&verificationDateBegin=${startDate || ""}&verificationDateEnd=${endDate || ""}&year=${year}&sortBy=lastChanged_desc&limit=${rows}&offset=0`
        let response = await fetch(url, {
            "headers": {
                "accept": "application/json, text/plain, */*",
                "authorization": authToken,
                "sec-fetch-mode": "cors",
                "sec-fetch-site": "same-origin"
            },
            "referrer": "https://fgis.gost.ru/fundmetrology/cm/lk/calibrations/published",
            "referrerPolicy": "strict-origin-when-cross-origin",
            "body": null,
            "method": "GET",
            "mode": "cors",
            "credentials": "include"
        }).then(res => res.json())
        return response.rgsPrepVriViews
    }

    async function deleteRecord(recordId, reason, orgId) {
        try {
            const res = await fetch(`https://fgis.gost.ru/fundmetrology/cm/lk/api/rgsprepvri/${orgId}/${recordId}`, {
                "headers": {
                    "accept": "application/json, text/plain, */*",
                    "authorization": authToken,
                    "content-type": "application/json",
                    "sec-fetch-dest": "empty",
                    "sec-fetch-mode": "cors",
                    "sec-fetch-site": "same-origin"
                },
                "referrer": "https://fgis.gost.ru/fundmetrology/cm/lk/calibrations/published",
                "referrerPolicy": "strict-origin-when-cross-origin",
                "body": `{"reason":"${reason}"}`,
                "method": "DELETE",
                "mode": "cors",
                "credentials": "include"

            });
            if (res.status != "MARKED_FOR_DELETION") {
                let error = new Error('Ошибка при удалении записи')
                error.status = res.status
                error.recordId = recordId
            }
            return res
        }
        catch (error) {
            throw error
        }

    }
    async function test() {
        let records = await getRecords()
        if (!records || !records.length) throw new Error('Не удалось получить опубликованные записи')
        console.log(records)
        const reason = document.getElementById('deleteReasonInput').value
        if (!reason) throw new Error('Не указана причина удаления')
        const selectedCertNums = getGlobalIdsFromTable()
        const foundRecords = records.filter(record => selectedCertNums.join(' ').includes(record.globalId?.toString()))
        if (foundRecords && foundRecords.length) {
            alert('Найденные номера записей:\n', foundRecords.map(el => el.globalId).join(', '))
            console.log('Найденные номера записей:\n', foundRecords)
        }
        else alert('Записи не найдены')
    }

    async function executeMainScript() {
        try {
            let records = await getRecords()
            if (!records || !records.length) throw new Error('Не удалось получить опубликованные записи')

            const reason = document.getElementById('deleteReasonInput').value
            if (!reason) throw new Error('Не указана причина удаления')

            let inputVal = document.getElementById('recordNumInput').value.split(' ')
            if (!inputVal || !inputVal.length) throw new Error('Не удалось обработать введенные номера записей')
            records = records.filter(record => inputVal.includes(record.globalId?.toString()))
            if (!confirm(`Введено номеров записей: ${inputVal.length}. Найдено совпадений: ${records.length}. Удалить ${records.length} записей?`)) return
            for await (const record of records) {
                const deleteResult = deleteRecord(record.id, reason, orgId)
                if (deleteResult.status == "MARKED_FOR_DELETION") console.log(`Запись ${record.globalId} помечена на удаление`)
                await new Promise(resolve => setTimeout(resolve, DELAY_BETWEEN_REQUESTS));
            }

            alert('Скрипт выполнен успешно')

        }
        catch (error) {
            console.error(error)
        }

    }

})();