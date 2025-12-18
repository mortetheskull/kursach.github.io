

        // --- STATE MANAGEMENT ---
        const AppState = {
            students: [],
            subjects: [], 
            nextId: 1
        };

        // --- INIT ---
        document.addEventListener('DOMContentLoaded', () => {
            loadMockData();
            // Force resize trigger to ensure charts/tables fit
            window.dispatchEvent(new Event('resize'));
        });

        function loadMockData() {
            AppState.subjects = ["Информатика", "Физика", "Математика"];
            AppState.students = [
                {id: 1, name: "Иванов Иван", class: "9А", grades: {"Информатика": 5, "Физика": 4, "Математика": 3}},
                {id: 2, name: "Петров Петр", class: "9А", grades: {"Информатика": 3, "Физика": 3, "Математика": 4}},
                {id: 3, name: "Сидоров Сидр", class: "9Б", grades: {"Информатика": 5, "Физика": 5, "Математика": 5}},
                {id: 4, name: "Алексеева Анна", class: "9А", grades: {"Информатика": 4, "Физика": 4, "Математика": 4}},
                {id: 5, name: "Борисов Борис", class: "9В", grades: {"Информатика": 2, "Физика": 3, "Математика": 3}},
            ];
            AppState.nextId = 6;
            refreshAll();
        }

        // --- NAVIGATION ---
        function switchTab(tabId) {
            // Hide all tabs
            document.querySelectorAll('.tab-content').forEach(el => {
                el.classList.remove('active');
            });
            
            // Show selected tab
            const target = document.getElementById(tabId);
            if(target) {
                target.classList.add('active');
            }
            
            // Update buttons state
            document.querySelectorAll('.tab-btn').forEach(btn => {
                if(btn.dataset.tab === tabId) {
                    btn.classList.remove('text-gray-500', 'hover:bg-gray-50', 'bg-white');
                    btn.classList.add('text-blue-600', 'bg-blue-50');
                } else {
                    btn.classList.add('text-gray-500', 'hover:bg-gray-50');
                    btn.classList.remove('text-blue-600', 'bg-blue-50');
                }
            });

            // Trigger specific updates
            if (tabId === 'stats-table') calculateStats();
            if (tabId === 'stats-graph') setTimeout(updateCharts, 50); // slight delay for layout
        }

        // --- FILE HANDLING ---
        function handleFileUpload() {
            const fileInput = document.getElementById('fileInput');
            const file = fileInput.files[0];
            
            if (!file) {
                showToast('Пожалуйста, выберите файл', 'error');
                return;
            }

            const fileName = file.name.toLowerCase();
            const reader = new FileReader();

            reader.onload = function(e) {
                try {
                    let content = e.target.result;
                    if (fileName.endsWith('.xlsx')) {
                        const data = new Uint8Array(content);
                        const workbook = XLSX.read(data, {type: 'array'});
                        const firstSheetName = workbook.SheetNames[0];
                        const worksheet = workbook.Sheets[firstSheetName];
                        content = XLSX.utils.sheet_to_csv(worksheet, {FS: ";"});
                    }
                    parseCSV(content);
                } catch (err) {
                    console.error(err);
                    showToast('Ошибка обработки файла', 'error');
                }
            };

            if (fileName.endsWith('.xlsx')) {
                reader.readAsArrayBuffer(file);
            } else {
                reader.readAsText(file);
            }
        }

        function parseCSV(content) {
            try {
                const lines = content.trim().split(/\r?\n/);
                if (lines.length < 2) throw new Error("Файл пуст или некорректен");

                const headers = lines[0].split(';').map(h => h.trim());
                // Assuming format: ФИО;Класс;Subj1;Subj2...
                const newSubjects = headers.slice(2).filter(h => h.length > 0);
                
                const newStudents = [];
                let currentId = 1;

                for (let i = 1; i < lines.length; i++) {
                    const line = lines[i].trim();
                    if (!line) continue;
                    
                    const values = line.split(';');
                    const name = values[0].trim();
                    const className = values[1].trim();
                    const grades = {};

                    newSubjects.forEach((subj, idx) => {
                        const valStr = values[idx + 2];
                        const val = parseInt(valStr);
                        grades[subj] = isNaN(val) ? null : val;
                    });

                    newStudents.push({
                        id: currentId++,
                        name: name,
                        class: className,
                        grades: grades
                    });
                }

                AppState.subjects = newSubjects;
                AppState.students = newStudents;
                AppState.nextId = currentId;

                refreshAll();
                showToast(`Загружено ${newStudents.length} записей!`, 'success');
                switchTab('editor'); 
                
                // Clear input
                document.getElementById('fileInput').value = '';
            } catch (err) {
                showToast('Ошибка при чтении: ' + err.message, 'error');
            }
        }

        // --- RENDER LOGIC ---
        function refreshAll() {
            renderPreviewTable();
            renderEditorTable();
            document.getElementById('recordCountBadge').textContent = `${AppState.students.length} записей`;
        }

        function renderPreviewTable() {
            const table = document.getElementById('previewTable');
            let html = `<thead class="bg-gray-50"><tr><th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase sticky-col-header">ФИО</th><th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase sticky-header">Класс</th>`;
            AppState.subjects.forEach(s => html += `<th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase sticky-header whitespace-nowrap">${s}</th>`);
            html += `</tr></thead><tbody class="bg-white divide-y divide-gray-200">`;
            
            AppState.students.slice(0, 100).forEach(st => {
                html += `<tr><td class="px-6 py-4 whitespace-nowrap sticky-col font-medium text-gray-900">${st.name}</td><td class="px-6 py-4 whitespace-nowrap">${st.class}</td>`;
                AppState.subjects.forEach(s => html += `<td class="px-6 py-4 whitespace-nowrap text-center">${st.grades[s] !== null ? st.grades[s] : '-'}</td>`);
                html += `</tr>`;
            });
            html += `</tbody>`;
            table.innerHTML = html;
        }

        function renderEditorTable() {
            const thead = document.querySelector('#editorTable thead');
            const tbody = document.getElementById('editorTableBody');
            
            let headerHTML = `
                <tr>
                    <th class="px-4 py-3 text-left text-xs font-bold text-gray-500 uppercase tracking-wider sticky-col-header shadow-sm bg-gray-50">ФИО</th>
                    <th class="px-4 py-3 text-left text-xs font-bold text-gray-500 uppercase tracking-wider sticky-header bg-gray-50">Класс</th>
            `;
            AppState.subjects.forEach(subj => {
                headerHTML += `<th class="px-4 py-3 text-center text-xs font-bold text-gray-500 uppercase tracking-wider sticky-header bg-gray-50 whitespace-nowrap">${subj}</th>`;
            });
            headerHTML += `<th class="px-4 py-3 text-center text-xs font-bold text-gray-500 uppercase tracking-wider sticky-header bg-gray-50 z-30">Действия</th></tr>`;
            thead.innerHTML = headerHTML;

            tbody.innerHTML = '';
            AppState.students.forEach(student => {
                const tr = document.createElement('tr');
                tr.className = 'hover:bg-blue-50 transition-colors group';
                
                let rowHTML = `
                    <td class="px-4 py-2 whitespace-nowrap border-b border-gray-200 font-medium sticky-col text-gray-900 shadow-sm group-hover:bg-blue-50">${student.name}</td>
                    <td class="px-4 py-2 whitespace-nowrap border-b border-gray-200 text-gray-600">${student.class}</td>
                `;

                AppState.subjects.forEach(subj => {
                    const grade = student.grades[subj] !== null ? student.grades[subj] : '-';
                    // Colorize bad grades
                    const colorClass = (grade === 2) ? 'text-red-600 font-bold' : ((grade === 5) ? 'text-green-600 font-bold' : 'text-gray-800');
                    rowHTML += `<td class="px-4 py-2 text-center border-b border-gray-200 ${colorClass}">${grade}</td>`;
                });

                rowHTML += `
                    <td class="px-4 py-2 text-center border-b border-gray-200 whitespace-nowrap">
                        <button onclick="editStudent(${student.id})" class="text-blue-600 hover:text-blue-900 p-1 mx-1 rounded hover:bg-blue-100 transition-colors" title="Редактировать"><i class="fas fa-pen"></i></button>
                        <button onclick="confirmDeleteStudent(${student.id})" class="text-red-600 hover:text-red-900 p-1 mx-1 rounded hover:bg-red-100 transition-colors" title="Удалить"><i class="fas fa-trash"></i></button>
                    </td>
                `;
                tr.innerHTML = rowHTML;
                tbody.appendChild(tr);
            });
        }

        // --- ACTIONS & CONFIRMATION ---

        let confirmCallback = null;
        const confirmOverlay = document.getElementById('confirmOverlay');
        const confirmMessage = document.getElementById('confirmMessage');

        function showConfirmModal(message, callback) {
            confirmMessage.textContent = message;
            confirmCallback = callback;
            confirmOverlay.classList.remove('hidden');
        }

        function closeConfirm() {
            confirmOverlay.classList.add('hidden');
            confirmCallback = null;
        }

        // Bind Yes button
        document.getElementById('confirmYesBtn').onclick = () => {
            if(confirmCallback) confirmCallback();
            closeConfirm();
        };

        function confirmDeleteStudent(id) {
            showConfirmModal('Вы уверены, что хотите удалить данные этого ученика?', () => {
                AppState.students = AppState.students.filter(s => s.id !== id);
                refreshAll();
                showToast('Ученик удален', 'success');
            });
        }

        function exportToCSV() {
            if(AppState.students.length === 0) {
                showToast('Нет данных для экспорта', 'error');
                return;
            }
            let csvContent = "ФИО;Класс;" + AppState.subjects.join(';') + "\n";
            AppState.students.forEach(st => {
                let row = `${st.name};${st.class}`;
                AppState.subjects.forEach(subj => {
                    row += `;${st.grades[subj] !== null ? st.grades[subj] : ''}`;
                });
                csvContent += row + "\n";
            });

            const blob = new Blob(["\ufeff", csvContent], { type: 'text/csv;charset=utf-8;' });
            const link = document.createElement("a");
            const url = URL.createObjectURL(blob);
            link.setAttribute("href", url);
            link.setAttribute("download", "journal_export.csv");
            document.body.appendChild(link);
            link.click();
            document.body.removeChild(link);
        }

        // --- MODALS (GENERAL) ---
        const modal = {
            overlay: document.getElementById('modalOverlay'),
            title: document.getElementById('modalTitle'),
            body: document.getElementById('modalBody'),
            actionBtn: document.getElementById('modalActionBtn')
        };

        function closeModal() {
            modal.overlay.classList.add('hidden');
        }

        function openModal(title, html, actionCallback) {
            modal.title.textContent = title;
            modal.body.innerHTML = html;
            modal.overlay.classList.remove('hidden');
            
            const newBtn = modal.actionBtn.cloneNode(true);
            modal.actionBtn.parentNode.replaceChild(newBtn, modal.actionBtn);
            modal.actionBtn = newBtn;
            
            modal.actionBtn.onclick = () => {
                if (actionCallback()) {
                    closeModal();
                }
            };
        }

        function openAddStudentModal() {
            let html = `
                <div class="space-y-4">
                    <div>
                        <label class="block text-sm font-medium text-gray-700">ФИО</label>
                        <input type="text" id="newFio" class="w-full border-gray-300 border p-2.5 rounded-md focus:ring-blue-500 focus:border-blue-500">
                    </div>
                    <div>
                        <label class="block text-sm font-medium text-gray-700">Класс</label>
                        <input type="text" id="newClass" class="w-full border-gray-300 border p-2.5 rounded-md focus:ring-blue-500 focus:border-blue-500">
                    </div>
                    <div><label class="block text-sm font-medium text-gray-700 mb-2">Оценки</label>
                    <div class="grid grid-cols-2 gap-3 max-h-40 overflow-y-auto p-1">
            `;
            AppState.subjects.forEach(subj => {
                html += `
                    <div>
                        <label class="block text-xs font-medium text-gray-500 mb-1 truncate" title="${subj}">${subj}</label>
                        <input type="number" min="1" max="5" id="grade_${subj}" class="w-full border-gray-300 border p-2 rounded text-center" placeholder="-">
                    </div>
                `;
            });
            html += `</div></div></div>`;

            openModal('Добавить ученика', html, () => {
                const fio = document.getElementById('newFio').value.trim();
                const cls = document.getElementById('newClass').value.trim();
                if(!fio || !cls) {
                    showToast('Заполните ФИО и Класс', 'error');
                    return false;
                }

                const grades = {};
                AppState.subjects.forEach(subj => {
                    const el = document.getElementById(`grade_${subj}`);
                    if(el) {
                        const val = el.value;
                        grades[subj] = val ? parseInt(val) : null;
                    }
                });

                AppState.students.push({
                    id: AppState.nextId++,
                    name: fio,
                    class: cls,
                    grades: grades
                });
                refreshAll();
                showToast('Ученик добавлен', 'success');
                return true;
            });
        }

        function editStudent(id) {
            const st = AppState.students.find(s => s.id === id);
            if(!st) return;

            let html = `
                <div class="space-y-4">
                    <div>
                        <label class="block text-sm font-medium text-gray-700">ФИО</label>
                        <input type="text" id="editFio" value="${st.name}" class="w-full border border-gray-300 p-2.5 rounded-md">
                    </div>
                    <div>
                        <label class="block text-sm font-medium text-gray-700">Класс</label>
                        <input type="text" id="editClass" value="${st.class}" class="w-full border border-gray-300 p-2.5 rounded-md">
                    </div>
                    <div><label class="block text-sm font-medium text-gray-700 mb-2">Оценки</label>
                    <div class="grid grid-cols-2 gap-3 max-h-60 overflow-y-auto p-1">
            `;
            AppState.subjects.forEach(subj => {
                const val = st.grades[subj] !== null ? st.grades[subj] : '';
                html += `
                    <div>
                        <label class="block text-xs font-medium text-gray-500 mb-1 truncate" title="${subj}">${subj}</label>
                        <input type="number" min="1" max="5" id="grade_${subj}" value="${val}" class="w-full border border-gray-300 p-2 rounded text-center">
                    </div>
                `;
            });
            html += `</div></div></div>`;

            openModal('Редактировать', html, () => {
                const fio = document.getElementById('editFio').value.trim();
                const cls = document.getElementById('editClass').value.trim();
                if(!fio || !cls) return false;

                st.name = fio;
                st.class = cls;
                AppState.subjects.forEach(subj => {
                    const el = document.getElementById(`grade_${subj}`);
                    if(el) {
                        const val = el.value;
                        st.grades[subj] = val ? parseInt(val) : null;
                    }
                });
                
                refreshAll();
                showToast('Сохранено', 'success');
                return true;
            });
        }

        function openManageSubjectsModal() {
            let html = `
                <div class="space-y-5">
                    <div class="bg-blue-50 p-3 rounded-lg border border-blue-100">
                        <label class="block text-sm font-bold text-blue-800 mb-2">Новый предмет</label>
                        <div class="flex gap-2">
                            <input type="text" id="newSubjectName" class="flex-1 border border-blue-200 p-2 rounded shadow-sm" placeholder="Название...">
                            <button onclick="addSubjectInternal()" class="bg-blue-600 text-white px-4 py-2 rounded hover:bg-blue-700 font-medium">Добавить</button>
                        </div>
                    </div>
                    
                    <div>
                        <label class="block text-sm font-bold text-gray-700 mb-2">Список предметов</label>
                        <div class="border rounded-lg max-h-60 overflow-y-auto divide-y divide-gray-100 bg-white shadow-inner">
            `;
            if(AppState.subjects.length === 0) {
                html += `<div class="p-4 text-center text-gray-400 text-sm">Список пуст</div>`;
            } else {
                AppState.subjects.forEach(subj => {
                    html += `
                        <li class="flex justify-between items-center p-3 hover:bg-gray-50">
                            <span class="font-medium text-gray-700">${subj}</span>
                            <button onclick="removeSubjectInternal('${subj}')" class="text-gray-400 hover:text-red-600 transition-colors p-1"><i class="fas fa-trash-alt"></i></button>
                        </li>
                    `;
                });
            }
            html += `</div></div></div>`;

            openModal('Предметы', html, () => true);
            
            // Re-attach handlers to global scope
            window.addSubjectInternal = () => {
                const name = document.getElementById('newSubjectName').value.trim();
                if (name && !AppState.subjects.includes(name)) {
                    AppState.subjects.push(name);
                    refreshAll();
                    // Re-render modal content without closing
                    closeModal(); 
                    openManageSubjectsModal(); 
                } else if (!name) {
                    showToast('Введите название', 'error');
                } else {
                    showToast('Такой предмет уже есть', 'error');
                }
            };

            window.removeSubjectInternal = (name) => {
                // Use custom confirm modal inside the other modal context? 
                // We'll close the manage modal first, show confirm, then re-open if canceled or just refresh.
                closeModal();
                showConfirmModal(`Удалить предмет "${name}" и все оценки?`, () => {
                    AppState.subjects = AppState.subjects.filter(s => s !== name);
                    AppState.students.forEach(st => delete st.grades[name]);
                    refreshAll();
                    // Re-open manager
                    openManageSubjectsModal();
                });
            };
        }

        // --- STATISTICS ---

        function calculateMetrics(gradesArray) {
            const valid = gradesArray.filter(g => g !== null && !isNaN(g));
            if (valid.length === 0) return { avg: 0, median: 0, count: 0, distribution: {5:0,4:0,3:0,2:0} };

            const sum = valid.reduce((a, b) => a + b, 0);
            const avg = (sum / valid.length).toFixed(2);

            valid.sort((a, b) => a - b);
            let median;
            const half = Math.floor(valid.length / 2);
            if (valid.length % 2) median = valid[half];
            else median = (valid[half - 1] + valid[half]) / 2.0;

            const dist = { 5:0, 4:0, 3:0, 2:0 };
            valid.forEach(g => {
                if(dist[g] !== undefined) dist[g]++;
            });

            return { avg, median, count: valid.length, distribution: dist };
        }

        function calculateStats() {
            // General Stats
            const generalTable = document.getElementById('generalStatsTable');
            let gHtml = `<thead class="bg-gray-50"><tr>
                <th class="px-4 py-2 text-left text-xs font-bold text-gray-500 uppercase">Предмет</th>
                <th class="px-4 py-2 text-center text-xs font-bold text-gray-500 uppercase">Ср.балл</th>
                <th class="px-4 py-2 text-center text-xs font-bold text-gray-500 uppercase">Медиана</th>
                <th class="px-4 py-2 text-center text-xs font-bold text-gray-500 uppercase">Оценок</th>
                <th class="px-4 py-2 text-center text-xs font-bold text-green-600 uppercase">5</th>
                <th class="px-4 py-2 text-center text-xs font-bold text-blue-600 uppercase">4</th>
                <th class="px-4 py-2 text-center text-xs font-bold text-yellow-600 uppercase">3</th>
                <th class="px-4 py-2 text-center text-xs font-bold text-red-600 uppercase">2</th>
            </tr></thead><tbody class="bg-white divide-y divide-gray-200">`;
            
            AppState.subjects.forEach(subj => {
                const allGrades = AppState.students.map(s => s.grades[subj]);
                const m = calculateMetrics(allGrades);
                gHtml += `
                    <tr class="hover:bg-gray-50">
                        <td class="px-4 py-3 font-medium text-gray-900">${subj}</td>
                        <td class="px-4 py-3 text-center font-bold text-blue-600 bg-blue-50 rounded">${m.avg}</td>
                        <td class="px-4 py-3 text-center">${m.median}</td>
                        <td class="px-4 py-3 text-center text-gray-500">${m.count}</td>
                        <td class="px-4 py-3 text-center text-xs text-gray-500 border-l">${m.distribution[5]} <span class="text-gray-400">(${(m.distribution[5]/m.count*100 || 0).toFixed(0)}%)</span></td>
                        <td class="px-4 py-3 text-center text-xs text-gray-500">${m.distribution[4]} <span class="text-gray-400">(${(m.distribution[4]/m.count*100 || 0).toFixed(0)}%)</span></td>
                        <td class="px-4 py-3 text-center text-xs text-gray-500">${m.distribution[3]} <span class="text-gray-400">(${(m.distribution[3]/m.count*100 || 0).toFixed(0)}%)</span></td>
                        <td class="px-4 py-3 text-center text-xs text-gray-500">${m.distribution[2]} <span class="text-gray-400">(${(m.distribution[2]/m.count*100 || 0).toFixed(0)}%)</span></td>
                    </tr>
                `;
            });
            gHtml += `</tbody>`;
            generalTable.innerHTML = gHtml;

            // Class Stats
            const container = document.getElementById('classStatsContainer');
            container.innerHTML = '';
            
            const classes = [...new Set(AppState.students.map(s => s.class))].sort();
            
            if(classes.length === 0) {
                container.innerHTML = '<div class="text-center text-gray-500 py-10">Нет данных о классах</div>';
                return;
            }

            classes.forEach(cls => {
                const studentsInClass = AppState.students.filter(s => s.class === cls);
                
                const div = document.createElement('div');
                div.className = 'bg-white rounded-lg shadow-sm border border-gray-200 overflow-hidden mb-6';
                
                let cHtml = `
                    <div class="p-3 border-b border-gray-200 bg-gray-50 flex justify-between items-center">
                        <h3 class="font-bold text-gray-800 flex items-center"><i class="fas fa-users mr-2 text-gray-400"></i> Класс: ${cls}</h3>
                        <span class="text-xs text-gray-500 font-medium bg-white px-2 py-1 rounded border">${studentsInClass.length} уч.</span>
                    </div>
                    <div class="overflow-x-auto">
                        <table class="min-w-full divide-y divide-gray-200">
                             <thead class="bg-gray-50"><tr>
                                <th class="px-4 py-2 text-left text-xs uppercase font-medium">Предмет</th>
                                <th class="px-4 py-2 text-center text-xs uppercase font-medium">Сред.</th>
                                <th class="px-4 py-2 text-center text-xs uppercase font-medium">Мед.</th>
                                <th class="px-4 py-2 text-center text-xs uppercase text-green-600">5</th>
                                <th class="px-4 py-2 text-center text-xs uppercase text-blue-600">4</th>
                                <th class="px-4 py-2 text-center text-xs uppercase text-yellow-600">3</th>
                                <th class="px-4 py-2 text-center text-xs uppercase text-red-600">2</th>
                            </tr></thead>
                             <tbody>
                `;
                
                AppState.subjects.forEach(subj => {
                    const grades = studentsInClass.map(s => s.grades[subj]);
                    const m = calculateMetrics(grades);
                    cHtml += `
                        <tr class="border-b hover:bg-gray-50">
                            <td class="px-4 py-2 text-sm font-medium text-gray-700">${subj}</td>
                            <td class="px-4 py-2 text-sm text-center font-bold text-blue-600">${m.avg}</td>
                            <td class="px-4 py-2 text-sm text-center text-gray-600">${m.median}</td>
                            <td class="px-4 py-2 text-center text-xs text-gray-500 border-l border-gray-100">${m.distribution[5]}</td>
                            <td class="px-4 py-2 text-center text-xs text-gray-500">${m.distribution[4]}</td>
                            <td class="px-4 py-2 text-center text-xs text-gray-500">${m.distribution[3]}</td>
                            <td class="px-4 py-2 text-center text-xs text-gray-500">${m.distribution[2]}</td>
                        </tr>
                    `;
                });
                cHtml += `</tbody></table></div>`;
                div.innerHTML = cHtml;
                container.appendChild(div);
            });
        }

        // --- CHARTS ---
        let charts = {};

        function updateCharts() {
            const select = document.getElementById('chartClassSelect');
            const currentVal = select.value;
            const classes = [...new Set(AppState.students.map(s => s.class))].sort();
            
            select.innerHTML = '<option value="all">Все классы</option>';
            classes.forEach(c => {
                const opt = document.createElement('option');
                opt.value = c;
                opt.textContent = c;
                select.appendChild(opt);
            });
            select.value = currentVal;

            const selectedClass = select.value;
            let targetStudents = AppState.students;
            if(selectedClass !== 'all') {
                targetStudents = targetStudents.filter(s => s.class === selectedClass);
            }

            const avgData = [];
            const distData = {5:0, 4:0, 3:0, 2:0};

            AppState.subjects.forEach(subj => {
                const grades = targetStudents.map(s => s.grades[subj]);
                const m = calculateMetrics(grades);
                avgData.push(m.avg);
                
                distData[5] += m.distribution[5];
                distData[4] += m.distribution[4];
                distData[3] += m.distribution[3];
                distData[2] += m.distribution[2];
            });

            if(charts.avg) charts.avg.destroy();
            if(charts.dist) charts.dist.destroy();

            const commonOptions = {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: { position: 'bottom' }
                }
            };

            const ctxAvg = document.getElementById('avgChart').getContext('2d');
            charts.avg = new Chart(ctxAvg, {
                type: 'bar',
                data: {
                    labels: AppState.subjects,
                    datasets: [{
                        label: 'Средний балл',
                        data: avgData,
                        backgroundColor: '#3B82F6',
                        borderRadius: 4
                    }]
                },
                options: {
                    ...commonOptions,
                    scales: { y: { beginAtZero: true, max: 5 } }
                }
            });

            const ctxDist = document.getElementById('distChart').getContext('2d');
            charts.dist = new Chart(ctxDist, {
                type: 'doughnut',
                data: {
                    labels: ['5 (Отлично)', '4 (Хорошо)', '3 (Удовл.)', '2 (Неуд.)'],
                    datasets: [{
                        data: [distData[5], distData[4], distData[3], distData[2]],
                        backgroundColor: ['#10B981', '#3B82F6', '#F59E0B', '#EF4444'],
                        borderWidth: 0
                    }]
                },
                options: commonOptions
            });
        }

        // --- TOAST ---
        function showToast(message, type = 'info') {
            const toast = document.getElementById('toast');
            toast.textContent = message;
            toast.className = `toast show ${type === 'error' ? 'bg-red-500' : (type === 'success' ? 'bg-green-600' : 'bg-gray-800')}`;
            
            setTimeout(() => {
                toast.classList.remove('show');
            }, 3000);
        }

    

