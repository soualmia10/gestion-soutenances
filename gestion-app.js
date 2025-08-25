// Ce script a été mis à jour pour prendre en charge deux pages différentes :
// une pour l'encadreur (le gestionnaire) et une pour l'étudiant.
// Il utilise le même code pour les fonctionnalités communes et des fonctions spécifiques à chaque page.

// Tableaux globaux pour stocker les données
let defenses = [];
let students = [];
let juryMembers = [];

// Éléments DOM spécifiques à la page de l'encadreur
const defenseForm = document.getElementById('defense-form');
const defenseList = document.getElementById('defense-list');
const importFile = document.getElementById('import-file');
const exportBtn = document.getElementById('export-excel-btn');
const studentSelect = document.getElementById('student-select');
const jurySelect = document.getElementById('jury-select');

// Éléments DOM spécifiques à la page de l'étudiant
const studentForm = document.getElementById('student-form');
const generateBtn = document.getElementById('generate-btn');

document.addEventListener('DOMContentLoaded', () => {
    // Charge les données depuis le stockage local
    loadData();

    // Vérifie sur quelle page nous nous trouvons et exécute le code approprié
    if (defenseForm) {
        // Logique pour la page de l'encadreur
        renderDefenses();
        updateDashboard();
        renderOptions();

        // Événements
        defenseForm.addEventListener('submit', handleFormSubmit);
        defenseList.addEventListener('click', handleListClick);
        importFile.addEventListener('change', handleImportChange);
        exportBtn.addEventListener('click', exportDataToExcel);

        // Gestion des modales d'ajout/gestion
        document.querySelectorAll('.management-btn').forEach(button => {
            button.addEventListener('click', (event) => {
                const type = event.target.dataset.type;
                if (type === 'students') {
                    showModal('add-student-modal', 'students');
                } else if (type === 'jury') {
                    showModal('add-jury-modal', 'juryMembers');
                }
            });
        });

        document.getElementById('add-student-form').addEventListener('submit', handleAddStudent);
        document.getElementById('add-jury-form').addEventListener('submit', handleAddJury);
        document.getElementById('manage-students-btn').addEventListener('click', () => showManageModal('students'));
        document.getElementById('manage-jury-btn').addEventListener('click', () => showManageModal('juryMembers'));
        
        document.getElementById('manage-students-list').addEventListener('click', (e) => {
            if (e.target.classList.contains('delete-item-btn')) {
                const index = e.target.dataset.index;
                students.splice(index, 1);
                saveData();
                renderOptions();
                showManageModal('students');
                showNotification('Étudiant supprimé.', 'error');
                updateDashboard();
            }
        });

        document.getElementById('manage-jury-list').addEventListener('click', (e) => {
            if (e.target.classList.contains('delete-item-btn')) {
                const index = e.target.dataset.index;
                juryMembers.splice(index, 1);
                saveData();
                renderOptions();
                showManageModal('juryMembers');
                showNotification('Membre du jury supprimé.', 'error');
                updateDashboard();
            }
        });
    }

    if (studentForm) {
        // Logique pour la page de l'étudiant
        studentForm.addEventListener('submit', handleStudentFormSubmit);
    }

    // Événements communs
    document.querySelectorAll('.close-modal-btn').forEach(button => {
        button.addEventListener('click', (event) => {
            const modalId = event.target.closest('.modal').id;
            document.getElementById(modalId).style.display = 'none';
        });
    });

    window.addEventListener('click', (event) => {
        if (event.target.classList.contains('modal')) {
            event.target.style.display = 'none';
        }
    });
});

// Fonctions pour la page de l'encadreur
function handleFormSubmit(e) {
    e.preventDefault();
    const defenseId = document.getElementById('defense-id').value;
    const defense = {
        id: defenseId || Date.now(),
        student: document.getElementById('student-select').value,
        title: document.getElementById('defense-title').value,
        jury: Array.from(document.getElementById('jury-select').selectedOptions).map(option => option.value),
        date: document.getElementById('defense-date').value,
        time: document.getElementById('defense-time').value,
        room: document.getElementById('defense-room').value,
        status: document.getElementById('defense-status').value
    };

    if (defenseId) {
        const index = defenses.findIndex(d => d.id == defenseId);
        if (index !== -1) {
            defenses[index] = defense;
            showNotification('Soutenance mise à jour avec succès!');
        }
    } else {
        defenses.push(defense);
        showNotification('Soutenance ajoutée avec succès!');
    }
    saveData();
    renderDefenses();
    updateDashboard();
    defenseForm.reset();
    document.getElementById('add-defense-btn').textContent = 'Ajouter Soutenance';
}

function handleListClick(e) {
    if (e.target.classList.contains('edit-btn')) {
        const defenseId = e.target.closest('.defense-item').dataset.id;
        editDefense(defenseId);
    } else if (e.target.classList.contains('delete-btn')) {
        const defenseId = e.target.closest('.defense-item').dataset.id;
        deleteDefense(defenseId);
    }
}

function handleAddStudent(e) {
    e.preventDefault();
    const studentName = document.getElementById('student-name-input').value;
    const studentId = document.getElementById('student-id-input').value;
    if (studentName && studentId) {
        students.push({ id: studentId, name: studentName });
        saveData();
        renderOptions();
        updateDashboard();
        document.getElementById('add-student-modal').style.display = 'none';
        showNotification('Étudiant ajouté avec succès!');
        e.target.reset();
    }
}

function handleAddJury(e) {
    e.preventDefault();
    const juryName = document.getElementById('jury-name-input').value;
    const jurySpecialty = document.getElementById('jury-specialty-input').value;
    if (juryName && jurySpecialty) {
        juryMembers.push({ name: juryName, specialty: jurySpecialty });
        saveData();
        renderOptions();
        updateDashboard();
        document.getElementById('add-jury-modal').style.display = 'none';
        showNotification('Membre du jury ajouté avec succès!');
        e.target.reset();
    }
}

function handleImportChange(e) {
    const file = e.target.files[0];
    if (file) {
        const reader = new FileReader();
        reader.onload = function(event) {
            const data = event.target.result;
            const workbook = XLSX.read(data, { type: 'binary' });
            const sheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[sheetName];
            const jsonData = XLSX.utils.sheet_to_json(worksheet);
            importDataFromExcel(jsonData);
        };
        reader.readAsBinaryString(file);
    }
}

function importDataFromExcel(data) {
    data.forEach(item => {
        if (!students.some(s => s.name === item.Étudiant)) {
            students.push({ id: students.length + 1, name: item.Étudiant });
        }
        const juryNames = item['Membres du jury'].split(',').map(name => name.trim());
        juryNames.forEach(name => {
            if (!juryMembers.some(j => j.name === name)) {
                juryMembers.push({ name: name, specialty: 'N/A' });
            }
        });
        defenses.push({
            id: Date.now() + Math.random(),
            student: item.Étudiant,
            title: item.Titre,
            jury: juryNames,
            date: item.Date,
            time: item.Heure,
            room: item.Salle,
            status: 'planned'
        });
    });

    saveData();
    renderDefenses();
    renderOptions();
    updateDashboard();
    showNotification('Données importées avec succès!');
}

function exportDataToExcel() {
    const dataForExport = defenses.map(d => ({
        'Étudiant': d.student,
        'Titre': d.title,
        'Membres du jury': d.jury.join(', '),
        'Date': d.date,
        'Heure': d.time,
        'Salle': d.room,
        'Statut': getStatusInFrench(d.status)
    }));

    const worksheet = XLSX.utils.json_to_sheet(dataForExport);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Soutenances');
    XLSX.writeFile(workbook, 'Soutenances.xlsx');
}

function renderDefenses() {
    if (!defenseList) return;
    defenseList.innerHTML = '';
    defenses.forEach(defense => {
        const item = document.createElement('div');
        item.className = 'defense-item';
        item.dataset.id = defense.id;
        item.innerHTML = `
            <div class="defense-details">
                <h3>${defense.title}</h3>
                <p><strong>Étudiant:</strong> ${defense.student}</p>
                <p><strong>Jury:</strong> ${defense.jury.join(', ')}</p>
                <p><strong>Date:</strong> ${defense.date}</p>
                <p><strong>Heure:</strong> ${defense.time}</p>
                <p><strong>Salle:</strong> ${defense.room}</p>
                <p><strong>Statut:</strong> <span class="status-badge ${defense.status}">${getStatusInFrench(defense.status)}</span></p>
            </div>
            <div class="defense-actions">
                <button class="edit-btn"><i class="fas fa-edit"></i> Modifier</button>
                <button class="delete-btn"><i class="fas fa-trash"></i> Supprimer</button>
            </div>
        `;
        defenseList.appendChild(item);
    });
}

function editDefense(id) {
    const defense = defenses.find(d => d.id == id);
    if (defense) {
        document.getElementById('defense-id').value = defense.id;
        document.getElementById('student-select').value = defense.student;
        document.getElementById('defense-title').value = defense.title;
        const jurySelect = document.getElementById('jury-select');
        Array.from(jurySelect.options).forEach(option => {
            option.selected = defense.jury.includes(option.value);
        });
        document.getElementById('defense-date').value = defense.date;
        document.getElementById('defense-time').value = defense.time;
        document.getElementById('defense-room').value = defense.room;
        document.getElementById('defense-status').value = defense.status;
        document.getElementById('add-defense-btn').textContent = 'Mettre à jour Soutenance';
    }
}

function deleteDefense(id) {
    if (confirm('Êtes-vous sûr de vouloir supprimer cette soutenance?')) {
        defenses = defenses.filter(d => d.id != id);
        saveData();
        renderDefenses();
        updateDashboard();
        showNotification('Soutenance supprimée avec succès!', 'error');
    }
}

function renderOptions() {
    if (studentSelect) {
        studentSelect.innerHTML = '';
        students.forEach(student => {
            const option = document.createElement('option');
            option.value = student.name;
            option.textContent = student.name;
            studentSelect.appendChild(option);
        });
    }

    if (jurySelect) {
        jurySelect.innerHTML = '';
        juryMembers.forEach(member => {
            const option = document.createElement('option');
            option.value = member.name;
            option.textContent = member.name;
            jurySelect.appendChild(option);
        });
    }
}

function showModal(modalId) {
    const modal = document.getElementById(modalId);
    if (modal) {
        modal.style.display = 'block';
    }
}

function showManageModal(type) {
    const modal = document.getElementById(`manage-${type}-modal`);
    const list = document.getElementById(`manage-${type}-list`);
    if (!list) return;

    list.innerHTML = '';
    let items;
    if (type === 'students') {
        items = students;
    } else if (type === 'juryMembers') {
        items = juryMembers;
    }

    items.forEach((item, index) => {
        const li = document.createElement('li');
        li.innerHTML = `
            ${item.name} ${item.specialty ? `(${item.specialty})` : ''}
            <button class="delete-item-btn" data-index="${index}">Supprimer</button>
        `;
        list.appendChild(li);
    });

    modal.style.display = 'block';
}

function updateDashboard() {
    const plannedDefenses = defenses.filter(d => d.status === 'planned').length;
    const totalStudents = students.length;
    const totalJuryMembers = juryMembers.length;
    const uniqueRooms = [...new Set(defenses.map(d => d.room))];

    const plannedDefensesCard = document.querySelector('.dashboard-cards .card:nth-child(1) .card-value');
    if (plannedDefensesCard) {
        plannedDefensesCard.textContent = plannedDefenses;
    }
    const studentsCard = document.querySelector('.dashboard-cards .card:nth-child(2) .card-value');
    if (studentsCard) {
        studentsCard.textContent = totalStudents;
    }
    const juryCard = document.querySelector('.dashboard-cards .card:nth-child(3) .card-value');
    if (juryCard) {
        juryCard.textContent = totalJuryMembers;
    }
    const roomsCard = document.querySelector('.dashboard-cards .card:nth-child(4) .card-value');
    if (roomsCard) {
        roomsCard.textContent = uniqueRooms.length;
    }
}

// Fonctions pour la page de l'étudiant
function handleStudentFormSubmit(e) {
    e.preventDefault();
    const studentName = document.getElementById('student-name').value;
    const projectTitle = document.getElementById('project-title').value;
    
    generateCoverPage(studentName, projectTitle);
    showNotification('Page de garde générée!');
}

function generateCoverPage(studentName, projectTitle) {
    // Crée un nouveau document jsPDF
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF();
    
    // Définit la police et la taille
    doc.setFont('helvetica');
    doc.setFontSize(18);

    // Ajoute le contenu au PDF
    doc.text('Université de Boumerdès', 105, 30, { align: 'center' });
    doc.text('Faculté des Sciences de l\'Information et de la Communication', 105, 40, { align: 'center' });
    
    doc.setFontSize(24);
    doc.text('Projet de Fin d\'Études', 105, 80, { align: 'center' });
    
    doc.setFontSize(20);
    doc.text('Thème:', 105, 100, { align: 'center' });
    doc.setFontSize(20);
    doc.text(projectTitle, 105, 110, { align: 'center' });
    
    doc.setFontSize(16);
    doc.text('Présenté par:', 105, 140, { align: 'center' });
    doc.setFontSize(18);
    doc.text(studentName, 105, 150, { align: 'center' });

    doc.text('Année universitaire: 2023/2024', 105, 200, { align: 'center' });
    
    // Télécharge le PDF
    doc.save(`Page_de_garde_${studentName}.pdf`);
}


// Fonctions utilitaires communes
function loadData() {
    const storedDefenses = localStorage.getItem('defenses');
    const storedStudents = localStorage.getItem('students');
    const storedJuryMembers = localStorage.getItem('juryMembers');

    if (storedDefenses) {
        defenses = JSON.parse(storedDefenses);
    }
    if (storedStudents) {
        students = JSON.parse(storedStudents);
    }
    if (storedJuryMembers) {
        juryMembers = JSON.parse(storedJuryMembers);
    }
}

function saveData() {
    localStorage.setItem('defenses', JSON.stringify(defenses));
    localStorage.setItem('students', JSON.stringify(students));
    localStorage.setItem('juryMembers', JSON.stringify(juryMembers));
}

function getStatusInFrench(status) {
    switch (status) {
        case 'planned': return 'Planifiée';
        case 'completed': return 'Terminée';
        case 'pending': return 'En attente';
        default: return status;
    }
}

function showNotification(message, type = 'success') {
    const notification = document.getElementById('notification');
    if (!notification) return;
    notification.textContent = message;
    notification.className = 'notification';
    if (type === 'error') {
        notification.classList.add('error');
    }
    notification.style.display = 'block';
    setTimeout(() => {
        notification.style.display = 'none';
    }, 3000);
}
