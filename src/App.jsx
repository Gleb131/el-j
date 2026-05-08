import { BrowserRouter as Router, Routes, Route, Link, useParams, useNavigate, Navigate } from 'react-router-dom';
import { useState, useEffect, Fragment, useMemo } from 'react';
import * as XLSX from 'xlsx';
import './App.css';

// ---------- Учётные записи ----------
const TEACHER_CREDENTIALS = [
  { login: 'teacher', password: 'teacher123', name: 'Преподаватель' },
];

const STUDENT_CREDENTIALS = [
  { login: 'zaytsev',    password: '1234', group: '3-А', studentId: 1, name: 'Зайцев' },
  { login: 'fokin',      password: '1234', group: '3-А', studentId: 2, name: 'Фокин' },
  { login: 'ivanova',    password: '1234', group: '3-А', studentId: 3, name: 'Иванова' },
  { login: 'petrov',     password: '1234', group: '3-А', studentId: 4, name: 'Петров' },
  { login: 'sidorov',    password: '1234', group: '3-Б', studentId: 1, name: 'Сидоров' },
  { login: 'kuznetsova', password: '1234', group: '3-Б', studentId: 2, name: 'Кузнецова' },
  { login: 'mikhaylov',  password: '1234', group: '3-Б', studentId: 3, name: 'Михайлов' },
  { login: 'alekseeva',  password: '1234', group: '4-А', studentId: 1, name: 'Алексеева' },
  { login: 'dmitriev',   password: '1234', group: '4-А', studentId: 2, name: 'Дмитриев' },
  { login: 'nikolaev',   password: '1234', group: '4-Б', studentId: 1, name: 'Николаев' },
  { login: 'egorova',    password: '1234', group: '4-Б', studentId: 2, name: 'Егорова' },
  { login: 'volkov',     password: '1234', group: '4-Б', studentId: 3, name: 'Волков' },
  { login: 'semenov',    password: '1234', group: '5-А', studentId: 1, name: 'Семенов' },
  { login: 'andreeva',   password: '1234', group: '5-А', studentId: 2, name: 'Андреева' },
  { login: 'timofeev',   password: '1234', group: '5-Б', studentId: 1, name: 'Тимофеев' },
  { login: 'pavlova',    password: '1234', group: '5-Б', studentId: 2, name: 'Павлова' },
  { login: 'fedorov',    password: '1234', group: '5-Б', studentId: 3, name: 'Федоров' },
];

function authenticate(login, password) {
  const l = (login || '').trim().toLowerCase();
  const p = password || '';
  const t = TEACHER_CREDENTIALS.find(u => u.login === l && u.password === p);
  if (t) return { role: 'teacher', name: t.name, login: t.login };
  const s = STUDENT_CREDENTIALS.find(u => u.login === l && u.password === p);
  if (s) return { role: 'student', name: s.name, login: s.login, group: s.group, studentId: s.studentId };
  return null;
}

// ---------- Данные по умолчанию ----------
const DEFAULT_GROUPS = ['3-А', '3-Б', '4-А', '4-Б', '5-А', '5-Б'];

const DEFAULT_SUBJECTS_BY_GROUP = {
  '3-А': [
    { id: 1, name: 'Русский язык' },
    { id: 2, name: 'Математика' },
    { id: 3, name: 'Литература' },
  ],
  '3-Б': [
    { id: 1, name: 'Русский язык' },
    { id: 2, name: 'Математика' },
    { id: 3, name: 'Английский язык' },
  ],
  '4-А': [
    { id: 1, name: 'Русский язык' },
    { id: 2, name: 'Математика' },
    { id: 3, name: 'Окружающий мир' },
  ],
  '4-Б': [
    { id: 1, name: 'Русский язык' },
    { id: 2, name: 'Математика' },
    { id: 3, name: 'История' },
  ],
  '5-А': [
    { id: 1, name: 'Русский язык' },
    { id: 2, name: 'Алгебра' },
    { id: 3, name: 'Физика' },
  ],
  '5-Б': [
    { id: 1, name: 'Русский язык' },
    { id: 2, name: 'Алгебра' },
    { id: 3, name: 'Биология' },
  ],
};

const DEFAULT_STUDENTS_BY_GROUP = {
  '3-А': [
    { id: 1, name: 'Зайцев' },
    { id: 2, name: 'Фокин' },
    { id: 3, name: 'Иванова' },
    { id: 4, name: 'Петров' },
  ],
  '3-Б': [
    { id: 1, name: 'Сидоров' },
    { id: 2, name: 'Кузнецова' },
    { id: 3, name: 'Михайлов' },
  ],
  '4-А': [
    { id: 1, name: 'Алексеева' },
    { id: 2, name: 'Дмитриев' },
  ],
  '4-Б': [
    { id: 1, name: 'Николаев' },
    { id: 2, name: 'Егорова' },
    { id: 3, name: 'Волков' },
  ],
  '5-А': [
    { id: 1, name: 'Семенов' },
    { id: 2, name: 'Андреева' },
  ],
  '5-Б': [
    { id: 1, name: 'Тимофеев' },
    { id: 2, name: 'Павлова' },
    { id: 3, name: 'Федоров' },
  ],
};

const LESSON_TYPES = ['Лекция', 'Практика', 'Лабораторная', 'Семинар', 'Контрольная', 'Самостоятельная'];

// ---------- Утилиты ----------
function parseGrade(value) {
  if (value === null || value === undefined || value === '') return null;
  const n = parseFloat(String(value).replace(',', '.'));
  if (isNaN(n) || n <= 0) return null;
  return n;
}

function averageOf(values) {
  const nums = values.map(parseGrade).filter(n => n !== null);
  if (nums.length === 0) return null;
  return nums.reduce((a, b) => a + b, 0) / nums.length;
}

function computeStudentSubjectAverage(group, subjectId, studentId) {
  try {
    const saved = localStorage.getItem(`journal_grades_${group}_${subjectId}`);
    if (!saved) return null;
    const allLessons = JSON.parse(saved);
    const studentGrades = Object.values(allLessons).map(l => l.grades?.[studentId]);
    return averageOf(studentGrades);
  } catch {
    return null;
  }
}

function averageColor(avg) {
  if (avg === null) return 'na';
  if (avg >= 4.5) return 'excellent';
  if (avg >= 3.5) return 'good';
  if (avg >= 2.5) return 'ok';
  return 'low';
}

// ---------- Login ----------
function LoginPage({ onLogin }) {
  const [login, setLogin] = useState('');
  const [password, setPassword] = useState('');
  const [error, setError] = useState('');
  const [showHint, setShowHint] = useState(false);

  const handleSubmit = (e) => {
    e.preventDefault();
    const user = authenticate(login, password);
    if (user) {
      setError('');
      onLogin(user);
    } else {
      setError('Неверный логин или пароль');
    }
  };

  return (
    <div className="login-screen">
      <div className="login-bg-blob blob1" />
      <div className="login-bg-blob blob2" />
      <div className="login-bg-blob blob3" />

      <div className="login-card">
        <div className="login-header">
          <div className="login-logo">
            <svg viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
              <path d="M3 5.5C3 4.67157 3.67157 4 4.5 4H10C11.1046 4 12 4.89543 12 6V20C12 18.8954 11.1046 18 10 18H4.5C3.67157 18 3 17.3284 3 16.5V5.5Z" fill="currentColor"/>
              <path d="M21 5.5C21 4.67157 20.3284 4 19.5 4H14C12.8954 4 12 4.89543 12 6V20C12 18.8954 12.8954 18 14 18H19.5C20.3284 18 21 17.3284 21 16.5V5.5Z" fill="currentColor" opacity="0.7"/>
            </svg>
          </div>
          <h1>Электронный журнал</h1>
          <p className="login-subtitle">Череповецкий химико-технологический колледж</p>
        </div>

        <form onSubmit={handleSubmit} className="login-form">
          <label className="login-label">
            <span>Логин</span>
            <input
              type="text"
              value={login}
              onChange={(e) => setLogin(e.target.value)}
              placeholder="Введите логин"
              autoComplete="username"
              autoFocus
            />
          </label>
          <label className="login-label">
            <span>Пароль</span>
            <input
              type="password"
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              placeholder="Введите пароль"
              autoComplete="current-password"
            />
          </label>

          {error && <div className="login-error">{error}</div>}

          <button type="submit" className="login-btn">Войти</button>
        </form>

        <button type="button" className="login-hint-toggle" onClick={() => setShowHint(s => !s)}>
          {showHint ? '▴ Скрыть тестовые учётные записи' : '▾ Показать тестовые учётные записи'}
        </button>

        {showHint && (
          <div className="login-hint">
            <div className="hint-row">
              <span className="hint-label">Преподаватель</span>
              <code>teacher</code> · <code>teacher123</code>
            </div>
            <div className="hint-divider" />
            <div className="hint-row hint-row-block">
              <span className="hint-label">Ученики (пароль для всех: <code>1234</code>)</span>
              <div className="hint-students">
                {STUDENT_CREDENTIALS.map(s => (
                  <span key={s.login} className="hint-chip">
                    <code>{s.login}</code> — {s.name} ({s.group})
                  </span>
                ))}
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

// ---------- Group Selector ----------
function GroupSelector({ selectedGroup, onGroupChange }) {
  const [isOpen, setIsOpen] = useState(false);
  return (
    <div className="group-selector-dropdown">
      <button className="group-selector-btn" onClick={() => setIsOpen(!isOpen)}>
        <span className="group-icon">●</span> Группа {selectedGroup}
        <span className="dropdown-arrow">{isOpen ? '▴' : '▾'}</span>
      </button>
      {isOpen && (
        <div className="group-dropdown-menu">
          {DEFAULT_GROUPS.map(group => (
            <button
              key={group}
              className={`group-dropdown-item ${selectedGroup === group ? 'active' : ''}`}
              onClick={() => { onGroupChange(group); setIsOpen(false); }}
            >
              {group}
            </button>
          ))}
        </div>
      )}
    </div>
  );
}

// ---------- KTP ----------
function KTPPage({ selectedGroup, subjectId, onTopicsChange, user }) {
  const canEdit = user.role === 'teacher';
  const [topics, setTopics] = useState([]);
  const [startDate, setStartDate] = useState('');
  const [endDate, setEndDate] = useState('');
  const [editingTopic, setEditingTopic] = useState(null);
  const [editForm, setEditForm] = useState({ topic: '', type: '', homework: '' });

  useEffect(() => {
    if (subjectId) {
      const key = `ktp_${selectedGroup}_${subjectId}`;
      const saved = localStorage.getItem(key);
      if (saved) {
        setTopics(JSON.parse(saved));
      } else {
        const defaultTopics = [
          { id: 1, number: 1, date: '2026-09-01', topic: 'Введение в предмет', type: 'Лекция', homework: '§1 читать', status: false },
          { id: 2, number: 2, date: '2026-09-08', topic: 'Тема 1. Основные понятия', type: 'Комбинированный', homework: '§2, упр.5', status: false },
        ];
        setTopics(defaultTopics);
        localStorage.setItem(key, JSON.stringify(defaultTopics));
      }
    }
  }, [selectedGroup, subjectId]);

  const saveTopics = (newTopics) => {
    setTopics(newTopics);
    localStorage.setItem(`ktp_${selectedGroup}_${subjectId}`, JSON.stringify(newTopics));
    if (onTopicsChange) onTopicsChange(newTopics);
  };

  const generateByDates = () => {
    if (!startDate || !endDate) { alert('Выберите диапазон дат'); return; }
    const start = new Date(startDate);
    const end = new Date(endDate);
    const days = [];
    for (let d = new Date(start); d <= end; d.setDate(d.getDate() + 1)) {
      const dayOfWeek = d.getDay();
      if (dayOfWeek >= 1 && dayOfWeek <= 5) {
        const year = d.getFullYear();
        const month = String(d.getMonth() + 1).padStart(2, '0');
        const day = String(d.getDate()).padStart(2, '0');
        days.push(`${year}-${month}-${day}`);
      }
    }
    if (days.length === 0) { alert('В выбранном диапазоне нет будних дней'); return; }
    const newTopics = [...topics];
    const lastNumber = topics.length > 0 ? Math.max(...topics.map(t => t.number)) : 0;
    days.forEach((date, index) => {
      newTopics.push({
        id: Date.now() + index,
        number: lastNumber + index + 1,
        date,
        topic: `Тема ${lastNumber + index + 1}`,
        type: LESSON_TYPES[0],
        homework: '',
        status: false,
      });
    });
    saveTopics(newTopics);
    alert(`Добавлено ${days.length} тем`);
  };

  const addTopic = () => {
    const newNumber = topics.length > 0 ? Math.max(...topics.map(t => t.number)) + 1 : 1;
    saveTopics([...topics, {
      id: Date.now(), number: newNumber, date: '', topic: 'Новая тема',
      type: LESSON_TYPES[0], homework: '', status: false,
    }]);
  };

  const deleteTopic = (id) => {
    if (window.confirm('Удалить тему? Это также удалит урок из журнала!')) {
      const newTopics = topics.filter(t => t.id !== id);
      newTopics.forEach((t, idx) => { t.number = idx + 1; });
      saveTopics(newTopics);
    }
  };

  const startEdit = (topic) => {
    setEditingTopic(topic.id);
    setEditForm({ topic: topic.topic, type: topic.type, homework: topic.homework });
  };

  const saveEdit = (id) => {
    saveTopics(topics.map(t => t.id === id ? { ...t, ...editForm } : t));
    setEditingTopic(null);
  };

  const updateDate = (id, date) => {
    saveTopics(topics.map(t => t.id === id ? { ...t, date } : t));
  };

  const toggleStatus = (id) => {
    saveTopics(topics.map(t => t.id === id ? { ...t, status: !t.status } : t));
  };

  return (
    <div className="ktp-container">
      {canEdit && (
        <div className="generate-section">
          <div className="generate-title">Создать темы на период</div>
          <div className="generate-controls">
            <label>От:</label>
            <input type="date" value={startDate} onChange={(e) => setStartDate(e.target.value)} className="date-input" />
            <label>До:</label>
            <input type="date" value={endDate} onChange={(e) => setEndDate(e.target.value)} className="date-input" />
            <button onClick={generateByDates} className="generate-btn">Сгенерировать темы</button>
          </div>
        </div>
      )}

      <div className="ktp-actions-header">
        {canEdit ? (
          <button onClick={addTopic} className="add-topic-btn">+ Добавить тему</button>
        ) : <span />}
        <span className="topics-count">Всего тем: {topics.length}</span>
      </div>

      <div className="ktp-table-wrapper">
        <table className="ktp-table">
          <thead>
            <tr>
              <th>№</th>
              <th>Дата</th>
              <th>Тема урока</th>
              <th>Тип занятия</th>
              <th>Домашнее задание</th>
              <th>Статус</th>
              {canEdit && <th>Действия</th>}
            </tr>
          </thead>
          <tbody>
            {topics.map(topic => (
              <tr key={topic.id} className={topic.status ? 'topic-completed' : ''}>
                <td className="num-cell">{topic.number}</td>
                <td>
                  {canEdit ? (
                    <input
                      type="date"
                      value={topic.date}
                      onChange={(e) => updateDate(topic.id, e.target.value)}
                      className="ktp-date-input"
                    />
                  ) : (
                    <span className="ktp-date-text">{topic.date ? topic.date.split('-').reverse().join('.') : '—'}</span>
                  )}
                </td>
                <td>
                  {editingTopic === topic.id && canEdit ? (
                    <input value={editForm.topic} onChange={(e) => setEditForm({ ...editForm, topic: e.target.value })} className="ktp-edit-input" />
                  ) : (<span className="ktp-topic-text">{topic.topic}</span>)}
                </td>
                <td>
                  {editingTopic === topic.id && canEdit ? (
                    <select value={editForm.type} onChange={(e) => setEditForm({ ...editForm, type: e.target.value })} className="ktp-edit-select">
                      {LESSON_TYPES.map(type => <option key={type} value={type}>{type}</option>)}
                    </select>
                  ) : (<span className="ktp-type-text">{topic.type}</span>)}
                </td>
                <td>
                  {editingTopic === topic.id && canEdit ? (
                    <input value={editForm.homework} onChange={(e) => setEditForm({ ...editForm, homework: e.target.value })} className="ktp-edit-input" placeholder="Домашнее задание" />
                  ) : (<span className="ktp-homework-text">{topic.homework || '—'}</span>)}
                </td>
                <td>
                  <button
                    className={`status-btn ${topic.status ? 'completed' : 'pending'} ${!canEdit ? 'readonly' : ''}`}
                    onClick={() => canEdit && toggleStatus(topic.id)}
                    disabled={!canEdit}
                  >
                    {topic.status ? 'Проведён' : 'Не проведён'}
                  </button>
                </td>
                {canEdit && (
                  <td className="ktp-actions">
                    {editingTopic === topic.id ? (
                      <button onClick={() => saveEdit(topic.id)} className="save-edit-btn" title="Сохранить">Сохранить</button>
                    ) : (
                      <button onClick={() => startEdit(topic)} className="edit-topic-btn" title="Редактировать">Изменить</button>
                    )}
                    <button onClick={() => deleteTopic(topic.id)} className="delete-topic-btn" title="Удалить">Удалить</button>
                  </td>
                )}
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {topics.length === 0 && (
        <div className="empty-ktp">
          <p>Нет тем в КТП. {canEdit ? 'Создайте темы по датам или добавьте вручную.' : 'Преподаватель ещё не добавил темы.'}</p>
        </div>
      )}
    </div>
  );
}

// ---------- Subject Detail (Journal) ----------
function SubjectDetailPage({ selectedGroup, user }) {
  const canEdit = user.role === 'teacher';
  const { id } = useParams();
  const navigate = useNavigate();
  const [subject, setSubject] = useState(null);
  const [activeTab, setActiveTab] = useState('journal');

  const [students, setStudents] = useState([]);
  const [lessons, setLessons] = useState({});
  const [groupedLessons, setGroupedLessons] = useState([]);

  const [topics, setTopics] = useState([]);
  const [isLoading, setIsLoading] = useState(true);

  const [startDate, setStartDate] = useState('');
  const [endDate, setEndDate] = useState('');
  const [filteredGroupedLessons, setFilteredGroupedLessons] = useState([]);

  const [sliderIndex, setSliderIndex] = useState(0);
  const [visibleDates, setVisibleDates] = useState([]);

  useEffect(() => {
    const saved = localStorage.getItem(`subjects_${selectedGroup}`);
    if (saved) {
      const found = JSON.parse(saved).find(s => s.id === parseInt(id));
      setSubject(found);
    }
  }, [id, selectedGroup]);

  useEffect(() => {
    const key = `students_${selectedGroup}`;
    const saved = localStorage.getItem(key);
    if (saved) {
      setStudents(JSON.parse(saved));
    } else {
      const defaultStudents = DEFAULT_STUDENTS_BY_GROUP[selectedGroup] || [];
      setStudents(defaultStudents);
      localStorage.setItem(key, JSON.stringify(defaultStudents));
    }
  }, [selectedGroup]);

  useEffect(() => {
    if (!subject || !selectedGroup) return;
    setIsLoading(true);
    const ktpKey = `ktp_${selectedGroup}_${subject.id}`;
    const savedKTP = localStorage.getItem(ktpKey);
    let loadedTopics = [];
    if (savedKTP) {
      loadedTopics = JSON.parse(savedKTP);
    } else {
      loadedTopics = [
        { id: 1, number: 1, date: '2026-09-01', topic: 'Введение в предмет', type: 'Лекция', homework: '§1 читать', status: false },
        { id: 2, number: 2, date: '2026-09-08', topic: 'Тема 1. Основные понятия', type: 'Комбинированный', homework: '§2, упр.5', status: false },
      ];
      localStorage.setItem(ktpKey, JSON.stringify(loadedTopics));
    }
    setTopics(loadedTopics);

    const gradesKey = `journal_grades_${selectedGroup}_${subject.id}`;
    const savedGrades = localStorage.getItem(gradesKey);
    let loadedGrades = savedGrades ? JSON.parse(savedGrades) : {};

    const newLessons = {};
    loadedTopics.forEach(topic => {
      const lessonKey = `${topic.date}_${topic.id}`;
      if (loadedGrades[lessonKey] && loadedGrades[lessonKey].grades) {
        newLessons[lessonKey] = {
          topicId: topic.id, topic: topic.topic, type: topic.type, date: topic.date,
          grades: loadedGrades[lessonKey].grades
        };
      } else {
        const grades = {};
        students.forEach(s => { grades[s.id] = ''; });
        newLessons[lessonKey] = {
          topicId: topic.id, topic: topic.topic, type: topic.type, date: topic.date, grades
        };
      }
    });
    setLessons(newLessons);
    setIsLoading(false);
  }, [subject, selectedGroup, students]);

  useEffect(() => {
    if (!subject || !selectedGroup || isLoading || !canEdit) return;
    const gradesOnly = {};
    Object.keys(lessons).forEach(key => {
      gradesOnly[key] = { grades: lessons[key].grades };
    });
    localStorage.setItem(`journal_grades_${selectedGroup}_${subject.id}`, JSON.stringify(gradesOnly));
  }, [lessons, subject, selectedGroup, isLoading, canEdit]);

  useEffect(() => {
    const grouped = {};
    Object.keys(lessons).forEach(key => {
      const lesson = lessons[key];
      if (!grouped[lesson.date]) grouped[lesson.date] = [];
      grouped[lesson.date].push({
        lessonId: key, topicId: lesson.topicId, topic: lesson.topic, type: lesson.type, grades: lesson.grades
      });
    });
    const sortedDates = Object.keys(grouped).sort();
    setGroupedLessons(sortedDates.map(date => ({ date, lessons: grouped[date] })));
  }, [lessons]);

  useEffect(() => {
    if (!startDate || !endDate) { setFilteredGroupedLessons(groupedLessons); return; }
    const start = new Date(startDate);
    const end = new Date(endDate);
    const filtered = groupedLessons.filter(day => {
      const lessonDate = new Date(day.date);
      return lessonDate >= start && lessonDate <= end;
    });
    setFilteredGroupedLessons(filtered);
    setSliderIndex(0);
  }, [startDate, endDate, groupedLessons]);

  useEffect(() => {
    const daysToShow = 5;
    const startIdx = Math.min(sliderIndex, Math.max(0, filteredGroupedLessons.length - daysToShow));
    setVisibleDates(filteredGroupedLessons.slice(startIdx, startIdx + daysToShow));
  }, [filteredGroupedLessons, sliderIndex]);

  // Видимые ученики (студент видит только себя)
  const visibleStudents = useMemo(() => {
    if (user.role === 'student') {
      return students.filter(s => s.id === user.studentId);
    }
    return students;
  }, [students, user]);

  // Средние баллы по студентам
  const averages = useMemo(() => {
    const result = {};
    visibleStudents.forEach(student => {
      const allGrades = Object.values(lessons).map(l => l.grades?.[student.id]);
      result[student.id] = averageOf(allGrades);
    });
    return result;
  }, [lessons, visibleStudents]);

  const updateGrade = (lessonKey, studentId, value) => {
    if (!canEdit) return;
    setLessons(prev => ({
      ...prev,
      [lessonKey]: {
        ...prev[lessonKey],
        grades: { ...prev[lessonKey].grades, [studentId]: value }
      }
    }));
  };

  const addStudent = () => {
    const name = prompt('Введите ФИО ученика:');
    if (name?.trim()) {
      const newStudent = { id: Date.now(), name: name.trim() };
      const newStudents = [...students, newStudent];
      setStudents(newStudents);
      localStorage.setItem(`students_${selectedGroup}`, JSON.stringify(newStudents));
      setLessons(prev => {
        const newLessons = { ...prev };
        Object.keys(newLessons).forEach(key => { newLessons[key].grades[newStudent.id] = ''; });
        return newLessons;
      });
    }
  };

  const deleteStudent = (studentId) => {
    if (window.confirm('Удалить ученика? Оценки будут удалены!')) {
      const newStudents = students.filter(s => s.id !== studentId);
      setStudents(newStudents);
      localStorage.setItem(`students_${selectedGroup}`, JSON.stringify(newStudents));
      setLessons(prev => {
        const newLessons = { ...prev };
        Object.keys(newLessons).forEach(key => { delete newLessons[key].grades[studentId]; });
        return newLessons;
      });
    }
  };

  const handleTopicsChange = (newTopics) => {
    setTopics(newTopics);
    const gradesKey = `journal_grades_${selectedGroup}_${subject.id}`;
    const savedGrades = localStorage.getItem(gradesKey);
    let loadedGrades = savedGrades ? JSON.parse(savedGrades) : {};
    const newLessons = {};
    newTopics.forEach(topic => {
      const lessonKey = `${topic.date}_${topic.id}`;
      if (loadedGrades[lessonKey] && loadedGrades[lessonKey].grades) {
        newLessons[lessonKey] = {
          topicId: topic.id, topic: topic.topic, type: topic.type, date: topic.date,
          grades: loadedGrades[lessonKey].grades
        };
      } else {
        const grades = {};
        students.forEach(s => { grades[s.id] = ''; });
        newLessons[lessonKey] = {
          topicId: topic.id, topic: topic.topic, type: topic.type, date: topic.date, grades
        };
      }
    });
    setLessons(newLessons);
  };

  const formatDateForDisplay = (dateStr) => {
    if (!dateStr) return '';
    const [year, month, day] = dateStr.split('-');
    return `${day}.${month}.${year}`;
  };

  if (isLoading) return <div className="page"><div className="loading">Загрузка...</div></div>;
  if (!subject) return <div className="page"><div className="loading">Предмет не найден...</div></div>;

  const myAverage = user.role === 'student' ? averages[user.studentId] : null;

  return (
    <div className="page subject-page">
      <div className="subject-header">
        <button className="back-btn" onClick={() => navigate('/')}>← Назад</button>
        <div className="subject-header-text">
          <h2 className="page-title">{subject.name}</h2>
          <span className="page-subtitle">Группа {selectedGroup}</span>
        </div>
        {user.role === 'student' && (
          <div className={`avg-badge avg-${averageColor(myAverage)}`}>
            <span className="avg-label">Средний балл</span>
            <span className="avg-value">{myAverage !== null ? myAverage.toFixed(2) : '—'}</span>
          </div>
        )}
      </div>

      <div className="tabs">
        <button className={`tab ${activeTab === 'journal' ? 'active' : ''}`} onClick={() => setActiveTab('journal')}>
          Журнал
        </button>
        <button className={`tab ${activeTab === 'ktp' ? 'active' : ''}`} onClick={() => setActiveTab('ktp')}>
          КТП
        </button>
      </div>

      {activeTab === 'ktp' && (
        <KTPPage selectedGroup={selectedGroup} subjectId={subject.id} onTopicsChange={handleTopicsChange} user={user} />
      )}

      {activeTab === 'journal' && (
        <>
          <div className="date-range-picker">
            <div className="date-inputs">
              <label>От:</label>
              <input type="date" value={startDate} onChange={(e) => setStartDate(e.target.value)} />
              <label>До:</label>
              <input type="date" value={endDate} onChange={(e) => setEndDate(e.target.value)} />
              {(startDate || endDate) && (
                <button className="reset-dates" onClick={() => { setStartDate(''); setEndDate(''); }}>
                  Сбросить
                </button>
              )}
            </div>
          </div>

          {filteredGroupedLessons.length > 5 && (
            <div className="date-slider journal-slider">
              <input
                type="range"
                min="0"
                max={Math.max(0, filteredGroupedLessons.length - 5)}
                value={sliderIndex}
                onChange={(e) => setSliderIndex(parseInt(e.target.value))}
                className="slider"
              />
              <div className="slider-labels">
                <span>{formatDateForDisplay(filteredGroupedLessons[0]?.date) || '—'}</span>
                <span>{formatDateForDisplay(filteredGroupedLessons[filteredGroupedLessons.length - 1]?.date) || '—'}</span>
              </div>
            </div>
          )}

          {visibleDates.length > 0 && visibleStudents.length > 0 ? (
            <div className="journal-wrapper">
              <table className="journal-table" cellSpacing="0" cellPadding="0">
                <thead>
                  <tr>
                    <th className="student-col">Ученик</th>
                    {visibleDates.map(day => (
                      <th key={day.date} colSpan={day.lessons.length} className="date-header">
                        {formatDateForDisplay(day.date)}
                      </th>
                    ))}
                    <th className="avg-col">Средний</th>
                  </tr>
                  <tr>
                    <th className="student-col"></th>
                    {visibleDates.map(day => (
                      <Fragment key={day.date}>
                        {day.lessons.map(lesson => (
                          <th key={lesson.lessonId} className="lesson-header">
                            <div className="lesson-controls">
                              <div className="lesson-topic">{lesson.topic}</div>
                              <div className="lesson-type-badge">{lesson.type}</div>
                            </div>
                          </th>
                        ))}
                      </Fragment>
                    ))}
                    <th className="avg-col"></th>
                  </tr>
                  <tr>
                    <th className="student-col"></th>
                    {visibleDates.map(day => (
                      <Fragment key={day.date}>
                        {day.lessons.map(lesson => (
                          <th key={`${lesson.lessonId}-grade`} className="grade-header">Оценка</th>
                        ))}
                      </Fragment>
                    ))}
                    <th className="avg-col"></th>
                  </tr>
                </thead>
                <tbody>
                  {visibleStudents.map(student => {
                    const avg = averages[student.id];
                    return (
                      <tr key={student.id}>
                        <td className="student-name-cell">
                          {student.name}
                          {canEdit && (
                            <button className="delete-student-btn" onClick={() => deleteStudent(student.id)}>×</button>
                          )}
                        </td>
                        {visibleDates.map(day => (
                          <Fragment key={day.date}>
                            {day.lessons.map(lesson => (
                              <td key={`${lesson.lessonId}-${student.id}`} className="grade-cell">
                                <input
                                  type="text"
                                  className="grade-input"
                                  value={lesson.grades[student.id] || ''}
                                  onChange={(e) => updateGrade(lesson.lessonId, student.id, e.target.value)}
                                  placeholder="—"
                                  readOnly={!canEdit}
                                />
                              </td>
                            ))}
                          </Fragment>
                        ))}
                        <td className={`avg-cell avg-${averageColor(avg)}`}>
                          {avg !== null ? avg.toFixed(2) : '—'}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          ) : (
            <div className="empty-journal">
              {groupedLessons.length === 0 ? (
                <>
                  <p>Нет уроков. {canEdit ? 'Сначала создайте темы в КТП!' : 'Преподаватель ещё не добавил темы.'}</p>
                  {canEdit && (
                    <button onClick={() => setActiveTab('ktp')} className="go-to-ktp-btn">Перейти в КТП</button>
                  )}
                </>
              ) : (
                <p>В выбранном диапазоне дат нет уроков.</p>
              )}
            </div>
          )}

          {canEdit && (
            <div className="journal-actions">
              <button onClick={addStudent} className="add-student-btn">+ Добавить ученика</button>
              <span className="autosave-hint">Оценки сохраняются автоматически</span>
            </div>
          )}
        </>
      )}
    </div>
  );
}

// ---------- Subjects List ----------
function SubjectsPage({ selectedGroup, user }) {
  const canEdit = user.role === 'teacher';
  const [subjects, setSubjects] = useState([]);
  const [newSubject, setNewSubject] = useState('');
  const [refreshKey, setRefreshKey] = useState(0);

  useEffect(() => {
    const key = `subjects_${selectedGroup}`;
    const saved = localStorage.getItem(key);
    if (saved) {
      setSubjects(JSON.parse(saved));
    } else {
      const defaultSubjects = DEFAULT_SUBJECTS_BY_GROUP[selectedGroup] || [];
      setSubjects(defaultSubjects);
      localStorage.setItem(key, JSON.stringify(defaultSubjects));
    }
  }, [selectedGroup]);

  // Пересчитывать средние при возвращении на страницу
  useEffect(() => {
    const handler = () => setRefreshKey(k => k + 1);
    window.addEventListener('focus', handler);
    return () => window.removeEventListener('focus', handler);
  }, []);

  const saveSubjects = (newSubjects) => {
    setSubjects(newSubjects);
    localStorage.setItem(`subjects_${selectedGroup}`, JSON.stringify(newSubjects));
  };

  const addSubject = () => {
    if (newSubject.trim()) {
      saveSubjects([...subjects, { id: Date.now(), name: newSubject.trim() }]);
      setNewSubject('');
    }
  };

  const deleteSubject = (id, e) => {
    e.preventDefault();
    e.stopPropagation();
    if (window.confirm('Удалить предмет? Все КТП и оценки будут удалены!')) {
      saveSubjects(subjects.filter(s => s.id !== id));
      localStorage.removeItem(`ktp_${selectedGroup}_${id}`);
      localStorage.removeItem(`journal_grades_${selectedGroup}_${id}`);
    }
  };

  // Средний балл для студента по каждому предмету
  const studentAverages = useMemo(() => {
    if (user.role !== 'student') return {};
    const result = {};
    subjects.forEach(s => {
      result[s.id] = computeStudentSubjectAverage(selectedGroup, s.id, user.studentId);
    });
    return result;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [subjects, selectedGroup, user, refreshKey]);

  return (
    <div className="page subjects-page">
      <div className="subjects-page-head">
        <h2 className="page-title">{user.role === 'student' ? 'Мои предметы' : 'Предметы'}</h2>
        <span className="page-subtitle">Группа {selectedGroup}</span>
      </div>

      <div className="subjects-grid">
        {subjects.map(subject => {
          const avg = studentAverages[subject.id];
          return (
            <Link to={`/subject/${subject.id}`} key={subject.id} className="subject-square">
              <div className="square-name">{subject.name}</div>
              {user.role === 'student' && (
                <div className={`square-avg avg-${averageColor(avg)}`}>
                  {avg !== null ? `Ср. балл: ${avg.toFixed(2)}` : 'Нет оценок'}
                </div>
              )}
              {canEdit && (
                <button className="square-delete" onClick={(e) => deleteSubject(subject.id, e)}>×</button>
              )}
            </Link>
          );
        })}
        {subjects.length === 0 && (
          <div className="empty-grid"><p>Нет предметов. {canEdit ? 'Добавьте первый предмет!' : ''}</p></div>
        )}
      </div>

      {canEdit && (
        <div className="add-subject-form">
          <input
            type="text"
            placeholder="Название нового предмета"
            value={newSubject}
            onChange={(e) => setNewSubject(e.target.value)}
            onKeyPress={(e) => e.key === 'Enter' && addSubject()}
          />
          <button onClick={addSubject}>+ Добавить предмет</button>
        </div>
      )}
    </div>
  );
}

// ---------- Final Grades (сводная по средним баллам) ----------
function FinalGradesPage({ selectedGroup, user }) {
  const [subjects, setSubjects] = useState([]);
  const [students, setStudents] = useState([]);

  useEffect(() => {
    const subjSaved = localStorage.getItem(`subjects_${selectedGroup}`);
    setSubjects(subjSaved ? JSON.parse(subjSaved) : (DEFAULT_SUBJECTS_BY_GROUP[selectedGroup] || []));
    const stuSaved = localStorage.getItem(`students_${selectedGroup}`);
    setStudents(stuSaved ? JSON.parse(stuSaved) : (DEFAULT_STUDENTS_BY_GROUP[selectedGroup] || []));
  }, [selectedGroup]);

  const visibleStudents = useMemo(() => {
    if (user.role === 'student') return students.filter(s => s.id === user.studentId);
    return students;
  }, [students, user]);

  const matrix = useMemo(() => {
    const result = {};
    visibleStudents.forEach(student => {
      result[student.id] = {};
      let totalSum = 0;
      let totalCount = 0;
      subjects.forEach(subject => {
        const avg = computeStudentSubjectAverage(selectedGroup, subject.id, student.id);
        result[student.id][subject.id] = avg;
        if (avg !== null) {
          totalSum += avg;
          totalCount++;
        }
      });
      result[student.id].total = totalCount > 0 ? totalSum / totalCount : null;
    });
    return result;
  }, [visibleStudents, subjects, selectedGroup]);

  const exportToExcel = () => {
    const headers = ['Ученик', ...subjects.map(s => s.name), 'Общий средний'];
    const rows = visibleStudents.map(student => [
      student.name,
      ...subjects.map(s => {
        const avg = matrix[student.id]?.[s.id];
        return (avg !== null && avg !== undefined) ? Number(avg.toFixed(2)) : '—';
      }),
      (matrix[student.id]?.total !== null && matrix[student.id]?.total !== undefined)
        ? Number(matrix[student.id].total.toFixed(2)) : '—'
    ]);
    const data = [headers, ...rows];
    const ws = XLSX.utils.aoa_to_sheet(data);
    const colWidths = [{ wch: 25 }, ...subjects.map(() => ({ wch: 18 })), { wch: 16 }];
    ws['!cols'] = colWidths;
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, `Группа ${selectedGroup}`);
    const filename = user.role === 'student'
      ? `Оценки_${user.name}_${selectedGroup}.xlsx`
      : `Итоговые_оценки_${selectedGroup}.xlsx`;
    XLSX.writeFile(wb, filename);
  };

  const hasData = visibleStudents.length > 0 && subjects.length > 0;

  return (
    <div className="page">
      <div className="subjects-page-head">
        <h2 className="page-title">Итоговые оценки</h2>
        <span className="page-subtitle">Группа {selectedGroup}</span>
      </div>

      <div className="grades-actions">
        <span className="grades-info">
          {user.role === 'student'
            ? 'Сводка ваших средних баллов по всем предметам.'
            : 'Сводная таблица средних баллов всех учеников по всем предметам.'}
        </span>
        <button className="export-btn" onClick={exportToExcel} disabled={!hasData}>
          Экспорт в Excel
        </button>
      </div>

      {!hasData ? (
        <div className="empty-grid">
          <p>Нет данных для отображения. Добавьте предметы и оценки.</p>
        </div>
      ) : (
        <div className="journal-wrapper">
          <table className="journal-table grades-summary-table">
            <thead>
              <tr>
                <th className="student-col">Ученик</th>
                {subjects.map(s => (
                  <th key={s.id} className="summary-subject-header">{s.name}</th>
                ))}
                <th className="summary-total-header">Общий средний</th>
              </tr>
            </thead>
            <tbody>
              {visibleStudents.map(student => {
                const total = matrix[student.id]?.total;
                return (
                  <tr key={student.id}>
                    <td className="student-name-cell">{student.name}</td>
                    {subjects.map(s => {
                      const avg = matrix[student.id]?.[s.id];
                      return (
                        <td key={s.id} className={`avg-cell avg-${averageColor(avg)}`}>
                          {avg !== null ? avg.toFixed(2) : '—'}
                        </td>
                      );
                    })}
                    <td className={`avg-cell summary-total-cell avg-${averageColor(total)}`}>
                      {total !== null ? total.toFixed(2) : '—'}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

// ---------- Main App ----------
function App() {
  const [sidebarOpen, setSidebarOpen] = useState(true);
  const [user, setUser] = useState(() => {
    try {
      const saved = localStorage.getItem('current_user');
      return saved ? JSON.parse(saved) : null;
    } catch { return null; }
  });
  const [selectedGroup, setSelectedGroup] = useState(() => {
    if (user?.role === 'student') return user.group;
    return localStorage.getItem('selected_group') || '3-А';
  });

  useEffect(() => {
    if (user?.role !== 'student') {
      localStorage.setItem('selected_group', selectedGroup);
    }
  }, [selectedGroup, user]);

  const handleLogin = (newUser) => {
    setUser(newUser);
    localStorage.setItem('current_user', JSON.stringify(newUser));
    if (newUser.role === 'student') setSelectedGroup(newUser.group);
  };

  const handleLogout = () => {
    localStorage.removeItem('current_user');
    setUser(null);
  };

  if (!user) return <LoginPage onLogin={handleLogin} />;

  const navItems = user.role === 'teacher'
    ? [
        ['/', 'Предметы'],
        ['/grades', 'Итоговые оценки'],
      ]
    : [
        ['/', 'Мои предметы'],
        ['/grades', 'Итоговые оценки'],
      ];

  return (
    <Router>
      <div className="app">
        <aside className={`sidebar ${sidebarOpen ? 'open' : 'closed'}`}>
          <div className="sidebar-header">
            {sidebarOpen && (
              <div className="brand">
                <span className="brand-mark">EJ</span>
                <span className="brand-text">Эл. журнал</span>
              </div>
            )}
            {!sidebarOpen && (
              <div className="brand brand-collapsed">
                <span className="brand-mark">EJ</span>
              </div>
            )}
          </div>
          <button
            className="toggle-btn"
            onClick={() => setSidebarOpen(!sidebarOpen)}
            aria-label={sidebarOpen ? 'Свернуть меню' : 'Развернуть меню'}
            title={sidebarOpen ? 'Свернуть меню' : 'Развернуть меню'}
          >
            {sidebarOpen ? '◀' : '▶'}
          </button>
          <nav className="sidebar-nav">
            {navItems.map(([path, text]) => (
              <Link key={path} to={path} className="nav-link">
                <span className="nav-text">{text}</span>
              </Link>
            ))}
          </nav>

          <div className="sidebar-footer">
            <div className="user-badge">
              <div className="user-avatar">{user.name?.[0] || '?'}</div>
              <div className="user-text">
                <span className="user-role-name">{user.name}</span>
                <span className="user-role-label">
                  {user.role === 'teacher' ? 'Преподаватель' : `Ученик · ${user.group}`}
                </span>
              </div>
            </div>
            <button className="logout-btn" onClick={handleLogout}>
              <span className="nav-text">Выйти</span>
            </button>
          </div>
        </aside>

        <main className={`main-content ${sidebarOpen ? 'sidebar-open' : 'sidebar-closed'}`}>
          <div className="global-group-bar">
            {user.role === 'teacher' ? (
              <GroupSelector selectedGroup={selectedGroup} onGroupChange={setSelectedGroup} />
            ) : (
              <div className="group-static">
                <span className="group-icon">●</span> Группа {selectedGroup}
              </div>
            )}
            <div className={`role-pill role-${user.role}`}>
              {user.role === 'teacher' ? 'Режим редактирования' : 'Режим просмотра'}
            </div>
          </div>

          <Routes>
            <Route path="/" element={<SubjectsPage selectedGroup={selectedGroup} user={user} />} />
            <Route path="/subject/:id" element={<SubjectDetailPage selectedGroup={selectedGroup} user={user} />} />
            <Route path="/grades" element={<FinalGradesPage selectedGroup={selectedGroup} user={user} />} />
            <Route path="*" element={<Navigate to="/" replace />} />
          </Routes>
        </main>
      </div>
    </Router>
  );
}

export default App;
