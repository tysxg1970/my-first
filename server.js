const express = require('express');
const cors = require('cors');
const xlsx = require('xlsx');
const fs = require('fs');
const path = require('path');

const app = express();
const PORT = 3000;

app.use(cors());
app.use(express.json());
app.use(express.static('public'));

const DATA_FILE = '德阳九中在校生异动登记表.xlsx';

// 确保数据文件存在
function ensureDataFile() {
    if (!fs.existsSync(DATA_FILE)) {
        console.log('❌ 错误：数据文件不存在！');
        console.log('📁 请将 "德阳九中在校生异动登记表.xlsx" 文件放置在项目根目录');
        console.log('📍 当前目录:', __dirname);
        console.log('💡 系统将创建空的数据文件结构');
        
        // 创建空的Excel文件结构
        createEmptyDataFile();
        return false;
    }
    
    // 检查文件大小
    const stats = fs.statSync(DATA_FILE);
    if (stats.size === 0) {
        console.log('⚠️  数据文件为空');
        return false;
    }
    
    console.log('✅ 数据文件存在，大小:', (stats.size / 1024).toFixed(2), 'KB');
    return true;
}

// 创建空的Excel文件结构
function createEmptyDataFile() {
    const workbook = xlsx.utils.book_new();
    
    // 创建表头
    const headers = ['学号', '年级', '班级', '学生姓名'];
    for (let i = 1; i <= 22; i++) {
        headers.push(`第${i}周`);
    }
    
    const data = [headers];
    const worksheet = xlsx.utils.aoa_to_sheet(data);
    xlsx.utils.book_append_sheet(workbook, worksheet, '总表');
    xlsx.writeFile(workbook, DATA_FILE);
    console.log('📄 已创建空的Excel文件结构，请将实际数据复制到文件中');
}

// 读取Excel数据
function readExcelData() {
    if (!ensureDataFile()) {
        return { students: [], grades: [], classes: [] };
    }
    
    try {
        console.log('📖 正在读取Excel文件:', DATA_FILE);
        const workbook = xlsx.readFile(DATA_FILE);
        
        // 检查工作表
        const sheetNames = workbook.SheetNames;
        console.log('📋 工作表列表:', sheetNames);
        
        if (!sheetNames.includes('总表')) {
            console.log('❌ 错误：未找到"总表"工作表');
            return { students: [], grades: [], classes: [] };
        }
        
        const worksheet = workbook.Sheets['总表'];
        const data = xlsx.utils.sheet_to_json(worksheet, { header: 1 });
        
        console.log(`✅ Excel文件读取成功，共 ${data.length} 行数据`);
        
        if (data.length < 2) {
            console.log('❌ Excel文件中没有学生数据');
            return { students: [], grades: [], classes: [] };
        }
        
        const headers = data[0];
        console.log('📊 表头信息:', headers.slice(0, 4), '...', headers.slice(-3));
        
        const students = [];
        const grades = new Set();
        const classes = new Set();
        
        let validStudentCount = 0;
        
        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            if (row.length === 0) continue;
            
            // 确保行数据有足够的列
            while (row.length < headers.length) {
                row.push('');
            }
            
            const student = {
                id: row[0] || i,
                grade: row[1] || '',
                class: row[2] || '',
                name: row[3] || '',
                status: {}
            };
            
            // 跳过空行（没有年级、班级、姓名的行）
            if (!student.grade && !student.class && !student.name) {
                continue;
            }
            
            // 读取每周状态
            for (let week = 1; week <= 22; week++) {
                const weekHeader = `第${week}周`;
                const headerIndex = headers.indexOf(weekHeader);
                if (headerIndex !== -1 && row[headerIndex] && row[headerIndex].trim() !== '') {
                    student.status[week] = row[headerIndex].trim();
                } else {
                    student.status[week] = 'present'; // 默认在校
                }
            }
            
            students.push(student);
            if (student.grade) grades.add(student.grade);
            if (student.class) classes.add(student.class);
            validStudentCount++;
            
            // 打印前3个学生信息用于调试
            if (validStudentCount <= 3) {
                console.log(`  示例学生 ${validStudentCount}:`, {
                    id: student.id,
                    grade: student.grade,
                    class: student.class,
                    name: student.name
                });
            }
        }
        
        console.log(`🎓 成功读取 ${validStudentCount} 名学生数据`);
        console.log('🏫 年级分布:', Array.from(grades).sort());
        console.log('📚 班级分布:', Array.from(classes).sort());
        
        // 统计各年级班级人数
        const gradeClassStats = {};
        students.forEach(student => {
            const key = `${student.grade}-${student.class}`;
            gradeClassStats[key] = (gradeClassStats[key] || 0) + 1;
        });
        
        console.log('📈 各班级人数统计:');
        Object.keys(gradeClassStats).sort().forEach(key => {
            console.log(`  ${key}: ${gradeClassStats[key]}人`);
        });
        
        return {
            students,
            grades: Array.from(grades).sort(),
            classes: Array.from(classes).sort()
        };
    } catch (error) {
        console.error('❌ 读取Excel文件错误:', error);
        return { students: [], grades: [], classes: [] };
    }
}

// 保存数据到Excel
function saveToExcel(data) {
    try {
        const workbook = xlsx.readFile(DATA_FILE);
        const worksheet = workbook.Sheets['总表'];
        const existingData = xlsx.utils.sheet_to_json(worksheet, { header: 1 });
        const headers = existingData[0];
        
        console.log('💾 开始保存数据到Excel...');
        
        // 更新数据
        let updateCount = 0;
        data.students.forEach(student => {
            const rowIndex = existingData.findIndex(row => row[0] === student.id);
            if (rowIndex !== -1) {
                // 更新每周状态
                for (let week = 1; week <= 22; week++) {
                    const weekHeader = `第${week}周`;
                    const headerIndex = headers.indexOf(weekHeader);
                    if (headerIndex !== -1) {
                        const oldValue = existingData[rowIndex][headerIndex] || '';
                        const newValue = student.status[week] || 'present';
                        if (oldValue !== newValue) {
                            existingData[rowIndex][headerIndex] = newValue;
                            updateCount++;
                        }
                    }
                }
            }
        });
        
        const newWorksheet = xlsx.utils.aoa_to_sheet(existingData);
        workbook.Sheets['总表'] = newWorksheet;
        xlsx.writeFile(workbook, DATA_FILE);
        
        console.log(`✅ 数据保存成功，更新了 ${updateCount} 个单元格`);
        return true;
    } catch (error) {
        console.error('❌ 保存Excel文件错误:', error);
        return false;
    }
}

// API路由

// 健康检查
app.get('/api/health', (req, res) => {
    res.json({ 
        status: 'ok', 
        message: '服务器运行正常',
        timestamp: new Date().toISOString(),
        dataFile: fs.existsSync(DATA_FILE) ? '存在' : '不存在'
    });
});

// 获取系统状态
app.get('/api/status', (req, res) => {
    const data = readExcelData();
    res.json({
        studentCount: data.students.length,
        grades: data.grades,
        classes: data.classes,
        dataFileExists: fs.existsSync(DATA_FILE)
    });
});

// 获取所有年级
app.get('/api/grades', (req, res) => {
    console.log('📬 收到获取年级请求');
    try {
        const data = readExcelData();
        console.log('📤 返回年级数据:', data.grades);
        res.json(data.grades);
    } catch (error) {
        console.error('❌ 获取年级错误:', error);
        res.status(500).json({ error: '获取年级失败' });
    }
});

// 获取所有班级
app.get('/api/classes', (req, res) => {
    console.log('📬 收到获取班级请求');
    try {
        const data = readExcelData();
        console.log('📤 返回班级数据:', data.classes);
        res.json(data.classes);
    } catch (error) {
        console.error('❌ 获取班级错误:', error);
        res.status(500).json({ error: '获取班级失败' });
    }
});

// 根据年级和班级获取学生
app.get('/api/students', (req, res) => {
    const { grade, class: className } = req.query;
    console.log('📬 收到获取学生请求:', { grade, className });
    
    try {
        const data = readExcelData();
        
        let filteredStudents = data.students;
        if (grade) {
            filteredStudents = filteredStudents.filter(s => s.grade === grade);
        }
        if (className) {
            filteredStudents = filteredStudents.filter(s => s.class === className);
        }
        
        console.log(`📊 筛选结果: ${grade}${className} 共有 ${filteredStudents.length} 名学生`);
        
        res.json(filteredStudents);
    } catch (error) {
        console.error('❌ 获取学生错误:', error);
        res.status(500).json({ error: '获取学生数据失败' });
    }
});

// 更新学生状态
app.post('/api/status', (req, res) => {
    const { studentId, week, status } = req.body;
    console.log('📬 收到状态更新请求:', { studentId, week, status });
    
    const data = readExcelData();
    const student = data.students.find(s => s.id === studentId);
    
    if (student) {
        student.status[week] = status;
        const success = saveToExcel(data);
        if (success) {
            res.json({ success: true, message: '状态更新成功' });
        } else {
            res.status(500).json({ success: false, message: '保存失败' });
        }
    } else {
        res.status(404).json({ success: false, message: '学生未找到' });
    }
});

// 批量更新状态
app.post('/api/status/batch', (req, res) => {
    const { updates } = req.body;
    console.log('📬 收到批量更新请求，数量:', updates.length);
    
    const data = readExcelData();
    
    updates.forEach(update => {
        const student = data.students.find(s => s.id === update.studentId);
        if (student) {
            student.status[update.week] = update.status;
        }
    });
    
    const success = saveToExcel(data);
    if (success) {
        res.json({ success: true, message: `批量更新成功，共更新 ${updates.length} 条记录` });
    } else {
        res.status(500).json({ success: false, message: '保存失败' });
    }
});

// 静态文件服务
app.get('/', (req, res) => {
    res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

// 启动服务器
app.listen(PORT, () => {
    console.log('='.repeat(50));
    console.log('🎉 德阳九中在校生异动登记系统');
    console.log(`🚀 服务器运行在 http://localhost:${PORT}`);
    console.log('='.repeat(50));
    
    // 初始化时读取一次数据测试
    console.log('🔍 初始化数据检查...');
    const data = readExcelData();
    console.log(`📊 系统初始化完成，共加载 ${data.students.length} 名学生`);
});

// 优雅关闭
process.on('SIGINT', () => {
    console.log('\n👋 正在关闭服务器...');
    process.exit(0);
});