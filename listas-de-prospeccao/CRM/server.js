const express = require('express');
const { spawn } = require('child_process');
const path = require('path');

const app = express();
const PORT = 3000;

app.use(express.json({ limit: '10mb' }));
app.use(express.static(path.join(__dirname, 'public')));

function getExcelPath(niche) {
    if (niche === 'psicologas') {
        return path.join(__dirname, '..', 'Psicologas', 'planilha-psicologas.xlsx');
    } else if (niche === 'desentupidoras') {
        return path.join(__dirname, '..', 'Desentupidoras', 'planilha-desentupidoras.xlsx');
    } else if (niche === 'nutricionistas') {
        return path.join(__dirname, '..', 'Nutricionistas', 'planilha-nutricionistas.xlsx');
    } else if (niche === 'esquadrias') {
        return path.join(__dirname, '..', 'Esquadrias', 'planilha-esquadrias.xlsx');
    } else if (niche === 'petshop') {
        return path.join(__dirname, '..', 'petshops', 'planilha-petshops.xlsx');
    } else {
        return path.join(__dirname, '..', 'Advocacia', 'planilha-50-escritorios.xlsx');
    }
}

// Fetch prospects
app.get('/api/prospects', (req, res) => {
    const excelPath = getExcelPath(req.query.niche);
    const pythonProcess = spawn('python', ['sync_excel.py', excelPath]);
    let stdoutData = '';
    let stderrData = '';

    pythonProcess.stdout.on('data', (data) => {
        stdoutData += data.toString();
    });

    pythonProcess.stderr.on('data', (data) => {
        stderrData += data.toString();
    });

    pythonProcess.on('close', (code) => {
        if (code !== 0) {
            console.error(`Python script exited with code ${code}. Stderr: ${stderrData}`);
            return res.status(500).json({ error: 'Failed to read data from Excel.' });
        }
        try {
            const json = JSON.parse(stdoutData);
            if (json.error) {
                return res.status(500).json({ error: json.error });
            }
            res.json(json);
        } catch (e) {
            console.error('Failed to parse JSON from Python script:', e, stdoutData);
            res.status(500).json({ error: 'Failed to parse data.' });
        }
    });
});

// Save prospects
app.post('/api/prospects', (req, res) => {
    const excelPath = getExcelPath(req.query.niche);
    const pythonProcess = spawn('python', ['sync_excel.py', excelPath, 'save']);
    let stdoutData = '';
    let stderrData = '';

    pythonProcess.stdout.on('data', (data) => {
        stdoutData += data.toString();
    });

    pythonProcess.stderr.on('data', (data) => {
        stderrData += data.toString();
    });

    pythonProcess.on('close', (code) => {
        if (code !== 0) {
            console.error(`Python script exited with code ${code}. Stderr: ${stderrData}`);
            return res.status(500).json({ error: 'Failed to save data to Excel.' });
        }
        try {
            const json = JSON.parse(stdoutData);
            if (json.error) {
                return res.status(500).json({ error: json.error });
            }
            res.json(json);
        } catch (e) {
            console.error('Failed to parse JSON from Python script:', e, stdoutData);
            res.status(500).json({ error: 'Failed to parse save result.' });
        }
    });

    // Write input JSON to stdin
    pythonProcess.stdin.write(JSON.stringify(req.body));
    pythonProcess.stdin.end();
});

// Upload and merge lists (CSV or XLSX)
app.post('/api/upload', (req, res) => {
    const excelPath = getExcelPath(req.query.niche);
    const pythonProcess = spawn('python', ['sync_excel.py', excelPath, 'merge']);
    let stdoutData = '';
    let stderrData = '';

    pythonProcess.stdout.on('data', (data) => {
        stdoutData += data.toString();
    });

    pythonProcess.stderr.on('data', (data) => {
        stderrData += data.toString();
    });

    pythonProcess.on('close', (code) => {
        if (code !== 0) {
            console.error(`Python script exited with code ${code}. Stderr: ${stderrData}`);
            return res.status(500).json({ error: 'Failed to merge file.' });
        }
        try {
            const json = JSON.parse(stdoutData);
            if (json.error) {
                return res.status(500).json({ error: json.error });
            }
            res.json(json);
        } catch (e) {
            console.error('Failed to parse JSON from Python script:', e, stdoutData);
            res.status(500).json({ error: 'Failed to parse merge result.' });
        }
    });

    // Write input JSON (fileData base64 and filename) to stdin
    pythonProcess.stdin.write(JSON.stringify(req.body));
    pythonProcess.stdin.end();
});

const os = require('os');

function getLocalIP() {
    const interfaces = os.networkInterfaces();
    for (const name of Object.keys(interfaces)) {
        for (const net of interfaces[name]) {
            if (net.family === 'IPv4' && !net.internal) {
                return net.address;
            }
        }
    }
    return 'localhost';
}

app.listen(PORT, '0.0.0.0', () => {
    const localIP = getLocalIP();
    console.log(`CRM Server running at http://localhost:${PORT}`);
    console.log(`CRM Server also running at http://${localIP}:${PORT}`);
});

