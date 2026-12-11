import ExcelJS from 'exceljs';

const REPO_OWNER = 'Tolotra4023';
const REPO_NAME = 'CR4';
const VALID_FOLDERS = ['KIBO4', 'KIBO2'];

function getPrixPath(folder) {
    return `${folder}/prix.xlsx`;
}

function todayFr() {
    const now = new Date();
    return `${String(now.getDate()).padStart(2, '0')}/${String(now.getMonth() + 1).padStart(2, '0')}/${now.getFullYear()}`;
}

function norm(v) {
    return String(v == null ? '' : v).trim().replace(/[\s.\-]/g, '').toLowerCase();
}

async function getFileFromGitHub(token, path) {
    const url = `https://api.github.com/repos/${REPO_OWNER}/${REPO_NAME}/contents/${path}`;
    const resp = await fetch(url, {
        headers: {
            Authorization: `token ${token}`,
            Accept: 'application/vnd.github.v3+json'
        }
    });
    if (resp.status === 404) return null;
    if (!resp.ok) {
        const err = await resp.json().catch(() => ({}));
        throw new Error(err.message || ('GitHub GET ' + resp.status));
    }
    const data = await resp.json();
    return {
        content: Buffer.from(data.content, 'base64'),
        sha: data.sha
    };
}

async function putFileToGitHub(token, path, contentBase64, sha, message) {
    const url = `https://api.github.com/repos/${REPO_OWNER}/${REPO_NAME}/contents/${path}`;
    let currentSha = sha || null;
    try {
        const existing = await getFileFromGitHub(token, path);
        if (existing && existing.sha) currentSha = existing.sha;
    } catch (_) {}

    const body = {
        message,
        content: contentBase64,
        branch: 'main'
    };
    if (currentSha) body.sha = currentSha;

    const resp = await fetch(url, {
        method: 'PUT',
        headers: {
            Authorization: `token ${token}`,
            'Content-Type': 'application/json',
            Accept: 'application/vnd.github.v3+json'
        },
        body: JSON.stringify(body)
    });
    if (!resp.ok) {
        const err = await resp.json().catch(() => ({}));
        if (resp.status === 404) {
            throw new Error('Dépôt ou chemin introuvable (404). Vérifiez Tolotra4023/CR4 et GITHUB_TOKEN.');
        }
        if (resp.status === 401 || resp.status === 403) {
            throw new Error('Token GitHub refusé (' + resp.status + ').');
        }
        throw new Error(err.message || resp.statusText || 'Erreur écriture GitHub');
    }
    return await resp.json();
}

export default async function handler(req, res) {
    const token = process.env.GITHUB_TOKEN;
    if (!token) {
        return res.status(500).json({ error: 'Token GitHub non configuré (GITHUB_TOKEN)' });
    }

    try {
        if (req.method === 'GET') {
            const folder = (req.query.folder || '').toUpperCase();
            if (!VALID_FOLDERS.includes(folder)) {
                return res.status(400).json({ error: 'Dossier invalide. Utilisez KIBO4 ou KIBO2.' });
            }
            const path = getPrixPath(folder);
            const file = await getFileFromGitHub(token, path);
            if (!file) {
                return res.status(200).json({ success: true, folder, path, rows: [], empty: true });
            }
            const wb = new ExcelJS.Workbook();
            await wb.xlsx.load(file.content);
            const ws = wb.worksheets[0];
            const rows = [];
            if (ws) {
                ws.eachRow((row, rn) => {
                    if (rn <= 2) return;
                    const code = String(row.getCell(1).value || '').trim();
                    const des = String(row.getCell(2).value || '').trim();
                    if (code && !/^date de mise/i.test(code) && code.toLowerCase() !== 'code article') {
                        rows.push({ codeArticle: code, designation: des });
                    }
                });
            }
            return res.status(200).json({
                success: true,
                folder,
                path,
                rows,
                sha: file.sha
            });
        }

        if (req.method === 'POST') {
            const { folder, rows } = req.body || {};
            if (!folder || !VALID_FOLDERS.includes(folder.toUpperCase())) {
                return res.status(400).json({ error: 'Dossier invalide. Utilisez KIBO4 ou KIBO2.' });
            }
            const folderUp = folder.toUpperCase();
            const path = getPrixPath(folderUp);
            const incoming = Array.isArray(rows) ? rows : [];
            // rows: [] = réinitialiser (fichier vide)
            if (!Array.isArray(rows)) {
                return res.status(400).json({ error: 'Paramètre rows manquant (tableau).' });
            }

            let existing = [];
            let fileSha = null;
            try {
                const prev = await getFileFromGitHub(token, path);
                if (prev) {
                    fileSha = prev.sha;
                    const wb = new ExcelJS.Workbook();
                    await wb.xlsx.load(prev.content);
                    const ws = wb.worksheets[0];
                    if (ws) {
                        ws.eachRow((row, rn) => {
                            if (rn <= 2) return;
                            const code = String(row.getCell(1).value || '').trim();
                            const des = String(row.getCell(2).value || '').trim();
                            if (code && !/^date de mise/i.test(code) && code.toLowerCase() !== 'code article') {
                                existing.push({ codeArticle: code, designation: des });
                            }
                        });
                    }
                }
            } catch (_) {}

            const map = new Map();
            existing.forEach(r => map.set(norm(r.codeArticle), r));
            incoming.forEach(r => {
                const code = String(r.codeArticle || r.codeBarre || '').trim();
                if (!code) return;
                map.set(norm(code), {
                    codeArticle: code,
                    designation: String(r.designation || '').trim()
                });
            });
            const finalRows = Array.from(map.values());

            const wb = new ExcelJS.Workbook();
            const ws = wb.addWorksheet('Prix');
            ws.getCell('A1').value = 'Date de mise à jour : ' + todayFr();
            ws.getCell('A1').font = { bold: true, size: 12, color: { argb: 'FF1E2F6B' } };
            ws.mergeCells('A1:B1');
            ['Code Article', 'Désignation'].forEach((h, i) => {
                const cell = ws.getCell(2, i + 1);
                cell.value = h;
                cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
                cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F172A' } };
            });
            finalRows.forEach((r, idx) => {
                ws.getCell(idx + 3, 1).value = r.codeArticle;
                ws.getCell(idx + 3, 2).value = r.designation;
            });
            ws.getColumn(1).width = 16;
            ws.getColumn(2).width = 48;

            const buffer = Buffer.from(await wb.xlsx.writeBuffer());
            const result = await putFileToGitHub(
                token,
                path,
                buffer.toString('base64'),
                fileSha,
                `Mise à jour prix ${folderUp} (${finalRows.length} articles)`
            );

            return res.status(200).json({
                success: true,
                folder: folderUp,
                path,
                count: finalRows.length,
                sha: result.content?.sha || null
            });
        }

        return res.status(405).json({ error: 'Méthode non autorisée. Utilisez GET ou POST.' });
    } catch (error) {
        console.error('[prix]', error);
        return res.status(500).json({ error: error.message || String(error) });
    }
}
