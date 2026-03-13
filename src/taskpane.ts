import { drawDiagram } from './drawer'

const dropZone    = document.getElementById('drop-zone')!
const fileInput   = document.getElementById('file-input') as HTMLInputElement
const dropLabel   = document.getElementById('drop-label')!
const generateBtn = document.getElementById('generate-btn') as HTMLButtonElement
const statusEl    = document.getElementById('status')!
const logEl       = document.getElementById('log')!

let selectedFile: File | null = null

function setFile(file: File) {
    if (!file.name.endsWith('.xlsx')) { setStatus('Only .xlsx files are supported.', 'error'); return }
    selectedFile = file
    dropLabel.textContent = file.name
    dropZone.classList.add('has-file')
    generateBtn.disabled = false
    setStatus('', '')
    logEl.style.display = 'none'
}

function setStatus(msg: string, type: 'error' | 'success' | 'info' | '') {
    statusEl.textContent = msg
    statusEl.className = type
}

dropZone.addEventListener('click', () => fileInput.click())
fileInput.addEventListener('change', () => { if (fileInput.files?.[0]) setFile(fileInput.files[0]) })
dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('drag-over') })
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'))
dropZone.addEventListener('drop', e => {
    e.preventDefault(); dropZone.classList.remove('drag-over')
    const file = e.dataTransfer?.files[0]; if (file) setFile(file)
})

generateBtn.addEventListener('click', async () => {
    if (!selectedFile) return
    generateBtn.disabled = true
    setStatus('Building diagram…', 'info')
    logEl.style.display = 'none'

    try {
        const buffer = await selectedFile.arrayBuffer()
        const log = await drawDiagram(buffer)
        setStatus('Done! Diagram added to a new slide.', 'success')
        if (log.length > 0) {
            logEl.textContent = log.join('\n')
            logEl.style.display = 'block'
        }
    } catch (err: any) {
        setStatus(err?.message ?? 'An unexpected error occurred.', 'error')
    } finally {
        generateBtn.disabled = false
    }
})

Office.onReady(() => {
    // Office is ready — nothing extra needed, event listeners are already attached
})
