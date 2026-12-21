import JSZip from 'jszip';

// 获取页面元素
const fileInput = document.getElementById('pptFile');
const fileInfo = document.getElementById('fileInfo');
const convertBtn = document.getElementById('convertBtn');
const status = document.getElementById('status');

// 当前选择的文件
let selectedFile = null;

// 监听文件选择
fileInput.addEventListener('change', () => {
    selectedFile = fileInput.files[0] || null;

    if (!selectedFile) {
        fileInfo.textContent = '尚未选择文件';
        convertBtn.disabled = true;
        return;
    }

    if (!selectedFile.name.toLowerCase().endsWith('.pptx')) {
        fileInfo.textContent = '请选择 PPTX 文件';
        convertBtn.disabled = true;
        return;
    }

    fileInfo.textContent =
        `文件：${selectedFile.name}
         大小：${(selectedFile.size / 1024).toFixed(1)} KB`;

    convertBtn.disabled = false;
    status.textContent = '文件已准备好';
});

// 提取 PPTX 内容
async function extractPPTX(file) {

    const arrayBuffer = await file.arrayBuffer();

    const zip = await JSZip.loadAsync(arrayBuffer);

    // 查找幻灯片 XML
    const slideFiles = Object.keys(zip.files)
        .filter(name =>
            /^ppt\/slides\/slide\d+\.xml$/.test(name)
        )
        .sort((a, b) => {
            const numA = parseInt(a.match(/slide(\d+)/)[1]);
            const numB = parseInt(b.match(/slide(\d+)/)[1]);
            return numA - numB;
        });

    const slides = [];

    for (const slideFile of slideFiles) {

        const xmlText = await zip.file(slideFile).async('text');

        const parser = new DOMParser();

        const xml = parser.parseFromString(
            xmlText,
            'application/xml'
        );

        const textNodes = xml.getElementsByTagName('a:t');

        const texts = [];

        for (const node of textNodes) {
            if (node.textContent.trim()) {
                texts.push(node.textContent);
            }
        }

        slides.push({
            slide: slideFile,
            texts: texts
        });
    }

    return slides;
}

// 开始转换
convertBtn.addEventListener('click', async () => {

    if (!selectedFile) return;

    convertBtn.disabled = true;

    status.textContent = '正在读取 PPTX...';

    try {

        const slides = await extractPPTX(selectedFile);

        let output = '';

        slides.forEach((slide, index) => {

            output += `\n第 ${index + 1} 张幻灯片\n`;

            slide.texts.forEach(text => {
                output += text + '\n';
            });

        });

        status.textContent =
            `提取成功！共 ${slides.length} 张幻灯片。`;

        // 显示提取结果
        let result = document.getElementById('result');

        if (!result) {
            result = document.createElement('pre');
            result.id = 'result';
            result.style.whiteSpace = 'pre-wrap';
            result.style.wordBreak = 'break-word';
            document.body.appendChild(result);
        }

        result.textContent = output;

    } catch (error) {

        console.error(error);

        status.textContent =
            '读取失败：' + error.message;

    } finally {

        convertBtn.disabled = false;

    }

});
