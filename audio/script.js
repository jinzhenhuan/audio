// 获取DOM元素
const dropArea = document.getElementById('dropArea');
const fileInput = document.getElementById('fileInput');
const progressBar = document.getElementById('progressBar');
const progressFill = document.getElementById('progressFill');
const progressText = document.getElementById('progressText');
const chapterList = document.getElementById('chapterList');
const downloadButton = document.getElementById('downloadButton');

// 添加键盘事件监听器，捕获ALT+S快捷键
 document.addEventListener('keydown', function(e) {
    // 检查是否按下了ALT+S组合键
    if (e.altKey && e.key === 's') {
        e.preventDefault(); // 阻止默认行为
        
        // 获取当前活动元素
        const activeElement = document.activeElement;
        
        // 检查活动元素是否是章节内容编辑器
        if (activeElement && activeElement.classList.contains('chapter-content-editor')) {
            // 获取编辑器的索引
            const index = activeElement.getAttribute('data-index');
            
            // 查找对应的保存按钮并点击
            if (index !== null) {
                const saveButton = document.querySelector(`.save-button[data-index="${index}"]`);
                if (saveButton) {
                    saveButton.click();
                }
            }
        }
    }
});

// 全局变量
let chapters = [];
let excelBuffer = null;

// 拖拽相关事件
['dragenter', 'dragover', 'dragleave', 'drop'].forEach(eventName => {
    dropArea.addEventListener(eventName, preventDefaults, false);
});

function preventDefaults(e) {
    e.preventDefault();
    e.stopPropagation();
}

['dragenter', 'dragover'].forEach(eventName => {
    dropArea.addEventListener(eventName, highlight, false);
});

['dragleave', 'drop'].forEach(eventName => {
    dropArea.addEventListener(eventName, unhighlight, false);
});

function highlight() {
    dropArea.classList.add('active');
}

function unhighlight() {
    dropArea.classList.remove('active');
}

// 处理文件拖放
function handleDrop(e) {
    const dt = e.dataTransfer;
    const files = dt.files;
    if (files.length > 0) {
        handleFile(files[0]);
    }
}

dropArea.addEventListener('drop', handleDrop, false);

// 处理文件选择
fileInput.addEventListener('change', function() {
    if (this.files.length > 0) {
        handleFile(this.files[0]);
    }
});

// 主要文件处理函数
async function handleFile(file) {
    // 检查文件类型
    if (!file.name.endsWith('.docx')) {
        alert('请上传.docx格式的Word文档');
        return;
    }
    
    // 重置状态
    chapters = [];
    chapterList.innerHTML = '';
    downloadButton.disabled = true;
    
    // 清除localStorage中保存的所有章节内容，确保加载新文档时不读取旧数据
    for (let key in localStorage) {
        if (key.startsWith('chapter_') && key.endsWith('_content')) {
            localStorage.removeItem(key);
        }
    }
    
    // 更新进度条
    updateProgress(0, '正在处理文件...');
    
    try {
        // 读取文件内容
        updateProgress(20, '读取文件内容...');
        const arrayBuffer = await readFileAsArrayBuffer(file);
        
        // 解析Word文档
        updateProgress(40, '解析Word文档...');
        await parseWordDocument(arrayBuffer);
        
        // 生成Excel文件
        updateProgress(70, '生成Excel文件...');
        await generateExcel();
        
        // 显示章节列表
        updateProgress(90, '显示章节信息...');
        displayChapters();
        
        // 完成处理
        updateProgress(100, '处理完成！');
        downloadButton.disabled = false;
        
    } catch (error) {
        console.error('处理文件时出错:', error);
        updateProgress(0, '处理失败: ' + error.message);
        alert('处理文件时出错: ' + error.message);
    }
}

// 读取文件为ArrayBuffer
function readFileAsArrayBuffer(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(reader.result);
        reader.onerror = reject;
        reader.readAsArrayBuffer(file);
    });
}

// 解析Word文档并提取章节
async function parseWordDocument(arrayBuffer) {
    try {
        // 使用JSZip解压docx文件（docx本质上是一个zip文件）
        const zip = await JSZip.loadAsync(arrayBuffer);
        
        // 获取文档的主要内容（通常在word/document.xml中）
        const docXml = await zip.file('word/document.xml').async('text');
        
        // 解析XML内容
        const parser = new DOMParser();
        const doc = parser.parseFromString(docXml, 'application/xml');
        
        // 提取所有段落文本
        const paragraphs = [];
        const pElements = doc.getElementsByTagName('w:p');
        
        for (let i = 0; i < pElements.length; i++) {
            const pElement = pElements[i];
            let text = '';
            
            // 获取段落中的所有文本元素
            const tElements = pElement.getElementsByTagName('w:t');
            for (let j = 0; j < tElements.length; j++) {
                text += tElements[j].textContent || '';
            }
            
            if (text.trim()) {
                paragraphs.push(text);
            }
        }
        
        // 增强的章节识别规则
        const chapterTitlePatterns = [
            /^第[一二三四五六七八九十百千]+章/,          // 中文数字章节：第一章、第二章
            /^第\d+章/,                                   // 阿拉伯数字章节：第1章、第2章
            /^第0\d+章/,                                  // 带0的阿拉伯数字章节：第01章、第02章
            /^Chapter\s+\d+/i,                           // 英文章节：Chapter 1、CHAPTER 2
            /^Section\s+\d+/i,                           // Section 1、SECTION 2
            /^Part\s+[A-Z0-9]+/i,                        // Part A、PART 1
            /^\d+\.\s+[A-Za-z0-9\u4e00-\u9fa5]/,      // 1. 标题、2.1 小标题
            /^[A-Z]\.\s+[A-Za-z0-9\u4e00-\u9fa5]/,     // A. 标题、B. 小标题
            /^\d+$/,                                      // 纯数字章节：1、2、3、4、5
            /^0\d+$/,                                     // 带0的纯数字章节：01、02、03、04
            /^[一二三四五六七八九十百千]+$/              // 中文数字章节：一、二、三、四、五
        ];
        
        // 提取章节标题和内容
        let currentChapter = null;
        
        paragraphs.forEach(text => {
            // 判断是否为章节标题
            const isChapterTitle = chapterTitlePatterns.some(pattern => pattern.test(text.trim()));
            
            if (isChapterTitle) {
                // 如果已经有当前章节，将其添加到章节列表
                if (currentChapter) {
                    chapters.push(currentChapter);
                }
                // 创建新章节，并将章节标题添加到content中以保留章节号和名称
                currentChapter = {
                    title: text.trim(),
                    content: text.trim() + '\n'
                };
            } else if (currentChapter) {
                // 将非标题文本添加到当前章节内容
                currentChapter.content += text + '\n';
            }
        });
        
        // 添加最后一个章节
        if (currentChapter) {
            chapters.push(currentChapter);
        }
        
        // 如果没有识别到章节，尝试将整个文档作为一个章节
        if (chapters.length === 0 && paragraphs.length > 0) {
            const fullContent = paragraphs.join('\n');
            chapters.push({
                title: '文档内容',
                content: fullContent
            });
            console.warn('未识别到明确的章节结构，将整个文档作为一个章节处理');
        }
        
        // 如果没有提取到任何内容，抛出错误
        if (chapters.length === 0) {
            throw new Error('无法从文档中提取内容，请检查文件是否包含文本');
        }
        
        console.log(`成功识别到 ${chapters.length} 个章节`);
        
    } catch (error) {
        console.error('解析Word文档时出错:', error);
        throw new Error('无法解析Word文档，请确保文件格式正确且未损坏');
    }
}

// 生成Excel文件
async function generateExcel() {
    try {
        // 创建工作簿
        const wb = XLSX.utils.book_new();
        
        // 创建工作表数据
        const wsData = [];
        const maxCellLength = 32767; // Excel单元格最大字符数限制
        
        // 处理每个章节
        chapters.forEach((chapter, index) => {
            let content = chapter.content.trim();
            
            // 检查内容长度是否超过Excel单元格限制
            if (content.length > maxCellLength) {
                content = content.substring(0, maxCellLength - 3) + '...';
                console.warn(`章节 ${index + 1} 内容过长，已截断到 ${maxCellLength} 字符`);
            }
            
            // 将内容添加到数据数组
            wsData.push([content]);
        });
        
        // 创建工作表
        const ws = XLSX.utils.aoa_to_sheet(wsData);
        
        // 将工作表添加到工作簿
        XLSX.utils.book_append_sheet(wb, ws, '章节内容');
        
        // 生成Excel文件
        excelBuffer = XLSX.write(wb, {
            bookType: 'xlsx',
            type: 'array'
        });
        
        console.log('Excel文件生成完成');
        
    } catch (error) {
        console.error('生成Excel文件时出错:', error);
        throw new Error('无法生成Excel文件：' + error.message);
    }
}

// 显示章节列表
function displayChapters() {
    chapterList.innerHTML = '';
    chapterList.classList.remove('empty');
    
    chapters.forEach((chapter, index) => {
        // 从localStorage加载保存的内容
        const savedContent = localStorage.getItem(`chapter_${index}_content`);
        const displayContent = savedContent || chapter.content.trim();
        
        const chapterItem = document.createElement('div');
        chapterItem.className = 'chapter-item';
        chapterItem.dataset.index = index;
        
        // 章节标题容器
        const titleContainer = document.createElement('div');
        titleContainer.className = 'chapter-header';
        
        // 展开/折叠按钮
        const toggleButton = document.createElement('button');
        toggleButton.className = 'toggle-button';
        toggleButton.innerHTML = '<i class="fas fa-chevron-down"></i>';
        toggleButton.setAttribute('aria-label', '展开/折叠章节');
        
        // 章节标题
        const title = document.createElement('div');
        title.className = 'chapter-title';
        title.textContent = `章节 ${index + 1}: ${chapter.title} (将放入Excel单元格 A${index + 1})`;
        
        // 保存状态提示
        const saveStatus = document.createElement('span');
        saveStatus.className = 'save-status';
        saveStatus.textContent = '已保存';
        
        // 章节内容容器（默认收起）
        const contentContainer = document.createElement('div');
        contentContainer.className = 'chapter-content-container';
        contentContainer.style.display = 'none'; // 默认隐藏
        
        // 可编辑的文本区域
        const contentEditor = document.createElement('textarea');
        contentEditor.className = 'chapter-content-editor';
        contentEditor.value = displayContent;
        contentEditor.setAttribute('data-index', index);
        contentEditor.setAttribute('placeholder', '请输入章节内容...');
        contentEditor.style.minWidth = '100%';
        contentEditor.style.maxWidth = 'none';
        contentEditor.style.position = 'relative';
        
        // 增强编辑器调整大小的体验
        contentEditor.addEventListener('mousedown', function(e) {
            // 仅在拖拽角时阻止事件冒泡，避免触发章节收起
            if (e.target === contentEditor && e.clientX > contentEditor.getBoundingClientRect().right - 15 && 
                e.clientY > contentEditor.getBoundingClientRect().bottom - 15) {
                contentEditor.style.pointerEvents = 'auto';
            }
        });
        
        // 鼠标松开时恢复默认行为
        document.addEventListener('mouseup', function() {
            contentEditor.style.pointerEvents = 'auto';
        });
        
        // 操作按钮区域
        const actionsDiv = document.createElement('div');
        actionsDiv.className = 'edit-actions';
        
        // 保存按钮
        const saveButton = document.createElement('button');
        saveButton.className = 'save-button';
        saveButton.textContent = '保存修改';
        saveButton.setAttribute('data-index', index);
        
        // 取消按钮
        const cancelButton = document.createElement('button');
        cancelButton.className = 'cancel-button';
        cancelButton.textContent = '取消';
        cancelButton.setAttribute('data-index', index);
        
        // 创建字数统计元素
        const wordCountElement = document.createElement('span');
        wordCountElement.className = 'word-count';
        wordCountElement.setAttribute('data-index', index);
        
        // 计算并显示初始字数
        const calculateWordCount = (text) => {
            // 添加空值检查，避免处理null或undefined时出现错误
            if (!text) return 0;
            // 移除所有空白字符，然后计算剩余字符数
            const cleanText = text.replace(/\s+/g, '');
            return cleanText.length;
        };
        const initialWordCount = calculateWordCount(displayContent);
        wordCountElement.textContent = `字数: ${initialWordCount}`;
        
        // 将元素组装起来
        actionsDiv.appendChild(wordCountElement);
        actionsDiv.appendChild(cancelButton);
        actionsDiv.appendChild(saveButton);
        titleContainer.appendChild(toggleButton);
        titleContainer.appendChild(title);
        titleContainer.appendChild(saveStatus);
        contentContainer.appendChild(contentEditor);
        contentContainer.appendChild(actionsDiv);
        chapterItem.appendChild(titleContainer);
        chapterItem.appendChild(contentContainer);
        chapterList.appendChild(chapterItem);
        
        // 添加点击事件：点击标题或切换按钮可以展开/折叠章节
        toggleButton.addEventListener('click', function() {
            toggleChapter(index, contentContainer, toggleButton);
        });
        
        title.addEventListener('click', function() {
            toggleChapter(index, contentContainer, toggleButton);
        });
        
        // 添加保存按钮事件
        saveButton.addEventListener('click', function() {
            saveChapterContent(index, contentEditor.value, saveStatus);
        });
        
        // 添加取消按钮事件
        cancelButton.addEventListener('click', function() {
            // 恢复原始内容
            contentEditor.value = chapters[index].content.trim();
            // 更新字数统计
            const wordCount = calculateWordCount(contentEditor.value);
            wordCountElement.textContent = `字数: ${wordCount}`;
            // 收起编辑区域
            contentContainer.style.display = 'none';
            toggleButton.innerHTML = '<i class="fas fa-chevron-down"></i>';
        });
        
        // 为内容编辑器添加input事件监听器，实时更新字数统计
        contentEditor.addEventListener('input', function() {
            const wordCount = calculateWordCount(this.value);
            wordCountElement.textContent = `字数: ${wordCount}`;
        });
    });
}

// 切换章节的展开/折叠状态
function toggleChapter(index, contentContainer, toggleButton) {
    // 切换显示/隐藏状态
    if (contentContainer.style.display === 'none') {
        contentContainer.style.display = 'block';
        toggleButton.innerHTML = '<i class="fas fa-chevron-up"></i>';
    } else {
        contentContainer.style.display = 'none';
        toggleButton.innerHTML = '<i class="fas fa-chevron-down"></i>';
    }
}

// 保存章节内容的修改
function saveChapterContent(index, newContent, saveStatus) {
    // 更新章节内容
    if (chapters[index]) {
        chapters[index].content = newContent;
        
        // 保存到localStorage
        localStorage.setItem(`chapter_${index}_content`, newContent);
        
        // 显示保存成功提示
        if (saveStatus) {
            saveStatus.classList.add('visible');
            setTimeout(() => {
                saveStatus.classList.remove('visible');
            }, 3000);
        }
        
        // 显示全局通知
        showSaveNotification(index);
        
        // 重新生成Excel文件，确保下载的文件包含最新修改
        regenerateExcelWithNewContent();
        
        // 自动收缩当前章节
        const chapterItem = document.querySelector(`.chapter-item[data-index="${index}"]`);
        if (chapterItem) {
            const contentContainer = chapterItem.querySelector('.chapter-content-container');
            const toggleButton = chapterItem.querySelector('.toggle-button');
            if (contentContainer && toggleButton) {
                // 收起当前章节
                contentContainer.style.display = 'none';
                toggleButton.innerHTML = '<i class="fas fa-chevron-down"></i>';
            }
        }
        
        // 自动展开下一章节（如果存在）
        const nextChapterIndex = parseInt(index) + 1;
        if (nextChapterIndex < chapters.length) {
            const nextChapterItem = document.querySelector(`.chapter-item[data-index="${nextChapterIndex}"]`);
            if (nextChapterItem) {
                const nextContentContainer = nextChapterItem.querySelector('.chapter-content-container');
                const nextToggleButton = nextChapterItem.querySelector('.toggle-button');
                if (nextContentContainer && nextToggleButton) {
                    // 展开下一章节
                    nextContentContainer.style.display = 'block';
                    nextToggleButton.innerHTML = '<i class="fas fa-chevron-up"></i>';
                    
                    // 滚动到下一章节，提升用户体验
                    nextChapterItem.scrollIntoView({ behavior: 'smooth', block: 'center' });
                    
                    // 自动选中下一章节的编辑区域的第一行
                    const nextContentEditor = nextChapterItem.querySelector('.chapter-content-editor');
                    if (nextContentEditor) {
                        // 使用setTimeout确保DOM更新完成后再聚焦
                        setTimeout(() => {
                            nextContentEditor.focus();
                            // 只选中第一行文本
                            const firstLineEnd = nextContentEditor.value.indexOf('\n');
                            if (firstLineEnd !== -1) {
                                // 存在换行符，选中从开始到第一个换行符的内容
                                nextContentEditor.selectionStart = 0;
                                nextContentEditor.selectionEnd = firstLineEnd;
                            } else {
                                // 不存在换行符，选中全部内容
                                nextContentEditor.select();
                            }
                            // 确保编辑区域滚动到文章开头（顶部）
                            nextContentEditor.scrollTop = 0;
                        }, 100);
                    }
                }
            }
        }
    }
}

// 显示保存成功通知
function showSaveNotification(chapterIndex) {
    // 创建通知元素
    const notification = document.createElement('div');
    notification.className = 'save-notification';
    notification.textContent = `章节 ${chapterIndex + 1} 已保存成功！`;
    
    // 添加到页面
    document.body.appendChild(notification);
    
    // 设置通知样式和动画
    notification.style.cssText = `
        position: fixed;
        bottom: 20px;
        right: 20px;
        background-color: #4CAF50;
        color: white;
        padding: 15px 20px;
        border-radius: 5px;
        box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);
        z-index: 1000;
        opacity: 0;
        transform: translateY(20px);
        transition: opacity 0.3s, transform 0.3s;
    `;
    
    // 显示通知
    setTimeout(() => {
        notification.style.opacity = '1';
        notification.style.transform = 'translateY(0)';
    }, 10);
    
    // 3秒后隐藏通知
    setTimeout(() => {
        notification.style.opacity = '0';
        notification.style.transform = 'translateY(20px)';
        setTimeout(() => {
            document.body.removeChild(notification);
        }, 300);
    }, 3000);
}

// 使用更新后的内容重新生成Excel文件
async function regenerateExcelWithNewContent() {
    try {
        // 创建工作簿
        const wb = XLSX.utils.book_new();
        
        // 创建工作表数据
        const wsData = [];
        const maxCellLength = 32767; // Excel单元格最大字符数限制
        
        // 处理每个章节（使用更新后的内容）
        chapters.forEach((chapter) => {
            let content = chapter.content.trim();
            
            // 检查内容长度是否超过Excel单元格限制
            if (content.length > maxCellLength) {
                content = content.substring(0, maxCellLength - 3) + '...';
                console.warn(`章节内容过长，已截断到 ${maxCellLength} 字符`);
            }
            
            // 将内容添加到数据数组
            wsData.push([content]);
        });
        
        // 创建工作表
        const ws = XLSX.utils.aoa_to_sheet(wsData);
        
        // 将工作表添加到工作簿
        XLSX.utils.book_append_sheet(wb, ws, '章节内容');
        
        // 生成Excel文件
        excelBuffer = XLSX.write(wb, {
            bookType: 'xlsx',
            type: 'array'
        });
        
        console.log('Excel文件已使用更新后的内容重新生成');
        
    } catch (error) {
        console.error('重新生成Excel文件时出错:', error);
        alert('更新Excel文件失败：' + error.message);
    }
}

// 更新进度条
function updateProgress(percent, text) {
    progressFill.style.width = `${percent}%`;
    progressText.textContent = text;
}

// 下载Excel文件
function downloadExcel() {
    if (!excelBuffer) return;
    
    // 创建Blob对象
    const blob = new Blob([excelBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    
    // 创建下载链接
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = '文档章节内容.xlsx';
    document.body.appendChild(a);
    a.click();
    
    // 清理
    setTimeout(() => {
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
    }, 100);
}

// 绑定下载按钮事件
downloadButton.addEventListener('click', downloadExcel);

// 初始化进度条
updateProgress(0, '准备就绪');
// 初始化章节列表，添加空占位符类
chapterList.classList.add('empty');
