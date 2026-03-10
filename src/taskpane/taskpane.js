(function () {
    let currentHost = null; // 记录当前宿主环境

    Office.onReady((info) => {
        const envStatus = document.getElementById("envStatus");
        currentHost = info.host;
        const btn = document.getElementById("btnGenerate");
        
        if (info.host === Office.HostType.Excel) {
            envStatus.innerHTML = "✅ 当前运行于 <strong>Excel</strong>，图片将插入到选中单元格旁。";
            envStatus.parentElement.style.background = "#d4edda";
            btn.textContent = "生成并插入 Excel";
        } else if (info.host === Office.HostType.Word) {
            envStatus.innerHTML = "✅ 当前运行于 <strong>Word</strong>，图片将插入到光标位置。";
            envStatus.parentElement.style.background = "#cce5ff"; // Word 用蓝色区分
            btn.textContent = "生成并插入 Word";
        } else {
            envStatus.innerHTML = "⚠️ 当前运行于 <strong>浏览器/未知环境</strong>，仅支持预览。";
            envStatus.parentElement.style.background = "#fff3cd";
        }

    });

    document.addEventListener("DOMContentLoaded", function () {
        console.log("插件已加载，支持 Excel 和 Word");
        
        // 绑定按钮事件
        const btn = document.getElementById("btnGenerate");
        if(btn) {
            btn.addEventListener("click", generateAndInsertBarcode);
        }
        
        // 实时预览
        const input = document.getElementById("barcodeInput");
        const formatSelect = document.getElementById("barcodeFormat");
        if(input) input.addEventListener("input", previewBarcode);
        if(formatSelect) formatSelect.addEventListener("change", previewBarcode);
        
        previewBarcode();
    });

    /**
     * 功能 1: 预览 (Canvas 绘制) - 保持不变
     */
    function previewBarcode() {
        const text = document.getElementById("barcodeInput")?.value.trim();
        const format = document.getElementById("barcodeFormat")?.value;
        const canvas = document.getElementById("barcodeCanvas");
        const statusMsg = document.getElementById("statusMsg");
        
        if (!canvas || !text) {
            if(canvas) {
                const ctx = canvas.getContext("2d");
                ctx.clearRect(0, 0, canvas.width, canvas.height);
            }
            return;
        }

        try {
            JsBarcode(canvas, text, {
                format: format,
                lineColor: "#000",
                width: 2,
                height: 60,
                displayValue: true,
                fontSize: 16,
                margin: 10,
                background: "#ffffff"
            });
            if(statusMsg) statusMsg.innerText = "";
        } catch (e) {
            console.error("条码生成失败:", e);
            if(statusMsg) statusMsg.innerText = "❌ 格式错误: " + e.message;
        }
    }

    /**
     * 功能 2: 生成并插入 (核心修改部分)
     */
    function generateAndInsertBarcode() {
        const text = document.getElementById("barcodeInput")?.value.trim();
        const format = document.getElementById("barcodeFormat")?.value;
        const statusDiv = document.getElementById("statusMsg");
        const canvas = document.getElementById("barcodeCanvas");

        if (!text) {
            if(statusDiv) statusDiv.innerText = "⚠️ 请输入内容";
            return;
        }

        if (!currentHost) {
            if(statusDiv) statusDiv.innerText = "⚠️ Office 环境未就绪，请稍后重试";
            return;
        }

        if(statusDiv) {
            statusDiv.innerText = "⏳ 正在生成并插入...";
            statusDiv.style.color = "#333";
        }

        // 1. 生成条码
        try {
            JsBarcode(canvas, text, {
                format: format,
                lineColor: "#000",
                width: 2,
                height: 60,
                displayValue: true,
                fontSize: 16,
                margin: 10,
                background: "#ffffff"
            });
        } catch (e) {
            if(statusDiv) {
                statusDiv.innerText = "❌ 生成失败: " + e.message;
                statusDiv.style.color = "red";
            }
            return;
        }

        // 2. 获取 Base64 数据
        const fullImageDataUrl = canvas.toDataURL("image/png"); 
        // fullImageDataUrl 格式: "data:image/png;base64,iVBORw0KG..."

        // 3. 根据宿主环境执行不同的插入逻辑
        if (currentHost === Office.HostType.Excel) {
            insertIntoExcel(fullImageDataUrl, statusDiv);
        } else if (currentHost === Office.HostType.Word) {
            insertIntoWord(fullImageDataUrl, statusDiv);
        } else {
            if(statusDiv) statusDiv.innerText = "⚠️ 不支持当前宿主环境";
        }
    }

    /**
     * 插入到 Excel 的逻辑
     * 注意：Excel setSelectedDataAsync 通常需要纯 Base64 (无前缀)
     */
    function insertIntoExcel(imageDataUrl, statusDiv) {
        const pureBase64 = imageDataUrl.replace(/^data:image\/\w+;base64,/, "");

        Office.context.document.setSelectedDataAsync(
            pureBase64,
            {
                coercionType: Office.CoercionType.Image,
                imageLeft: 0,
                imageTop: 0,
                imageWidth: 200,
                imageHeight: 70
            },
            function (result) {
                if (result.status === Office.AsyncResultStatus.Succeeded) {
                    if(statusDiv) {
                        statusDiv.innerText = "✅ 成功插入 Excel!";
                        statusDiv.style.color = "green";
                    }
                } else {
                    console.error("Excel 插入失败:", result.error);
                    if(statusDiv) {
                        statusDiv.innerText = "❌ 插入失败: " + result.error.message;
                        statusDiv.style.color = "red";
                        if (result.error.message.includes("selection")) {
                            statusDiv.innerText += " (请先在 Excel 中选中一个单元格)";
                        }
                    }
                }
            }
        );
    }

    /**
     * 插入到 Word 的逻辑
     * 注意：Word insertInlinePictureFromBase64 需要完整的 DataURL (带前缀)
     */
    function insertIntoWord(imageDataUrl, statusDiv) {
        const pureBase64 = imageDataUrl.replace(/^data:image\/\w+;base64,/, "");
        Word.run(async (context) => {
            const range = context.document.getSelection();
            const image = range.insertInlinePictureFromBase64(pureBase64, Word.InsertLocation.after);
            await context.sync();
            if(statusDiv) {
                statusDiv.innerText = "✅ 成功插入 Word!";
                statusDiv.style.color = "green";
            }
        }).catch((error) => {
            console.error("Word 插入失败:", error);
            let msg = "❌ 插入失败: " + error.message;
            if (error.name === "InvalidArgument") {
                msg += " （请确保光标位于可插入图片的位置）";
            } else if (error.name === "AccessDenied") {
                msg += " （权限不足，请检查文档是否受保护）";
            } else if (error.name === "NotSupported") {
                msg += " （当前 Word 版本不支持此操作）";
            }
            if(statusDiv) {
                statusDiv.innerText = msg;
                statusDiv.style.color = "red";
            }
        });
    }
})();