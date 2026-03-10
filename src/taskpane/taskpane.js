(function () {
    let isOfficeInitialized = false;
    Office.onReady((info) => {
        const envStatus = document.getElementById("envStatus");
        if (info.host === Office.HostType.Excel) {
            envStatus.innerHTML = "✅ 当前运行于 <strong>Excel 插件环境</strong>，所有功能可用！";
            envStatus.parentElement.style.background = "#d4edda";
            isOfficeInitialized = true;
        } else {
            envStatus.innerHTML = "⚠️ 当前运行于 <strong>浏览器环境</strong>，仅支持预览，无法插入 Excel。";
            envStatus.parentElement.style.background = "#fff3cd";
            isOfficeInitialized = false;
        }
    });

    // 页面加载完成后初始化
    document.addEventListener("DOMContentLoaded", function () {
        console.log("插件已加载");

        // 绑定按钮事件
        document.getElementById("btnGenerate").addEventListener("click", generateAndInsertBarcode);
        
        // 可选：输入变化时实时预览
        document.getElementById("barcodeInput").addEventListener("input", previewBarcode);
        document.getElementById("barcodeFormat").addEventListener("change", previewBarcode);

        // 初始预览一次
        previewBarcode();
    });

    /**
     * 功能 1: 仅预览 (在 Canvas 上绘制)
     */
    function previewBarcode() {
        const text = document.getElementById("barcodeInput").value.trim();
        const format = document.getElementById("barcodeFormat").value;
        const canvas = document.getElementById("barcodeCanvas");

        if (!text) {
            // 清空画布
            const ctx = canvas.getContext("2d");
            ctx.clearRect(0, 0, canvas.width, canvas.height);
            return;
        }

        try {
            JsBarcode(canvas, text, {
                format: format,
                lineColor: "#000",
                width: 2,
                height: 50,
                displayValue: true,
                fontSize: 14,
                margin: 10
            });
        } catch (e) {
            console.error("条码生成失败:", e);
            document.getElementById("statusMsg").innerText = "❌ 格式错误，请检查输入";
        }
    }

    /**
     * 功能 2: 生成并插入到 Excel (核心逻辑)
     */
    function generateAndInsertBarcode() {
        if (!isOfficeInitialized) {
            document.getElementById("statusMsg").innerText = "⚠️ Office 尚未初始化，请稍后再试";
            return;
        }

        const text = document.getElementById("barcodeInput").value.trim();
        const format = document.getElementById("barcodeFormat").value;
        const statusDiv = document.getElementById("statusMsg");
        const canvas = document.getElementById("barcodeCanvas");

        if (!text) {
            statusDiv.innerText = "⚠️ 请输入内容";
            return;
        }

        statusDiv.innerText = "⏳ 正在生成...";

        try {
            JsBarcode(canvas, text, {
                format: format,
                lineColor: "#000",
                width: 2,
                height: 60,
                displayValue: true,
                fontSize: 16,
                margin: 10,
                background: "#ffffff"  // ← 强制白底
            });
        } catch (e) {
            statusDiv.innerText = "❌ 生成失败: " + e.message;
            return;
        }

        // ✅ 关键修复：去掉 data:image/png;base64, 前缀
        const imageDataUrl = canvas.toDataURL("image/png");
        const base64Image = imageDataUrl.replace(/^data:image\/\w+;base64,/, "");

        // ✅ 插入到 Excel
        Office.context.document.setSelectedDataAsync(
            base64Image,  // ← 只传纯 base64 字符串
            {
                coercionType: Office.CoercionType.Image,
                imageLeft: 0,
                imageTop: 0,
                imageWidth: 200,
                imageHeight: 70
            },
            function (result) {
                if (result.status === Office.AsyncResultStatus.Succeeded) {
                    statusDiv.innerText = "✅ 成功插入 Excel!";
                    statusDiv.style.color = "green";
                } else {
                    console.error("插入失败:", result.error);
                    statusDiv.innerText = "❌ 插入失败: " + result.error.message;
                    statusDiv.style.color = "red";
                    
                    if (result.error.message.includes("selection")) {
                        statusDiv.innerText += " (请先在 Excel 中选中一个单元格)";
                    }
                }
            }
        );
    }
})();