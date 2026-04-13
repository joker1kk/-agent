const form = document.querySelector("#recommend-form");
const schoolSelect = document.querySelector("#school");
const deptSelect = document.querySelector("#dept");
const directionInput = document.querySelector("#direction");
const profileInput = document.querySelector("#student-profile");
const submitButton = document.querySelector("#submit-button");
const copyButton = document.querySelector("#copy-button");
const fillDemoButton = document.querySelector("#fill-demo");
const statusNode = document.querySelector("#status");
const resultMeta = document.querySelector("#result-meta");
const resultOutput = document.querySelector("#result-output");
const configTotal = document.querySelector("#config-total");
const supportedList = document.querySelector("#supported-list");
const banner = document.querySelector("#banner");

let schoolMap = {};
let isLoading = false;

function setBanner(message = "", visible = false) {
    banner.textContent = message;
    banner.classList.toggle("hidden", !visible);
}

function setStatus(message, mode = "idle") {
    statusNode.textContent = message;
    statusNode.classList.remove("is-loading", "is-error");

    if (mode === "loading") {
        statusNode.classList.add("is-loading");
    }

    if (mode === "error") {
        statusNode.classList.add("is-error");
    }
}

function renderSupported(items) {
    supportedList.innerHTML = "";

    items.forEach((item) => {
        const pill = document.createElement("span");
        pill.className = "supported-pill";
        pill.textContent = item.label;
        supportedList.appendChild(pill);
    });
}

function renderDeptOptions(school) {
    const depts = schoolMap[school] || [];
    deptSelect.innerHTML = "";

    if (!depts.length) {
        const option = document.createElement("option");
        option.value = "";
        option.textContent = "暂无可选院系";
        deptSelect.appendChild(option);
        return;
    }

    depts.forEach((dept, index) => {
        const option = document.createElement("option");
        option.value = dept;
        option.textContent = dept;
        option.selected = index === 0;
        deptSelect.appendChild(option);
    });
}

function renderSchoolOptions(schools) {
    schoolSelect.innerHTML = "";
    const schoolNames = Object.keys(schools);

    if (!schoolNames.length) {
        const option = document.createElement("option");
        option.value = "";
        option.textContent = "没有可用学校";
        schoolSelect.appendChild(option);
        renderDeptOptions("");
        return;
    }

    schoolNames.forEach((school, index) => {
        const option = document.createElement("option");
        option.value = school;
        option.textContent = school;
        option.selected = index === 0;
        schoolSelect.appendChild(option);
    });

    renderDeptOptions(schoolNames[0]);
}

function applyFormState() {
    const hasSchoolOptions = Object.keys(schoolMap).length > 0;
    const hasDeptOptions = (schoolMap[schoolSelect.value] || []).length > 0;
    schoolSelect.disabled = isLoading || !hasSchoolOptions;
    deptSelect.disabled = isLoading || !hasDeptOptions;
    directionInput.disabled = isLoading;
    profileInput.disabled = isLoading;
    submitButton.disabled = isLoading || !hasSchoolOptions || !hasDeptOptions;
    fillDemoButton.disabled = isLoading;
}

function setLoading(loading) {
    isLoading = loading;
    submitButton.textContent = loading ? "生成中..." : "开始生成";
    resultOutput.classList.toggle("loading-sheen", loading);
    applyFormState();
}

function fillDemo() {
    const schools = Object.keys(schoolMap);
    if (schools.length) {
        schoolSelect.value = schools[0];
        renderDeptOptions(schoolSelect.value);
    }

    directionInput.value = "大模型、多模态、Agent、RAG";
    profileInput.value = "本科计算机相关专业，成绩靠前，有一定科研和工程经历，熟悉 Python、深度学习与大模型应用，希望继续读研并做更偏研究型的工作。";
}

async function requestJson(url, options = {}) {
    const response = await fetch(url, options);
    const contentType = response.headers.get("content-type") || "";
    const data = contentType.includes("application/json") ? await response.json() : await response.text();

    if (!response.ok) {
        throw new Error(typeof data === "object" ? data.detail || "请求失败。" : "请求失败。");
    }

    return data;
}

async function loadOptions() {
    setStatus("正在读取学校配置...", "loading");
    setBanner();
    applyFormState();

    try {
        const data = await requestJson("/api/options");

        if (!data.ready) {
            schoolMap = {};
            renderSchoolOptions({});
            configTotal.textContent = "0";
            renderSupported([]);
            setBanner(data.error || "项目配置加载失败。", true);
            setStatus("配置加载失败，请检查后端。", "error");
            return;
        }

        schoolMap = data.schools || {};
        renderSchoolOptions(schoolMap);
        renderSupported(data.items || []);
        configTotal.textContent = String(data.total || 0);
        setStatus(`已载入 ${data.total || 0} 组学校和院系。`);
    } catch (error) {
        schoolMap = {};
        renderSchoolOptions({});
        configTotal.textContent = "0";
        renderSupported([]);
        setBanner(error.message || "无法连接后端。", true);
        setStatus("连接后端失败。", "error");
        console.error(error);
    } finally {
        applyFormState();
    }
}

schoolSelect.addEventListener("change", () => {
    renderDeptOptions(schoolSelect.value);
    applyFormState();
});

fillDemoButton.addEventListener("click", fillDemo);

copyButton.addEventListener("click", async () => {
    try {
        await navigator.clipboard.writeText(resultOutput.textContent);
        resultMeta.textContent = "结果已复制到剪贴板。";
    } catch (error) {
        resultMeta.textContent = "复制失败，请手动选择文本。";
        console.error(error);
    }
});

form.addEventListener("submit", async (event) => {
    event.preventDefault();
    setBanner();
    setLoading(true);
    copyButton.disabled = true;
    setStatus("正在整理导师信息，请稍等。", "loading");
    resultMeta.textContent = "已提交，正在生成推荐结果...";
    resultOutput.textContent = "正在生成，请稍候...";

    try {
        const data = await requestJson("/api/recommend", {
            method: "POST",
            headers: {
                "Content-Type": "application/json",
            },
            body: JSON.stringify({
                school: schoolSelect.value,
                dept: deptSelect.value,
                direction: directionInput.value,
                student_profile: profileInput.value,
            }),
        });

        resultOutput.textContent = data.result || "没有返回内容。";
        resultMeta.textContent = `生成时间：${data.generated_at || "-"} ｜ 耗时：${data.duration_seconds ?? "-"} 秒`;
        setStatus("已生成，可继续调整条件后重新查询。");
        copyButton.disabled = false;
    } catch (error) {
        resultOutput.textContent = "生成失败，请检查输入信息或后端日志。";
        resultMeta.textContent = error.message;
        setBanner(error.message, true);
        setStatus("生成失败。", "error");
        console.error(error);
    } finally {
        setLoading(false);
    }
});

loadOptions();
