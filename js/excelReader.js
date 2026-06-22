let debtChartInstance = null;

window.addEventListener(
    "DOMContentLoaded",
    async () => {

        // your code

    }
);
window.addEventListener(
    "DOMContentLoaded",
    async () => {

        const dateElement =
            document.getElementById(
                "todayDate"
            );

        if(dateElement){

            dateElement.innerText =
            new Date()
            .toLocaleDateString(
                "en-IN",
                {
                    day:"2-digit",
                    month:"short",
                    year:"numeric"
                }
            );

        }

        try{

            const response =
                await fetch(
                    "data/Siddhesh_Complete_Financial_System.xlsx"
                );

            const arrayBuffer =
                await response.arrayBuffer();

            const workbook =
                XLSX.read(
                    arrayBuffer,
                    {
                        type:"array"
                    }
                );

            processWorkbook(
                workbook
            );

            console.log(
                "Excel Loaded Successfully"
            );

        }
        catch(error){

            console.error(
                "Excel Load Error",
                error
            );

        }

    }
);


function processWorkbook(workbook) {

    // ==========================
    // SHEETS
    // ==========================

    const budgetSheet =
        workbook.Sheets["Monthly Budget"];

    const debtSheet =
        workbook.Sheets["Debt Tracker"];

    const insuranceSheet =
        workbook.Sheets["Insurance"];

    const budgetData =
        XLSX.utils.sheet_to_json(
            budgetSheet,
            { header: 1 }
        );
    console.log(budgetData);
    budgetData.forEach((row,index)=>{
    console.log(index,row);
});

    const debtData =
        XLSX.utils.sheet_to_json(
            debtSheet,
            { header: 1 }
        );

    const insuranceData =
        XLSX.utils.sheet_to_json(
            insuranceSheet,
            { header: 1 }
        );
        
    const bishiSheet =workbook.Sheets["Bishi Tracker"];


    if(bishiSheet){

    
        const bishiData = XLSX.utils.sheet_to_json(
            bishiSheet,
             {header:1}
        );

    loadBishiTable(
        bishiData
    );
}

    // ==========================
    // KPI CALCULATIONS
    // ==========================

    let income = 0;
let expenses = 0;
let investment = 0;
let totalDebt = 0;
let policyCount = 0;

let currentSection = "";

budgetData.forEach((row) => {

    const firstCell =
        String(row[0] || "").trim();

    if (firstCell === "Income") {
        currentSection = "income";
        return;
    }

    if (firstCell === "Expense") {
        currentSection = "expense";
        return;
    }

    if (firstCell === "Investment") {
        currentSection = "investment";
        return;
    }

    if (
        firstCell === "Category" ||
        firstCell === ""
    ) {
        return;
    }

    const actual =
        Number(row[2]) || 0;

    if (currentSection === "income") {
        income += actual;
    }

    else if (
        currentSection === "expense"
    ) {
        expenses += actual;
    }

    else if (
        currentSection === "investment"
    ) {
        investment += actual;
    }

});
debtData.forEach((row,index)=>{

    if(index === 0) return;

    totalDebt +=
    Number(row[1]) || 0;

});

insuranceData.forEach((row,index)=>{

    if(index === 0) return;

    if(row[0]){
        policyCount++;
    }

});

const availableCash =
    income -
    expenses -
    investment;

    // ==========================
    // KPI UPDATE
    // ==========================

   document.getElementById("income").innerText =
    "₹ " + income.toLocaleString();

document.getElementById("expenses").innerText =
    "₹ " + expenses.toLocaleString();

document.getElementById("investment").innerText =
    "₹ " + investment.toLocaleString();

document.getElementById("availableCash").innerText =
    "₹ " + availableCash.toLocaleString();

document.getElementById("debt").innerText =
    "₹ " + totalDebt.toLocaleString();

document.getElementById("policies").innerText =
    policyCount;

    // ==========================
    // FINANCIAL SCORE
    // ==========================

    let score = 0;

    if (income > 50000) score += 3;
    if (investment > 20000) score += 3;
    if (policyCount >= 2) score += 2;
    if (totalDebt < 600000) score += 2;

    document.getElementById("financialScore")
        .innerText =
        score + " / 10";

    document.getElementById("score")
        .innerText =
        score;

    // ==========================
    // TABLES
    // ==========================

    loadBudgetPageTable(
    budgetData
    );

    loadDebtPageTable(
    debtData
    );

    loadInsurancePageTable(
    insuranceData
    );

    updateNetWorth(
    investment,
    totalDebt,
    availableCash
);

    loadInvestmentTable(
    budgetData
    );
    
    loadInsuranceTable(
    insuranceData
    );

    loadDebtTable(
    debtData
    );

    // ==========================
    // GOALS + ROADMAP
    // ==========================

    loadGoalProgress();

    loadRoadmap();

    // ==========================
    // CHART
    // ==========================

    createDebtChart(
        debtData
    );

}

// ===================================
// DEBT CHART
// ===================================

function createDebtChart(debtData) {

    const labels = [];
    const values = [];

    debtData.forEach((row, index) => {

        if (index === 0) return;

        if (row[0]) {

            labels.push(row[0]);

            values.push(
                Number(row[1]) || 0
            );

        }

    });

    const ctx =
        document.getElementById(
            "debtChart"
        );

    if (!ctx) return;

    if (debtChartInstance) {
        debtChartInstance.destroy();
    }

    debtChartInstance =
        new Chart(ctx, {

            type: "doughnut",

            data: {

                labels: labels,

                datasets: [{
                    data: values
                }]

            },

            options: {
                responsive: true
            }

        });

}

// ===================================
// INSURANCE TABLE
// ===================================

function loadInsuranceTable(data) {

    const tbody =
        document.querySelector(
            "#insuranceTable tbody"
        );

    if (!tbody) return;

    tbody.innerHTML = "";

    data.forEach((row, index) => {

        if (index === 0) return;

        const tr =
            document.createElement("tr");

        tr.innerHTML = `
            <td>${row[0] || ""}</td>
            <td>₹ ${Number(row[1] || 0).toLocaleString()}</td>
            <td>${row[4] || ""}</td>
        `;

        tbody.appendChild(tr);

    });

}

// ===================================
// DEBT TABLE
// ===================================

function loadDebtTable(data) {

    const tbody =
        document.querySelector(
            "#debtTable tbody"
        );

    if (!tbody) return;

    tbody.innerHTML = "";

    data.forEach((row, index) => {

        if (index === 0) return;

        const tr =
            document.createElement("tr");

        tr.innerHTML = `
            <td>${row[0] || ""}</td>
            <td>₹ ${Number(row[1] || 0).toLocaleString()}</td>
        `;

        tbody.appendChild(tr);

    });

}

// ===================================
// INVESTMENT TABLE
// ===================================

function loadInvestmentTable(data) {

    const tbody =
        document.querySelector(
            "#investmentTable tbody"
        );

    if (!tbody) return;

    tbody.innerHTML = "";

    data.forEach(row => {

        if (
            row[0] === "Bishi" ||
            row[0] === "PPF" ||
            row[0] === "RD"
        ) {

            const tr =
                document.createElement("tr");

            tr.innerHTML = `
                <td>${row[0]}</td>
                <td>₹ ${Number(row[1]).toLocaleString()}</td>
            `;

            tbody.appendChild(tr);

        }

    });

}

// ===================================
// GOAL PROGRESS
// ===================================

function loadGoalProgress() {

    const container =
        document.getElementById(
            "goalProgress"
        );

    if (!container) return;

    container.innerHTML = `

        <div class="goal">
            <p>Emergency Fund</p>
            <div class="progress">
                <div class="fill" style="width:65%"></div>
            </div>
        </div>

        <div class="goal">
            <p>Debt Reduction</p>
            <div class="progress">
                <div class="fill" style="width:50%"></div>
            </div>
        </div>

        <div class="goal">
            <p>Investment Growth</p>
            <div class="progress">
                <div class="fill" style="width:75%"></div>
            </div>
        </div>

    `;

}

// ===================================
// ROADMAP
// ===================================

function loadRoadmap() {

    const roadmap =
        document.getElementById(
            "roadmap"
        );

    if (!roadmap) return;

    roadmap.innerHTML = `

        <div class="year-card">

            <h4>2026</h4>

            <ul>
                <li>Emergency Fund</li>
                <li>Health Insurance</li>
                <li>Debt Reduction</li>
            </ul>

        </div>

        <div class="year-card">

            <h4>2027</h4>

            <ul>
                <li>Bishi Completion</li>
                <li>Education Fund</li>
            </ul>

        </div>

        <div class="year-card">

            <h4>2028</h4>

            <ul>
                <li>House Purchase</li>
            </ul>

        </div>

    `;

}
//SIDEBAR NAVIGATION

function showPage(page){

    document
    .querySelectorAll(".page")
    .forEach(p=>{

        p.style.display = "none";

    });

    document.getElementById(
        page + "Page"
    ).style.display = "block";

}

//Budget
function loadBudgetPageTable(data){

    const tbody =
    document.querySelector(
        "#budgetPageTable tbody"
    );

    if(!tbody) return;

    tbody.innerHTML = "";
    data.forEach((row,index)=>{

        const category = String(row[0] || "").trim();

        // Skip blank rows
        if(!row[0] && !row[1] && !row[2]) return;

        // Skip section headers
        if(
            category === "Income" ||
            category === "Expense" ||
            category === "Investment" ||
            category === "Category"
        ) return;

        const tr = document.createElement("tr");
        tr.innerHTML = `
            <td>${row[0] || ""}</td>
            <td>₹ ${Number(row[1] || 0).toLocaleString()}</td>
            <td>₹ ${Number(row[2] || 0).toLocaleString()}</td>
        `;

        tbody.appendChild(tr);

    });

}
//DEBT
function loadDebtPageTable(data){

    const tbody =
    document.querySelector(
        "#debtPageTable tbody"
    );

    if(!tbody) return;

    tbody.innerHTML = "";

    data.forEach((row,index)=>{

        if(index === 0) return;

        const tr =
        document.createElement("tr");

        tr.innerHTML = `
            <td>${row[0] || ""}</td>
            <td>₹ ${Number(row[1] || 0).toLocaleString()}</td>
        `;

        tbody.appendChild(tr);

    });

}
//INSURANCE
function loadInsurancePageTable(data){

    const tbody =
    document.querySelector(
        "#insurancePageTable tbody"
    );

    if(!tbody) return;

    tbody.innerHTML = "";

    data.forEach((row,index)=>{

        if(index === 0) return;

        const tr =
        document.createElement("tr");

        tr.innerHTML = `
            <td>${row[0] || ""}</td>
            <td>₹ ${Number(row[1] || 0).toLocaleString()}</td>
            <td>${row[4] || ""}</td>
        `;

        tbody.appendChild(tr);

    });

}
//NET WORTH
function updateNetWorth(
    investment,
    debt,
    availableCash
){

    const netWorth =
        investment +
        availableCash -
        debt;

    const element =
    document.getElementById(
        "netWorthValue"
    );

    if(!element) return;

    element.innerText =
        "₹ " +
        netWorth.toLocaleString();

}
function loadBishiTable(data){

    const tbody =
    document.querySelector(
        "#bishiTable tbody"
    );

    if(!tbody) return;

    tbody.innerHTML = "";

    data.forEach((row,index)=>{

        if(index === 0) return;

        const tr =
        document.createElement("tr");

        tr.innerHTML = `

            <td>${row[0] || ""}</td>

            <td>
                ₹ ${Number(
                    row[1] || 0
                ).toLocaleString()}
            </td>
            
            <td>${formatExcelDate(row[2])}</td>
            <td>${formatExcelDate(row[3])}</td>

            <td>
                ₹ ${Number(
                    row[4] || 0
                ).toLocaleString()}
            </td>

            <td>
                ₹ ${Number(
                    row[5] || 0
                ).toLocaleString()}
            </td>

            <td>${row[6] || ""}</td>

        `;

        tbody.appendChild(tr);

        function formatExcelDate(value){
            
            if(typeof value === "number"){
                const date =
                XLSX.SSF.parse_date_code(value);
                return `${date.m}/${date.y}`;
    
            }
            return value || "";

        }
    });
}