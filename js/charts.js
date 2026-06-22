new Chart(
document.getElementById("netWorthChart"),
{
    type:"doughnut",

    data:{
        labels:[
            "House",
            "PPF",
            "EPF",
            "Savings",
            "Others"
        ],

        datasets:[{
            data:[
                7000000,
                520000,
                625000,
                148000,
                55000
            ]
        }]
    },

    options:{
        responsive:true,
        cutout:"70%"
    }
});
new Chart(
document.getElementById("cashFlowChart"),
{
    type:"bar",

    data:{
        labels:[
            "Income",
            "Expense",
            "Savings"
        ],

        datasets:[{
            data:[
                73910,
                38450,
                35460
            ]
        }]
    },

    options:{
        responsive:true
    }
});