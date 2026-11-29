
import { useEffect, useMemo, useState } from "react";
import * as XLSX from "xlsx";
import workbookUrl from "../data/personal_transactions_dashboard_ready.xlsx?url";
import {
  LayoutDashboard, Wallet, ArrowDownLeft, ArrowUpRight,
  Target, Settings, Search, Plus, Download, Trash2, Edit2,
  Menu, X, TrendingUp, AlertTriangle,
  PieChart as PieIcon, Filter
} from "lucide-react";
import {
  ResponsiveContainer, AreaChart, Area, PieChart, Pie, Cell,
  XAxis, YAxis, Tooltip, CartesianGrid, Legend
} from "recharts";
import "./App.css";

const EXPENSE_CATEGORIES = [
  "Food", "Shopping", "Transportation", "Entertainment", "Utilities", "Other"
];

const INCOME_CATEGORIES = [
  "Salary", "Freelance", "Business", "Other"
];

const INITIAL_TRANSACTIONS = [
  { id: 1, name: "Grocery Shopping", category: "Food", date: "2026-11-28", amount: 2500, type: "expense" },
  { id: 2, name: "Monthly Salary", category: "Salary", date: "2026-11-27", amount: 45000, type: "income" },
  { id: 3, name: "Electricity Bill", category: "Utilities", date: "2026-11-25", amount: 1200, type: "expense" },
  { id: 4, name: "Freelance Project", category: "Freelance", date: "2026-11-22", amount: 8000, type: "income" }
];

const INITIAL_BUDGETS = [
  { id: 1, category: "Food", limit: 10000 },
  { id: 2, category: "Transportation", limit: 5000 },
  { id: 3, category: "Entertainment", limit: 5000 }
];

const COLORS = ["#6366f1", "#06b6d4", "#f59e0b", "#ec4899", "#10b981", "#8b5cf6"];

function readStorage(key, fallback) {
  try {
    const saved = localStorage.getItem(key);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed)) return parsed;
    }
  } catch (error) {
    console.error("Storage read error:", error);
  }
  return fallback;
}

function amountValue(value) {
  return Math.abs(Number(String(value ?? "").replace(/[₹$€£,+\s,]/g, "")) || 0);
}

function parseDate(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value;
  }

  if (!value) return new Date();

  const text = String(value);

  if (/^\d{4}-\d{2}-\d{2}/.test(text)) {
    const [year, month, day] = text.slice(0, 10).split("-").map(Number);
    return new Date(year, month - 1, day);
  }

  const parsed = new Date(value);
  return Number.isNaN(parsed.getTime()) ? new Date() : parsed;
}

function dateString(value) {
  const date = parseDate(value);
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function monthKey(value) {
  const date = parseDate(value);
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}`;
}

function formatDate(value) {
  return parseDate(value).toLocaleDateString("en-IN", {
    day: "numeric",
    month: "short",
    year: "numeric"
  });
}

async function loadExcelTransactions() {
  const response = await fetch(workbookUrl);

  if (!response.ok) {
    throw new Error("Could not load the Excel dataset.");
  }

  const buffer = await response.arrayBuffer();
  const workbook = XLSX.read(buffer, {
    type: "array",
    cellDates: true
  });

  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });

  return rows.map((row, index) => {
    const category = String(row.Category || "Other").trim();
    const transactionType = String(row["Transaction Type"] || "").toLowerCase().trim();

    let date;

    if (row.Date instanceof Date) {
      date = dateString(row.Date);
    } else if (typeof row.Date === "number") {
      const parsed = XLSX.SSF.parse_date_code(row.Date);
      date = `${parsed.y}-${String(parsed.m).padStart(2, "0")}-${String(parsed.d).padStart(2, "0")}`;
    } else {
      date = String(row.Date || "").slice(0, 10);
    }

    const isTransfer = category.toLowerCase() === "credit card payment";

    const type = isTransfer
      ? "transfer"
      : transactionType === "credit"
        ? "income"
        : "expense";

    return {
      id: index + 1,
      name: String(row.Description || "Transaction"),
      category,
      date,
      amount: Math.abs(Number(row.Amount) || 0),
      type,
      account: String(row["Account Name"] || ""),
      month: String(row.Month || date.slice(0, 7))
    };
  }).filter(t => t.date && /^\d{4}-\d{2}-\d{2}$/.test(t.date));
}

function App() {
  const [page, setPage] = useState("Dashboard");
  const [mobileMenu, setMobileMenu] = useState(false);

  const [transactions, setTransactions] = useState(() =>
    readStorage("smartspend_transactions", INITIAL_TRANSACTIONS)
  );

  const [budgets, setBudgets] = useState(() =>
    readStorage("smartspend_budgets", INITIAL_BUDGETS)
  );

  const [settings, setSettings] = useState(() => {
    try {
      return JSON.parse(localStorage.getItem("smartspend_settings")) || {
        currency: "INR",
        monthlyGoal: 50000
      };
    } catch {
      return { currency: "INR", monthlyGoal: 50000 };
    }
  });

  const [transactionModal, setTransactionModal] = useState(false);
  const [budgetModal, setBudgetModal] = useState(false);
  const [editingTransaction, setEditingTransaction] = useState(null);
  const [editingBudget, setEditingBudget] = useState(null);

  const [transactionForm, setTransactionForm] = useState({
    name: "",
    category: "Food",
    amount: "",
    type: "expense",
    date: dateString(new Date())
  });

  const [budgetForm, setBudgetForm] = useState({
    category: "Food",
    limit: ""
  });

  const [search, setSearch] = useState("");
  const [filterCategory, setFilterCategory] = useState("All");
  const [filterType, setFilterType] = useState("All");
  const [sortOrder, setSortOrder] = useState("newest");
  const [fromDate, setFromDate] = useState("");
  const [toDate, setToDate] = useState("");
  const [reportMonth, setReportMonth] = useState("");

  // Import the Excel dataset once. Existing user edits are preserved on later visits.
  useEffect(() => {
    if (localStorage.getItem("smartspend_dataset_imported_v1") === "true") {
      return;
    }

    let cancelled = false;

    async function importDataset() {
      try {
        const excelTransactions = await loadExcelTransactions();

        if (!cancelled && excelTransactions.length > 0) {
          setTransactions(excelTransactions);
          localStorage.setItem("smartspend_dataset_imported_v1", "true");

          // Remove only the original example budgets, not user-created budgets.
          setBudgets(current => {
            const isExampleBudgets =
              current.length === 3 &&
              current.some(b => b.category === "Food") &&
              current.some(b => b.category === "Transportation") &&
              current.some(b => b.category === "Entertainment");

            return isExampleBudgets ? [] : current;
          });
        }
      } catch (error) {
        console.error("Excel import failed:", error);
      }
    }

    importDataset();

    return () => {
      cancelled = true;
    };
  }, []);

  useEffect(() => {
    localStorage.setItem("smartspend_transactions", JSON.stringify(transactions));
  }, [transactions]);

  useEffect(() => {
    localStorage.setItem("smartspend_budgets", JSON.stringify(budgets));
  }, [budgets]);

  useEffect(() => {
    localStorage.setItem("smartspend_settings", JSON.stringify(settings));
  }, [settings]);

  const currency = settings.currency || "INR";

  const money = (value) =>
    new Intl.NumberFormat("en-IN", {
      style: "currency",
      currency,
      maximumFractionDigits: 0
    }).format(value || 0);

  const expenseCategories = useMemo(() => {
    const datasetCategories = transactions
      .filter(t => t.type === "expense")
      .map(t => t.category)
      .filter(Boolean);

    return [...new Set([...datasetCategories, ...EXPENSE_CATEGORIES])].sort();
  }, [transactions]);

  const incomeCategories = useMemo(() => {
    const datasetCategories = transactions
      .filter(t => t.type === "income")
      .map(t => t.category)
      .filter(Boolean);

    return [...new Set([...datasetCategories, ...INCOME_CATEGORIES])].sort();
  }, [transactions]);

  const allCategories = useMemo(() =>
    [...new Set(transactions.map(t => t.category).filter(Boolean))].sort(),
    [transactions]
  );

  const totalIncome = transactions
    .filter(t => t.type === "income")
    .reduce((sum, t) => sum + amountValue(t.amount), 0);

  const totalExpenses = transactions
    .filter(t => t.type === "expense")
    .reduce((sum, t) => sum + amountValue(t.amount), 0);

  const balance = totalIncome - totalExpenses;

  // Use the newest month present in the dataset, not the computer's current month.
  const latestMonth = useMemo(() => {
    const months = transactions
      .map(t => monthKey(t.date))
      .sort();

    return months.length ? months[months.length - 1] : monthKey(new Date());
  }, [transactions]);

  const currentMonth = latestMonth;

  // Set the report's initial month from the dataset, but preserve the user's selection.
  useEffect(() => {
    if (!reportMonth && latestMonth) {
      setReportMonth(latestMonth);
    }
  }, [latestMonth, reportMonth]);

  const monthlyTransactions = transactions.filter(
    t => monthKey(t.date) === currentMonth
  );

  const monthlyIncome = monthlyTransactions
    .filter(t => t.type === "income")
    .reduce((sum, t) => sum + amountValue(t.amount), 0);

  const monthlyExpenses = monthlyTransactions
    .filter(t => t.type === "expense")
    .reduce((sum, t) => sum + amountValue(t.amount), 0);

  const savingsRate = monthlyIncome > 0
    ? Math.round(((monthlyIncome - monthlyExpenses) / monthlyIncome) * 100)
    : 0;

  const getBudgetSpent = (category, selectedMonth = currentMonth) =>
    transactions
      .filter(t =>
        t.type === "expense" &&
        t.category === category &&
        monthKey(t.date) === selectedMonth
      )
      .reduce((sum, t) => sum + amountValue(t.amount), 0);

  const openTransaction = (transaction = null, type = "expense") => {
    setEditingTransaction(transaction);

    if (transaction) {
      setTransactionForm({
        name: transaction.name,
        category: transaction.category,
        amount: String(amountValue(transaction.amount)),
        type: transaction.type,
        date: dateString(transaction.date)
      });
    } else {
      const categories = type === "income" ? incomeCategories : expenseCategories;

      setTransactionForm({
        name: "",
        category: categories[0] || "Other",
        amount: "",
        type,
        date: dateString(new Date())
      });
    }

    setTransactionModal(true);
  };

  const saveTransaction = (event) => {
    event.preventDefault();
    const amount = Number(transactionForm.amount);

    if (!transactionForm.name.trim() || !Number.isFinite(amount) || amount <= 0) {
      alert("Enter a valid transaction name and amount.");
      return;
    }

    const item = {
      id: editingTransaction ? editingTransaction.id : Date.now(),
      name: transactionForm.name.trim(),
      category: transactionForm.category,
      date: transactionForm.date,
      amount,
      type: transactionForm.type
    };

    setTransactions(current =>
      editingTransaction
        ? current.map(t => t.id === editingTransaction.id ? item : t)
        : [item, ...current]
    );

    setTransactionModal(false);
    setEditingTransaction(null);
  };

  const deleteTransaction = (id) => {
    if (window.confirm("Delete this transaction?")) {
      setTransactions(current => current.filter(t => t.id !== id));
    }
  };

  const openBudget = (budget = null) => {
    setEditingBudget(budget);
    setBudgetForm(budget
      ? { category: budget.category, limit: String(budget.limit) }
      : { category: expenseCategories[0] || "Other", limit: "" }
    );
    setBudgetModal(true);
  };

  const saveBudget = (event) => {
    event.preventDefault();
    const limit = Number(budgetForm.limit);

    if (!Number.isFinite(limit) || limit <= 0) {
      alert("Enter a valid budget limit.");
      return;
    }

    const duplicate = budgets.some(b =>
      b.category === budgetForm.category &&
      (!editingBudget || b.id !== editingBudget.id)
    );

    if (duplicate) {
      alert("A budget for this category already exists.");
      return;
    }

    const item = {
      id: editingBudget ? editingBudget.id : Date.now(),
      category: budgetForm.category,
      limit
    };

    setBudgets(current =>
      editingBudget
        ? current.map(b => b.id === editingBudget.id ? item : b)
        : [...current, item]
    );

    setBudgetModal(false);
    setEditingBudget(null);
  };

  const deleteBudget = (id) => {
    if (window.confirm("Delete this budget?")) {
      setBudgets(current => current.filter(b => b.id !== id));
    }
  };

  const filteredTransactions = useMemo(() => {
    let result = [...transactions];

    if (page === "Expenses") result = result.filter(t => t.type === "expense");
    if (page === "Income") result = result.filter(t => t.type === "income");

    if (filterType !== "All") {
      result = result.filter(t => t.type === filterType.toLowerCase());
    }

    if (filterCategory !== "All") {
      result = result.filter(t => t.category === filterCategory);
    }

    if (search.trim()) {
      result = result.filter(t =>
        `${t.name} ${t.category} ${t.account || ""}`.toLowerCase().includes(search.toLowerCase())
      );
    }

    if (fromDate) {
      result = result.filter(t => dateString(t.date) >= fromDate);
    }

    if (toDate) {
      result = result.filter(t => dateString(t.date) <= toDate);
    }

    result.sort((a, b) => {
      if (sortOrder === "newest") return parseDate(b.date) - parseDate(a.date);
      if (sortOrder === "oldest") return parseDate(a.date) - parseDate(b.date);
      if (sortOrder === "highest") return amountValue(b.amount) - amountValue(a.amount);
      return amountValue(a.amount) - amountValue(b.amount);
    });

    return result;
  }, [transactions, page, filterType, filterCategory, search, fromDate, toDate, sortOrder]);

  // Build the chart from the six latest months actually present in the Excel data.
  const monthlyChartData = useMemo(() => {
    const months = [...new Set(transactions.map(t => monthKey(t.date)))]
      .sort()
      .slice(-6);

    return months.map(key => {
      const items = transactions.filter(t => monthKey(t.date) === key);

      return {
        month: key,
        label: new Date(Number(key.slice(0, 4)), Number(key.slice(5, 7)) - 1, 1)
          .toLocaleDateString("en-IN", { month: "short", year: "2-digit" }),
        Income: items.filter(t => t.type === "income")
          .reduce((sum, t) => sum + amountValue(t.amount), 0),
        Expenses: items.filter(t => t.type === "expense")
          .reduce((sum, t) => sum + amountValue(t.amount), 0)
      };
    });
  }, [transactions]);

  const categoryChartData = useMemo(() => {
    const totals = {};

    transactions
      .filter(t => t.type === "expense" && monthKey(t.date) === currentMonth)
      .forEach(t => {
        totals[t.category] = (totals[t.category] || 0) + amountValue(t.amount);
      });

    return Object.entries(totals).map(([name, value]) => ({ name, value }));
  }, [transactions, currentMonth]);

  const reportTransactions = transactions.filter(
    t => monthKey(t.date) === (reportMonth || currentMonth)
  );

  const reportIncome = reportTransactions
    .filter(t => t.type === "income")
    .reduce((sum, t) => sum + amountValue(t.amount), 0);

  const reportExpenses = reportTransactions
    .filter(t => t.type === "expense")
    .reduce((sum, t) => sum + amountValue(t.amount), 0);

  const reportCategories = [...new Set(
    reportTransactions
      .filter(t => t.type === "expense")
      .map(t => t.category)
  )].sort();

  const exportCSV = () => {
    const rows = [
      ["Name", "Category", "Date", "Type", "Amount", "Account"],
      ...filteredTransactions.map(t => [
        t.name,
        t.category,
        dateString(t.date),
        t.type,
        amountValue(t.amount),
        t.account || ""
      ])
    ];

    const csv = rows.map(row =>
      row.map(value => `"${String(value).replace(/"/g, '""')}"`).join(",")
    ).join("\n");

    const blob = new Blob(["\uFEFF" + csv], {
      type: "text/csv;charset=utf-8;"
    });

    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "smartspend-transactions.csv";
    link.click();
    URL.revokeObjectURL(url);
  };

  const navItems = [
    { name: "Dashboard", icon: LayoutDashboard },
    { name: "Transactions", icon: Wallet },
    { name: "Expenses", icon: ArrowDownLeft },
    { name: "Income", icon: ArrowUpRight },
    { name: "Budgets", icon: Target },
    { name: "Reports", icon: PieIcon },
    { name: "Settings", icon: Settings }
  ];

  const styles = `
    * { box-sizing: border-box; }
    body { margin: 0; background: #f5f7fb; font-family: Inter, Arial, sans-serif; color: #172033; }
    button, input, select { font: inherit; }
    button { cursor: pointer; }
    .app-shell { display: flex; min-height: 100vh; }
    .sidebar { width: 245px; flex-shrink: 0; background: #111827; color: white; padding: 25px 16px; }
    .brand { font-size: 25px; font-weight: 800; color: #818cf8; padding: 8px 12px 34px; }
    .nav-label { color: #64748b; font-size: 11px; letter-spacing: 1.5px; padding: 0 12px 12px; }
    .nav-item { width: 100%; border: 0; border-radius: 9px; padding: 12px 13px; margin-bottom: 6px; background: transparent; color: #cbd5e1; display: flex; align-items: center; gap: 12px; text-align: left; }
    .nav-item:hover { background: #1e293b; }
    .nav-item.active { color: white; background: #3730a3; }
    .main-area { flex: 1; min-width: 0; padding: 30px; }
    .topbar { display: flex; justify-content: space-between; align-items: center; gap: 15px; margin-bottom: 27px; }
    .page-title { margin: 0; font-size: 27px; }
    .muted { color: #64748b; }
    .subtitle { margin: 6px 0 0; font-size: 14px; color: #64748b; }
    .primary-btn { display: inline-flex; gap: 8px; align-items: center; justify-content: center; background: #4f46e5; color: white; border: 0; border-radius: 8px; padding: 11px 16px; font-weight: 600; }
    .primary-btn:hover { background: #4338ca; }
    .secondary-btn { display: inline-flex; align-items: center; gap: 7px; background: white; border: 1px solid #e2e8f0; color: #334155; border-radius: 8px; padding: 9px 12px; }
    .danger-btn { color: #dc2626; }
    .stat-grid { display: grid; grid-template-columns: repeat(4,minmax(0,1fr)); gap: 17px; margin-bottom: 20px; }
    .stat-card, .panel { background: white; border: 1px solid #edf0f5; border-radius: 13px; padding: 20px; box-shadow: 0 3px 12px rgba(15,23,42,.025); }
    .stat-top { display: flex; justify-content: space-between; align-items: center; color: #64748b; font-size: 13px; }
    .stat-value { font-size: 25px; font-weight: 750; margin-top: 15px; letter-spacing: -.7px; }
    .stat-note { color: #94a3b8; font-size: 12px; margin-top: 7px; }
    .icon-box { display: grid; place-items: center; width: 39px; height: 39px; border-radius: 10px; background: #eef2ff; color: #4f46e5; }
    .panel-grid { display: grid; grid-template-columns: minmax(0,1.6fr) minmax(260px,1fr); gap: 18px; margin-bottom: 20px; }
    .panel-heading { display: flex; justify-content: space-between; align-items: center; gap: 12px; margin-bottom: 20px; }
    .panel-heading h2 { font-size: 17px; margin: 0; }
    .chart-wrap { width: 100%; height: 270px; }
    .budget-item { margin-bottom: 20px; }
    .budget-line { display: flex; justify-content: space-between; gap: 10px; font-size: 13px; margin-bottom: 9px; }
    .progress { width: 100%; height: 9px; background: #eef0f5; border-radius: 20px; overflow: hidden; }
    .progress-fill { height: 100%; border-radius: 20px; }
    .table-tools { display: flex; flex-wrap: wrap; gap: 10px; margin-bottom: 18px; }
    .field { padding: 10px 12px; border: 1px solid #e2e8f0; border-radius: 8px; background: white; color: #334155; min-width: 0; }
    .search-field { flex: 1; min-width: 180px; display: flex; gap: 8px; align-items: center; border: 1px solid #e2e8f0; border-radius: 8px; padding: 0 11px; background: white; }
    .search-field input { width: 100%; border: 0; outline: 0; padding: 10px 0; }
    .table-scroll { width: 100%; overflow-x: auto; }
    table { width: 100%; border-collapse: collapse; min-width: 650px; }
    th { color: #94a3b8; font-size: 11px; text-transform: uppercase; letter-spacing: .6px; text-align: left; padding: 12px 10px; border-bottom: 1px solid #edf0f5; }
    td { padding: 14px 10px; border-bottom: 1px solid #f1f5f9; font-size: 13px; }
    .amount-income { color: #059669; font-weight: 700; }
    .amount-expense { color: #e11d48; font-weight: 700; }
    .amount-transfer { color: #64748b; font-weight: 700; }
    .action-row { display: flex; gap: 6px; }
    .icon-btn { border: 1px solid #e2e8f0; background: white; color: #64748b; border-radius: 7px; padding: 7px; display: inline-grid; place-items: center; }
    .icon-btn:hover { background: #f8fafc; }
    .category-pill { background: #f1f5f9; color: #475569; border-radius: 20px; padding: 5px 9px; font-size: 11px; }
    .budget-grid { display: grid; grid-template-columns: repeat(3,minmax(0,1fr)); gap: 15px; }
    .budget-card { border: 1px solid #edf0f5; border-radius: 12px; padding: 18px; }
    .budget-card h3 { margin: 0; font-size: 16px; }
    .alert-box { display: flex; align-items: center; gap: 9px; padding: 11px 13px; border-radius: 8px; background: #fff7ed; color: #c2410c; font-size: 12px; margin-top: 12px; }
    .modal-backdrop { position: fixed; inset: 0; background: rgba(15,23,42,.55); display: grid; place-items: center; padding: 16px; z-index: 30; }
    .modal { background: white; border-radius: 15px; padding: 24px; width: 100%; max-width: 440px; max-height: 90vh; overflow-y: auto; }
    .modal h2 { margin: 0; font-size: 20px; }
    .form-group { margin: 17px 0; }
    .form-group label { display: block; font-size: 13px; font-weight: 650; margin-bottom: 7px; }
    .form-group input, .form-group select { width: 100%; padding: 11px; border: 1px solid #e2e8f0; border-radius: 8px; background: white; }
    .form-actions { display: flex; justify-content: flex-end; gap: 9px; margin-top: 22px; }
    .empty-state { text-align: center; color: #94a3b8; padding: 35px 12px; }
    .report-summary { display: grid; grid-template-columns: repeat(3,minmax(0,1fr)); gap: 14px; margin: 18px 0; }
    .report-box { background: #f8fafc; padding: 17px; border-radius: 10px; }
    .report-box small { color: #64748b; }
    .report-box strong { display: block; margin-top: 9px; font-size: 20px; }
    .mobile-toggle { display: none; border: 0; background: white; padding: 9px; border-radius: 8px; }
    .setting-row { display: flex; justify-content: space-between; align-items: center; gap: 20px; padding: 18px 0; border-bottom: 1px solid #edf0f5; }
    @media(max-width:1050px) { .stat-grid { grid-template-columns: repeat(2,minmax(0,1fr)); } .budget-grid { grid-template-columns: repeat(2,minmax(0,1fr)); } }
    @media(max-width:760px) {
      .sidebar { position: fixed; top: 0; bottom: 0; left: 0; z-index: 25; transform: translateX(-100%); transition: transform .2s; }
      .sidebar.open { transform: translateX(0); }
      .main-area { padding: 18px 14px; width: 100%; }
      .mobile-toggle { display: inline-grid; place-items: center; }
      .topbar { align-items: flex-start; }
      .topbar-left { display: flex; align-items: center; gap: 10px; }
      .page-title { font-size: 22px; }
      .panel-grid { grid-template-columns: 1fr; }
      .budget-grid { grid-template-columns: 1fr; }
      .report-summary { grid-template-columns: 1fr; }
    }
    @media(max-width:440px) { .stat-grid { grid-template-columns: 1fr 1fr; gap: 9px; } .stat-card { padding: 14px; } .stat-value { font-size: 19px; } .primary-btn { padding: 10px; font-size: 12px; } }
  `;

  const pageDescription = {
    Dashboard: "Your complete financial overview",
    Transactions: "Search, filter and manage your transactions",
    Expenses: "Track where your money goes",
    Income: "Track the money coming in",
    Budgets: "Plan your monthly spending limits",
    Reports: "Understand your financial performance",
    Settings: "Manage your SmartSpend preferences"
  };

  const renderTransactionTable = () => (
    <section className="panel">
      <div className="panel-heading">
        <div>
          <h2>{page === "Dashboard" ? "Recent Transactions" : "Transactions"}</h2>
          <p className="subtitle">{filteredTransactions.length} transaction(s) found</p>
        </div>
        <button className="secondary-btn" onClick={exportCSV}>
          <Download size={15} /> Export CSV
        </button>
      </div>

      <div className="table-tools">
        <div className="search-field">
          <Search size={16} color="#94a3b8" />
          <input
            placeholder="Search name, category or account..."
            value={search}
            onChange={e => setSearch(e.target.value)}
          />
        </div>

        <select className="field" value={filterCategory} onChange={e => setFilterCategory(e.target.value)}>
          <option value="All">All categories</option>
          {allCategories.map(c => <option key={c}>{c}</option>)}
        </select>

        {page === "Transactions" && (
          <select className="field" value={filterType} onChange={e => setFilterType(e.target.value)}>
            <option>All</option>
            <option>Income</option>
            <option>Expense</option>
            <option>Transfer</option>
          </select>
        )}

        <select className="field" value={sortOrder} onChange={e => setSortOrder(e.target.value)}>
          <option value="newest">Newest first</option>
          <option value="oldest">Oldest first</option>
          <option value="highest">Highest amount</option>
          <option value="lowest">Lowest amount</option>
        </select>

        <input className="field" type="date" value={fromDate} onChange={e => setFromDate(e.target.value)} title="From date" />
        <input className="field" type="date" value={toDate} onChange={e => setToDate(e.target.value)} title="To date" />

        <button className="secondary-btn" onClick={() => {
          setSearch("");
          setFilterCategory("All");
          setFilterType("All");
          setFromDate("");
          setToDate("");
          setSortOrder("newest");
        }}>
          <Filter size={14} /> Reset
        </button>
      </div>

      {filteredTransactions.length === 0 ? (
        <div className="empty-state">No transactions match your filters.</div>
      ) : (
        <div className="table-scroll">
          <table>
            <thead>
              <tr>
                <th>Description</th><th>Category</th><th>Date</th><th>Account</th><th>Type</th><th>Amount</th><th>Actions</th>
              </tr>
            </thead>
            <tbody>
              {(page === "Dashboard" ? filteredTransactions.slice(0, 6) : filteredTransactions).map(t => (
                <tr key={t.id}>
                  <td><strong>{t.name}</strong></td>
                  <td><span className="category-pill">{t.category}</span></td>
                  <td>{formatDate(t.date)}</td>
                  <td>{t.account || "—"}</td>
                  <td>{t.type === "income" ? "Income" : t.type === "transfer" ? "Transfer" : "Expense"}</td>
                  <td className={
                    t.type === "income" ? "amount-income" :
                    t.type === "transfer" ? "amount-transfer" : "amount-expense"
                  }>
                    {t.type === "income" ? "+" : t.type === "expense" ? "-" : ""}
                    {money(amountValue(t.amount))}
                  </td>
                  <td>
                    <div className="action-row">
                      {t.type !== "transfer" && (
                        <button className="icon-btn" title="Edit" onClick={() => openTransaction(t)}>
                          <Edit2 size={14} />
                        </button>
                      )}
                      <button className="icon-btn danger-btn" title="Delete" onClick={() => deleteTransaction(t.id)}>
                        <Trash2 size={14} />
                      </button>
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </section>
  );

  const renderBudgets = () => (
    <section className="panel">
      <div className="panel-heading">
        <div>
          <h2>Monthly Budgets</h2>
          <p className="subtitle">Your spending limits for {currentMonth}</p>
        </div>
        <button className="primary-btn" onClick={() => openBudget()}>
          <Plus size={16} /> Add Budget
        </button>
      </div>

      {budgets.length === 0 ? (
        <div className="empty-state">
          No budgets yet. Create a budget using one of your dataset's expense categories.
        </div>
      ) : (
        <div className="budget-grid">
          {budgets.map(b => {
            const spent = getBudgetSpent(b.category);
            const percent = b.limit > 0 ? Math.min((spent / b.limit) * 100, 100) : 0;
            const over = spent > b.limit;

            return (
              <div className="budget-card" key={b.id}>
                <div className="panel-heading">
                  <h3>{b.category}</h3>
                  <div className="action-row">
                    <button className="icon-btn" onClick={() => openBudget(b)}><Edit2 size={14} /></button>
                    <button className="icon-btn danger-btn" onClick={() => deleteBudget(b.id)}><Trash2 size={14} /></button>
                  </div>
                </div>
                <div className="budget-line">
                  <span className="muted">Spent</span>
                  <strong>{money(spent)}</strong>
                </div>
                <div className="budget-line">
                  <span className="muted">Monthly limit</span>
                  <strong>{money(b.limit)}</strong>
                </div>
                <div className="progress">
                  <div className="progress-fill" style={{
                    width: `${percent}%`,
                    background: over ? "#e11d48" : percent > 80 ? "#f59e0b" : "#4f46e5"
                  }} />
                </div>
                <p className="subtitle">{Math.round(percent)}% used</p>
                {over ? (
                  <div className="alert-box"><AlertTriangle size={15} /> Over budget by {money(spent - b.limit)}</div>
                ) : (
                  <p className="subtitle" style={{ color: "#059669" }}>
                    {money(b.limit - spent)} remaining
                  </p>
                )}
              </div>
            );
          })}
        </div>
      )}
    </section>
  );

  const renderDashboard = () => (
    <>
      <div className="stat-grid">
        <div className="stat-card">
          <div className="stat-top"><span>Total Balance</span><span className="icon-box"><Wallet size={18} /></span></div>
          <div className="stat-value">{money(balance)}</div>
          <div className="stat-note">All recorded transactions, excluding transfers</div>
        </div>
        <div className="stat-card">
          <div className="stat-top"><span>Monthly Income</span><span className="icon-box" style={{ color: "#059669", background: "#ecfdf5" }}><ArrowDownLeft size={18} /></span></div>
          <div className="stat-value" style={{ color: "#059669" }}>{money(monthlyIncome)}</div>
          <div className="stat-note">Income in {currentMonth}</div>
        </div>
        <div className="stat-card">
          <div className="stat-top"><span>Monthly Expenses</span><span className="icon-box" style={{ color: "#e11d48", background: "#fff1f2" }}><ArrowUpRight size={18} /></span></div>
          <div className="stat-value" style={{ color: "#e11d48" }}>{money(monthlyExpenses)}</div>
          <div className="stat-note">Expenses in {currentMonth}</div>
        </div>
        <div className="stat-card">
          <div className="stat-top"><span>Savings Rate</span><span className="icon-box" style={{ color: "#0d9488", background: "#f0fdfa" }}><TrendingUp size={18} /></span></div>
          <div className="stat-value">{savingsRate}%</div>
          <div className="stat-note">Of this month's income</div>
        </div>
      </div>

      <div className="panel-grid">
        <section className="panel">
          <div className="panel-heading">
            <div><h2>Income vs Expenses</h2><p className="subtitle">Latest months in your dataset</p></div>
          </div>
          <div className="chart-wrap">
            {monthlyChartData.length === 0 ? (
              <div className="empty-state">No monthly data available.</div>
            ) : (
              <ResponsiveContainer width="100%" height="100%">
                <AreaChart data={monthlyChartData}>
                  <defs>
                    <linearGradient id="incomeFill" x1="0" y1="0" x2="0" y2="1">
                      <stop offset="5%" stopColor="#10b981" stopOpacity={0.2} />
                      <stop offset="95%" stopColor="#10b981" stopOpacity={0} />
                    </linearGradient>
                    <linearGradient id="expenseFill" x1="0" y1="0" x2="0" y2="1">
                      <stop offset="5%" stopColor="#f43f5e" stopOpacity={0.2} />
                      <stop offset="95%" stopColor="#f43f5e" stopOpacity={0} />
                    </linearGradient>
                  </defs>
                  <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#eef2f7" />
                  <XAxis dataKey="label" axisLine={false} tickLine={false} />
                  <YAxis axisLine={false} tickLine={false} width={55} />
                  <Tooltip formatter={value => money(value)} />
                  <Legend />
                  <Area type="monotone" dataKey="Income" stroke="#10b981" fill="url(#incomeFill)" strokeWidth={2.5} />
                  <Area type="monotone" dataKey="Expenses" stroke="#f43f5e" fill="url(#expenseFill)" strokeWidth={2.5} />
                </AreaChart>
              </ResponsiveContainer>
            )}
          </div>
        </section>

        <section className="panel">
          <div className="panel-heading">
            <div><h2>Spending by Category</h2><p className="subtitle">{currentMonth}</p></div>
          </div>
          {categoryChartData.length === 0 ? (
            <div className="empty-state">No expenses recorded in this month.</div>
          ) : (
            <div className="chart-wrap">
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie data={categoryChartData} dataKey="value" nameKey="name" innerRadius={58} outerRadius={80} paddingAngle={3}>
                    {categoryChartData.map((entry, index) => (
                      <Cell key={entry.name} fill={COLORS[index % COLORS.length]} />
                    ))}
                  </Pie>
                  <Tooltip formatter={value => money(value)} />
                  <Legend
  layout="vertical"
  align="right"
  verticalAlign="middle"
  wrapperStyle={{
    paddingLeft: "5px",
    fontSize: "11px",
    lineHeight: "18px",
    maxWidth: "115px",
    overflow: "hidden"
  }}
/>
                </PieChart>
              </ResponsiveContainer>
            </div>
          )}
        </section>
      </div>

      <div className="panel-grid">
        <section className="panel">
          <div className="panel-heading">
            <div><h2>Budget Overview</h2><p className="subtitle">How your spending compares with your limits</p></div>
            <button className="secondary-btn" onClick={() => setPage("Budgets")}>View all</button>
          </div>
          {budgets.length === 0 ? (
            <div className="empty-state">Create a budget using one of your dataset's expense categories.</div>
          ) : budgets.slice(0, 4).map(b => {
            const spent = getBudgetSpent(b.category);
            const percent = b.limit > 0 ? Math.min(spent / b.limit * 100, 100) : 0;

            return (
              <div className="budget-item" key={b.id}>
                <div className="budget-line">
                  <strong>{b.category}</strong>
                  <span className="muted">{money(spent)} / {money(b.limit)}</span>
                </div>
                <div className="progress">
                  <div className="progress-fill" style={{
                    width: `${percent}%`,
                    background: spent > b.limit ? "#e11d48" : "#6366f1"
                  }} />
                </div>
              </div>
            );
          })}
        </section>

        <section className="panel">
          <div className="panel-heading"><h2>Monthly Snapshot</h2></div>
          <p className="muted" style={{ fontSize: 13 }}>Your remaining monthly income after expenses</p>
          <div className="stat-value" style={{ color: monthlyIncome - monthlyExpenses >= 0 ? "#059669" : "#e11d48" }}>
            {money(monthlyIncome - monthlyExpenses)}
          </div>
          <div className="progress" style={{ marginTop: 18 }}>
            <div className="progress-fill" style={{
              width: `${Math.max(0, Math.min(savingsRate, 100))}%`,
              background: "#10b981"
            }} />
          </div>
          <p className="subtitle">{savingsRate}% savings rate this month</p>
        </section>
      </div>

      {renderTransactionTable()}
    </>
  );

  const renderReports = () => (
    <section className="panel">
      <div className="panel-heading">
        <div><h2>Monthly Financial Report</h2><p className="subtitle">Choose a month to review your finances</p></div>
        <input className="field" type="month" value={reportMonth || currentMonth} onChange={e => setReportMonth(e.target.value)} />
      </div>

      <div className="report-summary">
        <div className="report-box"><small>Income</small><strong style={{ color: "#059669" }}>{money(reportIncome)}</strong></div>
        <div className="report-box"><small>Expenses</small><strong style={{ color: "#e11d48" }}>{money(reportExpenses)}</strong></div>
        <div className="report-box"><small>Net savings</small><strong>{money(reportIncome - reportExpenses)}</strong></div>
      </div>

      <h3 style={{ fontSize: 15 }}>Category breakdown</h3>
      {reportCategories.length === 0 ? (
        <div className="empty-state">No expense categories found for this month.</div>
      ) : reportCategories.map(category => {
        const total = reportTransactions
          .filter(t => t.type === "expense" && t.category === category)
          .reduce((sum, t) => sum + amountValue(t.amount), 0);

        return (
          <div className="budget-line" key={category} style={{ padding: "12px 0", borderBottom: "1px solid #f1f5f9" }}>
            <span>{category}</span><strong>{money(total)}</strong>
          </div>
        );
      })}

      <div style={{ marginTop: 20 }}>
        <button className="primary-btn" onClick={() => {
          setPage("Transactions");
          setFilterCategory("All");
          setFilterType("All");
          setSearch("");
          setFromDate("");
          setToDate("");
          setTimeout(exportCSV, 0);
        }}>
          <Download size={16} /> Export transactions CSV
        </button>
      </div>
    </section>
  );

  const renderSettings = () => (
    <section className="panel">
      <h2 style={{ marginTop: 0 }}>Preferences</h2>
      <div className="setting-row">
        <div><strong>Currency</strong><p className="subtitle">Choose how amounts are displayed</p></div>
        <select className="field" value={currency} onChange={e => setSettings(s => ({ ...s, currency: e.target.value }))}>
          <option value="INR">Indian Rupee (₹)</option>
          <option value="USD">US Dollar ($)</option>
          <option value="EUR">Euro (€)</option>
          <option value="GBP">British Pound (£)</option>
        </select>
      </div>
      <div className="setting-row">
        <div><strong>Monthly savings goal</strong><p className="subtitle">Your personal monthly target</p></div>
        <input className="field" type="number" min="0" value={settings.monthlyGoal} onChange={e => setSettings(s => ({ ...s, monthlyGoal: Number(e.target.value) }))} style={{ maxWidth: 160 }} />
      </div>
      <div className="setting-row">
        <div><strong>Export all transactions</strong><p className="subtitle">Download your records as a CSV file</p></div>
        <button className="secondary-btn" onClick={() => {
          setPage("Transactions");
          setFilterCategory("All");
          setFilterType("All");
          setSearch("");
          setFromDate("");
          setToDate("");
          setTimeout(exportCSV, 0);
        }}><Download size={15} /> Export</button>
      </div>
      <div className="setting-row">
        <div><strong>Saved data</strong><p className="subtitle">Your transactions and budgets are saved in this browser</p></div>
        <span style={{ color: "#059669", fontWeight: 700 }}>Active</span>
      </div>
    </section>
  );

  const renderPage = () => {
    if (page === "Dashboard") return renderDashboard();
    if (page === "Budgets") return renderBudgets();
    if (page === "Reports") return renderReports();
    if (page === "Settings") return renderSettings();
    return renderTransactionTable();
  };

  return (
    <>
      <style>{styles}</style>
      <div className="app-shell">
        <aside className={`sidebar ${mobileMenu ? "open" : ""}`}>
          <div className="brand">SmartSpend</div>
          <div className="nav-label">WORKSPACE</div>
          {navItems.map(item => {
            const Icon = item.icon;
            return (
              <button
                key={item.name}
                className={`nav-item ${page === item.name ? "active" : ""}`}
                onClick={() => {
                  setPage(item.name);
                  setMobileMenu(false);
                  setSearch("");
                  setFilterCategory("All");
                  setFilterType("All");
                  setFromDate("");
                  setToDate("");
                }}
              >
                <Icon size={18} /> {item.name}
              </button>
            );
          })}
          <div style={{ margin: "35px 12px 0", color: "#64748b", fontSize: 11 }}>
            SMARTSPEND • PERSONAL FINANCE
          </div>
        </aside>

        <main className="main-area">
          <header className="topbar">
            <div className="topbar-left">
              <button className="mobile-toggle" onClick={() => setMobileMenu(!mobileMenu)}>
                {mobileMenu ? <X size={20} /> : <Menu size={20} />}
              </button>
              <div>
                <h1 className="page-title">{page}</h1>
                <p className="subtitle">{pageDescription[page]}</p>
              </div>
            </div>
            {["Dashboard", "Transactions", "Expenses", "Income"].includes(page) && (
              <button className="primary-btn" onClick={() => openTransaction(null, page === "Income" ? "income" : "expense")}>
                <Plus size={16} /> Add Transaction
              </button>
            )}
          </header>

          {renderPage()}
        </main>
      </div>

      {transactionModal && (
        <div className="modal-backdrop" onClick={e => {
          if (e.target === e.currentTarget) setTransactionModal(false);
        }}>
          <form className="modal" onSubmit={saveTransaction}>
            <div className="panel-heading">
              <h2>{editingTransaction ? "Edit Transaction" : "Add Transaction"}</h2>
              <button type="button" className="icon-btn" onClick={() => setTransactionModal(false)}><X size={17} /></button>
            </div>

            <div className="form-group">
              <label>Description</label>
              <input value={transactionForm.name} onChange={e => setTransactionForm(f => ({ ...f, name: e.target.value }))} placeholder="e.g. Grocery Shopping" required />
            </div>

            <div className="form-group">
              <label>Transaction type</label>
              <select value={transactionForm.type} onChange={e => {
                const nextType = e.target.value;
                const categories = nextType === "income" ? incomeCategories : expenseCategories;
                setTransactionForm(f => ({
                  ...f,
                  type: nextType,
                  category: categories[0] || "Other"
                }));
              }}>
                <option value="expense">Expense</option>
                <option value="income">Income</option>
              </select>
            </div>

            <div className="form-group">
              <label>Category</label>
              <select value={transactionForm.category} onChange={e => setTransactionForm(f => ({ ...f, category: e.target.value }))}>
                {(transactionForm.type === "income" ? incomeCategories : expenseCategories).map(c => <option key={c}>{c}</option>)}
              </select>
            </div>

            <div className="form-group">
              <label>Amount</label>
              <input type="number" min="1" value={transactionForm.amount} onChange={e => setTransactionForm(f => ({ ...f, amount: e.target.value }))} placeholder="Enter amount" required />
            </div>

            <div className="form-group">
              <label>Date</label>
              <input type="date" value={transactionForm.date} onChange={e => setTransactionForm(f => ({ ...f, date: e.target.value }))} required />
            </div>

            <div className="form-actions">
              <button type="button" className="secondary-btn" onClick={() => setTransactionModal(false)}>Cancel</button>
              <button type="submit" className="primary-btn">{editingTransaction ? "Save Changes" : "Add Transaction"}</button>
            </div>
          </form>
        </div>
      )}

      {budgetModal && (
        <div className="modal-backdrop" onClick={e => {
          if (e.target === e.currentTarget) setBudgetModal(false);
        }}>
          <form className="modal" onSubmit={saveBudget}>
            <div className="panel-heading">
              <h2>{editingBudget ? "Edit Budget" : "Create Budget"}</h2>
              <button type="button" className="icon-btn" onClick={() => setBudgetModal(false)}><X size={17} /></button>
            </div>

            <div className="form-group">
              <label>Category</label>
              <select value={budgetForm.category} onChange={e => setBudgetForm(f => ({ ...f, category: e.target.value }))}>
                {expenseCategories.map(c => <option key={c}>{c}</option>)}
              </select>
            </div>

            <div className="form-group">
              <label>Monthly limit</label>
              <input type="number" min="1" value={budgetForm.limit} onChange={e => setBudgetForm(f => ({ ...f, limit: e.target.value }))} placeholder="Enter monthly limit" required />
            </div>

            <div className="form-actions">
              <button type="button" className="secondary-btn" onClick={() => setBudgetModal(false)}>Cancel</button>
              <button type="submit" className="primary-btn">{editingBudget ? "Save Changes" : "Create Budget"}</button>
            </div>
          </form>
        </div>
      )}
    </>
  );
}

export default App;
