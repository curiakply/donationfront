import React, { useState, useEffect, useMemo, useCallback } from "react";
import { MaterialReactTable } from "material-react-table";
import axiosInstance from "../axiosConfig";
import {
  Button, TextField, Box, Typography, IconButton, Tooltip, Card, CardContent, Chip,
  CircularProgress, Snackbar, Alert, CssBaseline, MenuItem, Divider, Collapse,
  Dialog, DialogContent, DialogTitle, DialogActions, LinearProgress,
  Checkbox, FormControlLabel,
} from "@mui/material";
import { styled } from "@mui/material/styles";
import {
  Refresh as RefreshIcon, FileDownload as FileDownloadIcon,
  MenuBook as LedgerIcon, FilterAlt as FilterIcon,
  ExpandMore as ExpandMoreIcon, ExpandLess as ExpandLessIcon,
  CurrencyRupee as RupeeIcon, Person as PersonIcon,
  VolunteerActivism as DonationIcon, AccountBalance as BalanceIcon,
  PeopleAlt as AllPriestsIcon,
} from "@mui/icons-material";
import { jsPDF } from "jspdf";
import autoTable from "jspdf-autotable";
import * as XLSX from "xlsx";
import JSZip from "jszip";

const Page = styled(Box)(() => ({ backgroundColor: "#f8fafc", minHeight: "100vh", padding: 24 }));
const StyledCard = styled(Card)(() => ({ backgroundColor: "#fff", borderRadius: 16, boxShadow: "0 4px 6px -1px rgba(0,0,0,0.1), 0 2px 4px -1px rgba(0,0,0,0.06)", transition: "all 0.3s ease", "&:hover": { transform: "translateY(-4px)", boxShadow: "0 10px 15px -3px rgba(0,0,0,0.1)" } }));
const Content = styled(CardContent)(({ theme }) => ({ padding: theme.spacing(3) }));
const IconBox = styled(Box)(({ color }) => ({ width: 56, height: 56, borderRadius: 12, display: "flex", alignItems: "center", justifyContent: "center", background: `linear-gradient(135deg, ${color}20, ${color}40)`, color }));
const ChartCard = styled(Card)(({ theme }) => ({ backgroundColor: "#fff", borderRadius: 16, padding: theme.spacing(3), boxShadow: "0 4px 6px -1px rgba(0,0,0,0.1), 0 2px 4px -1px rgba(0,0,0,0.06)" }));
const GradientBtn = styled(Button)(() => ({ background: "linear-gradient(135deg, #1a237e, #0d47a1)", color: "#fff", borderRadius: 12, padding: "10px 24px", fontWeight: 600, textTransform: "none", "&:hover": { background: "linear-gradient(135deg, #0d47a1, #1a237e)" } }));
const Field = styled(TextField)(() => ({ "& .MuiOutlinedInput-root": { borderRadius: 12, "& fieldset": { borderColor: "#E2E8F0" }, "&:hover fieldset": { borderColor: "#0d47a1" }, "&.Mui-focused fieldset": { borderColor: "#1a237e" } } }));
const GradientText = ({ children, variant = "h5", sx = {} }) => (<Typography variant={variant} sx={{ fontWeight: 700, background: "linear-gradient(45deg, #1a237e, #0d47a1)", backgroundClip: "text", WebkitBackgroundClip: "text", color: "transparent", ...sx }}>{children}</Typography>);
const StatBox = styled(Box)(() => ({ padding: "20px 24px", borderRadius: 16, backgroundColor: "#fff", boxShadow: "0 4px 6px -1px rgba(0,0,0,0.1), 0 2px 4px -1px rgba(0,0,0,0.06)", display: "flex", alignItems: "center", gap: 16, flex: 1, minWidth: 180, transition: "all 0.3s ease", "&:hover": { transform: "translateY(-4px)", boxShadow: "0 10px 15px -3px rgba(0,0,0,0.1)" } }));
const StatValue = styled(Typography)(() => ({ fontSize: "1.6rem", fontWeight: 700, lineHeight: 1.2, background: "linear-gradient(45deg, #1a237e, #0d47a1)", backgroundClip: "text", WebkitBackgroundClip: "text", color: "transparent" }));

// Screen formatters
const fmtINR = (n) => new Intl.NumberFormat("en-IN", { style: "currency", currency: "INR", maximumFractionDigits: 0 }).format(n || 0);
const fmtCurrency = (n, c) => new Intl.NumberFormat("en-US", { style: "currency", currency: c || "USD", maximumFractionDigits: 2 }).format(n || 0);

// Date formatter dd/MMM/yyyy
const fmtDate = (d) => {
  if (!d) return "";
  const dt = new Date(d);
  const day = String(dt.getDate()).padStart(2, "0");
  const mon = dt.toLocaleString("en-US", { month: "short" });
  const year = dt.getFullYear();
  return `${day}/${mon}/${year}`;
};

// PDF-safe formatters (plain ASCII)
const fmtINR_PDF = (n) => "INR " + Number(n || 0).toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const fmtCurrency_PDF = (n, c) => (c || "USD") + " " + Number(n || 0).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

const PriestLedger = () => {
  const [priests, setPriests] = useState([]); const [ledger, setLedger] = useState([]); const [summary, setSummary] = useState(null);
  const [loading, setLoading] = useState(false); const [msg, setMsg] = useState(null); const [filtersOpen, setFiltersOpen] = useState(true);
  const [selectedPriest, setSelectedPriest] = useState(""); const [fromDate, setFromDate] = useState(""); const [toDate, setToDate] = useState("");
  const [allPriestsLoading, setAllPriestsLoading] = useState(false);
  const [allPriestsProgress, setAllPriestsProgress] = useState({ current: 0, total: 0, priestName: "" });
  const [selectPriestsOpen, setSelectPriestsOpen] = useState(false);
  const [selectedPriestIds, setSelectedPriestIds] = useState([]);

  useEffect(() => { (async () => { try { setPriests((await axiosInstance.get("/priest-ledger")).data.priests || []); } catch { setMsg({ type: "error", text: "Failed to load priests" }); } })(); }, []);

  const fetch = useCallback(async () => {
    if (!selectedPriest) { setMsg({ type: "error", text: "Select a priest" }); return; }
    setLoading(true);
    try { const params = { priest: selectedPriest }; if (fromDate) params.from = fromDate; if (toDate) params.to = toDate; const res = await axiosInstance.get("/priest-ledger", { params }); setLedger(res.data.ledger || []); setSummary(res.data.summary || null); }
    catch { setMsg({ type: "error", text: "Failed to generate ledger" }); } finally { setLoading(false); }
  }, [selectedPriest, fromDate, toDate]);

  const clear = () => { setSelectedPriest(""); setFromDate(""); setToDate(""); setLedger([]); setSummary(null); };

  // ─── ALL PRIESTS REPORT (Mail Merge) ───────────────────────────────────────

  // Fetch all priests' data in batches of 5 with progress tracking
  const fetchAllPriestsData = async () => {
    const total = priests.length;
    setAllPriestsProgress({ current: 0, total, priestName: "Starting..." });
    const allResults = [];
    const batchSize = 5;

    for (let i = 0; i < total; i += batchSize) {
      const batch = priests.slice(i, i + batchSize);
      const batchPromises = batch.map((priest) => {
        const params = { priest: priest._id };
        if (fromDate) params.from = fromDate;
        if (toDate) params.to = toDate;
        return axiosInstance.get("/priest-ledger", { params }).then((res) => ({
          priestLedger: res.data.ledger || [],
          priestSummary: res.data.summary || null,
        })).catch(() => null);
      });

      const batchResults = await Promise.allSettled(batchPromises);
      batchResults.forEach((r) => {
        if (r.status === "fulfilled" && r.value && r.value.priestSummary) {
          allResults.push(r.value);
        }
      });

      const done = Math.min(i + batchSize, total);
      const lastName = batch[batch.length - 1]?.name || "";
      setAllPriestsProgress({ current: done, total, priestName: lastName });
    }

    return allResults;
  };

  // Helper: build a single-priest PDF and return as ArrayBuffer
  const buildSinglePriestPDF = (priestLedger, priestSummary) => {
    const doc = new jsPDF({ orientation: "landscape" });

    let y = 18;
    doc.setFontSize(16); doc.setFont("helvetica", "bold");
    doc.text("Priest Donation Ledger", 14, y); y += 10;

    doc.setFontSize(10); doc.setFont("helvetica", "normal");
    doc.text(`Priest: Fr. ${priestSummary.priest.name}`, 14, y); y += 6;

    if (priestSummary.priest.workingCountry) {
      doc.text(`Country: ${priestSummary.priest.workingCountry}`, 14, y); y += 6;
    }
    if (priestSummary.priest.phone) {
      doc.text(`Phone: ${priestSummary.priest.phone}`, 14, y); y += 6;
    }

    const parts = [];
    if (fromDate) parts.push(`From: ${fmtDate(fromDate)}`);
    if (toDate) parts.push(`To: ${fmtDate(toDate)}`);
    if (parts.length) { doc.text(parts.join("  |  "), 14, y); y += 6; }

    const currLines = Object.entries(priestSummary.currencyTotals).map(([c, a]) => `${c}: ${fmtCurrency_PDF(a, c)}`).join("  |  ");
    doc.setFontSize(9);
    doc.text(`Total Donations: ${priestSummary.totalDonations}  |  Grand Total INR: ${fmtINR_PDF(priestSummary.totalINR)}`, 14, y); y += 5;
    if (currLines) { doc.text(`Currency Totals -> ${currLines}`, 14, y); y += 5; }
    y += 2;

    if (priestLedger.length > 0) {
      autoTable(doc, {
        startY: y,
        head: [["#", "Receivers", "Date", "Purpose", "Currency", "Amount", "INR Amount", "Mode", "Remarks"]],
        body: priestLedger.map((r) => [
          r.slNo,
          r.organization,
          r.date ? fmtDate(r.date) : "-",
          r.purpose || "-",
          r.currency,
          fmtCurrency_PDF(r.amount, r.currency),
          fmtINR_PDF(r.inrAmount),
          r.modeOfTransfer || "-",
          r.remarks || "-",
        ]),
        styles: { fontSize: 7.5, cellPadding: 3 },
        headStyles: { fillColor: [26, 35, 126], textColor: 255, fontStyle: "bold" },
      });
    } else {
      doc.setFontSize(10); doc.setFont("helvetica", "italic");
      doc.text("No donations found for this priest.", 14, y);
    }

    return doc.output("arraybuffer");
  };

  // ─── INDIVIDUAL PDFs (one per priest, zipped) ──────────────────────────────

  const exportIndividualPDFs = async () => {
    if (!priests.length) return;
    setAllPriestsLoading(true);
    try {
      const allData = await fetchAllPriestsData();
      const zip = new JSZip();

      for (const { priestLedger, priestSummary } of allData) {
        const pdfBuffer = buildSinglePriestPDF(priestLedger, priestSummary);
        const fileName = `Priest_Ledger_Fr_${priestSummary.priest.name.replace(/\s/g, "_")}.pdf`;
        zip.file(fileName, pdfBuffer);
      }

      const zipBlob = await zip.generateAsync({ type: "blob" });
      const url = URL.createObjectURL(zipBlob);
      const a = document.createElement("a");
      a.href = url;
      const dateSuffix = fromDate || toDate ? `_${fromDate || "start"}_to_${toDate || "end"}` : "";
      a.download = `Individual_Priest_Ledgers${dateSuffix}.zip`;
      a.click();
      URL.revokeObjectURL(url);
      setMsg({ type: "success", text: `${allData.length} individual PDF files zipped and downloaded` });
    } catch {
      setMsg({ type: "error", text: "Failed to generate individual PDFs" });
    } finally {
      setAllPriestsLoading(false);
    }
  };

  // ─── SELECTED PRIESTS INDIVIDUAL PDFs (ZIP) ────────────────────────────────

  const openSelectPriestsDialog = () => {
    setSelectedPriestIds([]);
    setSelectPriestsOpen(true);
  };

  const togglePriestSelection = (id) => {
    setSelectedPriestIds((prev) => prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]);
  };

  const toggleSelectAll = () => {
    setSelectedPriestIds((prev) => prev.length === priests.length ? [] : priests.map((p) => p._id));
  };

  const exportSelectedPriestPDFs = async () => {
    if (!selectedPriestIds.length) return;
    setSelectPriestsOpen(false);
    setAllPriestsLoading(true);
    try {
      const selectedPriests = priests.filter((p) => selectedPriestIds.includes(p._id));
      const total = selectedPriests.length;
      setAllPriestsProgress({ current: 0, total, priestName: "Starting..." });
      const allResults = [];
      const batchSize = 5;
      for (let i = 0; i < total; i += batchSize) {
        const batch = selectedPriests.slice(i, i + batchSize);
        const batchPromises = batch.map((priest) => {
          const params = { priest: priest._id };
          if (fromDate) params.from = fromDate;
          if (toDate) params.to = toDate;
          return axiosInstance.get("/priest-ledger", { params }).then((res) => ({
            priestLedger: res.data.ledger || [],
            priestSummary: res.data.summary || null,
          })).catch(() => null);
        });
        const batchResults = await Promise.allSettled(batchPromises);
        batchResults.forEach((r) => {
          if (r.status === "fulfilled" && r.value && r.value.priestSummary) {
            allResults.push(r.value);
          }
        });
        const done = Math.min(i + batchSize, total);
        const lastName = batch[batch.length - 1]?.name || "";
        setAllPriestsProgress({ current: done, total, priestName: lastName });
      }

      const zip = new JSZip();
      for (const { priestLedger, priestSummary } of allResults) {
        const pdfBuffer = buildSinglePriestPDF(priestLedger, priestSummary);
        const fileName = `Priest_Ledger_Fr_${priestSummary.priest.name.replace(/\s/g, "_")}.pdf`;
        zip.file(fileName, pdfBuffer);
      }

      const zipBlob = await zip.generateAsync({ type: "blob" });
      const url = URL.createObjectURL(zipBlob);
      const a = document.createElement("a");
      a.href = url;
      const dateSuffix = fromDate || toDate ? `_${fromDate || "start"}_to_${toDate || "end"}` : "";
      a.download = `Selected_Priest_Ledgers${dateSuffix}.zip`;
      a.click();
      URL.revokeObjectURL(url);
      setMsg({ type: "success", text: `${allResults.length} individual PDF files zipped and downloaded` });
    } catch {
      setMsg({ type: "error", text: "Failed to generate selected priest PDFs" });
    } finally {
      setAllPriestsLoading(false);
    }
  };

  // ─── ALL PRIESTS COMBINED PDF ──────────────────────────────────────────────

  const exportAllPriestsPDF = async () => {
    if (!priests.length) return;
    setAllPriestsLoading(true);
    try {
      const allData = await fetchAllPriestsData();
      const doc = new jsPDF({ orientation: "landscape" });
      let firstPage = true;

      for (const { priestLedger, priestSummary } of allData) {

        // New page for each priest (except the first)
        if (!firstPage) doc.addPage();
        firstPage = false;

        let y = 18;
        doc.setFontSize(16); doc.setFont("helvetica", "bold");
        doc.text("Priest Donation Ledger", 14, y); y += 10;

        doc.setFontSize(10); doc.setFont("helvetica", "normal");
        doc.text(`Priest: Fr. ${priestSummary.priest.name}`, 14, y); y += 6;

        if (priestSummary.priest.workingCountry) {
          doc.text(`Country: ${priestSummary.priest.workingCountry}`, 14, y); y += 6;
        }
        if (priestSummary.priest.phone) {
          doc.text(`Phone: ${priestSummary.priest.phone}`, 14, y); y += 6;
        }

        const parts = [];
        if (fromDate) parts.push(`From: ${fmtDate(fromDate)}`);
        if (toDate) parts.push(`To: ${fmtDate(toDate)}`);
        if (parts.length) { doc.text(parts.join("  |  "), 14, y); y += 6; }

        const currLines = Object.entries(priestSummary.currencyTotals).map(([c, a]) => `${c}: ${fmtCurrency_PDF(a, c)}`).join("  |  ");
        doc.setFontSize(9);
        doc.text(`Total Donations: ${priestSummary.totalDonations}  |  Grand Total INR: ${fmtINR_PDF(priestSummary.totalINR)}`, 14, y); y += 5;
        if (currLines) { doc.text(`Currency Totals -> ${currLines}`, 14, y); y += 5; }
        y += 2;

        if (priestLedger.length > 0) {
          autoTable(doc, {
            startY: y,
            head: [["#", "Receivers", "Date", "Purpose", "Currency", "Amount", "INR Amount", "Mode", "Remarks"]],
            body: priestLedger.map((r) => [
              r.slNo,
              r.organization,
              r.date ? fmtDate(r.date) : "-",
              r.purpose || "-",
              r.currency,
              fmtCurrency_PDF(r.amount, r.currency),
              fmtINR_PDF(r.inrAmount),
              r.modeOfTransfer || "-",
              r.remarks || "-",
            ]),
            styles: { fontSize: 7.5, cellPadding: 3 },
            headStyles: { fillColor: [26, 35, 126], textColor: 255, fontStyle: "bold" },
          });
        } else {
          doc.setFontSize(10); doc.setFont("helvetica", "italic");
          doc.text("No donations found for this priest.", 14, y);
        }
      }

      if (firstPage) {
        // No data for any priest
        doc.setFontSize(14); doc.text("No ledger data found for any priest.", 14, 30);
      }

      const dateSuffix = fromDate || toDate ? `_${fromDate || "start"}_to_${toDate || "end"}` : "";
      doc.save(`All_Priests_Ledger${dateSuffix}.pdf`);
      setMsg({ type: "success", text: "All Priests PDF generated successfully" });
    } catch {
      setMsg({ type: "error", text: "Failed to generate All Priests report" });
    } finally {
      setAllPriestsLoading(false);
    }
  };

  const exportAllPriestsWord = async () => {
    if (!priests.length) return;
    setAllPriestsLoading(true);
    try {
      const allData = await fetchAllPriestsData();

      let html = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
<head><meta charset="utf-8"><title>All Priests Donation Ledger</title>
<style>
  body { font-family: Calibri, Arial, sans-serif; margin: 40px; }
  h1 { font-size: 18pt; color: #1a237e; margin-bottom: 4px; }
  h3 { font-size: 14pt; color: #1a237e; margin-bottom: 4px; page-break-before: always; }
  h3.first { page-break-before: avoid; }
  .subtitle { font-size: 10pt; color: #666; margin-bottom: 16px; }
  table { border-collapse: collapse; width: 100%; margin-top: 12px; }
  th { background-color: #1a237e; color: #fff; font-size: 10pt; padding: 8px 10px; text-align: left; }
  td { border: 1px solid #ccc; font-size: 10pt; padding: 6px 10px; vertical-align: top; }
  .priest-name { font-weight: bold; }
  .total-cell { font-weight: bold; }
  .summary-table { margin-bottom: 16px; }
  .summary-table td { border: none; padding: 2px 12px 2px 0; font-size: 10pt; }
  .summary-table td.label { font-weight: bold; color: #1a237e; }
  .no-data { font-style: italic; color: #999; margin: 12px 0; }
</style></head><body>`;

      let isFirst = true;

      for (const { priestLedger, priestSummary } of allData) {
        const priestName = priestSummary.priest.name;

        // h3 with page-break-before:always (except first)
        html += `<h3 class="${isFirst ? "first" : ""}">Priest Donation Ledger - Fr. ${priestName}</h3>`;
        isFirst = false;

        // Priest details
        html += `<table class="summary-table">`;
        if (priestSummary.priest.workingCountry) html += `<tr><td class="label">Country:</td><td>${priestSummary.priest.workingCountry}</td></tr>`;
        if (priestSummary.priest.phone) html += `<tr><td class="label">Phone:</td><td>${priestSummary.priest.phone}</td></tr>`;
        html += `<tr><td class="label">Total Donations:</td><td>${priestSummary.totalDonations}</td></tr>`;
        html += `<tr><td class="label">Grand Total (INR):</td><td>${fmtINR_PDF(priestSummary.totalINR)}</td></tr>`;
        Object.entries(priestSummary.currencyTotals).forEach(([c, a]) => {
          if (a > 0) html += `<tr><td class="label">Total (${c}):</td><td>${fmtCurrency_PDF(a, c)}</td></tr>`;
        });
        html += `</table>`;

        if (priestLedger.length > 0) {
          // Build total string
          const totalParts = [];
          Object.entries(priestSummary.currencyTotals).forEach(([c, a]) => {
            if (a > 0) totalParts.push(`${c} ${Number(a).toLocaleString("en-IN", { minimumFractionDigits: 0, maximumFractionDigits: 2 })}`);
          });
          const totalStr = totalParts.length ? totalParts.join(", ") : "—";
          const span = priestLedger.length;

          html += `<table><tr><th>Sl No</th><th>Date</th><th>Purpose</th><th>Currency</th><th>Amount</th><th>Total</th></tr>`;
          priestLedger.forEach((d, di) => {
            html += `<tr>`;
            if (di === 0) {
              html += `<td class="priest-name" style="text-align:center; vertical-align:middle" rowspan="${span}">1</td>`;
            }
            html += `<td>${d.date ? fmtDate(d.date) : ""}</td>`;
            html += `<td>${d.purpose || ""}</td>`;
            html += `<td style="text-align:center">${d.currency || ""}</td>`;
            html += `<td style="text-align:right">${d.amount ? Number(d.amount).toLocaleString("en-IN") : ""}</td>`;
            if (di === 0) {
              html += `<td class="total-cell" style="vertical-align:middle" rowspan="${span}">${totalStr}</td>`;
            }
            html += `</tr>`;
          });
          html += `</table>`;
        } else {
          html += `<p class="no-data">No donations found for this priest.</p>`;
        }
      }

      html += `</body></html>`;

      const blob = new Blob([html], { type: "application/msword" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      const dateSuffix = fromDate || toDate ? `_${fromDate || "start"}_to_${toDate || "end"}` : "";
      a.download = `All_Priests_Ledger${dateSuffix}.doc`;
      a.click();
      URL.revokeObjectURL(url);
      setMsg({ type: "success", text: "All Priests Word report generated successfully" });
    } catch {
      setMsg({ type: "error", text: "Failed to generate All Priests Word report" });
    } finally {
      setAllPriestsLoading(false);
    }
  };

  const exportAllPriestsExcel = async () => {
    if (!priests.length) return;
    setAllPriestsLoading(true);
    try {
      const allData = await fetchAllPriestsData();
      const wb = XLSX.utils.book_new();

      // Summary sheet with all priests
      const summaryRows = [["All Priests Donation Ledger"], []];
      if (fromDate || toDate) {
        summaryRows.push(["Date Range", `${fromDate ? fmtDate(fromDate) : "All"} to ${toDate ? fmtDate(toDate) : "All"}`]);
        summaryRows.push([]);
      }
      summaryRows.push(["Priest", "Country", "Phone", "Total Donations"]);

      for (const { priestSummary } of allData) {
        summaryRows.push([
          `Fr. ${priestSummary.priest.name}`,
          priestSummary.priest.workingCountry || "",
          priestSummary.priest.phone || "",
          priestSummary.totalDonations         
        ]);
      }

      const wsSummary = XLSX.utils.aoa_to_sheet(summaryRows);
      wsSummary["!cols"] = [{ wch: 24 }, { wch: 16 }, { wch: 16 }, { wch: 16 }, { wch: 18 }];
      XLSX.utils.book_append_sheet(wb, wsSummary, "Summary");

      // Individual sheet per priest
      for (const { priestLedger, priestSummary } of allData) {
        const priestName = priestSummary.priest.name;
        // Sanitize sheet name (max 31 chars, no special chars)
        let sheetName = `Fr. ${priestName}`.replace(/[\\/*?[\]:]/g, "").substring(0, 31);
        // Ensure unique sheet name
        let counter = 1;
        let baseName = sheetName;
        while (wb.SheetNames.includes(sheetName)) {
          sheetName = `${baseName.substring(0, 28)}_${counter}`;
          counter++;
        }

        const rows = [
          [`Priest Donation Ledger - Fr. ${priestName}`],
          [],
          ["Country", priestSummary.priest.workingCountry || ""],
          ["Phone", priestSummary.priest.phone || ""],
          ["Total Donations", priestSummary.totalDonations],
          ["Grand Total (INR)", priestSummary.totalINR || 0],
        ];

        Object.entries(priestSummary.currencyTotals).forEach(([cur, amt]) => {
          rows.push([`Total (${cur})`, amt]);
        });

        rows.push([]);
        rows.push(["Sl No", "Receivers", "Date", "Purpose", "Currency", "Amount", "INR Amount", "Mode", "Remarks"]);

        priestLedger.forEach((r) => {
          rows.push([
            r.slNo,
            r.organization,
            r.date ? fmtDate(r.date) : "",
            r.purpose || "",
            r.currency,
            r.amount || 0,
            r.inrAmount || 0,
            r.modeOfTransfer || "",
            r.remarks || "",
          ]);
        });

        const ws = XLSX.utils.aoa_to_sheet(rows);
        ws["!cols"] = [
          { wch: 8 }, { wch: 24 }, { wch: 12 }, { wch: 20 },
          { wch: 10 }, { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 20 },
        ];
        XLSX.utils.book_append_sheet(wb, ws, sheetName);
      }

      const dateSuffix = fromDate || toDate ? `_${fromDate || "start"}_to_${toDate || "end"}` : "";
      XLSX.writeFile(wb, `All_Priests_Ledger${dateSuffix}.xlsx`);
      setMsg({ type: "success", text: "All Priests Excel report generated successfully" });
    } catch {
      setMsg({ type: "error", text: "Failed to generate All Priests Excel report" });
    } finally {
      setAllPriestsLoading(false);
    }
  };

  // ─── SINGLE PRIEST EXPORTS (unchanged) ─────────────────────────────────────

  const exportPDF = () => {
    if (!ledger.length || !summary) return;
    const doc = new jsPDF({ orientation: "landscape" });
    doc.setFontSize(16); doc.setFont("helvetica", "bold"); doc.text("Priest Donation Ledger", 14, 18);
    doc.setFontSize(10); doc.setFont("helvetica", "normal");
    doc.text(`Priest: Fr. ${summary.priest.name}`, 14, 26);
    const parts = [];
    if (fromDate) parts.push(`From: ${fmtDate(fromDate)}`);
    if (toDate) parts.push(`To: ${fmtDate(toDate)}`);
    if (parts.length) doc.text(parts.join("  |  "), 14, 38);

    const currLines = Object.entries(summary.currencyTotals).map(([c, a]) => `${c}: ${fmtCurrency_PDF(a, c)}`).join("  |  ");
    doc.setFontSize(9);
    doc.text(`Totals -> ${currLines}  |  ${fmtINR_PDF(summary.totalINR)}`, 14, parts.length ? 44 : 38);

    const startY = parts.length ? 50 : 44;

    autoTable(doc, {
      startY,
      head: [["#", "Receivers","Date",  "Purpose", "Currency", "Amount", "INR Amount", "Mode", "Remarks"]],
      body: ledger.map((r) => [
        r.slNo,
        r.organization,
        r.date ? fmtDate(r.date) : "-",
        r.purpose || "-",
        r.currency,
        fmtCurrency_PDF(r.amount, r.currency),
        fmtINR_PDF(r.inrAmount),
        r.modeOfTransfer || "-",
        r.remarks || "-",
      ]),
      styles: { fontSize: 7.5, cellPadding: 3 },
      headStyles: { fillColor: [26, 35, 126], textColor: 255, fontStyle: "bold" },
    });

    doc.save(`Priest_Ledger_${summary.priest.name.replace(/\s/g, "_")}.pdf`);
  };

  const exportWord = () => {
    if (!ledger.length || !summary) return;
    const priestName = summary.priest.name;
    const filterParts = [];
    if (fromDate) filterParts.push(`From: ${fmtDate(fromDate)}`);
    if (toDate) filterParts.push(`To: ${fmtDate(toDate)}`);

    const totalParts = [];
    Object.entries(summary.currencyTotals).forEach(([c, a]) => {
      if (a > 0) totalParts.push(`${c} ${Number(a).toLocaleString("en-IN", { minimumFractionDigits: 0, maximumFractionDigits: 2 })}`);
    });
    const totalStr = totalParts.length ? totalParts.join(", ") : "—";

    let html = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
<head><meta charset="utf-8"><title>Priest Donation Ledger</title>
<style>
  body { font-family: Calibri, Arial, sans-serif; margin: 40px; }
  h1 { font-size: 18pt; color: #1a237e; margin-bottom: 4px; }
  .subtitle { font-size: 10pt; color: #666; margin-bottom: 16px; }
  table { border-collapse: collapse; width: 100%; margin-top: 12px; }
  th { background-color: #1a237e; color: #fff; font-size: 10pt; padding: 8px 10px; text-align: left; }
  td { border: 1px solid #ccc; font-size: 10pt; padding: 6px 10px; vertical-align: top; }
  .priest-name { font-weight: bold; }
  .total-cell { font-weight: bold; }
  .summary-table { margin-bottom: 16px; }
  .summary-table td { border: none; padding: 2px 12px 2px 0; font-size: 10pt; }
  .summary-table td.label { font-weight: bold; color: #1a237e; }
</style></head><body>
<h3>Priest Donation Ledger -Fr. ${priestName}</h3>
`;

    html += `<table class="summary-table"><tr><td class="label">Total Donations:</td><td>${summary.totalDonations}</td></tr></table>`;

    html += `<table><tr><th>Sl No</th><th>Date</th><th>Purpose</th><th>Currency</th><th>Amount</th><th>Total</th></tr>`;

    const span = ledger.length;
    if (ledger.length === 0) {
      html += `<tr><td class="priest-name" style="text-align:center">1</td><td></td><td></td><td></td><td></td><td class="total-cell">NIL</td></tr>`;
    } else {
      ledger.forEach((d, di) => {
        html += `<tr>`;
        if (di === 0) {
          html += `<td class="priest-name" style="text-align:center; vertical-align:middle" rowspan="${span}">1</td>`;
        }
        html += `<td>${d.date ? fmtDate(d.date) : ""}</td>`;
        html += `<td>${d.purpose || ""}</td>`;
        html += `<td style="text-align:center">${d.currency || ""}</td>`;
        html += `<td style="text-align:right">${d.amount ? Number(d.amount).toLocaleString("en-IN") : ""}</td>`;
        if (di === 0) {
          html += `<td class="total-cell" style="vertical-align:middle" rowspan="${span}">${totalStr}</td>`;
        }
        html += `</tr>`;
      });
    }

    html += `</table></body></html>`;

    const blob = new Blob([html], { type: "application/msword" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `Priest_Ledger_${priestName.replace(/\s/g, "_")}.doc`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const exportExcel = () => {
    if (!ledger.length || !summary) return;
    const wb = XLSX.utils.book_new();
    const priestName = summary.priest.name;

    const summaryRows = [
      ["Priest Donation Ledger"],
      [],
      ["Priest", `Fr. ${priestName}`],
      ["Country", summary.priest.workingCountry || ""],
      ["Phone", summary.priest.phone || ""],
      [],
      ["Filter", "Value"],
      ["From Date", fromDate ? fmtDate(fromDate) : "All"],
      ["To Date", toDate ? fmtDate(toDate) : "All"],
      [],
      ["Summary", ""],
      ["Total Donations", summary.totalDonations],
      ["Grand Total (INR)", summary.totalINR],
    ];
    Object.entries(summary.currencyTotals).forEach(([cur, amt]) => {
      summaryRows.push([`Total (${cur})`, amt]);
    });
    const wsSummary = XLSX.utils.aoa_to_sheet(summaryRows);
    wsSummary["!cols"] = [{ wch: 22 }, { wch: 24 }];
    XLSX.utils.book_append_sheet(wb, wsSummary, "Summary");

    const ledgerHeaders = ["Sl No", "Receivers","Date", "Purpose", "Currency", "Amount", "INR Amount", "Mode", "Remarks"];
    const ledgerRows = [ledgerHeaders];
    ledger.forEach((r) => {
      ledgerRows.push([
        r.slNo,
        r.organization,
        r.date ? fmtDate(r.date) : "",
        r.purpose || "",
        r.currency,
        r.amount || 0,
        r.inrAmount || 0,
        r.modeOfTransfer || "",
        r.remarks || "",
      ]);
    });
    const wsLedger = XLSX.utils.aoa_to_sheet(ledgerRows);
    wsLedger["!cols"] = [
      { wch: 6 }, { wch: 24 }, { wch: 12 }, { wch: 20 }, { wch: 10 },
      { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 20 },
    ];
    XLSX.utils.book_append_sheet(wb, wsLedger, "Ledger");

    XLSX.writeFile(wb, `Priest_Ledger_${priestName.replace(/\s/g, "_")}.xlsx`);
  };

  const columns = useMemo(() => [
    { accessorKey: "slNo", header: "#", size: 60, Cell: ({ row }) => <Typography variant="body2" sx={{ fontWeight: 600, textAlign: "center", color: "#64748B" }}>{row.original.slNo}</Typography> },
    { accessorKey: "organization", header: "Receivers", size: 180, Cell: ({ row }) => <Typography variant="body2" sx={{ fontWeight: 600, color: "#0F172A" }}>{row.original.organization}</Typography> },
    { accessorKey: "date", header: "Date", size: 120, Cell: ({ row }) => <Typography variant="body2" sx={{ fontWeight: 600, color: "#0F172A" }}>{row.original.date ? fmtDate(row.original.date) : "—"}</Typography> },
    { accessorKey: "purpose", header: "Purpose", size: 160, Cell: ({ row }) => <Typography variant="body2" sx={{ color: "#64748B" }}>{row.original.purpose || "—"}</Typography> },
    { accessorKey: "currency", header: "Currency", size: 100, Cell: ({ row }) => <Chip label={row.original.currency} size="small" sx={{ fontWeight: 700, fontSize: "0.7rem", height: 22, bgcolor: "#E8EAF6", color: "#1a237e" }} /> },
    { accessorKey: "amount", header: "Amount", size: 130, Cell: ({ row }) => <Typography variant="body2" sx={{ fontWeight: 700, textAlign: "right", color: "#4f46e5" }}>{fmtCurrency(row.original.amount, row.original.currency)}</Typography> },
    { accessorKey: "inrAmount", header: "INR Amount", size: 130, Cell: ({ row }) => <Typography variant="body2" sx={{ fontWeight: 700, textAlign: "right", color: "#059669" }}>{fmtINR(row.original.inrAmount)}</Typography> },
    { accessorKey: "modeOfTransfer", header: "Mode", size: 120, Cell: ({ row }) => <Chip label={row.original.modeOfTransfer || "—"} size="small" variant="outlined" sx={{ fontWeight: 600, fontSize: "0.7rem", height: 22, borderColor: "#C5CAE9", color: "#64748B" }} /> },
    { accessorKey: "remarks", header: "Remarks", size: 150, Cell: ({ row }) => <Typography variant="body2" sx={{ color: "#64748B", fontStyle: row.original.remarks ? "normal" : "italic" }}>{row.original.remarks || "—"}</Typography> },
  ], []);

  return (
    <Page><CssBaseline />
      <StyledCard sx={{ mb: 3 }}><Content><Box sx={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 2 }}>
        <Box sx={{ display: "flex", alignItems: "center", gap: 2 }}><IconBox color="#ea580c"><LedgerIcon sx={{ fontSize: 26 }} /></IconBox><Box><GradientText>Priest Ledger</GradientText><Typography variant="body2" sx={{ color: "#64748B" }}>Chronological donation ledger with running balance</Typography></Box></Box>
        <Box sx={{ display: "flex", gap: 1.5, flexWrap: "wrap" }}>
          {/* Single priest exports */}
          <GradientBtn startIcon={<FileDownloadIcon />} onClick={exportExcel} disabled={!ledger.length} sx={{ background: "linear-gradient(135deg, #059669, #047857)", "&:hover": { background: "linear-gradient(135deg, #047857, #059669)" } }}>Export Excel</GradientBtn>
          <GradientBtn startIcon={<FileDownloadIcon />} onClick={exportPDF} disabled={!ledger.length}>Export PDF</GradientBtn>
          <GradientBtn startIcon={<FileDownloadIcon />} onClick={exportWord} disabled={!ledger.length} sx={{ background: "linear-gradient(135deg, #7c3aed, #6d28d9)", "&:hover": { background: "linear-gradient(135deg, #6d28d9, #7c3aed)" } }}>Export Word</GradientBtn>
          <Divider orientation="vertical" flexItem sx={{ mx: 0.5 }} />
          {/* All priests exports */}
          <GradientBtn startIcon={allPriestsLoading ? <CircularProgress size={16} color="inherit" /> : <AllPriestsIcon />} onClick={exportAllPriestsPDF} disabled={!priests.length || allPriestsLoading} sx={{ background: "linear-gradient(135deg, #b91c1c, #991b1b)", "&:hover": { background: "linear-gradient(135deg, #991b1b, #b91c1c)" } }}>All Priests PDF</GradientBtn>
          <GradientBtn startIcon={allPriestsLoading ? <CircularProgress size={16} color="inherit" /> : <AllPriestsIcon />} onClick={exportAllPriestsWord} disabled={!priests.length || allPriestsLoading} sx={{ background: "linear-gradient(135deg, #c2410c, #9a3412)", "&:hover": { background: "linear-gradient(135deg, #9a3412, #c2410c)" } }}>All Priests Word</GradientBtn>
          <GradientBtn startIcon={allPriestsLoading ? <CircularProgress size={16} color="inherit" /> : <AllPriestsIcon />} onClick={exportAllPriestsExcel} disabled={!priests.length || allPriestsLoading} sx={{ background: "linear-gradient(135deg, #15803d, #166534)", "&:hover": { background: "linear-gradient(135deg, #166534, #15803d)" } }}>All Priests Excel</GradientBtn>
          {/* <GradientBtn startIcon={allPriestsLoading ? <CircularProgress size={16} color="inherit" /> : <AllPriestsIcon />} onClick={exportIndividualPDFs} disabled={!priests.length || allPriestsLoading} sx={{ background: "linear-gradient(135deg, #6d28d9, #4c1d95)", "&:hover": { background: "linear-gradient(135deg, #4c1d95, #6d28d9)" } }}>Individual PDFs (ZIP)</GradientBtn> */}
          <GradientBtn startIcon={<AllPriestsIcon />} onClick={openSelectPriestsDialog} disabled={!priests.length || allPriestsLoading} sx={{ background: "linear-gradient(135deg, #0369a1, #075985)", "&:hover": { background: "linear-gradient(135deg, #075985, #0369a1)" } }}>Select Priests PDF</GradientBtn>
        </Box>
      </Box></Content></StyledCard>

      <StyledCard sx={{ mb: 3, overflow: "visible" }}>
        <Box sx={{ p: 2.5, display: "flex", justifyContent: "space-between", alignItems: "center", cursor: "pointer" }} onClick={() => setFiltersOpen(!filtersOpen)}>
          <Box sx={{ display: "flex", alignItems: "center", gap: 1.5 }}><FilterIcon sx={{ color: "#1a237e" }} /><Typography variant="subtitle1" sx={{ fontWeight: 700 }}>Filters</Typography>{selectedPriest && <Chip label="Priest Selected" size="small" sx={{ bgcolor: "#D1FAE5", color: "#059669", fontWeight: 700, fontSize: "0.68rem", height: 22 }} />}</Box>
          <IconButton size="small">{filtersOpen ? <ExpandLessIcon /> : <ExpandMoreIcon />}</IconButton>
        </Box>
        <Collapse in={filtersOpen}><Divider sx={{ borderColor: "#E2E8F0" }} /><Box sx={{ p: 2.5, display: "flex", gap: 2, flexWrap: "wrap", alignItems: "flex-end" }}>
          <Field select label="Select Priest" value={selectedPriest} onChange={(e) => setSelectedPriest(e.target.value)} sx={{ minWidth: 250 }}><MenuItem value="">— Select Priest —</MenuItem>{priests.map((p) => <MenuItem key={p._id} value={p._id}>Fr. {p.name} {p.hname ? `(${p.hname})` : ""}</MenuItem>)}</Field>
          <Field label="From Date" type="date" value={fromDate} onChange={(e) => setFromDate(e.target.value)} InputLabelProps={{ shrink: true }} sx={{ minWidth: 180 }} />
          <Field label="To Date" type="date" value={toDate} onChange={(e) => setToDate(e.target.value)} InputLabelProps={{ shrink: true }} sx={{ minWidth: 180 }} />
          <GradientBtn onClick={fetch} disabled={loading || !selectedPriest} startIcon={loading ? <CircularProgress size={16} color="inherit" /> : <LedgerIcon />}>{loading ? "Loading..." : "Generate Ledger"}</GradientBtn>
          <Button variant="outlined" onClick={clear} sx={{ borderRadius: 3, fontWeight: 600, borderColor: "#C5CAE9", color: "#1a237e", textTransform: "none" }}>Clear</Button>
        </Box></Collapse>
      </StyledCard>

      {summary && (
        <>
          <StyledCard sx={{ p: 2.5, mb: 2, background: "linear-gradient(135deg, #f8fafc, #E8EAF6)" }}>
            <Box sx={{ display: "flex", alignItems: "center", gap: 2 }}>
              <IconBox color="#4f46e5" sx={{ width: 50, height: 50, borderRadius: "50%" }}><PersonIcon sx={{ fontSize: 26 }} /></IconBox>
              <Box><GradientText variant="h6">Fr. {summary.priest.name}</GradientText><Typography variant="body2" sx={{ color: "#64748B" }}>{summary.priest.workingCountry ? ` · ${summary.priest.workingCountry}` : ""}{summary.priest.phone ? ` · ${summary.priest.phone}` : ""}</Typography></Box>
            </Box>
          </StyledCard>

          <Box sx={{ display: "flex", gap: 2, mb: 3, flexWrap: "wrap" }}>
            <StatBox><IconBox color="#ea580c" sx={{ width: 44, height: 44 }}><DonationIcon sx={{ fontSize: 22 }} /></IconBox><Box><Typography variant="caption" sx={{ color: "#64748B", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.1em", fontSize: "0.7rem" }}>Total Donations</Typography><StatValue>{summary.totalDonations}</StatValue></Box></StatBox>
            <StatBox><IconBox color="#059669" sx={{ width: 44, height: 44 }}><RupeeIcon sx={{ fontSize: 22 }} /></IconBox><Box><Typography variant="caption" sx={{ color: "#64748B", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.1em", fontSize: "0.7rem" }}>Grand Total (INR)</Typography><StatValue sx={{ color: "#059669 !important", background: "none !important", WebkitTextFillColor: "#059669" }}>{fmtINR(summary.totalINR)}</StatValue></Box></StatBox>
            {Object.entries(summary.currencyTotals).map(([cur, amt]) => (
              <StatBox key={cur}><IconBox color="#4f46e5" sx={{ width: 44, height: 44 }}><BalanceIcon sx={{ fontSize: 22 }} /></IconBox><Box><Typography variant="caption" sx={{ color: "#64748B", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.1em", fontSize: "0.7rem" }}>Total ({cur})</Typography><StatValue>{fmtCurrency(amt, cur)}</StatValue></Box></StatBox>
            ))}
          </Box>
        </>
      )}

      <ChartCard>
        <MaterialReactTable columns={columns} data={ledger} enableColumnFiltering enableGlobalFilter enablePagination enableSorting enableColumnResizing state={{ isLoading: loading }}
          renderTopToolbarCustomActions={() => (<Box sx={{ p: 2 }}><IconButton onClick={fetch} disabled={!selectedPriest} sx={{ bgcolor: "#E8EAF6", "&:hover": { bgcolor: "#C5CAE9" } }}><RefreshIcon sx={{ color: "#1a237e" }} /></IconButton></Box>)}
          muiTablePaperProps={{ elevation: 0, sx: { borderRadius: 4, border: "none" } }}
          muiTableProps={{ sx: { "& .MuiTableCell-root": { borderBottom: "1px solid #F1F5F9" } } }}
          initialState={{ density: "comfortable", pagination: { pageSize: 50 } }} />
      </ChartCard>

      {!loading && !ledger.length && selectedPriest && summary === null && (
        <Box sx={{ textAlign: "center", py: 6 }}><LedgerIcon sx={{ fontSize: 48, color: "#C5CAE9", mb: 1 }} /><Typography variant="body1" sx={{ color: "#64748B" }}>Click "Generate Ledger" to view the donation history</Typography></Box>
      )}

      {/* Select Priests Dialog */}
      <Dialog open={selectPriestsOpen} onClose={() => setSelectPriestsOpen(false)} PaperProps={{ sx: { borderRadius: 4, minWidth: 420, maxHeight: "80vh" } }}>
        <DialogTitle sx={{ fontWeight: 700, color: "#1a237e", pb: 1 }}>
          Select Priests for Individual PDFs
          <Typography variant="body2" sx={{ color: "#64748B", mt: 0.5 }}>
            {selectedPriestIds.length} of {priests.length} selected
          </Typography>
        </DialogTitle>
        <DialogContent dividers sx={{ py: 1 }}>
          <FormControlLabel
            control={<Checkbox checked={selectedPriestIds.length === priests.length && priests.length > 0} indeterminate={selectedPriestIds.length > 0 && selectedPriestIds.length < priests.length} onChange={toggleSelectAll} sx={{ color: "#1a237e", "&.Mui-checked": { color: "#1a237e" } }} />}
            label={<Typography sx={{ fontWeight: 700 }}>Select All</Typography>}
            sx={{ mb: 1, borderBottom: "1px solid #E2E8F0", width: "100%", pb: 1 }}
          />
          {priests.map((p) => (
            <FormControlLabel key={p._id}
              control={<Checkbox checked={selectedPriestIds.includes(p._id)} onChange={() => togglePriestSelection(p._id)} sx={{ color: "#1a237e", "&.Mui-checked": { color: "#1a237e" } }} />}
              label={`Fr. ${p.name}${p.hname ? ` (${p.hname})` : ""}`}
              sx={{ display: "block", ml: 0, "& .MuiFormControlLabel-label": { fontSize: "0.9rem" } }}
            />
          ))}
        </DialogContent>
        <DialogActions sx={{ px: 3, py: 2 }}>
          <Button onClick={() => setSelectPriestsOpen(false)} sx={{ color: "#64748B", textTransform: "none" }}>Cancel</Button>
          <GradientBtn onClick={exportSelectedPriestPDFs} disabled={!selectedPriestIds.length} sx={{ px: 4 }}>
            Generate {selectedPriestIds.length} PDF{selectedPriestIds.length !== 1 ? "s" : ""}
          </GradientBtn>
        </DialogActions>
      </Dialog>

      {/* All Priests Progress Dialog */}
      <Dialog open={allPriestsLoading} PaperProps={{ sx: { borderRadius: 4, minWidth: 400, p: 1 } }}>
        <DialogContent sx={{ textAlign: "center", py: 4 }}>
          <AllPriestsIcon sx={{ fontSize: 48, color: "#1a237e", mb: 2 }} />
          <Typography variant="h6" sx={{ fontWeight: 700, color: "#1a237e", mb: 1 }}>Generating All Priests Report</Typography>
          <Typography variant="body2" sx={{ color: "#64748B", mb: 3 }}>
            {allPriestsProgress.current} of {allPriestsProgress.total} priests processed
            {allPriestsProgress.priestName ? ` — Fr. ${allPriestsProgress.priestName}` : ""}
          </Typography>
          <LinearProgress
            variant="determinate"
            value={allPriestsProgress.total ? (allPriestsProgress.current / allPriestsProgress.total) * 100 : 0}
            sx={{ height: 10, borderRadius: 5, bgcolor: "#E8EAF6", "& .MuiLinearProgress-bar": { borderRadius: 5, background: "linear-gradient(135deg, #1a237e, #0d47a1)" } }}
          />
          <Typography variant="caption" sx={{ color: "#94A3B8", mt: 1.5, display: "block" }}>
            {allPriestsProgress.total ? Math.round((allPriestsProgress.current / allPriestsProgress.total) * 100) : 0}% complete
          </Typography>
        </DialogContent>
      </Dialog>

      <Snackbar open={Boolean(msg)} autoHideDuration={5000} onClose={() => setMsg(null)} anchorOrigin={{ vertical: "bottom", horizontal: "right" }}><Alert onClose={() => setMsg(null)} severity={msg?.type || "info"} variant="filled" sx={{ borderRadius: 2, bgcolor: msg?.type === "error" ? "#DC2626" : "#1a237e" }}>{msg?.text}</Alert></Snackbar>
    </Page>
  );
};

export default PriestLedger;