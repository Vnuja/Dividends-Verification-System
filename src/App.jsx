import React, { useMemo, useState } from "react";
import * as XLSX from "xlsx";
import {
  Box,
  Button,
  Card,
  CardContent,
  CardHeader,
  Chip,
  Container,
  FormControlLabel,
  Grid,
  InputLabel,
  MenuItem,
  Select,
  Stack,
  Switch,
  TextField,
  Typography,
} from "@mui/material";
import DownloadRoundedIcon from "@mui/icons-material/DownloadRounded";
import UploadFileRoundedIcon from "@mui/icons-material/UploadFileRounded";

export default function ExcelComparator() {
  const CANON = [
    { key: "cdsId", label: "CDS ID", required: true },
    { key: "shareCount", label: "Share Count" },
    { key: "bankCode", label: "Bank Code" },
    { key: "branchCode", label: "Branch Code" },
    { key: "accountNumber", label: "Account Number" },
    { key: "value", label: "Value" },
  ];

  const HEADER_SYNONYMS = {
    cdsId: ["Referenceno", "reference", , "Debit_Narration", "Debit Narration"],
    shareCount: ["share count", "shares", "no of shares", "qty", "quantity"],
    bankCode: ["bank code", "bank", "bank_code"],
    branchCode: ["branch code", "branch", "branch_code"],
    accountNumber: ["account number", "account no", "acc no", "accno", "a/c no"],
    value: ["value", "amount", "total value", "net value"],
  };

  const [correctRows, setCorrectRows] = useState([]);
  const [createdRows, setCreatedRows] = useState([]);
  const [correctHeaders, setCorrectHeaders] = useState([]);
  const [createdHeaders, setCreatedHeaders] = useState([]);

  const [mapCorrect, setMapCorrect] = useState({});
  const [mapCreated, setMapCreated] = useState({});

  const [tolerance, setTolerance] = useState({
    trimStrings: true,
    ignoreCase: true,
    stripAccountFormatting: true,
    numericRounding: 6,
  });

  // ---------- helpers ----------
  function normalizeHeader(h) {
    return String(h || "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
  }

  function autosuggestMapping(headers) {
    const normHeaders = headers.map((h) => ({ raw: h, norm: normalizeHeader(h) }));
    const pick = (fieldKey) => {
      const choices = HEADER_SYNONYMS[fieldKey] || [];
      for (const c of choices) {
        const found = normHeaders.find((x) => x.norm === c);
        if (found) return found.raw;
      }
      for (const c of choices) {
        const found = normHeaders.find((x) => x.norm.includes(c));
        if (found) return found.raw;
      }
      for (const h of normHeaders) {
        if (choices.some((c) => h.norm.split(" ").some((t) => c.includes(t)))) return h.raw;
      }
      return "";
    };
    const res = {};
    for (const c of CANON) res[c.key] = pick(c.key);
    return res;
  }

  async function parseExcel(file, setRows, setHeaders, setMap) {
    if (!file) return;
    const data = await file.arrayBuffer();
    const wb = XLSX.read(data, { type: "array" });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const json = XLSX.utils.sheet_to_json(ws, { defval: "" });
    const headers = Object.keys(json[0] || {});
    setHeaders(headers);
    setRows(json);
    setMap((prev) => ({ ...prev, ...autosuggestMapping(headers) }));
  }

  function asNumber(val) {
    if (val === null || val === undefined || val === "") return null;
    const n = Number(String(val).toString().replace(/[, ]/g, ""));
    return isNaN(n) ? null : n;
  }
  function normString(val) {
    if (val === null || val === undefined) return "";
    let s = String(val);
    if (tolerance.trimStrings) s = s.trim();
    if (tolerance.ignoreCase) s = s.toLowerCase();
    return s;
  }
  function normAccount(val) {
    let s = String(val ?? "");
    if (tolerance.stripAccountFormatting) s = s.replace(/[\s\-]/g, "");
    return s;
  }
  function roundNumber(n) {
    if (n === null) return null;
    const p = Math.pow(10, tolerance.numericRounding);
    return Math.round(n * p) / p;
  }
  function pickValue(row, header) {
    if (!header) return "";
    const v = row?.[header];
    return v ?? "";
  }
  function buildIndex(rows, mapping) {
    const idx = new Map();
    for (const r of rows) {
      const key = String(pickValue(r, mapping.cdsId) ?? "").trim();
      if (!key) continue;
      idx.set(key, r);
    }
    return idx;
  }

  const result = useMemo(() => {
    if (!correctRows.length || !createdRows.length) return null;
    if (!mapCorrect.cdsId || !mapCreated.cdsId) return null;

    const idxCorrect = buildIndex(correctRows, mapCorrect);
    const idxCreated = buildIndex(createdRows, mapCreated);
    const allKeys = new Set([...idxCorrect.keys(), ...idxCreated.keys()]);

    const mismatches = [];
    const missingInCreated = [];
    const extraInCreated = [];

    for (const key of allKeys) {
      const rC = idxCorrect.get(key);
      const rN = idxCreated.get(key);
      if (rC && !rN) {
        missingInCreated.push({ cdsId: key, correct: rC });
        continue;
      }
      if (!rC && rN) {
        extraInCreated.push({ cdsId: key, created: rN });
        continue;
      }
      const diffs = [];
      if (mapCorrect.shareCount && mapCreated.shareCount) {
        const a = roundNumber(asNumber(pickValue(rC, mapCorrect.shareCount)));
        const b = roundNumber(asNumber(pickValue(rN, mapCreated.shareCount)));
        if (a !== b) diffs.push({ field: "Share Count", correct: a, created: b });
      }
      if (mapCorrect.bankCode && mapCreated.bankCode) {
        const a = normString(pickValue(rC, mapCorrect.bankCode));
        const b = normString(pickValue(rN, mapCreated.bankCode));
        if (a !== b) diffs.push({ field: "Bank Code", correct: a, created: b });
      }
      if (mapCorrect.branchCode && mapCreated.branchCode) {
        const a = normString(pickValue(rC, mapCorrect.branchCode));
        const b = normString(pickValue(rN, mapCreated.branchCode));
        if (a !== b) diffs.push({ field: "Branch Code", correct: a, created: b });
      }
      if (mapCorrect.accountNumber && mapCreated.accountNumber) {
        const a = normAccount(pickValue(rC, mapCorrect.accountNumber));
        const b = normAccount(pickValue(rN, mapCreated.accountNumber));
        if (a !== b) diffs.push({ field: "Account Number", correct: a, created: b });
      }
      if (mapCorrect.value && mapCreated.value) {
        const a = roundNumber(asNumber(pickValue(rC, mapCorrect.value)));
        const b = roundNumber(asNumber(pickValue(rN, mapCreated.value)));
        if (a !== b) diffs.push({ field: "Value", correct: a, created: b });
      }
      if (diffs.length) mismatches.push({ cdsId: key, diffs, correct: rC, created: rN });
    }

    return {
      mismatches,
      missingInCreated,
      extraInCreated,
      totalCorrect: idxCorrect.size,
      totalCreated: idxCreated.size,
    };
  }, [correctRows, createdRows, mapCorrect, mapCreated, tolerance]);

  // ---------- CSV ----------
  function asCsv(rows, columns) {
    const esc = (v) => {
      const s = v === undefined || v === null ? "" : String(v);
      if (/[",\n]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
      return s;
    };
    return [
      columns.map((c) => esc(c.header)).join(","),
      ...rows.map((r) => columns.map((c) => esc(c.value(r))).join(",")),
    ].join("\n");
  }
  function downloadCsv(filename, content) {
    const blob = new Blob([content], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    a.click();
    URL.revokeObjectURL(url);
  }

function exportMismatches() {
  if (!result) return;

  // Define columns
  const cols = [
    { header: "CDS ID", key: "cdsId" },
    { header: "Field", key: "field" },
    { header: "Correct", key: "correct" },
    { header: "Created", key: "created" },
  ];

  // Flatten mismatches
  const flat = result.mismatches.flatMap((m) =>
    m.diffs.map((d) => ({
      cdsId: m.cdsId,
      field: d.field,
      correct: d.correct,
      created: d.created,
    }))
  );

  // Convert JSON → worksheet
  const ws = XLSX.utils.json_to_sheet(flat, { header: cols.map((c) => c.key) });

  // Add custom headers
  XLSX.utils.sheet_add_aoa(ws, [cols.map((c) => c.header)], { origin: "A1" });

  // Create workbook & append sheet
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Mismatches");

  // Export as Excel
  XLSX.writeFile(wb, "mismatches.xlsx");
}

  function exportMissing() {
    if (!result) return;
    const cols = [{ header: "CDS ID", value: (r) => r.cdsId }];
    downloadCsv("missing_in_created.csv", asCsv(result.missingInCreated, cols));
  }
  function exportExtra() {
    if (!result) return;
    const cols = [{ header: "CDS ID", value: (r) => r.cdsId }];
    downloadCsv("extra_in_created.csv", asCsv(result.extraInCreated, cols));
  }

  const readyToCompare = useMemo(() => {
    if (!correctRows.length || !createdRows.length) return false;
    if (!mapCorrect.cdsId || !mapCreated.cdsId) return false;
    return true;
  }, [correctRows.length, createdRows.length, mapCorrect, mapCreated]);

  return (
    <Container maxWidth="lg" sx={{ py: 4 }}>
      <Stack spacing={3}>
        <Box>
          <Typography variant="h4" fontWeight={700} gutterBottom>
            Excel Sheet Comparator
          </Typography>
          <Typography variant="body2" color="text.secondary">
            Compare a <b>Correct</b> sheet vs a <b>Created</b> sheet using the unique <b>CDS Reference ID</b>.
          </Typography>
        </Box>

        {/* Uploads */}
        <Grid container spacing={2}>
          <Grid item xs={12} md={6}>
            <Card variant="outlined">
              <CardHeader title="1) Upload – Correct Sheet" />
              <CardContent>
                <Upload onFile={(f) => parseExcel(f, setCorrectRows, setCorrectHeaders, setMapCorrect)} />
                {correctHeaders.length > 0 && (
                  <HeaderMap
                    which="Correct"
                    headers={correctHeaders}
                    mapping={mapCorrect}
                    setMapping={setMapCorrect}
                    canon={CANON}
                  />
                )}
              </CardContent>
            </Card>
          </Grid>

          <Grid item xs={12} md={6}>
            <Card variant="outlined">
              <CardHeader title="2) Upload – Created Sheet" />
              <CardContent>
                <Upload onFile={(f) => parseExcel(f, setCreatedRows, setCreatedHeaders, setMapCreated)} />
                {createdHeaders.length > 0 && (
                  <HeaderMap
                    which="Created"
                    headers={createdHeaders}
                    mapping={mapCreated}
                    setMapping={setMapCreated}
                    canon={CANON}
                  />
                )}
              </CardContent>
            </Card>
          </Grid>
        </Grid>

        {/* Results */}
        <Card variant="outlined">
          <CardHeader title="4) Results" />
          <CardContent>
            {!readyToCompare ? (
              <Typography variant="body2" color="text.secondary">
                Upload both files and map at least the <b>CDS Reference ID</b> to compare.
              </Typography>
            ) : result ? (
              <Stack spacing={2}>
                <Stack direction="row" spacing={1} flexWrap="wrap" useFlexGap>
                  <Chip label={`Correct rows: ${result.totalCorrect}`} />
                  <Chip label={`Created rows: ${result.totalCreated}`} />
                  <Chip color="warning" label={`Mismatches: ${result.mismatches.length}`} />
                  <Chip color="error" label={`Missing in Created: ${result.missingInCreated.length}`} />
                  <Chip color="error" variant="outlined" label={`Extra in Created: ${result.extraInCreated.length}`} />
                </Stack>

                <Stack direction={{ xs: "column", sm: "row" }} spacing={1}>
                  <Button
                    variant="contained"
                    startIcon={<DownloadRoundedIcon />}
                    onClick={exportMismatches}
                    disabled={!result.mismatches.length}
                  >
                    Download mismatches CSV
                  </Button>
                  <Button
                    variant="outlined"
                    startIcon={<DownloadRoundedIcon />}
                    onClick={exportMissing}
                    disabled={!result.missingInCreated.length}
                  >
                    Missing in Created CSV
                  </Button>
                  <Button
                    variant="outlined"
                    startIcon={<DownloadRoundedIcon />}
                    onClick={exportExtra}
                    disabled={!result.extraInCreated.length}
                  >
                    Extra in Created CSV
                  </Button>
                </Stack>

                <MismatchTable data={result.mismatches} />

                <IdList title="Missing in Created (present in Correct)" rows={result.missingInCreated} color="error" />
                <IdList title="Extra in Created (not in Correct)" rows={result.extraInCreated} color="warning" />
              </Stack>
            ) : (
              <Typography variant="body2" color="text.secondary">No results yet.</Typography>
            )}
          </CardContent>
        </Card>

        {/* Options */}
        <Card variant="outlined">
          <CardHeader title="3) Options (tolerance)" />
          <CardContent>
            <Grid container spacing={2}>
              <Grid item xs={12} md={3}>
                <FormControlLabel
                  control={
                    <Switch
                      checked={tolerance.trimStrings}
                      onChange={(e) => setTolerance((t) => ({ ...t, trimStrings: e.target.checked }))}
                    />
                  }
                  label="Trim strings"
                />
              </Grid>
              <Grid item xs={12} md={3}>
                <FormControlLabel
                  control={
                    <Switch
                      checked={tolerance.ignoreCase}
                      onChange={(e) => setTolerance((t) => ({ ...t, ignoreCase: e.target.checked }))}
                    />
                  }
                  label="Case-insensitive"
                />
              </Grid>
              <Grid item xs={12} md={3}>
                <FormControlLabel
                  control={
                    <Switch
                      checked={tolerance.stripAccountFormatting}
                      onChange={(e) => setTolerance((t) => ({ ...t, stripAccountFormatting: e.target.checked }))}
                    />
                  }
                  label="Strip account spaces/dashes"
                />
              </Grid>
              <Grid item xs={12} md={3}>
                <TextField
                  label="Numeric rounding (decimals)"
                  type="number"
                  size="small"
                  inputProps={{ min: 0, max: 10 }}
                  value={tolerance.numericRounding}
                  onChange={(e) => setTolerance((t) => ({ ...t, numericRounding: Number(e.target.value || 0) }))}
                  fullWidth
                />
              </Grid>
            </Grid>
          </CardContent>
        </Card>

        <Typography variant="caption" color="text.secondary">
          Tip: If headers differ (e.g., "ACC NO" vs "Account Number"), use the mapping dropdowns above.
        </Typography>
      </Stack>
    </Container>
  );
}

// ---------------- UI subcomponents ----------------

function Upload({ onFile }) {
  const inputId = Math.random().toString(36).slice(2);
  return (
    <Box>
      <input
        id={inputId}
        type="file"
        accept=".xlsx,.xls,.csv"
        style={{ display: "none" }}
        onChange={(e) => onFile?.(e.target.files?.[0])}
      />
      <label htmlFor={inputId}>
        <Button component="span" variant="outlined" startIcon={<UploadFileRoundedIcon />}>
          Choose file
        </Button>
      </label>
    </Box>
  );
}

function HeaderMap({ which, headers, mapping, setMapping, canon }) {
  return (
    <Box mt={2}>
      <Typography variant="body2" color="text.secondary" gutterBottom>
        Map columns for <b>{which}</b> sheet
      </Typography>
      <Grid container spacing={2}>
        {canon.map((c) => (
          <Grid item xs={12} sm={6} key={c.key}>
            <InputLabel shrink>{c.label}{c.required ? " *" : ""}</InputLabel>
            <Select
              value={mapping[c.key] || ""}
              size="small"
              fullWidth
              displayEmpty
              onChange={(e) => setMapping((m) => ({ ...m, [c.key]: e.target.value }))}
            >
              <MenuItem value="">
                <em>Not mapped</em>
              </MenuItem>
              {headers.map((h) => (
                <MenuItem key={h} value={h}>{h}</MenuItem>
              ))}
            </Select>
          </Grid>
        ))}
      </Grid>
    </Box>
  );
}

function MismatchTable({ data }) {
  if (!data || !data.length) {
    return (
      <Card variant="outlined">
        <CardContent>
          <Typography variant="body2" color="text.secondary">No field mismatches 🎉</Typography>
        </CardContent>
      </Card>
    );
  }

  return (
    <Box sx={{ overflow: "auto", borderRadius: 1, border: 1, borderColor: "divider" }}>
      <table style={{ width: "100%", borderCollapse: "collapse" }}>
        <thead style={{ position: "sticky", top: 0, background: "var(--mui-palette-background-paper)" }}>
          <tr>
            <Th>CDS ID</Th>
            <Th>Field</Th>
            <Th>Correct</Th>
            <Th>Created</Th>
          </tr>
        </thead>
        <tbody>
          {data.flatMap((m) =>
            m.diffs.map((d, i) => (
              <tr key={`${m.cdsId}-${d.field}-${i}`}>
                <Td mono>{m.cdsId}</Td>
                <Td>{d.field}</Td>
                <Td mono>{fmt(d.correct)}</Td>
                <Td mono style={{ color: "#f44336" }}>{fmt(d.created)}</Td>
              </tr>
            ))
          )}
        </tbody>
      </table>
    </Box>
  );
}

function IdList({ title, rows, color = "default" }) {
  if (!rows?.length) return null;
  return (
    <Box>
      <Typography
        fontWeight={600}
        color={color === "error" ? "error.main" : color === "warning" ? "warning.main" : undefined}
        gutterBottom
      >
        {title} – {rows.length}
      </Typography>
      <Stack direction="row" spacing={1} useFlexGap flexWrap="wrap">
        {rows.map((r) => (
          <Chip key={r.cdsId} label={r.cdsId} variant="outlined" />
        ))}
      </Stack>
    </Box>
  );
}

function Th({ children }) {
  return (
    <th
      style={{
        textAlign: "left",
        padding: "10px",
        borderBottom: "1px solid var(--mui-palette-divider)",
        fontWeight: 600,
      }}
    >
      {children}
    </th>
  );
}
function Td({ children, mono = false }) {
  return (
    <td
      style={{
        padding: "10px",
        borderTop: "1px solid var(--mui-palette-divider)",
        fontFamily: mono
          ? "ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, 'Liberation Mono', 'Courier New', monospace"
          : undefined,
      }}
    >
      {children}
    </td>
  );
}

function fmt(v) {
  if (v === null || v === undefined) return "";
  return String(v);
}
