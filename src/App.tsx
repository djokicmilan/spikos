import { useMemo, useRef, useState } from 'react';
import { Alert, AppBar, Box, Button, Checkbox, Chip, Container, Dialog, DialogActions, DialogContent, DialogTitle, FormControlLabel, LinearProgress, Paper, Stack, Step, StepLabel, Stepper, Table, TableBody, TableCell, TableContainer, TableHead, TableRow, TextField, Toolbar, Typography } from '@mui/material';
import { flexRender, getCoreRowModel, getPaginationRowModel, useReactTable } from '@tanstack/react-table';
import type { ColumnDef } from '@tanstack/react-table';
import schema from './schema.json';
import { readWorkbook, validate } from './import';
import type { DataRow } from './import';

export default function App() {
  const [rows, setRows] = useState<DataRow[]>([]);
  const [filename, setFilename] = useState('');
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);
  const [onlyErrors, setOnlyErrors] = useState(false);
  const [submitted, setSubmitted] = useState(false);
  const [confirm, setConfirm] = useState(false);
  const [drag, setDrag] = useState(false);
  const request = useRef(0);
  const input = useRef<HTMLInputElement>(null);
  const errors = useMemo(() => Object.fromEntries(rows.map(row => [row.excelRow, Object.fromEntries(schema.map(c => [c.key, validate(c.key, row.values[c.key] ?? '')]).filter(([, message]) => message))])), [rows]);
  const invalidRows = rows.filter(r => Object.keys(errors[r.excelRow]).length > 0).length;
  const errorCount = Object.values(errors).reduce((sum, row) => sum + Object.keys(row).length, 0);
  const visible = useMemo(() => onlyErrors ? rows.filter(r => Object.keys(errors[r.excelRow]).length) : rows, [rows, errors, onlyErrors]);
  const columns = useMemo<ColumnDef<DataRow>[]>(() => [
    { id: 'row', header: 'Excel red', cell: ({ row }) => <Stack spacing={1}><Typography variant="body2">{row.original.excelRow}</Typography><Chip size="small" label={Object.keys(errors[row.original.excelRow]).length ? `${Object.keys(errors[row.original.excelRow]).length} grešaka` : 'Ispravno'} color={Object.keys(errors[row.original.excelRow]).length ? 'error' : 'success'} variant="outlined" /></Stack> },
    ...schema.map(c => ({ id: c.key, header: c.label, cell: ({ row }: { row: { original: DataRow } }) => {
      const message = errors[row.original.excelRow]?.[c.key];
      return <TextField size="small" fullWidth value={row.original.values[c.key] ?? ''} error={!!message} helperText={message || ' '} disabled={submitted || busy} slotProps={{ htmlInput: { 'aria-label': `${c.label}, Excel red ${row.original.excelRow}` } }} onChange={e => {
        const value = e.target.value;
        setRows(previous => previous.map(r => r.excelRow === row.original.excelRow ? { ...r, values: { ...r.values, [c.key]: value } } : r));
      }} />;
    } })),
  ], [errors, submitted, busy]);
  const table = useReactTable({ data: visible, columns, getRowId: row => String(row.excelRow), getCoreRowModel: getCoreRowModel(), getPaginationRowModel: getPaginationRowModel(), autoResetPageIndex: false, initialState: { pagination: { pageSize: 10 } } });
  async function upload(file: File) {
    const token = ++request.current;
    setBusy(true); setError('');
    try {
      const parsed = await readWorkbook(file);
      if (token !== request.current) return;
      setConfirm(false); setRows(parsed); setFilename(file.name); setOnlyErrors(false); setSubmitted(false); table.setPageIndex(0);
    } catch (e) { if (token === request.current) setError(e instanceof Error ? e.message : 'Datoteka nije učitana.'); }
    finally { if (token === request.current) setBusy(false); }
  }
  const shownRows = table.getRowModel().rows;
  return <Box sx={{ minHeight: '100vh', bgcolor: '#f5f7fb' }}>
    <AppBar position="static" elevation={0} color="inherit" sx={{ borderBottom: '1px solid #e2e8f0' }}><Toolbar sx={{ gap: 2 }}><Box sx={{ bgcolor: '#284bdb', color: 'white', px: 1.3, py: .5, borderRadius: 2, fontWeight: 800 }}>S</Box><Typography sx={{fontWeight: 800}}>spikos</Typography><Chip label="PROTOTIP" size="small" variant="outlined" /><Box sx={{ flex: 1 }} /><Typography variant="body2" color="text.secondary">Uvoz podataka • GDPR</Typography></Toolbar></AppBar>
    <Container maxWidth="xl" sx={{ py: 5 }}>
      <Typography variant="overline" color="primary" sx={{fontWeight: 700}}>MASOVNI UNOS PODATAKA</Typography>
      <Typography variant="h3" sx={{fontWeight: 750,  mt: 1, mb: 1, fontSize: { xs: 30, md: 40 } }}>Jedan Excel. Svi podaci na jednom mestu.</Typography>
      <Typography color="text.secondary">Preuzmite šablon, popunite podatke i proverite ih pre slanja. Greške ispravite direktno u tabeli.</Typography>
      <Stepper activeStep={submitted ? 3 : rows.length ? 2 : 0} sx={{ my: 4, maxWidth: 800 }}>{['Preuzmite šablon', 'Otpremite Excel', 'Proverite i pošaljite'].map(label => <Step key={label}><StepLabel>{label}</StepLabel></Step>)}</Stepper>
      <Stack direction={{ xs: 'column', md: 'row' }} spacing={3}>
        <Paper variant="outlined" sx={{ p: 3, flex: 1, borderRadius: 3 }}><Typography variant="h6" sx={{fontWeight: 700}}>1. Pripremite podatke</Typography><Typography color="text.secondary" sx={{ mt: 1, mb: 3 }}>Koristite originalni šablon. Ne menjajte nazive i raspored kolona. JMBG, PIB i matični broj unosite kao tekst da sačuvate početne nule.</Typography><Stack direction="row" sx={{gap: 1, flexWrap: "wrap"}}><Button variant="outlined" href={`${import.meta.env.BASE_URL}Osnovna_tabela-GDPR.xlsx`} download>Preuzmi šablon</Button><Button href={`${import.meta.env.BASE_URL}Primer_podataka.xlsx`} download>Primer sa greškama</Button></Stack></Paper>
        <Paper variant="outlined" sx={{ p: 3, flex: 1, borderRadius: 3, borderStyle: 'dashed', borderColor: drag ? 'primary.main' : undefined, bgcolor: drag ? '#edf2ff' : 'white' }} onDragOver={e => { e.preventDefault(); setDrag(true); }} onDragLeave={() => setDrag(false)} onDrop={e => { e.preventDefault(); setDrag(false); if (!busy && e.dataTransfer.files[0]) void upload(e.dataTransfer.files[0]); }}><Typography variant="h6" sx={{fontWeight: 700}}>2. Otpremite popunjen Excel</Typography><Typography color="text.secondary" sx={{ mt: 1, mb: 3 }}>Prevucite datoteku ovde ili je izaberite sa računara. .xlsx do 5 MB, najviše 500 popunjenih redova.</Typography><Button variant="contained" disableElevation disabled={busy} onClick={() => input.current?.click()}>{busy ? 'Učitavanje…' : rows.length ? 'Izaberi drugu datoteku' : 'Izaberi Excel datoteku'}</Button><input ref={input} type="file" accept=".xlsx" hidden onChange={e => { const file = e.target.files?.[0]; if (file) void upload(file); e.target.value = ''; }} /></Paper>
      </Stack>
      {busy && <LinearProgress sx={{ mt: 3 }} />}
      {error && <Alert severity="error" sx={{ mt: 3 }}>{error}</Alert>}
      {!rows.length && <Paper variant="outlined" sx={{ mt: 3, p: 5, textAlign: 'center', borderRadius: 3 }}><Typography variant="h6">Vaši podaci će se pojaviti ovde</Typography><Typography color="text.secondary" sx={{ mt: 1 }}>Za prvi pokušaj preuzmite primer sa namernim greškama, pa ga otpremite.</Typography></Paper>}
      {!!rows.length && <Paper variant="outlined" sx={{ mt: 3, borderRadius: 3, overflow: 'hidden' }}>
        <Box sx={{ p: 3 }}><Stack direction="row" sx={{gap: 2, flexWrap: "wrap", justifyContent: "space-between", alignItems: "center"}}><Box><Typography variant="h6" sx={{fontWeight: 700}}>3. Pregled i ispravka podataka</Typography><Typography variant="body2" color="text.secondary">{filename} · {rows.length} redova · {schema.length} kolona</Typography></Box><Stack direction="row" sx={{gap: 1}}><Chip label={`${rows.length - invalidRows} ispravnih redova`} color="success" variant="outlined" /><Chip label={`${errorCount} grešaka`} color={errorCount ? 'error' : 'success'} variant="outlined" /></Stack></Stack>
          <Alert severity={errorCount ? 'warning' : 'success'} sx={{ mt: 2 }}>{errorCount ? 'Kliknite na označenu ćeliju i ispravite podatak. Provera se osvežava dok unosite izmene.' : 'Svi podaci su prošli provere prototipa. Možete potvrditi unos.'}</Alert>
          <Typography variant="body2" color="text.secondary" sx={{ mt: 2 }}>Obavezno: naziv firme, PIB, matični broj, e-mail i ime, prezime i JMBG ovlašćenog lica. Ostala polja su opciona. Proveravamo format identifikatora i e-maila, dan, mesec, procenat i broj zaposlenih; ne proveravamo autentičnost ni kontrolne cifre.</Typography>
          <FormControlLabel control={<Checkbox checked={onlyErrors} onChange={e => { setOnlyErrors(e.target.checked); table.setPageIndex(0); }} />} label="Prikaži samo redove sa greškama" />
        </Box>
        <TableContainer sx={{ maxHeight: 530 }}><Table stickyHeader size="small"><TableHead>{table.getHeaderGroups().map(group => <TableRow key={group.id}>{group.headers.map(h => <TableCell key={h.id} sx={{ minWidth: h.id === 'row' ? 130 : 260, maxWidth: 300, bgcolor: '#eef2f8', fontWeight: 700, ...(h.id === 'row' ? { position: 'sticky', left: 0, zIndex: 4 } : {}) }}>{flexRender(h.column.columnDef.header, h.getContext())}</TableCell>)}</TableRow>)}</TableHead><TableBody>{shownRows.map(row => <TableRow key={row.id}>{row.getVisibleCells().map(cell => <TableCell key={cell.id} sx={{ verticalAlign: 'top', py: 1.5, ...(cell.column.id === 'row' ? { position: 'sticky', left: 0, bgcolor: 'white', zIndex: 1 } : { bgcolor: errors[row.original.excelRow]?.[cell.column.id] ? '#fff5f5' : undefined }) }}>{typeof cell.column.columnDef.cell === 'function' ? cell.column.columnDef.cell(cell.getContext()) : flexRender(cell.column.columnDef.cell, cell.getContext())}</TableCell>)}</TableRow>)}{!shownRows.length && <TableRow><TableCell colSpan={columns.length}>Nema redova za prikaz. Isključite filter ili se vratite na prvu stranu.</TableCell></TableRow>}</TableBody></Table></TableContainer>
        <Stack direction="row" sx={{gap: 2, flexWrap: "wrap", justifyContent: "space-between", alignItems: "center",  p: 2, borderTop: '1px solid #e2e8f0' }}><Stack direction="row" sx={{gap: 1, alignItems: "center"}}><Button disabled={!table.getCanPreviousPage()} onClick={() => table.previousPage()}>Prethodna</Button><Typography variant="body2">Strana {table.getState().pagination.pageIndex + 1} / {Math.max(1, table.getPageCount())}</Typography><Button disabled={!table.getCanNextPage()} onClick={() => table.nextPage()}>Sledeća</Button></Stack><Button variant="contained" disableElevation disabled={!!errorCount || busy || submitted} onClick={() => { if (!errorCount && rows.length) setConfirm(true); }}>{submitted ? 'Unos potvrđen' : `Potvrdi unos (${rows.length})`}</Button></Stack>
      </Paper>}
      {submitted && <Alert severity="success" sx={{ mt: 3 }}>Uspešno ste potvrdili {rows.length} redova u prototipu. Podaci nisu poslati na server.</Alert>}
      <Typography variant="caption" color="text.secondary" sx={{display: "block",  mt: 3 }}>Prototip · Obrada je lokalna u pregledaču. Osvežavanje stranice briše učitane podatke. Primer sadrži izmišljene podatke.</Typography>
    </Container>
    <Dialog open={confirm} onClose={() => setConfirm(false)}><DialogTitle>Potvrdite unos podataka</DialogTitle><DialogContent>Svih {rows.length} redova je prošlo provere prototipa. Ovo je demonstracija: podaci se neće slati na server.</DialogContent><DialogActions><Button onClick={() => setConfirm(false)}>Nazad</Button><Button variant="contained" onClick={() => { if (!errorCount && !busy) { setSubmitted(true); setConfirm(false); } }}>Potvrdi unos</Button></DialogActions></Dialog>
  </Box>;
}
