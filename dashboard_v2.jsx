import { useState, useMemo, useCallback } from "react";
import * as XLSX from "xlsx";
import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer } from "recharts";

const INITIAL_CAMPAIGNS = {
  "Desafio Semanal 04/05 a 08/05": {
    label: "Desafio Semanal 04/05 a 08/05", minItems: 5, pricePerItem: 15,
    items: [
      { cod: 53564, nome: "NASONEW SPRAY 50ML", fabricante: "AIRELA", meta: 15 },
      { cod: 53407, nome: "GUACOFLUS 100ML (MIKANIA GLOM)", fabricante: "AIRELA", meta: 15 },
      { cod: 53275, nome: "ABERALGINA 500MG/ML GTS 20ML (DIPIRONA)", fabricante: "AIRELA", meta: 20 },
      { cod: 4911,  nome: "GA SIMETICONA 75MG/ML GTS 10ML LUFTAL", fabricante: "AIRELA", meta: 25 },
      { cod: 2217,  nome: "FRALDA AD SAFETY REG G 7UN", fabricante: "CCM", meta: 10 },
      { cod: 2218,  nome: "FRALDA AD SAFETY REG EG 7UN", fabricante: "CCM", meta: 10 },
      { cod: 2174,  nome: "MILMUNE CONCENTRADO 30CPR", fabricante: "ECOFITUS", meta: 8 },
      { cod: 539281,nome: "ECOFLUX PO 600MG 16UN LARANJA (ACETILCISTEINA)", fabricante: "ECOFITUS", meta: 10 },
      { cod: 538811,nome: "MELATOMAX GOTAS 30ML (MELATONINA)", fabricante: "ECOFITUS", meta: 10 },
      { cod: 3887,  nome: "HELYDRA 500ML SBR FRUTAS VERMELHAS", fabricante: "ECOFITUS", meta: 15 },
      { cod: 3889,  nome: "HELYDRA 500ML SBR TANGERINA", fabricante: "ECOFITUS", meta: 15 },
      { cod: 536670,nome: "NARIDRIN 12HS GTS 30ML (NAFAZOLINA+MEDIPI+DEXPANTO)", fabricante: "EMS MARCAS", meta: 10 },
      { cod: 50726, nome: "GG ANLODIPINO 5MG 30CPR NORVASC FP", fabricante: "GEOLAB-GEN", meta: 25 },
      { cod: 828,   nome: "BECLONATO INJ 1AMP C/SER (DIPRO.FOSF.BET)", fabricante: "NEO QUIMICA (FARMA-SMART)", meta: 15 },
      { cod: 52212, nome: "GT CLOPIDOGREL 75MG 30CPR PLAVIX", fabricante: "TEUTO-GEN", meta: 10 },
      { cod: 51924, nome: "*GT CARBAMAZEPINA 200MG 30CPR TEGRETOL", fabricante: "TEUTO-GEN", meta: 15 },
      { cod: 4528,  nome: "GT FUROSEMIDA 40MG 30CPR LASIX FP", fabricante: "TEUTO-GEN", meta: 20 },
      { cod: 32631, nome: "GT CETOPROFENO GTS 20ML PROFENID", fabricante: "TEUTO-GEN", meta: 20 },
      { cod: 8397,  nome: "FERRONIL 40MG 50DRG (SULFATO FERROSO)", fabricante: "TEUTO-SIM", meta: 15 },
      { cod: 51679, nome: "LESTALGYN XP PET 120ML (DEXCLORF+BETAM) EQ", fabricante: "TEUTO-SIM", meta: 15 },
    ],
  },
};

const INITIAL_RCAS = [
  { gerente: "GVSC CAPITAL - MAICON", nome: "SC CARLOS CRC" },
  { gerente: "GVSC CAPITAL - MAICON", nome: "SC ANDRE ARA" },
  { gerente: "GVSC CAPITAL - MAICON", nome: "SC DIEGO TBR" },
  { gerente: "GVSC CAPITAL - MAICON", nome: "SC ELIESER TBR" },
  { gerente: "GVSC CAPITAL - MAICON", nome: "SC EMERSON FLN" },
  { gerente: "GVSC CAPITAL - MAICON", nome: "SC GILLIARD IMB" },
  { gerente: "GVSC CAPITAL - MAICON", nome: "SC GUSTAVO URU" },
  { gerente: "GVSC CAPITAL - MAICON", nome: "SC HERMES SJS" },
  { gerente: "GVSC CAPITAL - MAICON", nome: "SC PABLO ARA" },
  { gerente: "GVSC CAPITAL - MAICON", nome: "SC SANTOS CRI" },
  { gerente: "GVSC NORTE - JOSIEL",   nome: "SC ADELBERT BLU" },
  { gerente: "GVSC NORTE - JOSIEL",   nome: "SC DANIEL RSU" },
  { gerente: "GVSC NORTE - JOSIEL",   nome: "SC ANDRE CBR" },
  { gerente: "GVSC NORTE - JOSIEL",   nome: "SC LINDOMAR JRG" },
  { gerente: "GVSC NORTE - JOSIEL",   nome: "SC LUANA BRU" },
  { gerente: "GVSC NORTE - JOSIEL",   nome: "SC VITORIA JOI" },
  { gerente: "GVSC NORTE - JOSIEL",   nome: "SC PATRICK BLU" },
  { gerente: "GVSC NORTE - JOSIEL",   nome: "SC RAFAELA ITA" },
  { gerente: "GVSC OESTE - EDUARDO",  nome: "SC DANIEL XX" },
  { gerente: "GVSC OESTE - EDUARDO",  nome: "SC LEONARDO SMO" },
  { gerente: "GVSC OESTE - EDUARDO",  nome: "SC JULIO CHA" },
  { gerente: "GVSC OESTE - EDUARDO",  nome: "SC THIAGO JOA" },
  { gerente: "GVSC OESTE - EDUARDO",  nome: "SC EDUARDO LGS" },
  { gerente: "GVSC OESTE - EDUARDO",  nome: "SC DIONISIO CNH" },
  { gerente: "GVSC OESTE - EDUARDO",  nome: "SC MARCOS CHP" },
  { gerente: "GVSC OESTE - EDUARDO",  nome: "SC TIAGO LGS" },
];

const INITIAL_VENDAS = {
  "Desafio Semanal 04/05 a 08/05": [
    { rca: "SC ADELBERT BLU", cod: 828, qtd: 9 }, { rca: "SC ADELBERT BLU", cod: 2174, qtd: 8 },
    { rca: "SC ADELBERT BLU", cod: 2218, qtd: 10 }, { rca: "SC ADELBERT BLU", cod: 4528, qtd: 20 },
    { rca: "SC ADELBERT BLU", cod: 4911, qtd: 25 }, { rca: "SC ADELBERT BLU", cod: 8397, qtd: 15 },
    { rca: "SC ADELBERT BLU", cod: 32631, qtd: 20 }, { rca: "SC ADELBERT BLU", cod: 50726, qtd: 25 },
    { rca: "SC ADELBERT BLU", cod: 51679, qtd: 15 }, { rca: "SC ADELBERT BLU", cod: 51924, qtd: 15 },
    { rca: "SC ADELBERT BLU", cod: 53275, qtd: 20 }, { rca: "SC ADELBERT BLU", cod: 53564, qtd: 15 },
    { rca: "SC ADELBERT BLU", cod: 536670, qtd: 10 },
    { rca: "SC ANDRE ARA", cod: 4911, qtd: 15 }, { rca: "SC ANDRE ARA", cod: 32631, qtd: 5 },
    { rca: "SC ANDRE ARA", cod: 51679, qtd: 22 }, { rca: "SC ANDRE ARA", cod: 538811, qtd: 18 },
    { rca: "SC ANDRE CBR", cod: 2174, qtd: 8 }, { rca: "SC ANDRE CBR", cod: 4528, qtd: 30 },
    { rca: "SC ANDRE CBR", cod: 8397, qtd: 30 }, { rca: "SC ANDRE CBR", cod: 32631, qtd: 30 },
    { rca: "SC ANDRE CBR", cod: 50726, qtd: 25 },
    { rca: "SC DANIEL RSU", cod: 4911, qtd: 10 },
    { rca: "SC DANIEL XX", cod: 3889, qtd: 6 }, { rca: "SC DANIEL XX", cod: 53407, qtd: 3 },
    { rca: "SC DANIEL XX", cod: 539281, qtd: 12 },
    { rca: "SC DIEGO TBR", cod: 828, qtd: 15 }, { rca: "SC DIEGO TBR", cod: 32631, qtd: 18 },
    { rca: "SC DIEGO TBR", cod: 51679, qtd: 26 },
    { rca: "SC DIONISIO CNH", cod: 828, qtd: 15 }, { rca: "SC DIONISIO CNH", cod: 4528, qtd: 36 },
    { rca: "SC DIONISIO CNH", cod: 4911, qtd: 37 }, { rca: "SC DIONISIO CNH", cod: 8397, qtd: 18 },
    { rca: "SC DIONISIO CNH", cod: 32631, qtd: 20 }, { rca: "SC DIONISIO CNH", cod: 50726, qtd: 25 },
    { rca: "SC DIONISIO CNH", cod: 51679, qtd: 15 }, { rca: "SC DIONISIO CNH", cod: 51924, qtd: 15 },
    { rca: "SC DIONISIO CNH", cod: 53275, qtd: 20 }, { rca: "SC DIONISIO CNH", cod: 53564, qtd: 15 },
    { rca: "SC DIONISIO CNH", cod: 536670, qtd: 13 }, { rca: "SC DIONISIO CNH", cod: 538811, qtd: 2 },
    { rca: "SC EDUARDO LGS", cod: 828, qtd: 15 }, { rca: "SC EDUARDO LGS", cod: 2217, qtd: 34 },
    { rca: "SC EDUARDO LGS", cod: 2218, qtd: 10 }, { rca: "SC EDUARDO LGS", cod: 3887, qtd: 2 },
    { rca: "SC EDUARDO LGS", cod: 3889, qtd: 2 }, { rca: "SC EDUARDO LGS", cod: 4528, qtd: 32 },
    { rca: "SC EDUARDO LGS", cod: 4911, qtd: 25 }, { rca: "SC EDUARDO LGS", cod: 8397, qtd: 18 },
    { rca: "SC EDUARDO LGS", cod: 50726, qtd: 25 }, { rca: "SC EDUARDO LGS", cod: 51679, qtd: 15 },
    { rca: "SC EDUARDO LGS", cod: 51924, qtd: 16 }, { rca: "SC EDUARDO LGS", cod: 53275, qtd: 20 },
    { rca: "SC EDUARDO LGS", cod: 53407, qtd: 15 }, { rca: "SC EDUARDO LGS", cod: 53564, qtd: 15 },
    { rca: "SC EDUARDO LGS", cod: 536670, qtd: 10 },
    { rca: "SC ELIESER TBR", cod: 2174, qtd: 12 }, { rca: "SC ELIESER TBR", cod: 2217, qtd: 10 },
    { rca: "SC ELIESER TBR", cod: 2218, qtd: 10 }, { rca: "SC ELIESER TBR", cod: 4528, qtd: 6 },
    { rca: "SC ELIESER TBR", cod: 4911, qtd: 31 }, { rca: "SC ELIESER TBR", cod: 50726, qtd: 25 },
    { rca: "SC ELIESER TBR", cod: 51679, qtd: 33 }, { rca: "SC ELIESER TBR", cod: 53275, qtd: 24 },
    { rca: "SC ELIESER TBR", cod: 53407, qtd: 6 }, { rca: "SC ELIESER TBR", cod: 53564, qtd: 15 },
    { rca: "SC ELIESER TBR", cod: 536670, qtd: 16 }, { rca: "SC ELIESER TBR", cod: 538811, qtd: 11 },
    { rca: "SC ELIESER TBR", cod: 539281, qtd: 1 },
    { rca: "SC EMERSON FLN", cod: 2174, qtd: 8 }, { rca: "SC EMERSON FLN", cod: 2217, qtd: 4 },
    { rca: "SC EMERSON FLN", cod: 4528, qtd: 30 }, { rca: "SC EMERSON FLN", cod: 4911, qtd: 33 },
    { rca: "SC EMERSON FLN", cod: 8397, qtd: 19 }, { rca: "SC EMERSON FLN", cod: 32631, qtd: 6 },
    { rca: "SC EMERSON FLN", cod: 50726, qtd: 25 }, { rca: "SC EMERSON FLN", cod: 53275, qtd: 26 },
    { rca: "SC EMERSON FLN", cod: 53407, qtd: 15 }, { rca: "SC EMERSON FLN", cod: 53564, qtd: 15 },
    { rca: "SC GILLIARD IMB", cod: 2174, qtd: 1 }, { rca: "SC GILLIARD IMB", cod: 4528, qtd: 30 },
    { rca: "SC GILLIARD IMB", cod: 4911, qtd: 26 }, { rca: "SC GILLIARD IMB", cod: 8397, qtd: 20 },
    { rca: "SC GILLIARD IMB", cod: 32631, qtd: 30 }, { rca: "SC GILLIARD IMB", cod: 50726, qtd: 25 },
    { rca: "SC GILLIARD IMB", cod: 51679, qtd: 24 }, { rca: "SC GILLIARD IMB", cod: 52212, qtd: 5 },
    { rca: "SC GILLIARD IMB", cod: 53407, qtd: 15 }, { rca: "SC GILLIARD IMB", cod: 53564, qtd: 15 },
    { rca: "SC GILLIARD IMB", cod: 536670, qtd: 10 }, { rca: "SC GILLIARD IMB", cod: 539281, qtd: 24 },
    { rca: "SC GUSTAVO URU", cod: 2174, qtd: 2 }, { rca: "SC GUSTAVO URU", cod: 4911, qtd: 16 },
    { rca: "SC GUSTAVO URU", cod: 8397, qtd: 4 }, { rca: "SC GUSTAVO URU", cod: 32631, qtd: 19 },
    { rca: "SC HERMES SJS", cod: 2217, qtd: 8 }, { rca: "SC HERMES SJS", cod: 53275, qtd: 15 },
    { rca: "SC HERMES SJS", cod: 53564, qtd: 2 },
    { rca: "SC LUANA BRU", cod: 2217, qtd: 12 }, { rca: "SC LUANA BRU", cod: 4911, qtd: 20 },
    { rca: "SC LUANA BRU", cod: 32631, qtd: 2 }, { rca: "SC LUANA BRU", cod: 539281, qtd: 6 },
    { rca: "SC MARCOS CHP", cod: 2174, qtd: 3 }, { rca: "SC MARCOS CHP", cod: 32631, qtd: 20 },
    { rca: "SC MARCOS CHP", cod: 50726, qtd: 25 }, { rca: "SC MARCOS CHP", cod: 51679, qtd: 15 },
    { rca: "SC MARCOS CHP", cod: 53275, qtd: 20 }, { rca: "SC MARCOS CHP", cod: 53564, qtd: 15 },
    { rca: "SC MARCOS CHP", cod: 536670, qtd: 2 }, { rca: "SC MARCOS CHP", cod: 538811, qtd: 10 },
    { rca: "SC PABLO ARA", cod: 4911, qtd: 15 }, { rca: "SC PABLO ARA", cod: 51679, qtd: 6 },
    { rca: "SC PABLO ARA", cod: 538811, qtd: 4 }, { rca: "SC PABLO ARA", cod: 539281, qtd: 12 },
    { rca: "SC SANTOS CRI", cod: 828, qtd: 15 }, { rca: "SC SANTOS CRI", cod: 4528, qtd: 20 },
    { rca: "SC SANTOS CRI", cod: 51679, qtd: 18 }, { rca: "SC SANTOS CRI", cod: 52212, qtd: 10 },
    { rca: "SC SANTOS CRI", cod: 53275, qtd: 20 }, { rca: "SC SANTOS CRI", cod: 53407, qtd: 19 },
    { rca: "SC SANTOS CRI", cod: 536670, qtd: 12 },
    { rca: "SC VITORIA JOI", cod: 8397, qtd: 6 },
  ],
};

const GER_COLORS = {
  "GVSC CAPITAL - MAICON": "#378ADD",
  "GVSC NORTE - JOSIEL":   "#1D9E75",
  "GVSC OESTE - EDUARDO":  "#D85A30",
};

function abbrev(n) { return n.length > 30 ? n.slice(0, 29) + "…" : n; }
function calcItens(rca, items, vendas) {
  return items.map(item => {
    const v = vendas.find(v => v.rca === rca && v.cod === item.cod);
    const vendido = v ? v.qtd : 0;
    return { ...item, vendido, atingiu: vendido >= item.meta };
  });
}
function calcPremio(itens, minItems, price) {
  const n = itens.filter(i => i.atingiu).length;
  return n >= minItems ? n * price : 0;
}

export default function App() {
  const [campaigns, setCampaigns] = useState(INITIAL_CAMPAIGNS);
  const [rcas, setRcas] = useState(INITIAL_RCAS);
  const [vendasByCamp, setVendasByCamp] = useState(INITIAL_VENDAS);
  const [selectedCamp, setSelectedCamp] = useState("Desafio Semanal 04/05 a 08/05");
  const [activeTab, setActiveTab] = useState("individual");
  const [search, setSearch] = useState("");
  const [filterGerente, setFilterGerente] = useState("");
  const [expanded, setExpanded] = useState({});
  const [uploadCamp, setUploadCamp] = useState("");
  const [uploadMsg, setUploadMsg] = useState("");
  const [newCampName, setNewCampName] = useState("");
  const [newMinItems, setNewMinItems] = useState(5);
  const [newPrice, setNewPrice] = useState(15);

  const camp = campaigns[selectedCamp];
  const items = camp?.items || [];
  const vendas = vendasByCamp[selectedCamp] || [];
  const minItems = camp?.minItems || 5;
  const pricePerItem = camp?.pricePerItem || 15;

  const gerenteMap = useMemo(() => {
    const m = {}; rcas.forEach(r => { m[r.nome] = r.gerente; }); return m;
  }, [rcas]);

  const rcaList = useMemo(() => {
    return [...new Set([...rcas.map(r => r.nome), ...vendas.map(v => v.rca)])].sort();
  }, [rcas, vendas]);

  const rcaData = useMemo(() => rcaList.map(rca => {
    const itens = calcItens(rca, items, vendas);
    const atingidos = itens.filter(i => i.atingiu).length;
    const premio = calcPremio(itens, minItems, pricePerItem);
    const totalVendidos = itens.reduce((a, b) => a + b.vendido, 0);
    return { rca, itens, atingidos, premio, totalVendidos };
  }), [rcaList, items, vendas, minItems, pricePerItem]);

  const filtered = useMemo(() => {
    let list = [...rcaData];
    if (search.trim()) list = list.filter(r => r.rca.toLowerCase().includes(search.toLowerCase()));
    if (filterGerente) list = list.filter(r => gerenteMap[r.rca] === filterGerente);
    return list.sort((a, b) => b.premio !== a.premio ? b.premio - a.premio : b.atingidos - a.atingidos).map(r => r.rca);
  }, [rcaData, search, filterGerente, gerenteMap]);

  const top5 = useMemo(() => {
    const by = {}; vendas.forEach(v => { by[v.cod] = (by[v.cod] || 0) + v.qtd; });
    return Object.entries(by).map(([cod, qtd]) => {
      const it = items.find(i => i.cod === Number(cod));
      return { cod: Number(cod), nome: it?.nome || `Cód ${cod}`, fabricante: it?.fabricante || "", qtd };
    }).sort((a, b) => b.qtd - a.qtd).slice(0, 5);
  }, [vendas, items]);

  const metaGeralData = useMemo(() => items.map(item => {
    const vendido = vendas.filter(v => v.cod === item.cod).reduce((a, v) => a + v.qtd, 0);
    const meta = item.meta * rcaList.length;
    return { ...item, vendido, meta, pct: meta > 0 ? Math.round((vendido / meta) * 100) : 0 };
  }), [items, vendas, rcaList]);

  const industrData = useMemo(() => {
    const by = {};
    items.forEach(item => {
      if (!by[item.fabricante]) by[item.fabricante] = { meta: 0, vendido: 0 };
      by[item.fabricante].meta += item.meta * rcaList.length;
      by[item.fabricante].vendido += vendas.filter(v => v.cod === item.cod).reduce((a, v) => a + v.qtd, 0);
    });
    return Object.entries(by).map(([name, d]) => ({ name, Meta: d.meta, Venda: d.vendido }));
  }, [items, vendas, rcaList]);

  const gerenteData = useMemo(() => {
    return [...new Set(rcas.map(r => r.gerente))].map(ger => {
      const myRcas = rcaData.filter(r => gerenteMap[r.rca] === ger);
      return {
        gerente: ger, label: ger.split(" - ")[1] || ger,
        totalItens: myRcas.reduce((a, r) => a + r.atingidos, 0),
        totalVendas: myRcas.reduce((a, r) => a + r.totalVendidos, 0),
        bateram: myRcas.filter(r => r.premio > 0).length,
        totalPremio: myRcas.reduce((a, r) => a + r.premio, 0),
        totalRcas: myRcas.length,
      };
    });
  }, [rcaData, gerenteMap, rcas]);

  const progressData = useMemo(() => {
    const total = rcaList.length;
    return {
      total,
      bateram: rcaData.filter(r => r.atingidos >= minItems).length,
      parcial: rcaData.filter(r => r.atingidos > 0 && r.atingidos < minItems).length,
      zero: rcaData.filter(r => r.atingidos === 0).length,
      totalItensAting: rcaData.reduce((a, r) => a + r.atingidos, 0),
      totalItensPos: items.length * total,
    };
  }, [rcaData, minItems, rcaList, items]);

  const totalPremio = rcaData.reduce((a, r) => a + r.premio, 0);
  const totalBateram = rcaData.filter(r => r.atingidos >= minItems).length;
  const gerentesUniq = [...new Set(rcas.map(r => r.gerente))];

  const handleUploadCampanha = useCallback((e) => {
    const file = e.target.files[0]; if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb = XLSX.read(ev.target.result, { type: "array" });
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1 });
        let hi = rows.findIndex(r => r.some(c => String(c).toLowerCase().includes("prod")));
        if (hi === -1) hi = 0;
        const newItems = rows.slice(hi + 1).filter(r => r[0]).map(r => ({
          cod: Number(r[0]), nome: String(r[1] || ""), fabricante: String(r[2] || ""), meta: Number(r[4] || r[3] || 0),
        })).filter(i => i.cod && i.meta);
        const name = newCampName || `Campanha ${Object.keys(campaigns).length + 1}`;
        setCampaigns(prev => ({ ...prev, [name]: { label: name, minItems: Number(newMinItems), pricePerItem: Number(newPrice), items: newItems } }));
        setSelectedCamp(name);
        setUploadMsg(`✓ Campanha "${name}" carregada com ${newItems.length} itens.`);
      } catch { setUploadMsg("Erro ao ler arquivo da campanha."); }
    };
    reader.readAsArrayBuffer(file);
  }, [campaigns, newCampName, newMinItems, newPrice]);

  const handleUploadRCAs = useCallback((e) => {
    const file = e.target.files[0]; if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb = XLSX.read(ev.target.result, { type: "array" });
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1 });
        let hi = rows.findIndex(r => r.some(c => String(c).toLowerCase().includes("rca") || String(c).toLowerCase().includes("gerente") || String(c).toLowerCase().includes("superv")));
        if (hi === -1) hi = 0;
        const newRcas = rows.slice(hi + 1).filter(r => r[0] && r[1]).map(r => ({ gerente: String(r[0]), nome: String(r[1]) }));
        setRcas(newRcas);
        setUploadMsg(`✓ ${newRcas.length} RCAs carregados.`);
      } catch { setUploadMsg("Erro ao ler arquivo de RCAs."); }
    };
    reader.readAsArrayBuffer(file);
  }, []);

  const handleUploadVendas = useCallback((e) => {
    const file = e.target.files[0];
    if (!file || !uploadCamp) { setUploadMsg("Selecione a campanha antes de enviar as vendas."); return; }
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb = XLSX.read(ev.target.result, { type: "array" });
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1 });
        let hi = rows.findIndex(r => r.some(c => String(c).toLowerCase().includes("rca")));
        if (hi === -1) hi = 0;
        const newVendas = rows.slice(hi + 1).filter(r => r[0] && r[1]).map(r => ({
          rca: String(r[0]).trim(), cod: Number(r[1]), qtd: Number(r[2] || 0),
        })).filter(v => v.rca && v.cod);
        setVendasByCamp(prev => ({ ...prev, [uploadCamp]: newVendas }));
        setUploadMsg(`✓ ${newVendas.length} registros carregados para "${uploadCamp}".`);
      } catch { setUploadMsg("Erro ao ler arquivo de vendas."); }
    };
    reader.readAsArrayBuffer(file);
  }, [uploadCamp]);

  const TABS = [
    { id: "individual", label: "Individual por RCA", icon: "ti-user" },
    { id: "geral",      label: "Meta Geral",          icon: "ti-target" },
    { id: "graficos",   label: "Gráficos",             icon: "ti-chart-bar" },
    { id: "upload",     label: "Upload de Dados",      icon: "ti-upload" },
  ];

  const S = {
    card: { background: "#fff", border: "0.5px solid #E2E8F0", borderRadius: 12, padding: "16px 18px" },
    label: { fontSize: 11, color: "#8A96A8", marginBottom: 3 },
    section: { fontSize: 13, fontWeight: 600, color: "#1A2035", marginBottom: 14, display: "flex", alignItems: "center", gap: 7 },
  };

  return (
    <div style={{ fontFamily: "system-ui, sans-serif", background: "#F4F6FA", minHeight: "100vh", paddingBottom: 48 }}>
      <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@tabler/icons-webfont@latest/tabler-icons.min.css" />

      {/* Header */}
      <div style={{ background: "#fff", borderBottom: "0.5px solid #E2E8F0", padding: "14px 24px", display: "flex", alignItems: "center", gap: 14, flexWrap: "wrap" }}>
        <div style={{ width: 34, height: 34, borderRadius: 9, background: "#EBF5FF", display: "flex", alignItems: "center", justifyContent: "center" }}>
          <i className="ti ti-trophy" style={{ fontSize: 17, color: "#378ADD" }} aria-hidden="true" />
        </div>
        <div>
          <div style={{ fontSize: 14, fontWeight: 600, color: "#1A2035" }}>Dashboard de Campanhas</div>
          <div style={{ fontSize: 11, color: "#8A96A8" }}>Apuração e resultados</div>
        </div>
        <div style={{ flex: 1 }} />
        <div style={{ display: "flex", alignItems: "center", gap: 7 }}>
          <i className="ti ti-calendar-week" style={{ fontSize: 15, color: "#8A96A8" }} aria-hidden="true" />
          <select value={selectedCamp} onChange={e => setSelectedCamp(e.target.value)}
            style={{ fontSize: 13, fontWeight: 500, color: "#1A2035", border: "0.5px solid #CBD5E1", borderRadius: 8, padding: "6px 10px", background: "#F8FAFC", cursor: "pointer" }}>
            {Object.keys(campaigns).map(k => <option key={k} value={k}>{k}</option>)}
          </select>
        </div>
      </div>

      {/* KPI strip */}
      <div style={{ padding: "16px 24px 0", display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(150px, 1fr))", gap: 10 }}>
        {[
          { label: "Total RCAs",        value: rcaList.length,                          icon: "ti-users",          color: "#378ADD", bg: "#EBF5FF" },
          { label: "Bateram a meta",    value: totalBateram,                             icon: "ti-trophy",         color: "#1D9E75", bg: "#E6F7F0" },
          { label: "Itens campanha",    value: items.length,                             icon: "ti-clipboard-list", color: "#7F77DD", bg: "#F0EFFD" },
          { label: "Mín. p/ prêmio",   value: minItems,                                 icon: "ti-star",           color: "#BA7517", bg: "#FEF6EA" },
          { label: "Prêmio por item",   value: `R$ ${pricePerItem}`,                     icon: "ti-coin",           color: "#D85A30", bg: "#FEF0EA" },
          { label: "Total a pagar",     value: `R$ ${totalPremio.toLocaleString("pt-BR")}`, icon: "ti-cash",      color: "#1D9E75", bg: "#E6F7F0" },
        ].map((c, i) => (
          <div key={i} style={{ background: "#fff", border: "0.5px solid #E2E8F0", borderRadius: 10, padding: "12px 14px", display: "flex", gap: 10, alignItems: "center" }}>
            <div style={{ width: 32, height: 32, borderRadius: 8, background: c.bg, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
              <i className={`ti ${c.icon}`} style={{ fontSize: 16, color: c.color }} aria-hidden="true" />
            </div>
            <div>
              <div style={{ fontSize: 10, color: "#8A96A8", marginBottom: 1 }}>{c.label}</div>
              <div style={{ fontSize: 16, fontWeight: 600, color: "#1A2035" }}>{c.value}</div>
            </div>
          </div>
        ))}
      </div>

      {/* Tabs */}
      <div style={{ padding: "16px 24px 0", display: "flex", gap: 2 }}>
        {TABS.map(t => (
          <button key={t.id} onClick={() => setActiveTab(t.id)} style={{
            display: "flex", alignItems: "center", gap: 6, padding: "8px 14px",
            border: "none", borderRadius: "8px 8px 0 0", cursor: "pointer",
            background: activeTab === t.id ? "#fff" : "transparent",
            borderBottom: activeTab === t.id ? "2px solid #378ADD" : "2px solid transparent",
            color: activeTab === t.id ? "#378ADD" : "#8A96A8",
            fontWeight: activeTab === t.id ? 600 : 400, fontSize: 12,
          }}>
            <i className={`ti ${t.icon}`} style={{ fontSize: 14 }} aria-hidden="true" />
            {t.label}
          </button>
        ))}
      </div>
      <div style={{ borderTop: "0.5px solid #E2E8F0", margin: "0 24px" }} />

      <div style={{ padding: "20px 24px" }}>

        {/* ── ABA: Individual ── */}
        {activeTab === "individual" && (
          <div>
            <div style={{ display: "flex", gap: 10, marginBottom: 16, flexWrap: "wrap", alignItems: "center" }}>
              <div style={{ position: "relative", flex: 1, minWidth: 200 }}>
                <i className="ti ti-search" style={{ position: "absolute", left: 10, top: "50%", transform: "translateY(-50%)", fontSize: 14, color: "#8A96A8" }} aria-hidden="true" />
                <input type="text" placeholder="Pesquisar RCA..." value={search} onChange={e => setSearch(e.target.value)}
                  style={{ width: "100%", paddingLeft: 32, paddingRight: 10, height: 36, border: "0.5px solid #CBD5E1", borderRadius: 8, fontSize: 12, color: "#1A2035", background: "#fff", boxSizing: "border-box" }} />
              </div>
              <select value={filterGerente} onChange={e => setFilterGerente(e.target.value)}
                style={{ height: 36, border: "0.5px solid #CBD5E1", borderRadius: 8, fontSize: 12, color: filterGerente ? "#1A2035" : "#8A96A8", background: "#fff", padding: "0 10px", cursor: "pointer" }}>
                <option value="">Todos os gerentes</option>
                {gerentesUniq.map(g => <option key={g} value={g}>{g.split(" - ")[1] || g}</option>)}
              </select>
              <span style={{ fontSize: 11, color: "#8A96A8" }}>{filtered.length}/{rcaList.length} RCAs</span>
            </div>

            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(330px, 1fr))", gap: 14 }}>
              {filtered.map(rca => {
                const d = rcaData.find(r => r.rca === rca); if (!d) return null;
                const bateu = d.atingidos >= minItems;
                const ger = gerenteMap[rca];
                const gerLabel = ger ? ger.split(" - ")[1] || ger : "";
                const gerColor = GER_COLORS[ger] || "#8A96A8";
                const isOpen = !!expanded[rca];
                return (
                  <div key={rca} style={{ background: "#fff", border: `0.5px solid ${bateu ? "#A3D9BE" : "#E2E8F0"}`, borderRadius: 12, overflow: "hidden" }}>
                    <button onClick={() => setExpanded(p => ({ ...p, [rca]: !p[rca] }))}
                      style={{ width: "100%", padding: "11px 14px", background: bateu ? "#F0FBF6" : "#F8F9FB", display: "flex", justifyContent: "space-between", alignItems: "center", border: "none", borderBottom: isOpen ? "0.5px solid #E2E8F0" : "none", cursor: "pointer" }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 9 }}>
                        <div style={{ width: 28, height: 28, borderRadius: 7, background: bateu ? "#D1F0E3" : "#EBF5FF", display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                          <i className="ti ti-user" style={{ fontSize: 14, color: bateu ? "#1D9E75" : "#378ADD" }} aria-hidden="true" />
                        </div>
                        <div style={{ textAlign: "left" }}>
                          <div style={{ fontWeight: 600, fontSize: 12, color: "#1A2035" }}>{rca}</div>
                          {gerLabel && (
                            <div style={{ fontSize: 10, display: "flex", alignItems: "center", gap: 4, marginTop: 1 }}>
                              <span style={{ width: 6, height: 6, borderRadius: "50%", background: gerColor, display: "inline-block" }} />
                              <span style={{ color: gerColor, fontWeight: 500 }}>{gerLabel}</span>
                            </div>
                          )}
                        </div>
                      </div>
                      <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                        <span style={{ fontSize: 10, padding: "2px 7px", borderRadius: 5, background: bateu ? "#D1F0E3" : "#FFF4E0", color: bateu ? "#0F6E56" : "#8B5E00", fontWeight: 500 }}>
                          {d.atingidos}/{items.length} itens
                        </span>
                        {d.premio > 0 && (
                          <span style={{ fontSize: 10, padding: "2px 7px", borderRadius: 5, background: "#EBF5FF", color: "#185FA5", fontWeight: 500 }}>R$ {d.premio}</span>
                        )}
                        <i className={`ti ${isOpen ? "ti-chevron-up" : "ti-chevron-down"}`} style={{ fontSize: 13, color: "#8A96A8" }} aria-hidden="true" />
                      </div>
                    </button>
                    {isOpen && (
                      <div style={{ padding: "8px 14px 12px" }}>
                        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11 }}>
                          <thead>
                            <tr>
                              <th style={{ textAlign: "left", color: "#8A96A8", fontWeight: 500, padding: "3px 0", borderBottom: "0.5px solid #F1F4F8" }}>Produto</th>
                              <th style={{ textAlign: "center", color: "#8A96A8", fontWeight: 500, padding: "3px 4px", borderBottom: "0.5px solid #F1F4F8" }}>Venda</th>
                              <th style={{ textAlign: "center", color: "#8A96A8", fontWeight: 500, padding: "3px 4px", borderBottom: "0.5px solid #F1F4F8" }}>Meta</th>
                              <th style={{ textAlign: "center", color: "#8A96A8", fontWeight: 500, padding: "3px 0", borderBottom: "0.5px solid #F1F4F8" }}></th>
                            </tr>
                          </thead>
                          <tbody>
                            {d.itens.map(item => (
                              <tr key={item.cod} style={{ background: item.atingiu ? "#F6FDF9" : "transparent" }}>
                                <td style={{ padding: "4px 0", color: "#374151", maxWidth: 190, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={item.nome}>
                                  <span style={{ fontSize: 9, color: "#8A96A8", marginRight: 3, fontWeight: 500 }}>{item.fabricante.split(" ")[0]}</span>
                                  {abbrev(item.nome)}
                                </td>
                                <td style={{ textAlign: "center", padding: "4px", fontWeight: 600, color: item.atingiu ? "#1D9E75" : item.vendido > 0 ? "#BA7517" : "#CBD5E1" }}>{item.vendido}</td>
                                <td style={{ textAlign: "center", padding: "4px", color: "#8A96A8" }}>{item.meta}</td>
                                <td style={{ textAlign: "center", padding: "4px 0" }}>
                                  {item.atingiu
                                    ? <i className="ti ti-circle-check-filled" style={{ fontSize: 13, color: "#1D9E75" }} aria-hidden="true" />
                                    : item.vendido > 0
                                      ? <i className="ti ti-circle-half-2" style={{ fontSize: 13, color: "#BA7517" }} aria-hidden="true" />
                                      : <i className="ti ti-circle" style={{ fontSize: 13, color: "#CBD5E1" }} aria-hidden="true" />}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {/* ── ABA: Meta Geral ── */}
        {activeTab === "geral" && (
          <div>
            <div style={{ marginBottom: 24 }}>
              <div style={S.section}><i className="ti ti-medal" style={{ fontSize: 15, color: "#BA7517" }} aria-hidden="true" />Top 5 itens mais vendidos</div>
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(190px, 1fr))", gap: 10 }}>
                {top5.map((item, i) => (
                  <div key={item.cod} style={{ ...S.card, display: "flex", gap: 10, alignItems: "center", padding: "10px 14px" }}>
                    <div style={{ width: 26, height: 26, borderRadius: 7, background: i === 0 ? "#FEF6EA" : "#F8F9FB", display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 700, fontSize: 12, color: i === 0 ? "#BA7517" : "#888", flexShrink: 0 }}>{i + 1}</div>
                    <div style={{ flex: 1, minWidth: 0 }}>
                      <div style={{ fontSize: 11, fontWeight: 500, color: "#374151", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={item.nome}>{abbrev(item.nome)}</div>
                      <div style={{ fontSize: 10, color: "#8A96A8" }}>{item.fabricante}</div>
                    </div>
                    <div style={{ fontSize: 15, fontWeight: 700, color: "#378ADD", flexShrink: 0 }}>{item.qtd}</div>
                  </div>
                ))}
              </div>
            </div>
            <div style={S.section}><i className="ti ti-list-check" style={{ fontSize: 15, color: "#378ADD" }} aria-hidden="true" />Venda vs meta — todos os itens</div>
            <div style={{ ...S.card, padding: 0, overflow: "hidden" }}>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                <thead>
                  <tr style={{ background: "#F8F9FB" }}>
                    {["Produto", "Fabricante", "Meta total", "Vendido", "Progresso", "%"].map((h, i) => (
                      <th key={i} style={{ padding: "9px 14px", textAlign: i > 1 ? "center" : "left", fontWeight: 600, color: "#8A96A8", borderBottom: "0.5px solid #E2E8F0" }}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {metaGeralData.map((item, i) => (
                    <tr key={i} style={{ borderBottom: "0.5px solid #F1F4F8" }}>
                      <td style={{ padding: "8px 14px", color: "#374151", maxWidth: 200, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={item.nome}>{abbrev(item.nome)}</td>
                      <td style={{ padding: "8px 14px", textAlign: "center" }}>
                        <span style={{ fontSize: 10, padding: "2px 6px", borderRadius: 4, background: "#F0EFFD", color: "#534AB7", fontWeight: 500 }}>{item.fabricante.split(" ")[0]}</span>
                      </td>
                      <td style={{ padding: "8px 14px", textAlign: "center", color: "#8A96A8" }}>{item.meta}</td>
                      <td style={{ padding: "8px 14px", textAlign: "center", fontWeight: 600, color: item.vendido >= item.meta ? "#1D9E75" : item.vendido > 0 ? "#BA7517" : "#CBD5E1" }}>{item.vendido}</td>
                      <td style={{ padding: "8px 14px", minWidth: 100 }}>
                        <div style={{ height: 5, background: "#F1F4F8", borderRadius: 3 }}>
                          <div style={{ height: "100%", width: `${Math.min(item.pct, 100)}%`, background: item.pct >= 100 ? "#1D9E75" : item.pct > 50 ? "#378ADD" : "#BA7517", borderRadius: 3 }} />
                        </div>
                      </td>
                      <td style={{ padding: "8px 14px", textAlign: "center", fontWeight: 600, fontSize: 11, color: item.pct >= 100 ? "#1D9E75" : item.pct > 50 ? "#378ADD" : "#BA7517" }}>{item.pct}%</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* ── ABA: Gráficos ── */}
        {activeTab === "graficos" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 18 }}>

            {/* Comparativo gerentes — cards */}
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(210px, 1fr))", gap: 12 }}>
              {gerenteData.map(g => (
                <div key={g.gerente} style={{ ...S.card }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 7, marginBottom: 12 }}>
                    <span style={{ width: 8, height: 8, borderRadius: "50%", background: GER_COLORS[g.gerente] || "#8A96A8", display: "inline-block", flexShrink: 0 }} />
                    <span style={{ fontSize: 13, fontWeight: 600, color: "#1A2035" }}>{g.label}</span>
                  </div>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
                    {[
                      { label: "RCAs",         val: g.totalRcas,                              color: "#8A96A8" },
                      { label: "Premiados",     val: g.bateram,                                color: GER_COLORS[g.gerente] || "#8A96A8" },
                      { label: "Itens ating.",  val: g.totalItens,                             color: "#374151" },
                      { label: "Total prêmio",  val: `R$ ${g.totalPremio.toLocaleString("pt-BR")}`, color: "#1D9E75" },
                    ].map((m, i) => (
                      <div key={i} style={{ background: "#F8F9FB", borderRadius: 8, padding: "8px 10px" }}>
                        <div style={{ fontSize: 10, color: "#8A96A8", marginBottom: 2 }}>{m.label}</div>
                        <div style={{ fontSize: 14, fontWeight: 600, color: m.color }}>{m.val}</div>
                      </div>
                    ))}
                  </div>
                </div>
              ))}
            </div>

            {/* Gráfico comparativo gerentes */}
            <div style={S.card}>
              <div style={S.section}>
                <i className="ti ti-users-group" style={{ fontSize: 15, color: "#378ADD" }} aria-hidden="true" />
                Comparativo entre gerentes
              </div>
              <div style={{ display: "flex", gap: 14, marginBottom: 12, flexWrap: "wrap" }}>
                {[["#378ADD","Itens atingidos"],["#1D9E75","RCAs premiados"],["#E2E8F0","Total RCAs"]].map(([c,l],i) => (
                  <span key={i} style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 11, color: "#8A96A8" }}>
                    <span style={{ width: 10, height: 10, borderRadius: 2, background: c, display: "inline-block" }} />{l}
                  </span>
                ))}
              </div>
              <div style={{ position: "relative", width: "100%", height: 200 }}>
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={gerenteData} margin={{ left: 0, right: 10, top: 4, bottom: 4 }}>
                    <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#F1F4F8" />
                    <XAxis dataKey="label" tick={{ fontSize: 11, fill: "#374151" }} />
                    <YAxis tick={{ fontSize: 10, fill: "#8A96A8" }} />
                    <Tooltip contentStyle={{ fontSize: 11, borderRadius: 8, border: "0.5px solid #E2E8F0" }} />
                    <Bar dataKey="totalItens" name="Itens atingidos" fill="#378ADD" radius={[4,4,0,0]} barSize={26} />
                    <Bar dataKey="bateram"    name="RCAs premiados"  fill="#1D9E75" radius={[4,4,0,0]} barSize={26} />
                    <Bar dataKey="totalRcas"  name="Total RCAs"      fill="#E2E8F0" radius={[4,4,0,0]} barSize={26} />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>

            {/* Linha 2: indústria + progresso */}
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(300px, 1fr))", gap: 18 }}>
              {/* Venda vs Meta por indústria */}
              <div style={S.card}>
                <div style={S.section}><i className="ti ti-building-factory-2" style={{ fontSize: 15, color: "#7F77DD" }} aria-hidden="true" />Venda vs meta por indústria</div>
                <div style={{ display: "flex", gap: 12, marginBottom: 10 }}>
                  {[["#E2E8F0","Meta"],["#378ADD","Vendido"]].map(([c,l],i)=>(
                    <span key={i} style={{ display:"flex",alignItems:"center",gap:4,fontSize:11,color:"#8A96A8" }}>
                      <span style={{width:10,height:10,borderRadius:2,background:c,display:"inline-block"}} />{l}
                    </span>
                  ))}
                </div>
                <div style={{ position: "relative", width: "100%", height: industrData.length * 52 + 40 }}>
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={industrData} layout="vertical" margin={{ left: 0, right: 16, top: 4, bottom: 4 }}>
                      <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#F1F4F8" />
                      <XAxis type="number" tick={{ fontSize: 10, fill: "#8A96A8" }} />
                      <YAxis type="category" dataKey="name" width={100} tick={{ fontSize: 10, fill: "#374151" }} />
                      <Tooltip contentStyle={{ fontSize: 11, borderRadius: 8, border: "0.5px solid #E2E8F0" }} formatter={(v,n) => [v, n === "Meta" ? "Meta Total" : "Vendido"]} />
                      <Bar dataKey="Meta"  fill="#E2E8F0" radius={[0,3,3,0]} barSize={11} />
                      <Bar dataKey="Venda" fill="#378ADD" radius={[0,3,3,0]} barSize={11} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>

              {/* Progresso da campanha */}
              <div style={S.card}>
                <div style={S.section}><i className="ti ti-progress" style={{ fontSize: 15, color: "#1D9E75" }} aria-hidden="true" />Progresso da campanha</div>
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8, marginBottom: 18 }}>
                  {[
                    { label: "Bateram meta", val: progressData.bateram, color: "#1D9E75", bg: "#E6F7F0" },
                    { label: "Parcial",      val: progressData.parcial, color: "#BA7517", bg: "#FEF6EA" },
                    { label: "Sem venda",    val: progressData.zero,    color: "#CBD5E1", bg: "#F8F9FB" },
                  ].map((c, i) => (
                    <div key={i} style={{ textAlign: "center", background: c.bg, borderRadius: 9, padding: "10px 6px" }}>
                      <div style={{ fontSize: 20, fontWeight: 700, color: c.color }}>{c.val}</div>
                      <div style={{ fontSize: 10, color: "#8A96A8", marginTop: 2 }}>{c.label}</div>
                    </div>
                  ))}
                </div>
                {[
                  { label: "RCAs que bateram a meta", val: `${progressData.bateram}/${progressData.total}`, pct: progressData.total > 0 ? Math.round((progressData.bateram/progressData.total)*100) : 0, color: "#1D9E75" },
                  { label: "Itens atingidos (total)",  val: `${progressData.totalItensAting}/${progressData.totalItensPos}`, pct: progressData.totalItensPos > 0 ? Math.round((progressData.totalItensAting/progressData.totalItensPos)*100) : 0, color: "#378ADD" },
                ].map((p, i) => (
                  <div key={i} style={{ marginBottom: 14 }}>
                    <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, color: "#8A96A8", marginBottom: 4 }}>
                      <span>{p.label}</span><span style={{ fontWeight: 600, color: p.color }}>{p.val}</span>
                    </div>
                    <div style={{ height: 8, background: "#F1F4F8", borderRadius: 5 }}>
                      <div style={{ height: "100%", width: `${p.pct}%`, background: p.color, borderRadius: 5 }} />
                    </div>
                  </div>
                ))}
                <div style={{ marginTop: 16 }}>
                  <div style={{ fontSize: 11, fontWeight: 600, color: "#8A96A8", marginBottom: 8 }}>Ranking de RCAs</div>
                  {[...rcaData].sort((a,b)=>b.atingidos-a.atingidos).slice(0,8).map((r,i)=>(
                    <div key={r.rca} style={{ display:"flex",alignItems:"center",gap:7,marginBottom:5 }}>
                      <span style={{ fontSize:10,color:"#8A96A8",width:12 }}>{i+1}</span>
                      <span style={{ fontSize:11,color:"#374151",flex:1,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap" }}>{r.rca}</span>
                      <div style={{ width:55,height:4,background:"#F1F4F8",borderRadius:3 }}>
                        <div style={{ height:"100%",width:`${items.length>0?Math.round((r.atingidos/items.length)*100):0}%`,background:r.atingidos>=minItems?"#1D9E75":"#378ADD",borderRadius:3 }} />
                      </div>
                      <span style={{ fontSize:11,fontWeight:600,color:r.atingidos>=minItems?"#1D9E75":"#374151",width:28,textAlign:"right" }}>{r.atingidos}</span>
                    </div>
                  ))}
                </div>
              </div>
            </div>
          </div>
        )}

        {/* ── ABA: Upload ── */}
        {activeTab === "upload" && (
          <div style={{ maxWidth: 660 }}>
            {uploadMsg && (
              <div style={{ background: uploadMsg.startsWith("✓") ? "#E6F7F0" : "#FEECEC", border: `0.5px solid ${uploadMsg.startsWith("✓") ? "#A3D9BE" : "#FBBEBE"}`, borderRadius: 8, padding: "9px 14px", fontSize: 12, color: uploadMsg.startsWith("✓") ? "#0F6E56" : "#9B1C1C", marginBottom: 16, display: "flex", alignItems: "center", gap: 7 }}>
                <i className={`ti ${uploadMsg.startsWith("✓") ? "ti-circle-check" : "ti-alert-circle"}`} style={{ fontSize: 14 }} aria-hidden="true" />
                {uploadMsg}
              </div>
            )}
            {[
              {
                num: "1", icon: "ti-table-import", color: "#7F77DD", bg: "#F0EFFD", border: "#AFA9EC",
                title: "Upload da tabela da campanha (itens + metas)",
                extra: (
                  <div style={{ display: "grid", gridTemplateColumns: "1fr auto auto", gap: 10, marginBottom: 12 }}>
                    <div>
                      <div style={S.label}>Nome da campanha</div>
                      <input type="text" placeholder="Ex: Desafio Semanal 12/05..." value={newCampName} onChange={e => setNewCampName(e.target.value)}
                        style={{ width: "100%", padding: "6px 9px", border: "0.5px solid #CBD5E1", borderRadius: 7, fontSize: 12, boxSizing: "border-box" }} />
                    </div>
                    <div>
                      <div style={S.label}>Mín. itens</div>
                      <input type="number" value={newMinItems} onChange={e => setNewMinItems(e.target.value)} style={{ width: 65, padding: "6px 9px", border: "0.5px solid #CBD5E1", borderRadius: 7, fontSize: 12 }} />
                    </div>
                    <div>
                      <div style={S.label}>R$ por item</div>
                      <input type="number" value={newPrice} onChange={e => setNewPrice(e.target.value)} style={{ width: 75, padding: "6px 9px", border: "0.5px solid #CBD5E1", borderRadius: 7, fontSize: 12 }} />
                    </div>
                  </div>
                ),
                hint: "Formato: Cód. Prod. | Produto | Fabricante | Preço | Meta (por RCA)",
                onChange: handleUploadCampanha,
              },
              {
                num: "2", icon: "ti-users", color: "#185FA5", bg: "#EBF5FF", border: "#85B7EB",
                title: "Upload de participantes (RCAs)",
                hint: "Formato: Gerente | RCA",
                onChange: handleUploadRCAs,
              },
              {
                num: "3", icon: "ti-receipt-2", color: "#993C1D", bg: "#FEF0EA", border: "#F0997B",
                title: "Upload de vendas",
                extra: (
                  <div style={{ marginBottom: 10 }}>
                    <div style={{ fontSize: 11, color: "#8A96A8", marginBottom: 4, display: "flex", alignItems: "center", gap: 4 }}>
                      <i className="ti ti-alert-circle" style={{ fontSize: 12, color: "#BA7517" }} aria-hidden="true" />
                      Selecione a campanha correspondente
                    </div>
                    <select value={uploadCamp} onChange={e => setUploadCamp(e.target.value)}
                      style={{ width: "100%", padding: "7px 10px", border: "0.5px solid #CBD5E1", borderRadius: 8, fontSize: 12, background: "#FFFDF4", color: uploadCamp ? "#1A2035" : "#8A96A8", boxSizing: "border-box" }}>
                      <option value="">-- Selecione a campanha --</option>
                      {Object.keys(campaigns).map(k => <option key={k} value={k}>{k}</option>)}
                    </select>
                  </div>
                ),
                hint: "Formato: RCA | Código do Produto | Quantidade",
                onChange: handleUploadVendas,
                disabled: !uploadCamp,
              },
            ].map((blk, i) => (
              <div key={i} style={{ ...S.card, marginBottom: 12 }}>
                <div style={{ ...S.section, marginBottom: 12 }}>
                  <i className={`ti ${blk.icon}`} style={{ fontSize: 15, color: blk.color }} aria-hidden="true" />
                  {blk.num}. {blk.title}
                </div>
                {blk.extra}
                <label style={{ display: "inline-flex", alignItems: "center", gap: 6, background: blk.bg, color: blk.color, padding: "7px 14px", borderRadius: 8, fontSize: 12, fontWeight: 500, cursor: blk.disabled ? "not-allowed" : "pointer", border: `0.5px solid ${blk.border}`, opacity: blk.disabled ? 0.5 : 1 }}>
                  <i className="ti ti-upload" style={{ fontSize: 13 }} aria-hidden="true" />
                  Selecionar arquivo (.xlsx)
                  <input type="file" accept=".xlsx,.xls" onChange={blk.onChange} style={{ display: "none" }} disabled={!!blk.disabled} />
                </label>
                <div style={{ fontSize: 10, color: "#8A96A8", marginTop: 6 }}>{blk.hint}</div>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}
