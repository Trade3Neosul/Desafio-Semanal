
import { useState, useMemo, useRef, useCallback } from "react";
import * as XLSX from "xlsx";
import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, Cell, RadialBarChart, RadialBar } from "recharts";

const INITIAL_CAMPAIGNS = {
  "Desafio Semanal 04/05 a 08/05": {
    label: "Desafio Semanal 04/05 a 08/05",
    minItems: 5,
    pricePerItem: 15,
    items: [
      { cod: 53564, nome: "NASONEW SPRAY 50ML", fabricante: "AIRELA", meta: 15 },
      { cod: 53407, nome: "GUACOFLUS 100ML (MIKANIA GLOM)", fabricante: "AIRELA", meta: 15 },
      { cod: 53275, nome: "ABERALGINA 500MG/ML GTS 20ML (DIPIRONA)", fabricante: "AIRELA", meta: 20 },
      { cod: 4911, nome: "GA SIMETICONA 75MG/ML GTS 10ML LUFTAL", fabricante: "AIRELA", meta: 25 },
      { cod: 2217, nome: "FRALDA AD SAFETY REG G 7UN", fabricante: "CCM", meta: 10 },
      { cod: 2218, nome: "FRALDA AD SAFETY REG EG 7UN", fabricante: "CCM", meta: 10 },
      { cod: 2174, nome: "MILMUNE CONCENTRADO 30CPR", fabricante: "ECOFITUS", meta: 8 },
      { cod: 539281, nome: "ECOFLUX PO 600MG 16UN LARANJA (ACETILCISTEINA)", fabricante: "ECOFITUS", meta: 10 },
      { cod: 538811, nome: "MELATOMAX GOTAS 30ML (MELATONINA)", fabricante: "ECOFITUS", meta: 10 },
      { cod: 3887, nome: "HELYDRA 500ML SBR FRUTAS VERMELHAS", fabricante: "ECOFITUS", meta: 15 },
      { cod: 3889, nome: "HELYDRA 500ML SBR TANGERINA", fabricante: "ECOFITUS", meta: 15 },
      { cod: 536670, nome: "NARIDRIN 12HS GTS 30ML (NAFAZOLINA+MEDIPI+DEXPANTO)", fabricante: "EMS MARCAS", meta: 10 },
      { cod: 50726, nome: "GG ANLODIPINO 5MG 30CPR NORVASC FP", fabricante: "GEOLAB-GEN", meta: 25 },
      { cod: 828, nome: "BECLONATO INJ 1AMP C/SER (DIPRO.FOSF.BET)", fabricante: "NEO QUIMICA (FARMA-SMART)", meta: 15 },
      { cod: 52212, nome: "GT CLOPIDOGREL 75MG 30CPR PLAVIX", fabricante: "TEUTO-GEN", meta: 10 },
      { cod: 51924, nome: "*GT CARBAMAZEPINA 200MG 30CPR TEGRETOL", fabricante: "TEUTO-GEN", meta: 15 },
      { cod: 4528, nome: "GT FUROSEMIDA 40MG 30CPR LASIX FP", fabricante: "TEUTO-GEN", meta: 20 },
      { cod: 32631, nome: "GT CETOPROFENO GTS 20ML PROFENID", fabricante: "TEUTO-GEN", meta: 20 },
      { cod: 8397, nome: "FERRONIL 40MG 50DRG (SULFATO FERROSO)", fabricante: "TEUTO-SIM", meta: 15 },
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
  { gerente: "GVSC NORTE - JOSIEL", nome: "SC ADELBERT BLU" },
  { gerente: "GVSC NORTE - JOSIEL", nome: "SC DANIEL RSU" },
  { gerente: "GVSC NORTE - JOSIEL", nome: "SC ANDRE CBR" },
  { gerente: "GVSC NORTE - JOSIEL", nome: "SC LINDOMAR JRG" },
  { gerente: "GVSC NORTE - JOSIEL", nome: "SC LUANA BRU" },
  { gerente: "GVSC NORTE - JOSIEL", nome: "SC VITORIA JOI" },
  { gerente: "GVSC NORTE - JOSIEL", nome: "SC PATRICK BLU" },
  { gerente: "GVSC NORTE - JOSIEL", nome: "SC RAFAELA ITA" },
  { gerente: "GVSC OESTE - EDUARDO", nome: "SC DANIEL XX" },
  { gerente: "GVSC OESTE - EDUARDO", nome: "SC LEONARDO SMO" },
  { gerente: "GVSC OESTE - EDUARDO", nome: "SC JULIO CHA" },
  { gerente: "GVSC OESTE - EDUARDO", nome: "SC THIAGO JOA" },
  { gerente: "GVSC OESTE - EDUARDO", nome: "SC EDUARDO LGS" },
  { gerente: "GVSC OESTE - EDUARDO", nome: "SC DIONISIO CNH" },
  { gerente: "GVSC OESTE - EDUARDO", nome: "SC MARCOS CHP" },
  { gerente: "GVSC OESTE - EDUARDO", nome: "SC TIAGO LGS" },
];

const INITIAL_VENDAS = {
  "Desafio Semanal 04/05 a 08/05": [
    { rca: "SC ADELBERT BLU", cod: 828, qtd: 9 },
    { rca: "SC ADELBERT BLU", cod: 2174, qtd: 8 },
    { rca: "SC ADELBERT BLU", cod: 2218, qtd: 10 },
    { rca: "SC ADELBERT BLU", cod: 4528, qtd: 20 },
    { rca: "SC ADELBERT BLU", cod: 4911, qtd: 25 },
    { rca: "SC ADELBERT BLU", cod: 8397, qtd: 15 },
    { rca: "SC ADELBERT BLU", cod: 32631, qtd: 20 },
    { rca: "SC ADELBERT BLU", cod: 50726, qtd: 25 },
    { rca: "SC ADELBERT BLU", cod: 51679, qtd: 15 },
    { rca: "SC ADELBERT BLU", cod: 51924, qtd: 15 },
    { rca: "SC ADELBERT BLU", cod: 53275, qtd: 20 },
    { rca: "SC ADELBERT BLU", cod: 53564, qtd: 15 },
    { rca: "SC ADELBERT BLU", cod: 536670, qtd: 10 },
    { rca: "SC ANDRE ARA", cod: 4911, qtd: 15 },
    { rca: "SC ANDRE ARA", cod: 32631, qtd: 5 },
    { rca: "SC ANDRE ARA", cod: 51679, qtd: 22 },
    { rca: "SC ANDRE ARA", cod: 538811, qtd: 18 },
    { rca: "SC ANDRE CBR", cod: 2174, qtd: 8 },
    { rca: "SC ANDRE CBR", cod: 4528, qtd: 30 },
    { rca: "SC ANDRE CBR", cod: 8397, qtd: 30 },
    { rca: "SC ANDRE CBR", cod: 32631, qtd: 30 },
    { rca: "SC ANDRE CBR", cod: 50726, qtd: 25 },
    { rca: "SC DANIEL RSU", cod: 4911, qtd: 10 },
    { rca: "SC DANIEL XX", cod: 3889, qtd: 6 },
    { rca: "SC DANIEL XX", cod: 53407, qtd: 3 },
    { rca: "SC DANIEL XX", cod: 539281, qtd: 12 },
    { rca: "SC DIEGO TBR", cod: 828, qtd: 15 },
    { rca: "SC DIEGO TBR", cod: 32631, qtd: 18 },
    { rca: "SC DIEGO TBR", cod: 51679, qtd: 26 },
    { rca: "SC DIONISIO CNH", cod: 828, qtd: 15 },
    { rca: "SC DIONISIO CNH", cod: 4528, qtd: 36 },
    { rca: "SC DIONISIO CNH", cod: 4911, qtd: 37 },
    { rca: "SC DIONISIO CNH", cod: 8397, qtd: 18 },
    { rca: "SC DIONISIO CNH", cod: 32631, qtd: 20 },
    { rca: "SC DIONISIO CNH", cod: 50726, qtd: 25 },
    { rca: "SC DIONISIO CNH", cod: 51679, qtd: 15 },
    { rca: "SC DIONISIO CNH", cod: 51924, qtd: 15 },
    { rca: "SC DIONISIO CNH", cod: 53275, qtd: 20 },
    { rca: "SC DIONISIO CNH", cod: 53564, qtd: 15 },
    { rca: "SC DIONISIO CNH", cod: 536670, qtd: 13 },
    { rca: "SC DIONISIO CNH", cod: 538811, qtd: 2 },
    { rca: "SC EDUARDO LGS", cod: 828, qtd: 15 },
    { rca: "SC EDUARDO LGS", cod: 2217, qtd: 34 },
    { rca: "SC EDUARDO LGS", cod: 2218, qtd: 10 },
    { rca: "SC EDUARDO LGS", cod: 3887, qtd: 2 },
    { rca: "SC EDUARDO LGS", cod: 3889, qtd: 2 },
    { rca: "SC EDUARDO LGS", cod: 4528, qtd: 32 },
    { rca: "SC EDUARDO LGS", cod: 4911, qtd: 25 },
    { rca: "SC EDUARDO LGS", cod: 8397, qtd: 18 },
    { rca: "SC EDUARDO LGS", cod: 50726, qtd: 25 },
    { rca: "SC EDUARDO LGS", cod: 51679, qtd: 15 },
    { rca: "SC EDUARDO LGS", cod: 51924, qtd: 16 },
    { rca: "SC EDUARDO LGS", cod: 53275, qtd: 20 },
    { rca: "SC EDUARDO LGS", cod: 53407, qtd: 15 },
    { rca: "SC EDUARDO LGS", cod: 53564, qtd: 15 },
    { rca: "SC EDUARDO LGS", cod: 536670, qtd: 10 },
    { rca: "SC ELIESER TBR", cod: 2174, qtd: 12 },
    { rca: "SC ELIESER TBR", cod: 2217, qtd: 10 },
    { rca: "SC ELIESER TBR", cod: 2218, qtd: 10 },
    { rca: "SC ELIESER TBR", cod: 4528, qtd: 6 },
    { rca: "SC ELIESER TBR", cod: 4911, qtd: 31 },
    { rca: "SC ELIESER TBR", cod: 50726, qtd: 25 },
    { rca: "SC ELIESER TBR", cod: 51679, qtd: 33 },
    { rca: "SC ELIESER TBR", cod: 53275, qtd: 24 },
    { rca: "SC ELIESER TBR", cod: 53407, qtd: 6 },
    { rca: "SC ELIESER TBR", cod: 53564, qtd: 15 },
    { rca: "SC ELIESER TBR", cod: 536670, qtd: 16 },
    { rca: "SC ELIESER TBR", cod: 538811, qtd: 11 },
    { rca: "SC ELIESER TBR", cod: 539281, qtd: 1 },
    { rca: "SC EMERSON FLN", cod: 2174, qtd: 8 },
    { rca: "SC EMERSON FLN", cod: 2217, qtd: 4 },
    { rca: "SC EMERSON FLN", cod: 4528, qtd: 30 },
    { rca: "SC EMERSON FLN", cod: 4911, qtd: 33 },
    { rca: "SC EMERSON FLN", cod: 8397, qtd: 19 },
    { rca: "SC EMERSON FLN", cod: 32631, qtd: 6 },
    { rca: "SC EMERSON FLN", cod: 50726, qtd: 25 },
    { rca: "SC EMERSON FLN", cod: 53275, qtd: 26 },
    { rca: "SC EMERSON FLN", cod: 53407, qtd: 15 },
    { rca: "SC EMERSON FLN", cod: 53564, qtd: 15 },
    { rca: "SC GILLIARD IMB", cod: 2174, qtd: 1 },
    { rca: "SC GILLIARD IMB", cod: 4528, qtd: 30 },
    { rca: "SC GILLIARD IMB", cod: 4911, qtd: 26 },
    { rca: "SC GILLIARD IMB", cod: 8397, qtd: 20 },
    { rca: "SC GILLIARD IMB", cod: 32631, qtd: 30 },
    { rca: "SC GILLIARD IMB", cod: 50726, qtd: 25 },
    { rca: "SC GILLIARD IMB", cod: 51679, qtd: 24 },
    { rca: "SC GILLIARD IMB", cod: 52212, qtd: 5 },
    { rca: "SC GILLIARD IMB", cod: 53407, qtd: 15 },
    { rca: "SC GILLIARD IMB", cod: 53564, qtd: 15 },
    { rca: "SC GILLIARD IMB", cod: 536670, qtd: 10 },
    { rca: "SC GILLIARD IMB", cod: 539281, qtd: 24 },
    { rca: "SC GUSTAVO URU", cod: 2174, qtd: 2 },
    { rca: "SC GUSTAVO URU", cod: 4911, qtd: 16 },
    { rca: "SC GUSTAVO URU", cod: 8397, qtd: 4 },
    { rca: "SC GUSTAVO URU", cod: 32631, qtd: 19 },
    { rca: "SC HERMES SJS", cod: 2217, qtd: 8 },
    { rca: "SC HERMES SJS", cod: 53275, qtd: 15 },
    { rca: "SC HERMES SJS", cod: 53564, qtd: 2 },
    { rca: "SC LUANA BRU", cod: 2217, qtd: 12 },
    { rca: "SC LUANA BRU", cod: 4911, qtd: 20 },
    { rca: "SC LUANA BRU", cod: 32631, qtd: 2 },
    { rca: "SC LUANA BRU", cod: 539281, qtd: 6 },
    { rca: "SC MARCOS CHP", cod: 2174, qtd: 3 },
    { rca: "SC MARCOS CHP", cod: 32631, qtd: 20 },
    { rca: "SC MARCOS CHP", cod: 50726, qtd: 25 },
    { rca: "SC MARCOS CHP", cod: 51679, qtd: 15 },
    { rca: "SC MARCOS CHP", cod: 53275, qtd: 20 },
    { rca: "SC MARCOS CHP", cod: 53564, qtd: 15 },
    { rca: "SC MARCOS CHP", cod: 536670, qtd: 2 },
    { rca: "SC MARCOS CHP", cod: 538811, qtd: 10 },
    { rca: "SC PABLO ARA", cod: 4911, qtd: 15 },
    { rca: "SC PABLO ARA", cod: 51679, qtd: 6 },
    { rca: "SC PABLO ARA", cod: 538811, qtd: 4 },
    { rca: "SC PABLO ARA", cod: 539281, qtd: 12 },
    { rca: "SC SANTOS CRI", cod: 828, qtd: 15 },
    { rca: "SC SANTOS CRI", cod: 4528, qtd: 20 },
    { rca: "SC SANTOS CRI", cod: 51679, qtd: 18 },
    { rca: "SC SANTOS CRI", cod: 52212, qtd: 10 },
    { rca: "SC SANTOS CRI", cod: 53275, qtd: 20 },
    { rca: "SC SANTOS CRI", cod: 53407, qtd: 19 },
    { rca: "SC SANTOS CRI", cod: 536670, qtd: 12 },
    { rca: "SC VITORIA JOI", cod: 8397, qtd: 6 },
  ],
};

const FAB_COLORS = {
  "AIRELA": "#378ADD",
  "CCM": "#1D9E75",
  "ECOFITUS": "#639922",
  "EMS MARCAS": "#BA7517",
  "GEOLAB-GEN": "#D4537E",
  "NEO QUIMICA (FARMA-SMART)": "#7F77DD",
  "TEUTO-GEN": "#D85A30",
  "TEUTO-SIM": "#888780",
};

function abbrev(n) {
  return n.length > 28 ? n.slice(0, 27) + "…" : n;
}

function calcRCA(rca, items, vendas, minItems, pricePerItem) {
  return items.map(item => {
    const v = vendas.find(v => v.rca === rca && v.cod === item.cod);
    const vendido = v ? v.qtd : 0;
    const atingiu = vendido >= item.meta;
    return { ...item, vendido, atingiu };
  });
}

function calcPremio(itensRCA, minItems, pricePerItem) {
  const atingidos = itensRCA.filter(i => i.atingiu).length;
  if (atingidos < minItems) return 0;
  return atingidos * pricePerItem;
}

export default function App() {
  const [campaigns, setCampaigns] = useState(INITIAL_CAMPAIGNS);
  const [rcas, setRcas] = useState(INITIAL_RCAS);
  const [vendasByCamp, setVendasByCamp] = useState(INITIAL_VENDAS);
  const [selectedCamp, setSelectedCamp] = useState("Desafio Semanal 04/05 a 08/05");
  const [activeTab, setActiveTab] = useState("individual");
  const [search, setSearch] = useState("");
  const [uploadCamp, setUploadCamp] = useState("");
  const [uploadMsg, setUploadMsg] = useState("");
  const [newCampName, setNewCampName] = useState("");
  const [newMinItems, setNewMinItems] = useState(5);
  const [newPrice, setNewPrice] = useState(15);
  const [expandedCards, setExpandedCards] = useState({});
  const [filterGerente, setFilterGerente] = useState("");

  const camp = campaigns[selectedCamp];
  const items = camp ? camp.items : [];
  const vendas = vendasByCamp[selectedCamp] || [];
  const minItems = camp ? camp.minItems : 5;
  const pricePerItem = camp ? camp.pricePerItem : 15;

  const rcaList = useMemo(() => {
    const names = [...new Set([
      ...rcas.map(r => r.nome),
      ...vendas.map(v => v.rca),
    ])];
    return names.sort();
  }, [rcas, vendas]);

  const rcaData = useMemo(() => {
    return rcaList.map(rca => {
      const itensRCA = calcRCA(rca, items, vendas, minItems, pricePerItem);
      const atingidos = itensRCA.filter(i => i.atingiu).length;
      const premio = calcPremio(itensRCA, minItems, pricePerItem);
      const totalVendidos = itensRCA.reduce((a, b) => a + b.vendido, 0);
      return { rca, itensRCA, atingidos, premio, totalVendidos };
    });
  }, [rcaList, items, vendas, minItems, pricePerItem]);

  const filtered = useMemo(() => {
    let list = [...rcaData];
    if (search.trim()) list = list.filter(r => r.rca.toLowerCase().includes(search.toLowerCase()));
    if (filterGerente) list = list.filter(r => gerenteMap[r.rca] === filterGerente);
    return list
      .sort((a, b) => b.premio !== a.premio ? b.premio - a.premio : b.atingidos - a.atingidos)
      .map(r => r.rca);
  }, [rcaData, search, filterGerente, gerenteMap]);

  const gerenteMap = useMemo(() => {
    const m = {};
    rcas.forEach(r => { m[r.nome] = r.gerente; });
    return m;
  }, [rcas]);

  const gerenteColors = {
    "GVSC CAPITAL - MAICON": "#378ADD",
    "GVSC NORTE - JOSIEL": "#1D9E75",
    "GVSC OESTE - EDUARDO": "#D85A30",
  };

  const gerenteData = useMemo(() => {
    const gerentes = [...new Set(rcas.map(r => r.gerente))];
    return gerentes.map(ger => {
      const myRcas = rcaData.filter(r => gerenteMap[r.rca] === ger);
      const totalItens = myRcas.reduce((a, r) => a + r.atingidos, 0);
      const totalVendas = myRcas.reduce((a, r) => a + r.totalVendidos, 0);
      const bateram = myRcas.filter(r => r.premio > 0).length;
      const totalPremio = myRcas.reduce((a, r) => a + r.premio, 0);
      const totalRcas = myRcas.length;
      return { gerente: ger, label: ger.split(" - ")[1] || ger, totalItens, totalVendas, bateram, totalPremio, totalRcas };
    });
  }, [rcaData, gerenteMap, rcas]);

  const top5 = useMemo(() => {
    const byItem = {};
    vendas.forEach(v => {
      byItem[v.cod] = (byItem[v.cod] || 0) + v.qtd;
    });
    return Object.entries(byItem)
      .map(([cod, qtd]) => {
        const item = items.find(i => i.cod === Number(cod));
        return { cod: Number(cod), nome: item ? item.nome : `Cód ${cod}`, fabricante: item ? item.fabricante : "", qtd };
      })
      .sort((a, b) => b.qtd - a.qtd)
      .slice(0, 5);
  }, [vendas, items]);

  const metaGeralData = useMemo(() => {
    return items.map(item => {
      const totalVendido = vendas.filter(v => v.cod === item.cod).reduce((a, v) => a + v.qtd, 0);
      return {
        nome: abbrev(item.nome),
        nomeCompleto: item.nome,
        fabricante: item.fabricante,
        meta: item.meta * rcaList.length,
        vendido: totalVendido,
        pct: item.meta * rcaList.length > 0 ? Math.round((totalVendido / (item.meta * rcaList.length)) * 100) : 0,
      };
    });
  }, [items, vendas, rcaList]);

  const industrData = useMemo(() => {
    const byFab = {};
    items.forEach(item => {
      if (!byFab[item.fabricante]) byFab[item.fabricante] = { meta: 0, vendido: 0 };
      byFab[item.fabricante].meta += item.meta * rcaList.length;
      const totalVendido = vendas.filter(v => v.cod === item.cod).reduce((a, v) => a + v.qtd, 0);
      byFab[item.fabricante].vendido += totalVendido;
    });
    return Object.entries(byFab).map(([fab, d]) => ({
      name: fab,
      Meta: d.meta,
      Venda: d.vendido,
      pct: d.meta > 0 ? Math.round((d.vendido / d.meta) * 100) : 0,
    }));
  }, [items, vendas, rcaList]);

  const progressData = useMemo(() => {
    const total = rcaList.length;
    const bateram = rcaData.filter(r => r.atingidos >= minItems).length;
    const parcial = rcaData.filter(r => r.atingidos > 0 && r.atingidos < minItems).length;
    const zero = rcaData.filter(r => r.atingidos === 0).length;
    const totalItensAting = rcaData.reduce((a, r) => a + r.atingidos, 0);
    const totalItensPos = items.length * total;
    return { total, bateram, parcial, zero, totalItensAting, totalItensPos };
  }, [rcaData, minItems, rcaList, items]);

  // Upload handlers
  const handleUploadCampanha = useCallback((e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb = XLSX.read(ev.target.result, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1 });
        // Try to find header row
        let headerIdx = rows.findIndex(r => r.some(c => String(c).toLowerCase().includes("prod")));
        if (headerIdx === -1) headerIdx = 0;
        const dataRows = rows.slice(headerIdx + 1).filter(r => r[0]);
        const newItems = dataRows.map(r => ({
          cod: Number(r[0]),
          nome: String(r[1] || ""),
          fabricante: String(r[2] || ""),
          meta: Number(r[4] || r[3] || 0),
        })).filter(i => i.cod && i.meta);
        const name = newCampName || `Campanha ${Object.keys(campaigns).length + 1}`;
        setCampaigns(prev => ({
          ...prev,
          [name]: { label: name, minItems: Number(newMinItems), pricePerItem: Number(newPrice), items: newItems },
        }));
        setSelectedCamp(name);
        setUploadMsg(`✓ Campanha "${name}" carregada com ${newItems.length} itens.`);
      } catch {
        setUploadMsg("Erro ao ler arquivo da campanha.");
      }
    };
    reader.readAsArrayBuffer(file);
  }, [campaigns, newCampName, newMinItems, newPrice]);

  const handleUploadRCAs = useCallback((e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb = XLSX.read(ev.target.result, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1 });
        let headerIdx = rows.findIndex(r => r.some(c => String(c).toLowerCase().includes("rca") || String(c).toLowerCase().includes("gerente")));
        if (headerIdx === -1) headerIdx = 0;
        const dataRows = rows.slice(headerIdx + 1).filter(r => r[0] && r[1]);
        const newRcas = dataRows.map(r => ({ gerente: String(r[0]), nome: String(r[1]) }));
        setRcas(newRcas);
        setUploadMsg(`✓ ${newRcas.length} RCAs carregados.`);
      } catch {
        setUploadMsg("Erro ao ler arquivo de RCAs.");
      }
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
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1 });
        let headerIdx = rows.findIndex(r => r.some(c => String(c).toLowerCase().includes("rca")));
        if (headerIdx === -1) headerIdx = 0;
        const dataRows = rows.slice(headerIdx + 1).filter(r => r[0] && r[1]);
        const newVendas = dataRows.map(r => ({
          rca: String(r[0]).trim(),
          cod: Number(r[1]),
          qtd: Number(r[2] || 0),
        })).filter(v => v.rca && v.cod);
        setVendasByCamp(prev => ({ ...prev, [uploadCamp]: newVendas }));
        setUploadMsg(`✓ ${newVendas.length} registros de venda carregados para "${uploadCamp}".`);
      } catch {
        setUploadMsg("Erro ao ler arquivo de vendas.");
      }
    };
    reader.readAsArrayBuffer(file);
  }, [uploadCamp]);

  const TABS = [
    { id: "individual", label: "Individual por RCA", icon: "ti-user" },
    { id: "geral", label: "Meta Geral", icon: "ti-target" },
    { id: "graficos", label: "Gráficos", icon: "ti-chart-bar" },
    { id: "upload", label: "Upload de Dados", icon: "ti-upload" },
  ];

  const totalPremio = rcaData.reduce((a, r) => a + r.premio, 0);
  const totalBateram = rcaData.filter(r => r.atingidos >= minItems).length;

  return (
    <div style={{ fontFamily: "'DM Sans', sans-serif", background: "#F8F9FB", minHeight: "100vh", padding: "0 0 40px" }}>
      <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600&display=swap" rel="stylesheet" />
      <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@tabler/icons-webfont@latest/tabler-icons.min.css" />

      {/* Header */}
      <div style={{ background: "#fff", borderBottom: "0.5px solid #E2E8F0", padding: "16px 28px", display: "flex", alignItems: "center", gap: 16, flexWrap: "wrap" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
          <div style={{ width: 36, height: 36, borderRadius: 10, background: "#EBF5FF", display: "flex", alignItems: "center", justifyContent: "center" }}>
            <i className="ti ti-trophy" style={{ fontSize: 18, color: "#378ADD" }} aria-hidden="true" />
          </div>
          <div>
            <div style={{ fontSize: 15, fontWeight: 600, color: "#1A2035" }}>Dashboard de Campanhas</div>
            <div style={{ fontSize: 12, color: "#8A96A8" }}>Apuração e resultados</div>
          </div>
        </div>
        <div style={{ flex: 1 }} />
        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
          <i className="ti ti-calendar-week" style={{ fontSize: 16, color: "#8A96A8" }} aria-hidden="true" />
          <label style={{ fontSize: 12, color: "#8A96A8", marginRight: 4 }}>Campanha:</label>
          <select
            value={selectedCamp}
            onChange={e => setSelectedCamp(e.target.value)}
            style={{ fontSize: 13, fontWeight: 500, color: "#1A2035", border: "0.5px solid #CBD5E1", borderRadius: 8, padding: "6px 12px", background: "#F8FAFC", cursor: "pointer" }}
          >
            {Object.keys(campaigns).map(k => (
              <option key={k} value={k}>{k}</option>
            ))}
          </select>
        </div>
      </div>

      {/* Summary cards */}
      <div style={{ padding: "20px 28px 0", display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))", gap: 12 }}>
        {[
          { label: "Total RCAs", value: rcaList.length, icon: "ti-users", color: "#378ADD", bg: "#EBF5FF" },
          { label: "Bateram a meta", value: totalBateram, icon: "ti-trophy", color: "#1D9E75", bg: "#E6F7F0" },
          { label: "Itens na campanha", value: items.length, icon: "ti-clipboard-list", color: "#7F77DD", bg: "#F0EFFD" },
          { label: "Mín. itens p/ prêmio", value: minItems, icon: "ti-star", color: "#BA7517", bg: "#FEF6EA" },
          { label: "Prêmio por item", value: `R$ ${pricePerItem}`, icon: "ti-coin", color: "#D85A30", bg: "#FEF0EA" },
          { label: "Total a pagar", value: `R$ ${totalPremio.toLocaleString("pt-BR")}`, icon: "ti-cash", color: "#1D9E75", bg: "#E6F7F0" },
        ].map((c, i) => (
          <div key={i} style={{ background: "#fff", border: "0.5px solid #E2E8F0", borderRadius: 12, padding: "14px 16px", display: "flex", gap: 10, alignItems: "center" }}>
            <div style={{ width: 34, height: 34, borderRadius: 8, background: c.bg, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
              <i className={`ti ${c.icon}`} style={{ fontSize: 17, color: c.color }} aria-hidden="true" />
            </div>
            <div>
              <div style={{ fontSize: 11, color: "#8A96A8", marginBottom: 2 }}>{c.label}</div>
              <div style={{ fontSize: 17, fontWeight: 600, color: "#1A2035" }}>{c.value}</div>
            </div>
          </div>
        ))}
      </div>

      {/* Tabs */}
      <div style={{ padding: "20px 28px 0", display: "flex", gap: 4, borderBottom: "0.5px solid #E2E8F0", background: "transparent" }}>
        {TABS.map(t => (
          <button
            key={t.id}
            onClick={() => setActiveTab(t.id)}
            style={{
              display: "flex", alignItems: "center", gap: 6, padding: "8px 16px", border: "none", borderRadius: "8px 8px 0 0",
              background: activeTab === t.id ? "#fff" : "transparent",
              borderBottom: activeTab === t.id ? "2px solid #378ADD" : "2px solid transparent",
              color: activeTab === t.id ? "#378ADD" : "#8A96A8",
              fontWeight: activeTab === t.id ? 600 : 400, fontSize: 13, cursor: "pointer",
            }}
          >
            <i className={`ti ${t.icon}`} style={{ fontSize: 15 }} aria-hidden="true" />
            {t.label}
          </button>
        ))}
      </div>

      {/* Tab content */}
      <div style={{ padding: "24px 28px" }}>

        {/* ABA: Individual por RCA */}
        {activeTab === "individual" && (
          <div>
            <div style={{ display: "flex", gap: 12, marginBottom: 20, flexWrap: "wrap", alignItems: "center" }}>
              <div style={{ position: "relative", flex: 1, minWidth: 220 }}>
                <i className="ti ti-search" style={{ position: "absolute", left: 12, top: "50%", transform: "translateY(-50%)", fontSize: 15, color: "#8A96A8" }} aria-hidden="true" />
                <input
                  type="text"
                  placeholder="Pesquisar RCA..."
                  value={search}
                  onChange={e => setSearch(e.target.value)}
                  style={{ width: "100%", paddingLeft: 36, paddingRight: 12, height: 38, border: "0.5px solid #CBD5E1", borderRadius: 8, fontSize: 13, color: "#1A2035", background: "#fff", boxSizing: "border-box" }}
                />
              </div>
              <select
                value={filterGerente}
                onChange={e => setFilterGerente(e.target.value)}
                style={{ height: 38, border: "0.5px solid #CBD5E1", borderRadius: 8, fontSize: 13, color: filterGerente ? "#1A2035" : "#8A96A8", background: "#fff", padding: "0 12px", cursor: "pointer" }}
              >
                <option value="">Todos os gerentes</option>
                {[...new Set(rcas.map(r => r.gerente))].map(g => (
                  <option key={g} value={g}>{g}</option>
                ))}
              </select>
              <div style={{ fontSize: 12, color: "#8A96A8" }}>{filtered.length} de {rcaList.length} RCAs</div>
            </div>

            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(340px, 1fr))", gap: 16 }}>
              {filtered.map(rca => {
                const d = rcaData.find(r => r.rca === rca);
                if (!d) return null;
                const bateu = d.atingidos >= minItems;
                return (
                  <div key={rca} style={{ background: "#fff", border: `0.5px solid ${bateu ? "#A3D9BE" : "#E2E8F0"}`, borderRadius: 12, overflow: "hidden" }}>
                    <button
                      onClick={() => setExpandedCards(prev => ({ ...prev, [rca]: !prev[rca] }))}
                      style={{ width: "100%", padding: "12px 16px", background: bateu ? "#F0FBF6" : "#F8F9FB", borderBottom: expandedCards[rca] ? "0.5px solid #E2E8F0" : "none", display: "flex", justifyContent: "space-between", alignItems: "center", border: "none", cursor: "pointer", textAlign: "left" }}
                    >
                      <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                        <div style={{ width: 30, height: 30, borderRadius: 8, background: bateu ? "#D1F0E3" : "#EBF5FF", display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                          <i className="ti ti-user" style={{ fontSize: 15, color: bateu ? "#1D9E75" : "#378ADD" }} aria-hidden="true" />
                        </div>
                        <div>
                          <span style={{ fontWeight: 600, fontSize: 13, color: "#1A2035" }}>{rca}</span>
                          {gerenteMap[rca] && (
                            <div style={{ fontSize: 10, color: "#8A96A8", marginTop: 1 }}>{gerenteMap[rca].split(" - ")[1] || gerenteMap[rca]}</div>
                          )}
                        </div>
                      </div>
                      <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                        <span style={{ fontSize: 11, padding: "3px 8px", borderRadius: 6, background: bateu ? "#D1F0E3" : "#FFF4E0", color: bateu ? "#0F6E56" : "#8B5E00", fontWeight: 500 }}>
                          {d.atingidos}/{items.length} itens
                        </span>
                        {d.premio > 0 && (
                          <span style={{ fontSize: 11, padding: "3px 8px", borderRadius: 6, background: "#EBF5FF", color: "#185FA5", fontWeight: 500 }}>
                            R$ {d.premio}
                          </span>
                        )}
                        <i className={`ti ${expandedCards[rca] ? "ti-chevron-up" : "ti-chevron-down"}`} style={{ fontSize: 14, color: "#8A96A8", transition: "transform 0.2s" }} aria-hidden="true" />
                      </div>
                    </button>
                    {expandedCards[rca] && (
                      <div style={{ padding: "10px 16px" }}>
                        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11.5 }}>
                          <thead>
                            <tr>
                              <th style={{ textAlign: "left", color: "#8A96A8", fontWeight: 500, padding: "4px 0", borderBottom: "0.5px solid #E2E8F0" }}>Produto</th>
                              <th style={{ textAlign: "center", color: "#8A96A8", fontWeight: 500, padding: "4px 4px", borderBottom: "0.5px solid #E2E8F0" }}>Venda</th>
                              <th style={{ textAlign: "center", color: "#8A96A8", fontWeight: 500, padding: "4px 4px", borderBottom: "0.5px solid #E2E8F0" }}>Meta</th>
                              <th style={{ textAlign: "center", color: "#8A96A8", fontWeight: 500, padding: "4px 0", borderBottom: "0.5px solid #E2E8F0" }}></th>
                            </tr>
                          </thead>
                          <tbody>
                            {d.itensRCA.map(item => (
                              <tr key={item.cod} style={{ background: item.atingiu ? "#F6FDF9" : "transparent" }}>
                                <td style={{ padding: "5px 0", color: "#374151", maxWidth: 180, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={item.nome}>
                                  <span style={{ fontSize: 9, color: "#8A96A8", marginRight: 4, fontWeight: 500 }}>{item.fabricante.split(" ")[0]}</span>
                                  {abbrev(item.nome)}
                                </td>
                                <td style={{ textAlign: "center", padding: "5px 4px", fontWeight: 600, color: item.atingiu ? "#1D9E75" : (item.vendido > 0 ? "#BA7517" : "#CBD5E1") }}>
                                  {item.vendido}
                                </td>
                                <td style={{ textAlign: "center", padding: "5px 4px", color: "#8A96A8" }}>{item.meta}</td>
                                <td style={{ textAlign: "center", padding: "5px 0" }}>
                                  {item.atingiu
                                    ? <i className="ti ti-circle-check-filled" style={{ fontSize: 14, color: "#1D9E75" }} aria-hidden="true" />
                                    : item.vendido > 0
                                      ? <i className="ti ti-circle-half-2" style={{ fontSize: 14, color: "#BA7517" }} aria-hidden="true" />
                                      : <i className="ti ti-circle" style={{ fontSize: 14, color: "#CBD5E1" }} aria-hidden="true" />
                                  }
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

        {/* ABA: Meta Geral */}
        {activeTab === "geral" && (
          <div>
            {/* Top 5 */}
            <div style={{ marginBottom: 28 }}>
              <div style={{ fontSize: 14, fontWeight: 600, color: "#1A2035", marginBottom: 14 }}>
                <i className="ti ti-medal" style={{ fontSize: 16, marginRight: 6, color: "#BA7517" }} aria-hidden="true" />
                Top 5 itens mais vendidos
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(200px, 1fr))", gap: 10 }}>
                {top5.map((item, i) => (
                  <div key={item.cod} style={{ background: "#fff", border: "0.5px solid #E2E8F0", borderRadius: 10, padding: "12px 14px", display: "flex", gap: 10, alignItems: "center" }}>
                    <div style={{ width: 28, height: 28, borderRadius: 8, background: i === 0 ? "#FEF6EA" : i === 1 ? "#F1EFE8" : "#F8F9FB", display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 700, fontSize: 13, color: i === 0 ? "#BA7517" : i === 1 ? "#5F5E5A" : "#888" }}>
                      {i + 1}
                    </div>
                    <div style={{ flex: 1, minWidth: 0 }}>
                      <div style={{ fontSize: 11.5, fontWeight: 500, color: "#374151", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }} title={item.nome}>{abbrev(item.nome)}</div>
                      <div style={{ fontSize: 10, color: "#8A96A8" }}>{item.fabricante}</div>
                    </div>
                    <div style={{ fontSize: 16, fontWeight: 700, color: "#378ADD" }}>{item.qtd}</div>
                  </div>
                ))}
              </div>
            </div>

            {/* Meta geral por item */}
            <div style={{ fontSize: 14, fontWeight: 600, color: "#1A2035", marginBottom: 14 }}>
              <i className="ti ti-list-check" style={{ fontSize: 16, marginRight: 6, color: "#378ADD" }} aria-hidden="true" />
              Venda vs meta — todos os itens
            </div>
            <div style={{ background: "#fff", border: "0.5px solid #E2E8F0", borderRadius: 12, overflow: "hidden" }}>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
                <thead>
                  <tr style={{ background: "#F8F9FB" }}>
                    <th style={{ padding: "10px 16px", textAlign: "left", fontWeight: 600, color: "#8A96A8", borderBottom: "0.5px solid #E2E8F0" }}>Produto</th>
                    <th style={{ padding: "10px 12px", textAlign: "center", fontWeight: 600, color: "#8A96A8", borderBottom: "0.5px solid #E2E8F0" }}>Fabricante</th>
                    <th style={{ padding: "10px 12px", textAlign: "center", fontWeight: 600, color: "#8A96A8", borderBottom: "0.5px solid #E2E8F0" }}>Meta Total</th>
                    <th style={{ padding: "10px 12px", textAlign: "center", fontWeight: 600, color: "#8A96A8", borderBottom: "0.5px solid #E2E8F0" }}>Vendido</th>
                    <th style={{ padding: "10px 16px", textAlign: "left", fontWeight: 600, color: "#8A96A8", borderBottom: "0.5px solid #E2E8F0", minWidth: 120 }}>Progresso</th>
                    <th style={{ padding: "10px 12px", textAlign: "center", fontWeight: 600, color: "#8A96A8", borderBottom: "0.5px solid #E2E8F0" }}>%</th>
                  </tr>
                </thead>
                <tbody>
                  {metaGeralData.map((item, i) => (
                    <tr key={i} style={{ borderBottom: "0.5px solid #F1F4F8" }}>
                      <td style={{ padding: "9px 16px", color: "#374151", maxWidth: 220, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={item.nomeCompleto}>{abbrev(item.nomeCompleto)}</td>
                      <td style={{ padding: "9px 12px", textAlign: "center" }}>
                        <span style={{ fontSize: 10, padding: "2px 7px", borderRadius: 5, background: "#F0EFFD", color: "#534AB7", fontWeight: 500 }}>{item.fabricante.split(" ")[0]}</span>
                      </td>
                      <td style={{ padding: "9px 12px", textAlign: "center", color: "#8A96A8" }}>{item.meta}</td>
                      <td style={{ padding: "9px 12px", textAlign: "center", fontWeight: 600, color: item.vendido >= item.meta ? "#1D9E75" : item.vendido > 0 ? "#BA7517" : "#CBD5E1" }}>{item.vendido}</td>
                      <td style={{ padding: "9px 16px" }}>
                        <div style={{ height: 6, background: "#F1F4F8", borderRadius: 4, overflow: "hidden" }}>
                          <div style={{ height: "100%", width: `${Math.min(item.pct, 100)}%`, background: item.pct >= 100 ? "#1D9E75" : item.pct > 50 ? "#378ADD" : "#BA7517", borderRadius: 4, transition: "width .4s" }} />
                        </div>
                      </td>
                      <td style={{ padding: "9px 12px", textAlign: "center", fontWeight: 600, color: item.pct >= 100 ? "#1D9E75" : item.pct > 50 ? "#378ADD" : "#BA7517", fontSize: 12 }}>{item.pct}%</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* ABA: Gráficos */}
        {activeTab === "graficos" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 20 }}>
            {/* Row 1: gerente comparison */}
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(200px, 1fr))", gap: 12 }}>
              {gerenteData.map(g => (
                <div key={g.gerente} style={{ background: "#fff", border: "0.5px solid #E2E8F0", borderRadius: 12, padding: "16px 18px" }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 14 }}>
                    <div style={{ width: 8, height: 8, borderRadius: "50%", background: gerenteColors[g.gerente] || "#8A96A8", flexShrink: 0 }} />
                    <span style={{ fontSize: 13, fontWeight: 600, color: "#1A2035" }}>{g.label}</span>
                  </div>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
                    {[
                      { label: "RCAs", val: g.totalRcas, color: "#8A96A8" },
                      { label: "Premiados", val: g.bateram, color: gerenteColors[g.gerente] || "#8A96A8" },
                      { label: "Itens ating.", val: g.totalItens, color: "#374151" },
                      { label: "Total prêmio", val: `R$ ${g.totalPremio}`, color: "#1D9E75" },
                    ].map((m, i) => (
                      <div key={i} style={{ background: "#F8F9FB", borderRadius: 8, padding: "8px 10px" }}>
                        <div style={{ fontSize: 10, color: "#8A96A8", marginBottom: 2 }}>{m.label}</div>
                        <div style={{ fontSize: 15, fontWeight: 600, color: m.color }}>{m.val}</div>
                      </div>
                    ))}
                  </div>
                </div>
              ))}
            </div>

            {/* Row 1b: bar chart gerente comparison */}
            <div style={{ background: "#fff", border: "0.5px solid #E2E8F0", borderRadius: 12, padding: "18px 20px" }}>
              <div style={{ fontSize: 13, fontWeight: 600, color: "#1A2035", marginBottom: 16 }}>
                <i className="ti ti-users-group" style={{ fontSize: 15, marginRight: 6, color: "#378ADD" }} aria-hidden="true" />
                Comparativo entre gerentes — itens atingidos vs RCAs premiados
              </div>
              <div style={{ display: "flex", gap: 16, marginBottom: 10, flexWrap: "wrap" }}>
                <span style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 11, color: "#8A96A8" }}><span style={{ width: 10, height: 10, borderRadius: 2, background: "#378ADD", display: "inline-block" }} />Itens atingidos</span>
                <span style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 11, color: "#8A96A8" }}><span style={{ width: 10, height: 10, borderRadius: 2, background: "#1D9E75", display: "inline-block" }} />RCAs premiados</span>
                <span style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 11, color: "#8A96A8" }}><span style={{ width: 10, height: 10, borderRadius: 2, background: "#E2E8F0", display: "inline-block" }} />Total RCAs</span>
              </div>
              <div style={{ position: "relative", width: "100%", height: 220 }}>
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={gerenteData} margin={{ left: 0, right: 20, top: 4, bottom: 4 }}>
                    <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#F1F4F8" />
                    <XAxis dataKey="label" tick={{ fontSize: 11, fill: "#374151" }} />
                    <YAxis tick={{ fontSize: 10, fill: "#8A96A8" }} />
                    <Tooltip contentStyle={{ fontSize: 11, borderRadius: 8, border: "0.5px solid #E2E8F0" }} />
                    <Bar dataKey="totalItens" name="Itens atingidos" fill="#378ADD" radius={[4, 4, 0, 0]} barSize={28} />
                    <Bar dataKey="bateram" name="RCAs premiados" fill="#1D9E75" radius={[4, 4, 0, 0]} barSize={28} />
                    <Bar dataKey="totalRcas" name="Total RCAs" fill="#E2E8F0" radius={[4, 4, 0, 0]} barSize={28} />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>

            {/* Row 2: original charts side by side */}
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(300px, 1fr))", gap: 20 }}>
            {/* Gráfico 1: Venda vs Meta por indústria */}
            <div style={{ background: "#fff", border: "0.5px solid #E2E8F0", borderRadius: 12, padding: "18px 20px" }}>
              <div style={{ fontSize: 13, fontWeight: 600, color: "#1A2035", marginBottom: 16 }}>
                <i className="ti ti-building-factory-2" style={{ fontSize: 15, marginRight: 6, color: "#7F77DD" }} aria-hidden="true" />
                Venda vs meta por indústria
              </div>
              <div style={{ display: "flex", gap: 12, marginBottom: 10, flexWrap: "wrap" }}>
                <span style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 11, color: "#8A96A8" }}><span style={{ width: 10, height: 10, borderRadius: 2, background: "#CBD5E1", display: "inline-block" }} />Meta</span>
                <span style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 11, color: "#8A96A8" }}><span style={{ width: 10, height: 10, borderRadius: 2, background: "#378ADD", display: "inline-block" }} />Vendido</span>
              </div>
              <div style={{ position: "relative", width: "100%", height: industrData.length * 56 + 40 }}>
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={industrData} layout="vertical" margin={{ left: 0, right: 20, top: 4, bottom: 4 }}>
                    <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#F1F4F8" />
                    <XAxis type="number" tick={{ fontSize: 10, fill: "#8A96A8" }} />
                    <YAxis type="category" dataKey="name" width={110} tick={{ fontSize: 10, fill: "#374151" }} />
                    <Tooltip
                      contentStyle={{ fontSize: 11, borderRadius: 8, border: "0.5px solid #E2E8F0" }}
                      formatter={(v, n) => [v, n === "Meta" ? "Meta Total" : "Vendido"]}
                    />
                    <Bar dataKey="Meta" fill="#E2E8F0" radius={[0, 3, 3, 0]} barSize={12} />
                    <Bar dataKey="Venda" fill="#378ADD" radius={[0, 3, 3, 0]} barSize={12} />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>

            {/* Gráfico 2: Progresso da campanha */}
            <div style={{ background: "#fff", border: "0.5px solid #E2E8F0", borderRadius: 12, padding: "18px 20px" }}>
              <div style={{ fontSize: 13, fontWeight: 600, color: "#1A2035", marginBottom: 16 }}>
                <i className="ti ti-progress" style={{ fontSize: 15, marginRight: 6, color: "#1D9E75" }} aria-hidden="true" />
                Progresso da campanha
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 10, marginBottom: 20 }}>
                {[
                  { label: "Bateram meta", val: progressData.bateram, color: "#1D9E75", bg: "#E6F7F0" },
                  { label: "Parcial", val: progressData.parcial, color: "#BA7517", bg: "#FEF6EA" },
                  { label: "Sem venda", val: progressData.zero, color: "#CBD5E1", bg: "#F8F9FB" },
                ].map((c, i) => (
                  <div key={i} style={{ textAlign: "center", background: c.bg, borderRadius: 10, padding: "12px 8px" }}>
                    <div style={{ fontSize: 22, fontWeight: 700, color: c.color }}>{c.val}</div>
                    <div style={{ fontSize: 11, color: "#8A96A8", marginTop: 2 }}>{c.label}</div>
                  </div>
                ))}
              </div>
              <div style={{ marginBottom: 16 }}>
                <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, color: "#8A96A8", marginBottom: 5 }}>
                  <span>RCAs que bateram a meta</span>
                  <span style={{ fontWeight: 600, color: "#1D9E75" }}>{progressData.bateram}/{progressData.total}</span>
                </div>
                <div style={{ height: 10, background: "#F1F4F8", borderRadius: 6, overflow: "hidden" }}>
                  <div style={{ height: "100%", width: `${progressData.total > 0 ? Math.round((progressData.bateram / progressData.total) * 100) : 0}%`, background: "#1D9E75", borderRadius: 6 }} />
                </div>
              </div>
              <div>
                <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, color: "#8A96A8", marginBottom: 5 }}>
                  <span>Itens atingidos (total)</span>
                  <span style={{ fontWeight: 600, color: "#378ADD" }}>{progressData.totalItensAting}/{progressData.totalItensPos}</span>
                </div>
                <div style={{ height: 10, background: "#F1F4F8", borderRadius: 6, overflow: "hidden" }}>
                  <div style={{ height: "100%", width: `${progressData.totalItensPos > 0 ? Math.round((progressData.totalItensAting / progressData.totalItensPos) * 100) : 0}%`, background: "#378ADD", borderRadius: 6 }} />
                </div>
              </div>

              {/* Ranking */}
              <div style={{ marginTop: 20 }}>
                <div style={{ fontSize: 12, fontWeight: 600, color: "#8A96A8", marginBottom: 10 }}>Ranking de RCAs</div>
                {[...rcaData].sort((a, b) => b.atingidos - a.atingidos).slice(0, 8).map((r, i) => (
                  <div key={r.rca} style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 6 }}>
                    <span style={{ fontSize: 10, color: "#8A96A8", width: 14 }}>{i + 1}</span>
                    <span style={{ fontSize: 11.5, color: "#374151", flex: 1, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{r.rca}</span>
                    <div style={{ width: 60, height: 5, background: "#F1F4F8", borderRadius: 3, overflow: "hidden" }}>
                      <div style={{ height: "100%", width: `${items.length > 0 ? Math.round((r.atingidos / items.length) * 100) : 0}%`, background: r.atingidos >= minItems ? "#1D9E75" : "#378ADD", borderRadius: 3 }} />
                    </div>
                    <span style={{ fontSize: 11, fontWeight: 600, color: r.atingidos >= minItems ? "#1D9E75" : "#374151", width: 32, textAlign: "right" }}>{r.atingidos}</span>
                  </div>
                ))}
              </div>
            </div>
            </div>
          </div>
        )}

        {/* ABA: Upload */}
        {activeTab === "upload" && (
          <div style={{ maxWidth: 680 }}>
            {uploadMsg && (
              <div style={{ background: uploadMsg.startsWith("✓") ? "#E6F7F0" : "#FEECEC", border: `0.5px solid ${uploadMsg.startsWith("✓") ? "#A3D9BE" : "#FBBEBE"}`, borderRadius: 8, padding: "10px 16px", fontSize: 13, color: uploadMsg.startsWith("✓") ? "#0F6E56" : "#9B1C1C", marginBottom: 20, display: "flex", alignItems: "center", gap: 8 }}>
                <i className={`ti ${uploadMsg.startsWith("✓") ? "ti-circle-check" : "ti-alert-circle"}`} style={{ fontSize: 15 }} aria-hidden="true" />
                {uploadMsg}
              </div>
            )}

            {/* Upload campanha */}
            <div style={{ background: "#fff", border: "0.5px solid #E2E8F0", borderRadius: 12, padding: "20px", marginBottom: 16 }}>
              <div style={{ fontSize: 13, fontWeight: 600, color: "#1A2035", marginBottom: 14, display: "flex", alignItems: "center", gap: 8 }}>
                <i className="ti ti-table-import" style={{ fontSize: 16, color: "#7F77DD" }} aria-hidden="true" />
                1. Upload da tabela da campanha (itens + metas)
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12, marginBottom: 12 }}>
                <div>
                  <label style={{ fontSize: 11, color: "#8A96A8", display: "block", marginBottom: 4 }}>Nome da campanha</label>
                  <input type="text" placeholder="Ex: Desafio Semanal 12/05..." value={newCampName} onChange={e => setNewCampName(e.target.value)} style={{ width: "100%", padding: "7px 10px", border: "0.5px solid #CBD5E1", borderRadius: 7, fontSize: 12, boxSizing: "border-box" }} />
                </div>
                <div style={{ display: "flex", gap: 8 }}>
                  <div>
                    <label style={{ fontSize: 11, color: "#8A96A8", display: "block", marginBottom: 4 }}>Mín. itens</label>
                    <input type="number" value={newMinItems} onChange={e => setNewMinItems(e.target.value)} style={{ width: 70, padding: "7px 10px", border: "0.5px solid #CBD5E1", borderRadius: 7, fontSize: 12 }} />
                  </div>
                  <div>
                    <label style={{ fontSize: 11, color: "#8A96A8", display: "block", marginBottom: 4 }}>R$ por item</label>
                    <input type="number" value={newPrice} onChange={e => setNewPrice(e.target.value)} style={{ width: 80, padding: "7px 10px", border: "0.5px solid #CBD5E1", borderRadius: 7, fontSize: 12 }} />
                  </div>
                </div>
              </div>
              <label style={{ display: "inline-flex", alignItems: "center", gap: 7, background: "#F0EFFD", color: "#534AB7", padding: "8px 16px", borderRadius: 8, fontSize: 12, fontWeight: 500, cursor: "pointer", border: "0.5px solid #AFA9EC" }}>
                <i className="ti ti-upload" style={{ fontSize: 14 }} aria-hidden="true" />
                Selecionar arquivo (.xlsx)
                <input type="file" accept=".xlsx,.xls" onChange={handleUploadCampanha} style={{ display: "none" }} />
              </label>
              <div style={{ fontSize: 10.5, color: "#8A96A8", marginTop: 8 }}>Formato esperado: Cód. Prod. | Produto | Fabricante | Preço | Meta (por RCA)</div>
            </div>

            {/* Upload RCAs */}
            <div style={{ background: "#fff", border: "0.5px solid #E2E8F0", borderRadius: 12, padding: "20px", marginBottom: 16 }}>
              <div style={{ fontSize: 13, fontWeight: 600, color: "#1A2035", marginBottom: 14, display: "flex", alignItems: "center", gap: 8 }}>
                <i className="ti ti-users" style={{ fontSize: 16, color: "#378ADD" }} aria-hidden="true" />
                2. Upload de participantes (RCAs)
              </div>
              <label style={{ display: "inline-flex", alignItems: "center", gap: 7, background: "#EBF5FF", color: "#185FA5", padding: "8px 16px", borderRadius: 8, fontSize: 12, fontWeight: 500, cursor: "pointer", border: "0.5px solid #85B7EB" }}>
                <i className="ti ti-upload" style={{ fontSize: 14 }} aria-hidden="true" />
                Selecionar arquivo (.xlsx)
                <input type="file" accept=".xlsx,.xls" onChange={handleUploadRCAs} style={{ display: "none" }} />
              </label>
              <div style={{ fontSize: 10.5, color: "#8A96A8", marginTop: 8 }}>Formato esperado: Gerente | RCA</div>
            </div>

            {/* Upload vendas */}
            <div style={{ background: "#fff", border: "0.5px solid #E2E8F0", borderRadius: 12, padding: "20px" }}>
              <div style={{ fontSize: 13, fontWeight: 600, color: "#1A2035", marginBottom: 14, display: "flex", alignItems: "center", gap: 8 }}>
                <i className="ti ti-receipt-2" style={{ fontSize: 16, color: "#D85A30" }} aria-hidden="true" />
                3. Upload de vendas
              </div>
              <div style={{ marginBottom: 12 }}>
                <label style={{ fontSize: 11, color: "#8A96A8", display: "block", marginBottom: 4 }}>
                  <i className="ti ti-alert-circle" style={{ fontSize: 12, color: "#BA7517", marginRight: 4 }} aria-hidden="true" />
                  Selecione a campanha correspondente às vendas
                </label>
                <select
                  value={uploadCamp}
                  onChange={e => setUploadCamp(e.target.value)}
                  style={{ width: "100%", padding: "8px 12px", border: "0.5px solid #CBD5E1", borderRadius: 8, fontSize: 13, background: "#FFFDF4", color: uploadCamp ? "#1A2035" : "#8A96A8", boxSizing: "border-box" }}
                >
                  <option value="">-- Selecione a campanha --</option>
                  {Object.keys(campaigns).map(k => <option key={k} value={k}>{k}</option>)}
                </select>
              </div>
              <label style={{ display: "inline-flex", alignItems: "center", gap: 7, background: "#FEF0EA", color: "#993C1D", padding: "8px 16px", borderRadius: 8, fontSize: 12, fontWeight: 500, cursor: "pointer", border: "0.5px solid #F0997B", opacity: uploadCamp ? 1 : 0.5 }}>
                <i className="ti ti-upload" style={{ fontSize: 14 }} aria-hidden="true" />
                Selecionar arquivo (.xlsx)
                <input type="file" accept=".xlsx,.xls" onChange={handleUploadVendas} style={{ display: "none" }} disabled={!uploadCamp} />
              </label>
              <div style={{ fontSize: 10.5, color: "#8A96A8", marginTop: 8 }}>Formato esperado: RCA | Código do Produto | Quantidade</div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
