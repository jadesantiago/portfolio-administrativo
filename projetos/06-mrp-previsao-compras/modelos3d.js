// Modelos 3D paramétricos dos equipamentos da Metalúrgica Modelo, montados com primitivas do Three.js.
// Medidas em metros. Cada peça leva em userData os materiais da estrutura (M001...) de que é feita,
// para o painel pintar a peça conforme a situação do material no MRP.
(function () {
  const T = THREE;
  const COR = {
    pintura: 0x2f7d4a,     // tinta esmalte sintético verde (M019)
    estrutura: 0x34433a,   // perfis e cantoneiras
    chapa: 0xc5ccc8,       // chapa lisa de silos e calhas
    motor: 0x4a6d8c,
    correia: 0x2b2b2b,
    caneca: 0xe07b39,
    peneira: 0x8f9a95,
    martelo: 0x5a5f63,
    painel: 0xdedad0,
    cabo: 0x1d1d1d,
    saco: 0xf2efe6,
    celula: 0x9aa3a8,
  };
  const mats = {};
  const material = (cor, extra = {}) => {
    const k = cor + JSON.stringify(extra);
    return mats[k] || (mats[k] = new T.MeshStandardMaterial({ color: cor, roughness: 0.62, metalness: 0.18, ...extra }));
  };

  function peca(geo, cor, tags, nome, extra) {
    const m = new T.Mesh(geo, material(cor, extra).clone());
    m.castShadow = true; m.receiveShadow = true;
    m.userData = { tags: tags || [], nome: nome || "", corBase: cor };
    return m;
  }
  const at = (o, x, y, z, rx = 0, ry = 0, rz = 0) => { o.position.set(x, y, z); o.rotation.set(rx, ry, rz); return o; };
  const caixa = (w, h, d, cor, tags, nome) => peca(new T.BoxGeometry(w, h, d), cor, tags, nome);
  const cil = (r1, r2, h, cor, tags, nome, seg = 28, extra) => peca(new T.CylinderGeometry(r1, r2, h, seg), cor, tags, nome, extra);
  const grupo = (...filhos) => { const g = new T.Group(); filhos.forEach(f => f && g.add(f)); return g; };

  // ---- peças repetidas -------------------------------------------------------
  function motor(cv, codigo) {
    const r = 0.11 + Math.sqrt(cv || 2) * 0.035, c = r * 3.2;
    const g = grupo(
      at(cil(r, r, c, COR.motor, [codigo], "Motor elétrico"), 0, 0, 0, 0, 0, Math.PI / 2),
      at(caixa(c * 0.8, r * 0.25, r * 1.6, COR.motor, [codigo], "Motor elétrico"), 0, -r * 0.95, 0),
      at(caixa(r * 0.7, r * 0.6, r * 0.7, COR.motor, [codigo, "M029", "M030"], "Caixa de ligação"), 0, r * 0.95, 0),
      at(cil(r * 0.18, r * 0.18, r * 0.8, COR.martelo, [codigo], "Eixo do motor", 12), c / 2 + r * 0.35, 0, 0, 0, 0, Math.PI / 2));
    for (let i = -3; i <= 3; i++) g.add(at(caixa(c * 0.85, r * 0.08, r * 0.05, COR.motor, [codigo], "Aletas do motor"), 0, Math.sin(i / 3) * r, Math.cos(i / 3) * r * 1.01));
    return g;
  }
  function redutor(codigo) {
    return grupo(at(caixa(0.32, 0.34, 0.3, COR.motor, [codigo], "Motorredutor"), 0, 0, 0),
      at(cil(0.12, 0.12, 0.42, COR.motor, [codigo], "Motorredutor"), -0.36, 0.02, 0, 0, 0, Math.PI / 2));
  }
  function pernas(w, d, h, tags = ["M005", "M006"]) {
    const g = new T.Group();
    [[-1, -1], [1, -1], [-1, 1], [1, 1]].forEach(([a, b]) => g.add(at(caixa(0.09, h, 0.09, COR.estrutura, tags, "Pé de perfil U"), a * w / 2, h / 2, b * d / 2)));
    g.add(at(caixa(w, 0.07, 0.07, COR.estrutura, ["M006"], "Travessa de cantoneira"), 0, h * 0.35, -d / 2));
    g.add(at(caixa(w, 0.07, 0.07, COR.estrutura, ["M006"], "Travessa de cantoneira"), 0, h * 0.35, d / 2));
    return g;
  }
  function funil(topo, base, h, cor, tags, nome) {   // tremonha quadrada
    const m = peca(new T.CylinderGeometry(topo * Math.SQRT1_2, base * Math.SQRT1_2, h, 4, 1), cor, tags, nome);
    m.rotation.y = Math.PI / 4;
    return grupo(m);
  }
  function painelEletrico(escala = 1) {
    const g = grupo(at(caixa(0.6 * escala, 0.9 * escala, 0.28 * escala, COR.painel, ["M028", "M027", "M030"], "Painel elétrico de comando"), 0, 0, 0));
    [[-0.15, 0.25, 0xd23b2f], [0, 0.25, 0x2f9e4f], [0.15, 0.25, 0xf2b705]].forEach(([x, y, c]) =>
      g.add(at(cil(0.03 * escala, 0.03 * escala, 0.04, c, ["M030"], "Botoeira", 12), x * escala, y * escala, 0.15 * escala, Math.PI / 2)));
    g.add(at(caixa(0.3 * escala, 0.18 * escala, 0.02, 0x20262a, ["M028"], "IHM do CLP"), 0, 0, 0.15 * escala));
    return g;
  }

  // ---- equipamentos ----------------------------------------------------------
  const E = {};
  E.misturador = (cap, cv) => {   // EQP-001 / EQP-002
    const L = cap > 1500 ? 3.4 : 2.6, W = cap > 1500 ? 1.4 : 1.1, H = 0.75, alt = 0.85;
    const g = grupo(pernas(L * 0.86, W * 0.9, alt));
    g.add(at(caixa(L, H, W, COR.pintura, ["M001", "M019", "M020"], "Corpo do misturador (chapa 3 mm)"), 0, alt + W / 2 + H / 2, 0));
    const fundo = peca(new T.CylinderGeometry(W / 2, W / 2, L, 32, 1, false, 0, Math.PI), COR.pintura, ["M001", "M019"], "Fundo em U do misturador");
    g.add(at(fundo, 0, alt + W / 2, 0, Math.PI / 2, 0, Math.PI / 2));
    g.add(at(caixa(L + 0.05, 0.05, W + 0.05, COR.estrutura, ["M003", "M006"], "Tampa e flange (chapa 6,3 mm)"), 0, alt + W / 2 + H + 0.02, 0));
    g.add(at(caixa(0.5, 0.35, 0.5, COR.pintura, ["M001"], "Boca de carga"), -L * 0.25, alt + W / 2 + H + 0.2, 0));
    g.add(at(caixa(0.6, 0.18, 0.35, COR.estrutura, ["M003"], "Comporta de descarga"), 0, alt - 0.05, 0));
    g.add(at(cil(0.07, 0.07, L + 0.5, COR.martelo, ["M014", "M015"], "Eixo com rolamentos", 12), 0, alt + W / 2, 0, 0, 0, Math.PI / 2));
    [-1, 1].forEach(s => g.add(at(caixa(0.18, 0.16, 0.2, COR.martelo, ["M015"], "Mancal UCP 210"), s * (L / 2 + 0.15), alt + W / 2, 0)));
    g.add(at(redutor("M013"), L / 2 + 0.55, alt + W / 2, 0));
    g.add(at(motor(cv, cv > 20 ? "M012" : "M011"), L / 2 + 0.6, alt + W / 2 - 0.05, -0.7, 0, Math.PI / 2));
    return g;
  };
  E.moinho = (cv, grande) => {   // EQP-003 / EQP-004
    const s = grande ? 1.35 : 1;
    const g = grupo(at(caixa(2.2 * s, 0.16, 0.9 * s, COR.estrutura, ["M005", "M006"], "Base do moinho (perfil U)"), 0.25 * s, 0.08, 0));
    g.add(at(caixa(0.9 * s, 0.8 * s, 0.8 * s, COR.pintura, ["M003", "M019"], "Carcaça do moinho (chapa 6,3 mm)"), -0.35 * s, 0.16 + 0.4 * s, 0));
    g.add(at(peca(new T.CylinderGeometry(0.45 * s, 0.45 * s, 0.8 * s, 32, 1, false, 0, Math.PI), COR.pintura, ["M003", "M019"], "Câmara de moagem"),
      -0.35 * s, 0.16 + 0.8 * s, 0, Math.PI / 2, 0, -Math.PI / 2));
    g.add(at(funil(0.7 * s, 0.32 * s, 0.55 * s, COR.pintura, ["M001"], "Moega de alimentação"), -0.35 * s, 0.16 + 1.25 * s + 0.27 * s, 0));
    g.add(at(caixa(0.55 * s, 0.03, 0.55 * s, COR.peneira, ["M031"], "Peneira 3 mm (chapa perfurada)"), -0.35 * s, 0.2, 0));
    for (let i = 0; i < 6; i++) g.add(at(caixa(0.05, 0.22 * s, 0.6 * s, COR.martelo, ["M032"], "Martelos temperados"), -0.35 * s + Math.cos(i) * 0.2 * s, 0.16 + 0.75 * s + Math.sin(i) * 0.2 * s, 0, 0, 0, i));
    g.add(at(caixa(0.4, 0.3, 0.6 * s, COR.martelo, ["M014", "M015"], "Acoplamento e mancais"), 0.3 * s, 0.16 + 0.4 * s, 0));
    g.add(at(motor(cv, cv > 20 ? "M012" : "M011"), 0.95 * s, 0.16 + 0.32 * s, 0));
    return g;
  };
  E.elevador = (alt) => {   // EQP-005
    const H = alt || 12;
    const g = grupo(at(caixa(0.9, 1.1, 0.75, COR.pintura, ["M001", "M019"], "Pé do elevador (bota)"), 0, 0.55, 0));
    [-0.22, 0.22].forEach(z => g.add(at(caixa(0.32, H - 1.8, 0.28, COR.pintura, ["M001", "M019"], "Tubo do elevador"), 0, 1.1 + (H - 1.8) / 2, z)));
    for (let y = 2.5; y < H - 1; y += 2.5) g.add(at(caixa(0.4, 0.05, 0.75, COR.estrutura, ["M006"], "Travamento de cantoneira"), 0, y, 0));
    g.add(at(caixa(0.9, 0.9, 0.75, COR.pintura, ["M001", "M003"], "Cabeça do elevador"), 0, H - 0.75, 0));
    g.add(at(peca(new T.CylinderGeometry(0.45, 0.45, 0.75, 28, 1, false, 0, Math.PI), COR.pintura, ["M001"], "Capacete da cabeça"), 0, H - 0.3, 0, Math.PI / 2, 0, -Math.PI / 2));
    g.add(at(caixa(0.3, 0.3, 1.2, COR.pintura, ["M001"], "Bica de descarga"), 0.5, H - 1.1, 0, 0, Math.PI / 2, -0.6));
    g.add(at(peca(new T.TorusGeometry(0.33, 0.03, 8, 32), COR.correia, ["M016"], "Correia de lona 6\""), 0, H - 0.3, -0.45));
    for (let i = 0; i < 8; i++) g.add(at(caixa(0.12, 0.08, 0.16, COR.caneca, ["M017"], "Canecas plásticas 6\""), Math.cos(i * 0.8) * 0.37, H - 0.3 + Math.sin(i * 0.8) * 0.37, -0.45, 0, 0, i * 0.8));
    g.add(at(motor(5, "M010"), 0.75, H - 0.6, 0.15, 0, Math.PI / 2));
    g.add(at(redutor("M013"), 0.6, H - 0.55, -0.15));
    return g;
  };
  E.roscaTubular = (L) => {   // EQP-006
    const len = L || 6, ang = 0.42;
    const g = new T.Group();
    const corpo = grupo(at(cil(0.12, 0.12, len, COR.pintura, ["M007", "M019"], "Tubo da rosca (tubo 6\")"), len / 2, 0, 0, 0, 0, Math.PI / 2),
      at(motor(2, "M009"), len + 0.45, 0.05, 0),
      at(funil(0.5, 0.22, 0.4, COR.pintura, ["M001"], "Moega de entrada"), 0.4, 0.32, 0));
    const helice = new T.Group();
    for (let i = 0; i < 18; i++) helice.add(at(caixa(0.02, 0.2, 0.06, COR.martelo, ["M001", "M008"], "Helicoide"), 0.3 + i * (len - 0.6) / 18, 0, 0, i * 0.7));
    corpo.add(helice);
    corpo.rotation.z = ang; corpo.position.y = 0.35;
    g.add(corpo);
    g.add(at(caixa(0.07, Math.sin(ang) * len * 0.75, 0.07, COR.estrutura, ["M006"], "Cavalete"), Math.cos(ang) * len * 0.75, Math.sin(ang) * len * 0.75 / 2 + 0.1, 0));
    return g;
  };
  E.roscaCalha = (L) => {   // EQP-007
    const len = L || 4;
    const g = grupo(pernas(len * 0.85, 0.35, 0.6));
    g.add(at(peca(new T.CylinderGeometry(0.2, 0.2, len, 24, 1, false, 0, Math.PI), COR.pintura, ["M001", "M019"], "Calha em U"), 0, 0.82, 0, Math.PI / 2, 0, Math.PI / 2));
    [-0.2, 0.2].forEach(z => g.add(at(caixa(len, 0.2, 0.02, COR.pintura, ["M001"], "Lateral da calha"), 0, 0.92, z)));
    g.add(at(caixa(len, 0.02, 0.42, COR.chapa, ["M001", "M022"], "Tampa parafusada"), 0, 1.03, 0));
    g.add(at(motor(2, "M009"), len / 2 + 0.45, 0.82, 0));
    return g;
  };
  E.redler = (L) => {   // EQP-008
    const len = L || 10;
    const g = new T.Group();
    g.add(at(caixa(len, 0.42, 0.5, COR.pintura, ["M001", "M003", "M019"], "Caixa do transportador Redler"), 0, 0.21, 0));
    g.add(at(caixa(0.9, 0.6, 0.6, COR.pintura, ["M003"], "Cabeça de acionamento"), len / 2 - 0.2, 0.3, 0));
    for (let x = -len / 2 + 0.6; x < len / 2 - 0.6; x += 1.2) g.add(at(caixa(0.06, 0.06, 0.56, COR.estrutura, ["M006"], "Flange de emenda"), x, 0.44, 0));
    for (let x = -len / 2 + 1; x < len / 2 - 1; x += 2.2) g.add(at(caixa(0.3, 0.25, 0.3, COR.pintura, ["M001"], "Saída com gaveta"), x, -0.12, 0));
    g.add(at(motor(5, "M010"), len / 2 + 0.25, 0.35, -0.6, 0, Math.PI / 2));
    g.add(at(redutor("M013"), len / 2 + 0.05, 0.3, -0.3));
    return g;
  };
  E.ensacadeira = () => {   // EQP-009
    const g = grupo(pernas(0.9, 0.9, 1.9));
    g.add(at(funil(1.0, 0.35, 0.8, COR.pintura, ["M001", "M019"], "Moega de produto acabado"), 0, 2.4, 0));
    g.add(at(caixa(0.55, 0.45, 0.55, COR.pintura, ["M001"], "Caçamba de pesagem"), 0, 1.75, 0));
    [-1, 1].forEach(s => g.add(at(cil(0.04, 0.04, 0.1, COR.celula, ["M026"], "Célula de carga 1.000 kg", 12), s * 0.3, 2.02, 0)));
    g.add(at(cil(0.14, 0.18, 0.35, COR.chapa, ["M001"], "Bico ensacador"), 0, 1.35, 0));
    g.add(at(caixa(0.5, 0.75, 0.32, COR.saco, [], "Saco de 25 kg"), 0, 0.85, 0));
    g.add(at(caixa(1.8, 0.1, 0.45, COR.correia, ["M016"], "Esteira de saída"), 0.8, 0.42, 0));
    g.add(at(painelEletrico(0.7), -0.85, 1.4, 0, 0, Math.PI / 2));
    return g;
  };
  E.peneira = () => {   // EQP-010
    const g = grupo(at(caixa(2.8, 0.14, 1.1, COR.estrutura, ["M005"], "Base da peneira"), 0, 0.07, 0));
    const tambor = cil(0.42, 0.42, 2.4, COR.peneira, ["M031"], "Tambor de chapa perfurada", 28, { wireframe: false, transparent: true, opacity: 0.75 });
    g.add(at(tambor, 0, 1.0, 0, 0, 0, Math.PI / 2 + 0.08));
    g.add(at(caixa(2.6, 0.5, 1.0, COR.pintura, ["M001", "M019"], "Coifa"), 0, 1.25, 0));
    [-1, 1].forEach(s => g.add(at(caixa(0.12, 0.85, 0.12, COR.estrutura, ["M006"], "Suporte"), s * 1.15, 0.55, 0)));
    g.add(at(funil(0.6, 0.25, 0.4, COR.pintura, ["M001"], "Saída de impurezas"), -0.6, 0.42, 0));
    g.add(at(motor(2, "M009"), 1.6, 0.4, 0));
    return g;
  };
  E.silo = () => {   // EQP-011 (20 m³)
    const D = 2.75, Hc = 2.6, Hk = 1.4, alt = 1.6;
    const g = grupo(pernas(D * 0.72, D * 0.72, alt + Hk * 0.6));
    g.add(at(cil(D / 2, D / 2, Hc, COR.chapa, ["M001"], "Corpo do silo (chapa 3 mm)", 40), 0, alt + Hk + Hc / 2, 0));
    for (let y = 0.5; y < Hc; y += 0.65) g.add(at(peca(new T.TorusGeometry(D / 2 + 0.01, 0.025, 6, 40), COR.estrutura, ["M006"], "Anel de reforço"), 0, alt + Hk + y, 0, Math.PI / 2));
    g.add(at(cil(D / 2, 0.18, Hk, COR.chapa, ["M003"], "Fundo cônico (chapa 6,3 mm)", 40), 0, alt + Hk / 2, 0));
    g.add(at(cil(0.1, D / 2, 0.45, COR.pintura, ["M001", "M019"], "Teto cônico", 40), 0, alt + Hk + Hc + 0.22, 0));
    g.add(at(cil(0.15, 0.15, 0.35, COR.pintura, ["M001"], "Saída com registro"), 0, alt - 0.15, 0));
    const esc = new T.Group();
    [-0.2, 0.2].forEach(x => esc.add(at(caixa(0.04, Hc + Hk, 0.04, COR.estrutura, ["M006"], "Escada"), x, 0, 0)));
    for (let y = -(Hc + Hk) / 2 + 0.2; y < (Hc + Hk) / 2; y += 0.35) esc.add(at(caixa(0.4, 0.03, 0.03, COR.estrutura, ["M006"], "Degrau"), 0, y, 0));
    g.add(at(esc, 0, alt + (Hc + Hk) / 2, D / 2 + 0.12));
    return g;
  };
  E.valvula = () => {   // EQP-012
    const g = grupo(at(caixa(0.5, 0.45, 0.5, COR.pintura, ["M001", "M019"], "Corpo da válvula direcional"), 0, 0.6, 0),
      at(cil(0.14, 0.14, 0.4, COR.pintura, ["M007"], "Entrada"), 0, 1.0, 0));
    for (let i = 0; i < 4; i++) g.add(at(cil(0.1, 0.1, 0.7, COR.pintura, ["M007"], "Saída"), Math.cos(i * Math.PI / 2) * 0.35, 0.22, Math.sin(i * Math.PI / 2) * 0.35, Math.sin(i * Math.PI / 2) * 0.6, 0, -Math.cos(i * Math.PI / 2) * 0.6));
    g.add(at(redutor("M013"), 0, 0.95, 0.4));
    return g;
  };
  E.cone = () => {   // EQP-013
    const g = grupo(at(cil(0.6, 0.15, 0.7, COR.pintura, ["M001", "M019"], "Cone vibratório", 32), 0, 0.75, 0),
      at(peca(new T.TorusGeometry(0.61, 0.04, 8, 32), COR.estrutura, ["M006", "M022"], "Flange"), 0, 1.1, 0, Math.PI / 2),
      at(cil(0.12, 0.12, 0.3, COR.chapa, ["M001"], "Bocal de saída"), 0, 0.25, 0));
    g.add(at(motor(2, "M009"), 0.55, 0.7, 0, 0, 0, 0.5));
    return g;
  };
  E.cacamba = () => {   // EQP-014
    const g = grupo(pernas(1.4, 1.4, 1.5));
    g.add(at(funil(1.6, 0.4, 1.1, COR.pintura, ["M001", "M019"], "Caçamba de pesagem"), 0, 2.15, 0));
    g.add(at(caixa(1.25, 0.35, 1.25, COR.pintura, ["M001"], "Corpo da caçamba"), 0, 2.85, 0));
    [[-1, -1], [1, -1], [-1, 1], [1, 1]].forEach(([a, b]) => g.add(at(cil(0.05, 0.05, 0.12, COR.celula, ["M026"], "Célula de carga 1.000 kg", 12), a * 0.62, 2.6, b * 0.62)));
    g.add(at(caixa(0.4, 0.15, 0.4, COR.estrutura, ["M003"], "Comporta pneumática"), 0, 1.5, 0));
    g.add(at(painelEletrico(0.6), 1.0, 1.3, 0, 0, -Math.PI / 2));
    return g;
  };
  E.alimentador = () => {   // EQP-015
    const g = grupo(at(cil(0.3, 0.3, 0.6, COR.pintura, ["M003", "M019"], "Carcaça do alimentador rotativo"), 0, 0.5, 0, Math.PI / 2),
      at(caixa(0.6, 0.06, 0.6, COR.estrutura, ["M003"], "Flange superior"), 0, 0.83, 0),
      at(caixa(0.6, 0.06, 0.6, COR.estrutura, ["M003"], "Flange inferior"), 0, 0.17, 0));
    g.add(at(redutor("M013"), 0, 0.5, 0.55, 0, Math.PI / 2));
    return g;
  };
  E.skip = () => {   // EQP-016
    const H = 9, g = new T.Group();
    [[-0.6, -0.6], [0.6, -0.6], [-0.6, 0.6], [0.6, 0.6]].forEach(([x, z]) => g.add(at(caixa(0.12, H, 0.12, COR.estrutura, ["M005"], "Coluna da torre"), x, H / 2, z)));
    for (let y = 1; y < H; y += 1.5) [0.6, -0.6].forEach(z => g.add(at(caixa(1.3, 0.06, 0.06, COR.estrutura, ["M006"], "Contraventamento"), 0, y, z, 0, 0, 0.5)));
    g.add(at(caixa(1.0, 0.8, 1.0, COR.pintura, ["M001", "M019"], "Caçamba do skip"), 0, 3.2, 0));
    g.add(at(caixa(1.4, 0.6, 1.4, COR.pintura, ["M003"], "Cabeçote"), 0, H + 0.3, 0));
    g.add(at(motor(5, "M010"), 0.2, H + 0.85, 0));
    g.add(at(cil(0.02, 0.02, H - 3.6, COR.cabo, ["M029"], "Cabo de aço", 6), 0.3, (H + 3.6) / 2, 0));
    return g;
  };

  // ---- peças de reposição ----------------------------------------------------
  const P = {};
  P.martelos = () => { const g = new T.Group(); for (let i = 0; i < 24; i++) g.add(at(caixa(0.05, 0.2, 0.06, COR.martelo, ["M032"], "Martelo temperado"), (i % 6) * 0.1 - 0.25, 0.1, Math.floor(i / 6) * 0.12 - 0.18)); return g; };
  P.peneira = () => grupo(at(peca(new T.CylinderGeometry(0.45, 0.45, 0.6, 28, 1, true, 0, Math.PI), COR.peneira, ["M031"], "Peneira 3 mm", { side: T.DoubleSide }), 0, 0.3, 0, Math.PI / 2, 0, 0));
  P.correia = () => grupo(at(cil(0.3, 0.3, 0.16, COR.correia, ["M016"], "Rolo de correia 6\""), 0, 0.3, 0, Math.PI / 2));
  P.canecas = () => { const g = new T.Group(); for (let i = 0; i < 10; i++) g.add(at(caixa(0.16, 0.1, 0.12, COR.caneca, ["M017"], "Caneca plástica 6\""), (i % 5) * 0.2 - 0.4, 0.05 + Math.floor(i / 5) * 0.11, 0)); return g; };
  P.rolamento = () => grupo(at(peca(new T.TorusGeometry(0.09, 0.035, 12, 32), COR.martelo, ["M014"], "Rolamento 22210"), 0, 0.12, 0), at(cil(0.05, 0.05, 0.05, COR.celula, ["M014"], "Anel interno", 24), 0, 0.12, 0, Math.PI / 2));
  P.motor = (cv, cod) => grupo(at(motor(cv, cod), 0, 0.3, 0));
  P.redutor = () => grupo(at(redutor("M013"), 0, 0.25, 0));
  P.helicoide = () => {
    const pts = []; for (let t = 0; t <= 1; t += 0.005) pts.push(new T.Vector3(t * 3 - 1.5, Math.cos(t * 60) * 0.12, Math.sin(t * 60) * 0.12));
    return grupo(at(peca(new T.TubeGeometry(new T.CatmullRomCurve3(pts), 600, 0.02, 6), COR.martelo, ["M001", "M023"], "Helicoide"), 0, 0.2, 0),
      at(cil(0.03, 0.03, 3.1, COR.martelo, ["M008"], "Eixo (barra SAE 1045)", 12), 0, 0.2, 0, 0, 0, Math.PI / 2));
  };
  P.pas = () => { const g = grupo(at(cil(0.04, 0.04, 2.2, COR.martelo, ["M003"], "Eixo"), 0, 0.3, 0, 0, 0, Math.PI / 2)); for (let i = 0; i < 8; i++) g.add(at(caixa(0.18, 0.04, 0.3, COR.pintura, ["M003", "M022"], "Pá"), i * 0.28 - 1, 0.3, 0, i * 0.8)); return g; };
  P.celula = () => grupo(at(caixa(0.18, 0.06, 0.05, COR.celula, ["M026"], "Célula de carga 1.000 kg"), 0, 0.03, 0));
  P.painel = () => grupo(at(painelEletrico(1.2), 0, 0.55, 0));

  // ---- catálogo --------------------------------------------------------------
  const CATALOGO = {
    "EQP-001": () => E.misturador(1000, 15), "EQP-002": () => E.misturador(2000, 30), "EQP-003": () => E.moinho(15, false),
    "EQP-004": () => E.moinho(30, true), "EQP-005": () => E.elevador(12), "EQP-006": () => E.roscaTubular(6),
    "EQP-007": () => E.roscaCalha(4), "EQP-008": () => E.redler(10), "EQP-009": () => E.ensacadeira(), "EQP-010": () => E.peneira(),
    "EQP-011": () => E.silo(), "EQP-012": () => E.valvula(), "EQP-013": () => E.cone(), "EQP-014": () => E.cacamba(),
    "EQP-015": () => E.alimentador(), "EQP-016": () => E.skip(),
    "PEC-001": P.martelos, "PEC-002": P.peneira, "PEC-003": P.correia, "PEC-004": P.canecas, "PEC-005": P.rolamento,
    "PEC-006": () => P.motor(15, "M011"), "PEC-007": () => P.motor(5, "M010"), "PEC-008": P.redutor, "PEC-009": P.helicoide,
    "PEC-010": P.pas, "PEC-011": P.celula, "PEC-012": P.painel,
  };

  // fábrica completa: arranjo dos equipamentos da estrutura num galpão
  function fabrica(bom) {
    const g = new T.Group(), qtd = Object.fromEntries(bom.map(b => [b.c, b.q]));
    const marca = (obj, cod) => { obj.userData.eq = cod; obj.traverse(o => { if (o.isMesh) o.userData.eq = cod; }); return obj; };
    const n = c => qtd[c] || 0;
    const silos = n("EQP-011"), passo = 3.3;
    const larguraSilos = Math.max(1, silos) * passo;
    // silos em linha, no fundo
    for (let i = 0; i < silos; i++) g.add(marca(at(E.silo(), i * passo - larguraSilos / 2 + passo / 2, 0, -4), "EQP-011"));
    const topoSilo = 1.6 + 1.4 + 2.6 + 0.5;
    // Redler sobre os silos
    for (let i = 0; i < n("EQP-008"); i++) g.add(marca(at(E.redler(Math.max(6, larguraSilos)), 0, topoSilo + i * 0.7, -4 + (i % 2 ? 0.6 : 0)), "EQP-008"));
    // elevadores ao lado dos silos
    for (let i = 0; i < n("EQP-005"); i++) g.add(marca(at(E.elevador(topoSilo + 3), -larguraSilos / 2 - 1.4 - i * 1.4, 0, -3.2), "EQP-005"));
    // válvulas no topo dos elevadores
    for (let i = 0; i < n("EQP-012"); i++) g.add(marca(at(E.valvula(), -larguraSilos / 2 - 1.4 - (i % Math.max(1, n("EQP-005"))) * 1.4, topoSilo + 1.6 + Math.floor(i / Math.max(1, n("EQP-005"))) * 1.4, -2.2), "EQP-012"));
    // peneiras e cones sob os silos
    for (let i = 0; i < n("EQP-013"); i++) g.add(marca(at(E.cone(), i * passo - larguraSilos / 2 + passo / 2, 0, -1.8), "EQP-013"));
    for (let i = 0; i < n("EQP-015"); i++) g.add(marca(at(E.alimentador(), (i + n("EQP-013")) * passo - larguraSilos / 2 + passo / 2, 0, -1.9), "EQP-015"));
    // linha de processo na frente: peneira -> moinho -> caçamba -> misturador -> ensacadeira
    let x = -larguraSilos / 2 - 0.5;
    const linha = (cod, criar, largura) => { for (let i = 0; i < n(cod); i++) { g.add(marca(at(criar(), x + largura / 2, 0, 2.2), cod)); x += largura + 0.8; } };
    linha("EQP-010", E.peneira, 3.2);
    linha("EQP-003", () => E.moinho(15, false), 2.4);
    linha("EQP-004", () => E.moinho(30, true), 3.2);
    linha("EQP-014", E.cacamba, 1.8);
    linha("EQP-001", () => E.misturador(1000, 15), 3.6);
    linha("EQP-002", () => E.misturador(2000, 30), 4.4);
    linha("EQP-009", E.ensacadeira, 2.8);
    // roscas ligando as máquinas
    for (let i = 0; i < n("EQP-006"); i++) g.add(marca(at(E.roscaTubular(5), -larguraSilos / 2 + i * 4, 0, 0.2, 0, 0.3), "EQP-006"));
    for (let i = 0; i < n("EQP-007"); i++) g.add(marca(at(E.roscaCalha(4), -larguraSilos / 2 + i * 4.6 + 2, 0, -0.2), "EQP-007"));
    for (let i = 0; i < n("EQP-016"); i++) g.add(marca(at(E.skip(), larguraSilos / 2 + 2, 0, -3), "EQP-016"));
    g.add(at(painelEletrico(1.4), x + 1, 0.75, 2.2));
    return g;
  }

  window.Modelos3D = {
    COR,
    construir(codigo, produto) {
      if (produto && produto.t === "Fábrica completa") return fabrica(produto.bom);
      const f = CATALOGO[codigo];
      const g = f ? f() : grupo(caixa(0.5, 0.5, 0.5, COR.chapa, [], produto ? produto.d : codigo));
      g.traverse(o => { if (o.isMesh) o.userData.eq = codigo; });
      return g;
    },
  };
})();
