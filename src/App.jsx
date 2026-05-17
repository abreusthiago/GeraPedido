import React, { useMemo, useState } from 'react';
import ExcelJS from 'exceljs';
import { saveAs } from 'file-saver';
import './index.css';

const TEXTS = {
  pt: {
    title: 'Pedido da Loja',
    catalog: 'Catálogo de produtos',
    currentOrder: 'Pedido atual',
    customerData: 'Dados do cliente',
    orderSummary: 'Resumo do pedido',
    fullName: 'Nome completo',
    cpf: 'CPF',
    phone: 'Número de telefone com DDD',
    postalCode: 'Código postal (CEP)',
    city: 'Cidade',
    state: 'Estado',
    country: 'País',
    address: 'Endereço (com número e complemento se houver)',
    size: 'Tamanho',
    qty: 'Qtd',
    type: 'Tipo',
    custom: 'Personalização',
    product: 'Produto',
    action: 'Ação',
    remove: 'Remover',
    addToOrder: 'Adicionar ao pedido',
    addAnother: 'Adicionar outro item',
    generateExcel: 'Gerar Excel',
    copyMessage: 'Copiar mensagem',
    itemsInOrder: 'Itens no pedido',
    totalPieces: 'Total de peças',
    footer: 'O arquivo Excel será gerado com duas abas: Cliente e Pedido.',
    translate: '中文',
  },
  zh: {
    title: '订单',
    catalog: '商品目录',
    currentOrder: '当前订单',
    customerData: '客户信息',
    orderSummary: '订单汇总',
    fullName: '姓名',
    cpf: 'CPF',
    phone: '带区号电话',
    postalCode: '邮政编码',
    city: '城市',
    state: '州',
    country: '国家',
    address: '地址（含门牌号和补充信息）',
    size: '尺码',
    qty: '数量',
    type: '类型',
    custom: '定制内容',
    product: '商品',
    action: '操作',
    remove: '删除',
    addToOrder: '加入订单',
    addAnother: '再添加一项',
    generateExcel: '生成 Excel',
    copyMessage: '复制消息',
    itemsInOrder: '订单项目数',
    totalPieces: '总件数',
    footer: 'Excel 文件将生成两个工作表：客户 和 订单。',
    translate: 'PT',
  },
};

const PRODUCTS = [
  { id: 'BRA-AM-JOG-2026', name: 'Camisa Brasil 2026 uniforme 1 amarela masculina versão jogador', image: '/camisas/bra-am-jog-2026.jpeg' },
  { id: 'BRA-AM-FEM-2026', name: 'Camisa Brasil 2026 uniforme 1 amarela feminina', image: '/camisas/bra-am-fem-2026.jpeg' },
  { id: 'BRA-AZ-FEM-2026', name: 'Camisa Brasil 2026 uniforme 2 azul feminina', image: '/camisas/bra-az-fem-2026.jpeg' },
  { id: 'BRA-INF-2026', name: 'Camisa Brasil 2026 uniforme 1 amarela infantil', image: '/camisas/bra-inf-2026.jpeg' },
];

const WARNING = 'Por favor, verifique o preenchimento correto das informações solicitadas. Não nos responsabilizamos se o pacote for retido pela alfândega devido a nome incompleto ou dados incorretos.';

const createLine = (productId = PRODUCTS[0].id) => {
  const product = PRODUCTS.find((p) => p.id === productId) || PRODUCTS[0];
  return { productId: product.id, productName: product.name, size: '', qty: 1, type: '', custom: '' };
};

export default function App() {
  const [lang, setLang] = useState('pt');
  const t = TEXTS[lang];

  const [customer, setCustomer] = useState({
    fullName: '',
    cpf: '',
    phone: '',
    postalCode: '',
    city: '',
    state: '',
    country: 'Brasil',
    address: '',
  });

  const [items, setItems] = useState([]);
  const totalQty = useMemo(() => items.reduce((sum, item) => sum + Number(item.qty || 0), 0), [items]);

  const updateCustomer = (key, value) => setCustomer((prev) => ({ ...prev, [key]: value }));

  const updateItem = (index, key, value) =>
    setItems((prev) =>
      prev.map((item, i) => {
        if (i !== index) return item;
        if (key === 'productId') {
          const product = PRODUCTS.find((p) => p.id === value) || PRODUCTS[0];
          return { ...item, productId: product.id, productName: product.name };
        }
        return { ...item, [key]: value };
      })
    );

  const addFromCard = (productId, cardState) => {
  const product = PRODUCTS.find((p) => p.id === productId) || PRODUCTS[0];
  setItems((prev) => [
    ...prev,
    {
      productId: product.id,
      productName: product.name,
      size: cardState.size || '',
      qty: Number(cardState.qty || 1),
      type: cardState.type || '',
      custom: cardState.custom || '',
    },
  ]);
};

  const removeItem = (index) => setItems((prev) => prev.filter((_, i) => i !== index));

  const imageToBase64 = async (url) => {
    const res = await fetch(url);
    const blob = await res.blob();
    return await new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onloadend = () => resolve(reader.result);
      reader.onerror = reject;
      reader.readAsDataURL(blob);
    });
  };

  const generateExcel = async () => {
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Pedido da Loja';
    wb.created = new Date();

    const wsCustomer = wb.addWorksheet('Cliente');
    wsCustomer.columns = [
      { header: 'Campo', key: 'field', width: 42 },
      { header: 'Valor', key: 'value', width: 86 },
    ];
    wsCustomer.addRows([
      ['Nome completo', customer.fullName],
      ['CPF', customer.cpf],
      ['Número de telefone com DDD', customer.phone],
      ['Código postal (CEP)', customer.postalCode],
      ['Cidade', customer.city],
      ['Estado', customer.state],
      ['País', customer.country],
      ['Endereço (com número e complemento se houver)', customer.address],
      ['Aviso', WARNING],
    ]);
    wsCustomer.getRow(1).font = { bold: true };
    wsCustomer.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } };
    wsCustomer.eachRow((row, n) => {
      row.height = n === 1 ? 22 : 20;
    });

    const wsOrder = wb.addWorksheet('Pedido');
    wsOrder.columns = [
      { header: 'Imagem / 图片', key: 'image', width: 14 },
      { header: 'Modelo da camisa / 衣服款式', key: 'product', width: 36 },
      { header: 'Tamanho / 尺寸', key: 'size', width: 14 },
      { header: 'Quantidade / 数量', key: 'qty', width: 12 },
      { header: 'Cor / 颜色', key: 'color', width: 14 },
      { header: 'Personalização / 个性化姓名+号码', key: 'custom', width: 28 },
      { header: 'Gênero / 性别', key: 'gender', width: 14 },
      { header: 'Jogador/Torcedor / 球员/球迷版', key: 'mode', width: 24 },
      { header: 'Tamanho das costas / 后背尺码', key: 'backsize', width: 18 },
    ];

    wsOrder.getRow(1).font = { bold: true };
    wsOrder.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9EAD3' } };
    wsOrder.getRow(1).alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    wsOrder.getRow(1).height = 34;

    const mapGender = (type) => {
      if (type === 'Jogador') return 'M/男';
      if (type === 'Torcedor') return 'F/女';
      return '';
    };

    const mapMode = (type) => {
      if (type === 'Jogador') return 'Jogador/球员版';
      if (type === 'Torcedor') return 'Torcedor/球迷版';
      return '';
    };

    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      const rowNum = i + 2;
      const row = wsOrder.getRow(rowNum);
      row.height = 60;
      row.getCell(2).value = item.productName;
      row.getCell(3).value = item.size || '';
      row.getCell(4).value = Number(item.qty || 1);
      row.getCell(5).value = '';
      row.getCell(6).value = item.custom || '';
      row.getCell(7).value = mapGender(item.type);
      row.getCell(8).value = mapMode(item.type);
      row.getCell(9).value = item.backsize || item.size || '';
      row.alignment = { vertical: 'middle', wrapText: true };
      row.eachCell((cell) => {
        cell.border = {
          top: { style: 'thin' },
          left: { style: 'thin' },
          bottom: { style: 'thin' },
          right: { style: 'thin' },
        };
      });

      const product = PRODUCTS.find((p) => p.id === item.productId);
      if (product?.image) {
        try {
          const dataUrl = await imageToBase64(product.image);
          const ext = dataUrl.startsWith('data:image/png') ? 'png' : 'jpeg';
          const imgId = wb.addImage({ base64: dataUrl, extension: ext });
          wsOrder.addImage(imgId, { tl: { col: 0, row: rowNum - 1 }, ext: { width: 52, height: 52 } });
        } catch (e) {}
      }
    }

    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    saveAs(blob, `pedido-${customer.fullName || 'cliente'}.xlsx`);
  };

  const copyMessage = async () => {
    const lines = [
      'Pedido da loja',
      `Nome: ${customer.fullName}`,
      `Telefone: ${customer.phone}`,
      `CPF: ${customer.cpf || '-'}`,
      `Endereço: ${customer.address}`,
      `Cidade/Estado: ${customer.city} - ${customer.state}`,
      `País: ${customer.country}`,
      `CEP: ${customer.postalCode}`,
      '',
      'Itens do pedido:',
      ...items.map(
        (item, i) =>
          `${i + 1}. ${item.productName || '-'} | Cód: ${item.productId} | Tam: ${item.size || '-'} | Qtd: ${item.qty || 1} | Tipo: ${item.type || '-'} | Personalização: ${item.custom || '-'}`
      ),
      '',
      `Itens: ${items.length}`,
      `Total de peças: ${totalQty}`,
      '',
      'Por favor, confira também o arquivo Excel do pedido.',
    ];
    await navigator.clipboard.writeText(lines.join('\n'));
    alert('Mensagem copiada com sucesso.');
  };

  return (
    <div className="page">
      <div className="header" style={{ position: 'relative' }}>
        <h1>{t.title}</h1>
        <button className="lang-btn" onClick={() => setLang((prev) => (prev === 'pt' ? 'zh' : 'pt'))}>
          {t.translate}
        </button>
      </div>

      <div className="warning">{WARNING}</div>

      <div className="layout">
        <section className="panel left-panel">
          <h2>{t.catalog}</h2>
          <div className="catalog">
            {PRODUCTS.map((product) => (
              <ProductCard key={product.id} product={product} onAdd={addFromCard} t={t} />
            ))}
          </div>

          <h2 style={{ marginTop: '18px' }}>{t.currentOrder}</h2>
          <div className="order-list">
            {items.map((item, index) => (
              <div className="order-card" key={index}>
                <div className="order-card-top">
                  <div className="order-card-thumb-wrap">
                    <img className="order-card-thumb" src={PRODUCTS.find((p) => p.id === item.productId)?.image} alt={item.productName} />
                  </div>
                  <div className="order-card-info">
                    <div className="order-card-name">{item.productName}</div>
                    <div className="order-card-code">Código: {item.productId}</div>
                  </div>
                  <div className="order-card-remove-wrap">
                    {items.length > 1 ? (
                      <button className="remove-btn small" onClick={() => removeItem(index)}>
                        {t.remove}
                      </button>
                    ) : (
                      <span className="muted">-</span>
                    )}
                  </div>
                </div>

                <div className="order-grid">
                  <div>
                    <label>{t.product}</label>
                    <select value={item.productId} onChange={(e) => updateItem(index, 'productId', e.target.value)}>
                      {PRODUCTS.map((p) => (
                        <option key={p.id} value={p.id}>
                          {p.name}
                        </option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label>{t.size}</label>
                    <input value={item.size} onChange={(e) => updateItem(index, 'size', e.target.value)} placeholder="Ex: M" />
                  </div>

                  <div>
                    <label>{t.qty}</label>
                    <input type="number" min="1" value={item.qty} onChange={(e) => updateItem(index, 'qty', e.target.value)} />
                  </div>

                  <div>
                    <label>{t.type}</label>
                    <select value={item.type} onChange={(e) => updateItem(index, 'type', e.target.value)}>
                      <option value=""></option>
                      <option value="Jogador">Jogador</option>
                      <option value="Torcedor">Torcedor</option>
                    </select>
                  </div>

                  <div className="full-span">
                    <label>{t.custom}</label>
                    <input value={item.custom} onChange={(e) => updateItem(index, 'custom', e.target.value)} placeholder="Ex: Neymar 10" />
                  </div>
                </div>
              </div>
            ))}
          </div>

          <button className="btn btn-ghost add-btn" onClick={() => addFromCard(PRODUCTS[0].id, createLine(PRODUCTS[0].id))}>
            {t.addAnother}
          </button>
        </section>

        <section className="panel right-panel">
          <h2>{t.customerData}</h2>

          <div className="field-row">
            <div>
              <label>{t.fullName}</label>
              <input value={customer.fullName} onChange={(e) => updateCustomer('fullName', e.target.value)} />
            </div>
            <div>
              <label>{t.cpf}</label>
              <input value={customer.cpf} onChange={(e) => updateCustomer('cpf', e.target.value)} />
            </div>
          </div>

          <div className="field-row">
            <div>
              <label>{t.phone}</label>
              <input value={customer.phone} onChange={(e) => updateCustomer('phone', e.target.value)} />
            </div>
            <div>
              <label>{t.postalCode}</label>
              <input value={customer.postalCode} onChange={(e) => updateCustomer('postalCode', e.target.value)} />
            </div>
          </div>

          <div className="field-row">
            <div>
              <label>{t.city}</label>
              <input value={customer.city} onChange={(e) => updateCustomer('city', e.target.value)} />
            </div>
            <div>
              <label>{t.state}</label>
              <input value={customer.state} onChange={(e) => updateCustomer('state', e.target.value)} />
            </div>
          </div>

          <div className="field-row">
            <div>
              <label>{t.country}</label>
              <input value={customer.country} onChange={(e) => updateCustomer('country', e.target.value)} />
            </div>
            <div>
              <label>{t.address}</label>
              <input value={customer.address} onChange={(e) => updateCustomer('address', e.target.value)} />
            </div>
          </div>

          <h2>{t.orderSummary}</h2>
          <div className="summary-box">
            <div>
              {t.itemsInOrder}: <strong>{items.length}</strong>
            </div>
            <div>
              {t.totalPieces}: <strong>{totalQty}</strong>
            </div>
          </div>

          <button className="btn btn-primary" onClick={generateExcel}>
            {t.generateExcel}
          </button>
          <button className="btn btn-secondary" onClick={copyMessage}>
            {t.copyMessage}
          </button>
          <p className="footer-note">{t.footer}</p>
        </section>
      </div>
    </div>
  );
}

function ProductCard({ product, onAdd, t }) {
  const [size, setSize] = useState('');
  const [qty, setQty] = useState(1);
  const [type, setType] = useState('');
  const [custom, setCustom] = useState('');

  const resetCard = () => {
  setSize('');
  setQty(1);
  setType('');
  setCustom('');
};

  return (
    <div className="catalog-card product-card">
      <img className="product-image" src={product.image} alt={product.name} />
      <div className="product-name">{product.name}</div>
      <div className="product-code">Código: {product.id}</div>

      <div className="card-form">
        <div>
          <label>{t.size}</label>
          <input value={size} onChange={(e) => setSize(e.target.value)} placeholder="Ex: M" />
        </div>
        <div>
          <label>{t.qty}</label>
          <input type="number" min="1" value={qty} onChange={(e) => setQty(e.target.value)} />
        </div>
        <div>
          <label>{t.type}</label>
          <select value={type} onChange={(e) => setType(e.target.value)}>
            <option value=""></option>
            <option value="Jogador">Jogador</option>
            <option value="Torcedor">Torcedor</option>
          </select>
        </div>
        <div>
          <label>{t.custom}</label>
          <input value={custom} onChange={(e) => setCustom(e.target.value)} placeholder="Ex: Neymar 10" />
        </div>
      </div>

      <button
        className="mini-add"
        onClick={() => {
          onAdd(product.id, { size, qty, type, custom });
          resetCard();
        }}
      >
  {t.addToOrder}
</button>
    </div>
  );
}