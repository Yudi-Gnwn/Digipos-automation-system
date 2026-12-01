// Keranjang hanya mengatur tampilan. Harga, kuantitas, dan stok diverifikasi lagi oleh Flask.
document.addEventListener('DOMContentLoaded', () => {
  const form = document.querySelector('#checkout-form');
  if (!form) return;
  const buttons = document.querySelectorAll('.product-choice');
  const list = document.querySelector('#cart-items');
  const totalEl = document.querySelector('#cart-total');
  const dataEl = document.querySelector('#cart-data');
  const payment = document.querySelector('#payment');
  const changeEl = document.querySelector('#cart-change');
  const cart = {};
  const money = n => 'Rp' + Number(n).toLocaleString('id-ID');
  const sum = () => Object.values(cart).reduce((t, i) => t + i.price * i.qty, 0);
  function updatePayment() {
    const remaining = Number(payment.value || 0) - sum();
    changeEl.textContent = remaining < 0 ? 'Kurang ' + money(-remaining) : money(remaining);
  }
  function draw() {
    list.replaceChildren();
    Object.values(cart).forEach(i => {
      const row = document.createElement('div');
      row.className = 'cart-line d-flex justify-content-between align-items-center';
      const desc = document.createElement('span');
      desc.textContent = i.name;
      const small = document.createElement('small');
      small.className = 'd-block text-muted';
      small.textContent = `${money(i.price)} × ${i.qty}`;
      desc.append(small);
      const remove = document.createElement('button');
      remove.type = 'button'; remove.className = 'btn btn-sm btn-outline-danger';
      remove.dataset.remove = i.id; remove.textContent = 'Hapus';
      row.append(desc, remove); list.append(row);
    });
    if (!Object.keys(cart).length) {
      const empty = document.createElement('p');
      empty.className = 'text-muted'; empty.textContent = 'Belum ada produk.'; list.append(empty);
    }
    totalEl.textContent = money(sum());
    dataEl.value = Object.values(cart).map(i => `${i.id}:${i.qty}`).join(',');
    updatePayment();
  }
  buttons.forEach(b => b.addEventListener('click', () => {
    const id = b.dataset.id;
    if (!cart[id]) cart[id] = {id, name:b.dataset.name, price:Number(b.dataset.price), qty:0, stock:Number(b.dataset.stock)};
    if (cart[id].qty < cart[id].stock) cart[id].qty++;
    draw();
  }));
  list.addEventListener('click', e => {
    const id = e.target.dataset.remove;
    if (id) { delete cart[id]; draw(); }
  });
  payment.addEventListener('input', updatePayment);
  form.addEventListener('submit', e => {
    if (!Object.keys(cart).length) { e.preventDefault(); alert('Keranjang masih kosong.'); }
    else if (Number(payment.value) < sum()) { e.preventDefault(); alert('Uang pembayaran kurang.'); }
  });
  draw();
});
