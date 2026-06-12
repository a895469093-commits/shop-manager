import { supabase } from '../lib/supabase.js'

let editingId = null
let currentShopId = ''

function modalHTML(product = {}) {
  return `
    <div class="modal-overlay" id="product-modal">
      <div class="modal">
        <h3>${product.id ? '编辑商品' : '新增商品'}</h3>
        <div class="form-group">
          <label>商品 ID</label>
          <input id="f-product-id" value="${product.product_id || ''}" placeholder="TikTok 商品 ID" />
        </div>
        <div class="form-group">
          <label>商品名称</label>
          <input id="f-product-name" value="${product.name || ''}" placeholder="商品名称" />
        </div>
        <div class="form-group">
          <label>评分</label>
          <input id="f-rating" value="${product.rating ?? ''}" placeholder="0.00" type="number" step="0.01" />
        </div>
        <div class="form-group">
          <label>库存</label>
          <input id="f-stock" value="${product.stock ?? ''}" placeholder="0" type="number" />
        </div>
        <div class="form-actions">
          <button class="btn btn-ghost" onclick="document.getElementById('product-modal').classList.remove('open')">取消</button>
          <button class="btn btn-primary" id="btn-save-product">保存</button>
        </div>
      </div>
    </div>
  `
}

export async function render() {
  document.getElementById('page-title').textContent = '商品管理'

  const { data: shops } = await supabase.from('shops').select('*').order('shop_id')
  if (!shops?.length) {
    document.getElementById('page-content').innerHTML = '<div class="card empty">请先在「店铺管理」中添加店铺</div>'
    return
  }

  if (!currentShopId) currentShopId = shops[0].shop_id

  const { data: products } = await supabase
    .from('products')
    .select('*')
    .eq('shop_id', currentShopId)
    .order('created_at', { ascending: false })

  document.getElementById('page-content').innerHTML = `
    <div id="alert" class="alert"></div>
    <div class="toolbar">
      <select id="shop-select" style="padding:8px 12px;border:1px solid #d9d9d9;border-radius:6px;font-size:14px">
        ${shops.map(s => `<option value="${s.shop_id}" ${s.shop_id === currentShopId ? 'selected' : ''}>${s.shop_name}</option>`).join('')}
      </select>
      <button class="btn btn-primary" id="btn-add-product">+ 新增商品</button>
    </div>
    <div class="card">
      <table>
        <thead>
          <tr><th>商品 ID</th><th>名称</th><th>评分</th><th>库存</th><th style="width:120px">操作</th></tr>
        </thead>
        <tbody id="product-tbody">
          ${(products ?? []).map(p => `
            <tr>
              <td><code>${p.product_id}</code></td>
              <td>${p.name || '-'}</td>
              <td>${p.rating ?? '-'}</td>
              <td>${p.stock ?? 0}</td>
              <td>
                <button class="btn btn-sm btn-ghost" data-edit='${JSON.stringify(p).replace(/'/g, "&#39;")}'>编辑</button>
                <button class="btn btn-sm btn-danger" data-id="${p.id}">删除</button>
              </td>
            </tr>
          `).join('') || '<tr><td colspan="5" class="empty">暂无商品</td></tr>'}
        </tbody>
      </table>
    </div>
    ${modalHTML()}
  `

  document.getElementById('shop-select').onchange = (e) => {
    currentShopId = e.target.value
    render()
  }

  document.getElementById('btn-add-product').onclick = () => {
    editingId = null
    document.getElementById('product-modal').innerHTML = modalHTML()
    document.getElementById('product-modal').classList.add('open')
    document.getElementById('btn-save-product').onclick = saveProduct
  }

  document.querySelectorAll('#product-tbody [data-edit]').forEach(el => {
    el.onclick = () => {
      const p = JSON.parse(el.dataset.edit)
      editingId = p.id
      document.getElementById('product-modal').innerHTML = modalHTML(p)
      document.getElementById('product-modal').classList.add('open')
      document.getElementById('btn-save-product').onclick = saveProduct
    }
  })

  document.querySelectorAll('#product-tbody [data-id]').forEach(el => {
    el.onclick = async () => {
      if (!confirm('确定删除该商品？')) return
      const { error } = await supabase.from('products').delete().eq('id', el.dataset.id)
      if (error) return showAlert('删除失败: ' + error.message, 'error')
      render()
    }
  })
}

async function saveProduct() {
  const product_id = document.getElementById('f-product-id').value.trim()
  const name = document.getElementById('f-product-name').value.trim()
  const rating = parseFloat(document.getElementById('f-rating').value) || 0
  const stock = parseInt(document.getElementById('f-stock').value) || 0
  if (!product_id) return showAlert('请输入商品 ID', 'error')

  const data = { shop_id: currentShopId, product_id, name, rating, stock }
  const { error } = editingId
    ? await supabase.from('products').update(data).eq('id', editingId)
    : await supabase.from('products').insert(data)

  if (error) return showAlert('保存失败: ' + error.message, 'error')
  document.getElementById('product-modal').classList.remove('open')
  render()
}

function showAlert(msg, type) {
  const el = document.getElementById('alert')
  el.className = `alert ${type}`
  el.textContent = msg
  setTimeout(() => el.className = 'alert', 3000)
}
