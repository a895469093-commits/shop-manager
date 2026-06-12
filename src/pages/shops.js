import { supabase } from '../lib/supabase.js'

let editingId = null

function modalHTML(shop = {}) {
  return `
    <div class="modal-overlay" id="shop-modal">
      <div class="modal">
        <h3>${shop.id ? '编辑店铺' : '新增店铺'}</h3>
        <div class="form-group">
          <label>店铺 ID</label>
          <input id="f-shop-id" value="${shop.shop_id || ''}" placeholder="如 tk17, DS" />
        </div>
        <div class="form-group">
          <label>店铺名称</label>
          <input id="f-shop-name" value="${shop.shop_name || ''}" placeholder="如 tk17" />
        </div>
        <div class="form-group">
          <label>Profile ID</label>
          <input id="f-profile-id" value="${shop.profile_id || ''}" placeholder="AdsPower profile ID" />
        </div>
        <div class="form-actions">
          <button class="btn btn-ghost" onclick="document.getElementById('shop-modal').classList.remove('open')">取消</button>
          <button class="btn btn-primary" id="btn-save-shop">保存</button>
        </div>
      </div>
    </div>
  `
}

export async function render() {
  document.getElementById('page-title').textContent = '店铺管理'
  const { data: shops } = await supabase.from('shops').select('*').order('shop_id')

  document.getElementById('page-content').innerHTML = `
    <div id="alert" class="alert"></div>
    <div class="toolbar">
      <span>共 ${shops?.length ?? 0} 个店铺</span>
      <button class="btn btn-primary" id="btn-add-shop">+ 新增店铺</button>
    </div>
    <div class="card">
      <table>
        <thead>
          <tr><th>店铺 ID</th><th>店铺名称</th><th>Profile ID</th><th style="width:120px">操作</th></tr>
        </thead>
        <tbody id="shop-tbody">
          ${(shops ?? []).map(s => `
            <tr>
              <td>${s.shop_id}</td>
              <td>${s.shop_name}</td>
              <td><code>${s.profile_id}</code></td>
              <td>
                <button class="btn btn-sm btn-ghost" data-edit='${JSON.stringify(s).replace(/'/g, "&#39;")}'>编辑</button>
                <button class="btn btn-sm btn-danger" data-id="${s.id}">删除</button>
              </td>
            </tr>
          `).join('') || '<tr><td colspan="4" class="empty">暂无店铺，点击右上角新增</td></tr>'}
        </tbody>
      </table>
    </div>
    ${modalHTML()}
  `

  document.getElementById('btn-add-shop').onclick = () => {
    editingId = null
    document.getElementById('shop-modal').innerHTML = modalHTML()
    document.getElementById('shop-modal').classList.add('open')
    document.getElementById('btn-save-shop').onclick = saveShop
  }

  document.querySelectorAll('[data-edit]').forEach(el => {
    el.onclick = () => {
      editingId = JSON.parse(el.dataset.edit).id
      document.getElementById('shop-modal').innerHTML = modalHTML(JSON.parse(el.dataset.edit))
      document.getElementById('shop-modal').classList.add('open')
      document.getElementById('btn-save-shop').onclick = saveShop
    }
  })

  document.querySelectorAll('[data-id]').forEach(el => {
    el.onclick = async () => {
      if (!confirm('确定删除该店铺？')) return
      const { error } = await supabase.from('shops').delete().eq('id', el.dataset.id)
      if (error) return showAlert('删除失败: ' + error.message, 'error')
      render()
    }
  })
}

async function saveShop() {
  const shop_id = document.getElementById('f-shop-id').value.trim()
  const shop_name = document.getElementById('f-shop-name').value.trim()
  const profile_id = document.getElementById('f-profile-id').value.trim()
  if (!shop_id || !shop_name || !profile_id) return showAlert('请填写所有字段', 'error')

  const data = { shop_id, shop_name, profile_id }
  const { error } = editingId
    ? await supabase.from('shops').update(data).eq('id', editingId)
    : await supabase.from('shops').insert(data)

  if (error) return showAlert('保存失败: ' + error.message, 'error')
  document.getElementById('shop-modal').classList.remove('open')
  render()
}

function showAlert(msg, type) {
  const el = document.getElementById('alert')
  el.className = `alert ${type}`
  el.textContent = msg
  setTimeout(() => el.className = 'alert', 3000)
}
