import { supabase } from '../lib/supabase.js'

export async function render() {
  const { data: shops } = await supabase.from('shops').select('*')
  const { count: productCount } = await supabase
    .from('products')
    .select('*', { count: 'exact', head: true })

  document.getElementById('page-title').textContent = '概览'
  document.getElementById('page-content').innerHTML = `
    <div class="stats">
      <div class="stat-card">
        <div class="number">${shops?.length ?? 0}</div>
        <div class="label">店铺总数</div>
      </div>
      <div class="stat-card">
        <div class="number">${productCount ?? 0}</div>
        <div class="label">商品总数</div>
      </div>
    </div>
    <div class="card">
      <h3 style="margin-bottom:16px">店铺列表</h3>
      <table>
        <thead>
          <tr><th>店铺 ID</th><th>店铺名称</th><th>Profile ID</th></tr>
        </thead>
        <tbody>
          ${(shops ?? []).map(s => `
            <tr><td>${s.shop_id}</td><td>${s.shop_name}</td><td>${s.profile_id}</td></tr>
          `).join('') || '<tr><td colspan="3" class="empty">暂无店铺</td></tr>'}
        </tbody>
      </table>
    </div>
  `
}
