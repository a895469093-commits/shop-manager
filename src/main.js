import './style.css'

const routes = {
  '/': () => import('./pages/dashboard.js'),
  '/shops': () => import('./pages/shops.js'),
  '/products': () => import('./pages/products.js'),
}

function setActive(path) {
  document.querySelectorAll('.nav-link').forEach(el => {
    el.classList.toggle('active', el.getAttribute('href') === `#${path}`)
  })
}

async function router() {
  const path = window.location.hash.replace(/^#/, '') || '/'
  setActive(path)
  const load = routes[path]
  if (!load) return
  const mod = await load()
  mod.render()
}

window.addEventListener('hashchange', router)
router()
