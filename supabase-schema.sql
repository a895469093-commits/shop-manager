-- 在 Supabase SQL Editor 中运行

CREATE TABLE shops (
  id BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
  shop_id TEXT UNIQUE NOT NULL,
  profile_id TEXT NOT NULL,
  shop_name TEXT NOT NULL,
  created_at TIMESTAMPTZ DEFAULT NOW()
);

CREATE TABLE products (
  id BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
  shop_id TEXT NOT NULL REFERENCES shops(shop_id) ON DELETE CASCADE,
  product_id TEXT NOT NULL,
  name TEXT NOT NULL DEFAULT '',
  rating DECIMAL(3,2) DEFAULT 0,
  stock INT DEFAULT 0,
  created_at TIMESTAMPTZ DEFAULT NOW(),
  UNIQUE(shop_id, product_id)
);

-- 开启 Row Level Security (允许匿名读写)
ALTER TABLE shops ENABLE ROW LEVEL SECURITY;
ALTER TABLE products ENABLE ROW LEVEL SECURITY;

CREATE POLICY "允许所有操作" ON shops FOR ALL USING (true) WITH CHECK (true);
CREATE POLICY "允许所有操作" ON products FOR ALL USING (true) WITH CHECK (true);
