const express = require('express');
const sqlite3 = require('sqlite3').verbose();
const cors = require('cors');
const XLSX = require('xlsx');

const app = express();
const PORT = 3000;

app.use(cors());
app.use(express.json());

const db = new sqlite3.Database('./assets.db', (err) => {
  if (err) {
    console.error('数据库连接失败:', err.message);
  } else {
    console.log('已连接到 SQLite 数据库');
  }
});

function initSeedData() {
  db.get(`SELECT COUNT(*) AS count FROM assets`, [], (err, row) => {
    if (err) {
      console.error('检查种子数据失败:', err.message);
      return;
    }

    if (row.count > 0) {
      console.log('已有资产数据，跳过种子数据初始化');
      return;
    }

    console.log('开始初始化种子数据...');

    const stmt = db.prepare(`
      INSERT INTO assets
      (asset_no, name, category, brand, model, purchase_date, price, location, status, remark, deleted)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `);

    const seedAssets = [
      ['AST-20260321-001', 'MacBook Pro 14', '电子设备', 'Apple', 'M1 Pro', '2024-01-01', 12000, '厦门办公室', '在用', '研发部办公电脑', 0],
      ['AST-20260321-002', 'Dell 显示器', '电子设备', 'Dell', 'U2723QE', '2024-02-15', 3200, '上海办公室', '闲置', '备用显示器', 0],
      ['AST-20260321-003', '办公椅', '办公家具', 'Herman Miller', 'Aeron', '2023-11-20', 9800, '北京办公室', '在用', '人体工学椅', 0],
      ['AST-20260321-004', '联想笔记本', '电子设备', 'Lenovo', 'ThinkPad X1', '2024-03-05', 9800, '厦门办公室', '在用', '产品经理办公电脑', 0],
      ['AST-20260321-005', '惠普打印机', '电子设备', 'HP', 'LaserJet Pro', '2024-01-12', 2600, '上海办公室', '维修', '卡纸待维修', 0],
      ['AST-20260321-006', '会议桌', '办公家具', '宜家', 'LISABO', '2023-10-08', 3500, '北京办公室', '在用', '小会议室使用', 0],
      ['AST-20260321-007', '投影仪', '电子设备', 'BenQ', 'E500', '2024-02-01', 4200, '厦门办公室', '在用', '会议室投影设备', 0],
      ['AST-20260321-008', '文件柜', '办公家具', '震旦', 'FC-02', '2023-09-18', 1200, '上海办公室', '闲置', '暂未使用', 0],
      ['AST-20260321-009', '键盘', '电子设备', 'Logitech', 'MX Keys', '2024-01-22', 799, '厦门办公室', '在用', '无线键盘', 0],
      ['AST-20260321-010', '鼠标', '电子设备', 'Logitech', 'MX Master 3', '2024-01-22', 699, '厦门办公室', '在用', '无线鼠标', 0],
      ['AST-20260321-011', '工位桌', '办公家具', '宜家', 'BEKANT', '2023-08-10', 1800, '北京办公室', '在用', '开放工位', 0],
      ['AST-20260321-012', '路由器', '电子设备', 'TP-Link', 'AX6000', '2024-02-28', 999, '上海办公室', '在用', '网络设备', 0],
      ['AST-20260321-013', '交换机', '电子设备', 'H3C', 'S1208', '2024-02-28', 850, '上海办公室', '在用', '网络设备', 0],
      ['AST-20260321-014', '扫描仪', '电子设备', 'Canon', 'Lide 400', '2023-12-12', 1200, '厦门办公室', '闲置', '文档扫描', 0],
      ['AST-20260321-015', '饮水机', '其他', '美的', 'YD1518S', '2023-07-05', 680, '北京办公室', '在用', '公共区域设备', 0],
      ['AST-20260321-016', '微波炉', '其他', '格兰仕', 'P70D20', '2023-07-15', 499, '上海办公室', '在用', '茶水间设备', 0],
      ['AST-20260321-017', '空气净化器', '其他', '小米', 'Air Purifier 4', '2024-01-08', 1299, '厦门办公室', '在用', '办公环境改善', 0],
      ['AST-20260321-018', '电话机', '电子设备', '飞利浦', 'CORD165', '2023-06-18', 260, '北京办公室', '报废', '老旧设备淘汰', 0],
      ['AST-20260321-019', '台式主机', '电子设备', 'Dell', 'OptiPlex 7000', '2024-03-10', 6500, '上海办公室', '在用', '财务部电脑', 0],
      ['AST-20260321-020', '会议平板', '电子设备', 'MAXHUB', 'V6', '2024-02-05', 15000, '北京办公室', '在用', '大会议室', 0],
      ['AST-20260321-021', '笔记本电脑', '电子设备', '华为', 'MateBook X Pro', '2024-03-12', 8999, '厦门办公室', '闲置', '待分配', 0],
      ['AST-20260321-022', '办公沙发', '办公家具', '顾家家居', 'KG-201', '2023-11-01', 4200, '上海办公室', '在用', '前台接待区', 0],
      ['AST-20260321-023', '白板', '办公家具', '得力', '7894', '2023-09-25', 350, '厦门办公室', '在用', '会议记录', 0],
      ['AST-20260321-024', '碎纸机', '电子设备', '科密', 'C-838', '2024-01-30', 780, '北京办公室', '维修', '电机异常', 0],
      ['AST-20260321-025', '考勤机', '电子设备', '钉钉', 'M2', '2023-10-15', 599, '上海办公室', '在用', '门禁考勤', 0],
      ['AST-20260321-026', '储物柜', '办公家具', '震旦', 'CG-11', '2023-08-22', 1600, '北京办公室', '闲置', '备用家具', 0],
      ['AST-20260321-027', '服务器', '电子设备', '浪潮', 'NF5280', '2024-02-20', 22000, '厦门机房', '在用', '内部测试服务器', 0],
      ['AST-20260321-028', '移动硬盘', '电子设备', 'Samsung', 'T7 1TB', '2024-03-03', 699, '厦门办公室', '在用', '数据备份', 0],
      ['AST-20260321-029', '摄像头', '电子设备', 'Logitech', 'C920', '2024-01-18', 550, '上海办公室', '在用', '视频会议', 0],
      ['AST-20260321-030', '升降桌', '办公家具', '乐歌', 'E5', '2024-03-01', 2300, '北京办公室', '在用', '健康办公', 0]
    ];

    for (const asset of seedAssets) {
      stmt.run(asset);
    }

    stmt.finalize((finalizeErr) => {
      if (finalizeErr) {
        console.error('种子数据插入失败:', finalizeErr.message);
      } else {
        console.log('种子数据初始化完成，共插入 30 条资产记录');
      }
    });
  });
}

db.serialize(() => {
  db.run(`
    CREATE TABLE IF NOT EXISTS categories (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL UNIQUE
    )
  `);

  db.run(`
    CREATE TABLE IF NOT EXISTS assets (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      asset_no TEXT NOT NULL UNIQUE,
      name TEXT NOT NULL,
      category TEXT NOT NULL,
      brand TEXT,
      model TEXT,
      purchase_date TEXT,
      price REAL CHECK(price > 0),
      location TEXT,
      status TEXT NOT NULL,
      remark TEXT,
      deleted INTEGER DEFAULT 0
    )
  `, (err) => {
    if (err) {
      console.error('创建 assets 表失败:', err.message);
      return;
    }

    // ✅ 关键：建表完成后再初始化
    initSeedData();
  });
});

app.get('/', (req, res) => {
  res.json({
    code: 200,
    message: 'success',
    data: 'Asset Management API is running'
  });
});

app.get('/assets', (req, res) => {
  const {
    page = 1,
    pageSize = 10,
    name,
    category,
    status
  } = req.query;

  const offset = (Number(page) - 1) * Number(pageSize);

  let sql = `SELECT * FROM assets WHERE deleted = 0`;
  let params = [];

  if (name) {
    sql += ` AND name LIKE ?`;
    params.push(`%${name}%`);
  }

  if (category) {
    sql += ` AND category = ?`;
    params.push(category);
  }

  if (status) {
    sql += ` AND status = ?`;
    params.push(status);
  }

  sql += ` ORDER BY id DESC LIMIT ? OFFSET ?`;
  params.push(Number(pageSize), Number(offset));

  db.all(sql, params, (err, rows) => {
    if (err) {
      return res.status(500).json({
        code: 500,
        message: err.message,
        data: null
      });
    }

    res.json({
      code: 200,
      message: 'success',
      data: rows
    });
  });
});

//删除
app.delete('/assets/:id', (req, res) => {
  const { id } = req.params;

  db.run(
    "UPDATE assets SET deleted = 1 WHERE id = ?",
    [id],
    function (err) {
      if (err) {
        return res.status(500).json({
          code: 500,
          message: err.message,
          data: null
        });
      }

      res.json({
        code: 200,
        message: '删除成功',
        data: null
      });
    }
  );
});



//编辑
app.put('/assets/:id', (req, res) => {
  const { id } = req.params;
  const { name, category, price } = req.body;

  db.run(
    "UPDATE assets SET name=?, category=?, price=? WHERE id=?",
    [name, category, price, id],
    function (err) {
      if (err) {
        return res.status(500).json({
          code: 500,
          message: err.message,
          data: null
        });
      }

      res.json({
        code: 200,
        message: '更新成功',
        data: null
      });
    }
  );
});

// 新增
app.post('/assets', (req, res) => {
  const {
    asset_no,
    name,
    category,
    brand,
    model,
    purchase_date,
    price,
    location,
    status,
    remark
  } = req.body;

  if (!name) {
    return res.status(400).json({
      code: 400,
      message: '资产名称必填',
      data: null
    });
  }

  if (price !== undefined && price !== null && Number(price) <= 0) {
    return res.status(400).json({
      code: 400,
      message: '价格必须为正数',
      data: null
    });
  }

  const sql = `
    INSERT INTO assets
    (asset_no, name, category, brand, model, purchase_date, price, location, status, remark)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
  `;

  db.run(
    sql,
    [
      asset_no,
      name,
      category,
      brand,
      model,
      purchase_date,
      price,
      location,
      status,
      remark
    ],
    function (err) {
      if (err) {
        return res.status(500).json({
          code: 500,
          message: err.message,
          data: null
        });
      }

      res.json({
        code: 200,
        message: 'success',
        data: { id: this.lastID }
      });
    }
  );
});


//看板1： 统计总数 + 总价值
app.get('/stats/summary', (req, res) => {
  const sql = `
    SELECT 
      COUNT(*) as total,
      SUM(price) as total_value
    FROM assets
    WHERE deleted = 0
  `;

  db.get(sql, [], (err, row) => {
    if (err) {
      return res.status(500).json({
        code: 500,
        message: err.message,
        data: null
      });
    }

    res.json({
      code: 200,
      message: 'success',
      data: row
    });
  });
});

//看板2：卡片
app.get('/stats/status', (req, res) => {
  const sql = `
    SELECT status, COUNT(*) as count
    FROM assets
    WHERE deleted = 0
    GROUP BY status
  `;

  db.all(sql, [], (err, rows) => {
    if (err) {
      return res.status(500).json({
        code: 500,
        message: err.message,
        data: null
      });
    }

    res.json({
      code: 200,
      message: 'success',
      data: rows
    });
  });
});

//饼图
app.get('/stats/category', (req, res) => {
  const sql = `
    SELECT category, COUNT(*) as count
    FROM assets
    WHERE deleted = 0
    GROUP BY category
  `;

  db.all(sql, [], (err, rows) => {
    if (err) {
      return res.status(500).json({
        code: 500,
        message: err.message,
        data: null
      });
    }

    res.json({
      code: 200,
      message: 'success',
      data: rows
    });
  });
});

app.get('/stats/trend', (req, res) => {
  const sql = `
    SELECT 
      strftime('%Y-%m', purchase_date) as month,
      COUNT(*) as count
    FROM assets
    WHERE deleted = 0
    GROUP BY month
    ORDER BY month
  `;

  db.all(sql, [], (err, rows) => {
    if (err) {
      return res.status(500).json({
        code: 500,
        message: err.message,
        data: null
      });
    }

    res.json({
      code: 200,
      message: 'success',
      data: rows
    });
  });
});

//导出
app.get('/assets/export', (req, res) => {
  const { name, category, status } = req.query;

  let sql = `SELECT asset_no, name, category, brand, model, purchase_date, price, location, status, remark
             FROM assets
             WHERE deleted = 0`;
  let params = [];

  if (name) {
    sql += ` AND name LIKE ?`;
    params.push(`%${name}%`);
  }

  if (category) {
    sql += ` AND category = ?`;
    params.push(category);
  }

  if (status) {
    sql += ` AND status = ?`;
    params.push(status);
  }

  sql += ` ORDER BY id DESC`;

  db.all(sql, params, (err, rows) => {
    if (err) {
      return res.status(500).json({
        code: 500,
        message: err.message,
        data: null
      });
    }

    try {
      const worksheet = XLSX.utils.json_to_sheet(rows);
      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, worksheet, 'Assets');

      const buffer = XLSX.write(workbook, {
        type: 'buffer',
        bookType: 'xlsx'
      });

      res.setHeader(
        'Content-Disposition',
        'attachment; filename="assets_export.xlsx"'
      );
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );

      res.send(buffer);
    } catch (error) {
      return res.status(500).json({
        code: 500,
        message: error.message,
        data: null
      });
    }
  });
});


if (require.main === module) {
  app.listen(PORT, () => {
    console.log(`服务器运行在 http://localhost:${PORT}`);
  });
}

module.exports = app;

