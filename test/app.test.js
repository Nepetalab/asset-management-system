const request = require('supertest');
const app = require('../server');

describe('Asset Management API Tests', () => {
  test('GET /assets should return asset list', async () => {
    const res = await request(app).get('/assets');

    expect(res.statusCode).toBe(200);
    expect(res.body.code).toBe(200);
    expect(Array.isArray(res.body.data)).toBe(true);
  });

  test('GET /stats/summary should return summary data', async () => {
    const res = await request(app).get('/stats/summary');

    expect(res.statusCode).toBe(200);
    expect(res.body.code).toBe(200);
    expect(res.body.data).toHaveProperty('total');
    expect(res.body.data).toHaveProperty('total_value');
  });

  test('POST /assets should create a new asset', async () => {
    const newAsset = {
      asset_no: `TEST-${Date.now()}`,
      name: 'Test Laptop',
      category: '电子设备',
      brand: 'Lenovo',
      model: 'ThinkPad',
      purchase_date: '2024-01-01',
      price: 5000,
      location: '测试办公室',
      status: '在用',
      remark: '测试数据'
    };

    const res = await request(app)
      .post('/assets')
      .send(newAsset);

    expect(res.statusCode).toBe(200);
    expect(res.body.code).toBe(200);
    expect(res.body.data).toHaveProperty('id');
  });
});