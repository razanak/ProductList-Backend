import express from 'express';
import cors from 'cors';
import xlsx from 'xlsx';
import dotenv from 'dotenv';
import fs from 'fs';
import bcrypt from 'bcrypt';
import jwt from 'jsonwebtoken';
import multer from 'multer';
import path from 'path';
import { fileURLToPath } from 'url';

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = Number(process.env.PORT || 5000);
const CLIENT_URL = process.env.CLIENT_URL || 'http://localhost:5173';
const JWT_SECRET = process.env.JWT_SECRET || 'change-this-secret-in-production';
const EXCEL_FILE = path.join(__dirname, 'products.xlsx');
const USERS_FILE = path.join(__dirname, 'users.json');
const UPLOAD_DIR = path.join(__dirname, 'uploads');

const allowedOrigins = [
  'http://localhost:5173',
  CLIENT_URL,
].filter(Boolean);

app.use(
  cors({
    origin: (origin, callback) => {
      if (!origin || allowedOrigins.includes(origin)) {
        callback(null, true);
      } else {
        callback(new Error('Not allowed by CORS'));
      }
    },
    credentials: true,
  })
);

app.use(express.json({ limit: '5mb' }));
app.use('/uploads', express.static(UPLOAD_DIR));

// Ensure required files/folders exist
for (const filePath of [UPLOAD_DIR, USERS_FILE]) {
  if (!fs.existsSync(filePath)) {
    if (filePath.endsWith('.json')) {
      fs.writeFileSync(filePath, '[]', 'utf-8');
    } else {
      fs.mkdirSync(filePath, { recursive: true });
    }
  }
}

// Multer storage
const storage = multer.diskStorage({
  destination: (_, __, cb) => cb(null, UPLOAD_DIR),
  filename: (_, file, cb) => {
    const safeName = `${Date.now()}-${file.originalname.replace(/\s+/g, '-')}`;
    cb(null, safeName);
  },
});

const upload = multer({ storage });

// Helpers
const readJsonFile = (filePath, fallback = []) => {
  try {
    if (!fs.existsSync(filePath)) return fallback;
    return JSON.parse(fs.readFileSync(filePath, 'utf-8'));
  } catch {
    return fallback;
  }
};

const writeJsonFile = (filePath, data) => {
  fs.writeFileSync(filePath, JSON.stringify(data, null, 2), 'utf-8');
};

const writeExcel = (data) => {
  const worksheet = xlsx.utils.json_to_sheet(data);
  const workbook = xlsx.utils.book_new();
  xlsx.utils.book_append_sheet(workbook, worksheet, 'Products');
  xlsx.writeFile(workbook, EXCEL_FILE);
};

const ensureWorkbook = () => {
  if (!fs.existsSync(EXCEL_FILE)) {
    const seed = [
      {
        id: 1,
        name: 'Product A',
        price: 9.99,
        active: true,
        flag: true,
        description: 'Starter product',
        category: 'General',
        image: '',
      },
      {
        id: 2,
        name: 'Product B',
        price: 14.5,
        active: true,
        flag: true,
        description: 'Popular item',
        category: 'General',
        image: '',
      },
    ];
    writeExcel(seed);
  }
};

const readExcel = () => {
  ensureWorkbook();
  const workbook = xlsx.readFile(EXCEL_FILE);
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  return xlsx.utils.sheet_to_json(sheet).map((product, index) => ({
    id: Number(product.id ?? index + 1),
    name: product.name ?? '',
    price: Number(product.price ?? 0),
    active: product.active !== false && product.active !== 'false',
    flag: product.flag !== false && product.flag !== 'false',
    category: product.category ?? 'General',
    description: product.description ?? '',
    image: product.image ?? '',
  }));
};

const getNextId = (products) =>
  products.reduce((max, item) => Math.max(max, Number(item.id) || 0), 0) + 1;

const authenticate = (req, res, next) => {
  const authHeader = req.headers.authorization || '';
  const token = authHeader.startsWith('Bearer ')
    ? authHeader.split(' ')[1]
    : null;

  if (!token) {
    return res.status(401).json({ message: 'No token provided.' });
  }

  try {
    const decoded = jwt.verify(token, JWT_SECRET);
    req.user = decoded;
    next();
  } catch {
    return res.status(401).json({ message: 'Unauthorized.' });
  }
};

const validateProductPayload = (payload) => {
  const errors = [];

  if (!payload.name || String(payload.name).trim().length < 2) {
    errors.push('Product name must be at least 2 characters long.');
  }

  if (payload.price === undefined || Number.isNaN(Number(payload.price))) {
    errors.push('Product price must be a valid number.');
  }

  return errors;
};

// Routes
app.get('/health', (_, res) => {
  res.json({ status: 'ok', message: 'Backend is running.' });
});

app.post('/register', async (req, res) => {
  try {
    const { username, password } = req.body;

    if (!username || !password) {
      return res.status(400).json({
        message: 'Username and password are required.',
      });
    }

    const users = readJsonFile(USERS_FILE, []);
    const exists = users.some(
      (user) =>
        user.username.toLowerCase() === String(username).trim().toLowerCase()
    );

    if (exists) {
      return res.status(400).json({ message: 'User already exists.' });
    }

    const hashedPassword = await bcrypt.hash(password, 10);

    users.push({
      id: Date.now(),
      username: String(username).trim(),
      password: hashedPassword,
      createdAt: new Date().toISOString(),
    });

    writeJsonFile(USERS_FILE, users);

    return res.status(201).json({
      message: 'User registered successfully.',
    });
  } catch (error) {
    console.error('Register error:', error);
    return res.status(500).json({ message: 'Internal server error.' });
  }
});

app.post('/login', async (req, res) => {
  try {
    const { username, password } = req.body;

    const users = readJsonFile(USERS_FILE, []);
    const user = users.find(
      (entry) =>
        entry.username.toLowerCase() === String(username || '').trim().toLowerCase()
    );

    if (!user) {
      return res.status(401).json({ message: 'Invalid credentials.' });
    }

    const match = await bcrypt.compare(password || '', user.password);

    if (!match) {
      return res.status(401).json({ message: 'Invalid credentials.' });
    }

    const token = jwt.sign(
      { username: user.username, id: user.id },
      JWT_SECRET,
      { expiresIn: '8h' }
    );

    return res.json({
      token,
      user: {
        id: user.id,
        username: user.username,
      },
    });
  } catch (error) {
    console.error('Login error:', error);
    return res.status(500).json({ message: 'Internal server error.' });
  }
});

app.get('/products', authenticate, (_, res) => {
  try {
    const products = readExcel();
    return res.json(products);
  } catch (error) {
    console.error('Get products error:', error);
    return res.status(500).json({ message: 'Internal server error.' });
  }
});

app.get('/products/stats', authenticate, (_, res) => {
  try {
    const products = readExcel();
    const total = products.length;
    const active = products.filter((product) => product.active).length;
    const inactive = total - active;
    const inventoryValue = products.reduce(
      (sum, product) => sum + Number(product.price || 0),
      0
    );

    return res.json({ total, active, inactive, inventoryValue });
  } catch (error) {
    console.error('Get product stats error:', error);
    return res.status(500).json({ message: 'Internal server error.' });
  }
});

app.post('/products', authenticate, (req, res) => {
  try {
    const errors = validateProductPayload(req.body);

    if (errors.length) {
      return res.status(400).json({ message: errors.join(' ') });
    }

    const products = readExcel();
    const newProduct = {
      id: getNextId(products),
      name: String(req.body.name).trim(),
      price: Number(req.body.price),
      active: req.body.active !== false,
      flag: req.body.flag !== false,
      category: req.body.category || 'General',
      description: req.body.description || '',
      image: req.body.image || '',
    };

    products.push(newProduct);
    writeExcel(products);

    return res.status(201).json(newProduct);
  } catch (error) {
    console.error('Create product error:', error);
    return res.status(500).json({ message: 'Internal server error.' });
  }
});

app.put('/products/:id', authenticate, (req, res) => {
  try {
    const productId = Number(req.params.id);
    const errors = validateProductPayload(req.body);

    if (errors.length) {
      return res.status(400).json({ message: errors.join(' ') });
    }

    const products = readExcel();
    const index = products.findIndex(
      (product) => Number(product.id) === productId
    );

    if (index === -1) {
      return res.status(404).json({ message: 'Product not found.' });
    }

    products[index] = {
      ...products[index],
      ...req.body,
      id: productId,
      name: String(req.body.name).trim(),
      price: Number(req.body.price),
    };

    writeExcel(products);
    return res.json(products[index]);
  } catch (error) {
    console.error('Update product error:', error);
    return res.status(500).json({ message: 'Internal server error.' });
  }
});

app.patch('/products/:id/deactivate', authenticate, (req, res) => {
  try {
    const productId = Number(req.params.id);
    const products = readExcel();
    const index = products.findIndex(
      (product) => Number(product.id) === productId
    );

    if (index === -1) {
      return res.status(404).json({ message: 'Product not found.' });
    }

    products[index].active = false;
    writeExcel(products);

    return res.json({ message: 'Product deactivated successfully.' });
  } catch (error) {
    console.error('Deactivate product error:', error);
    return res.status(500).json({ message: 'Internal server error.' });
  }
});

app.post('/upload', authenticate, upload.single('file'), (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({ message: 'No file uploaded.' });
    }

    return res.status(201).json({
      message: 'File uploaded successfully.',
      filename: req.file.filename,
      url: `/uploads/${req.file.filename}`,
    });
  } catch (error) {
    console.error('Upload error:', error);
    return res.status(500).json({ message: 'Internal server error.' });
  }
});

app.get('/download/:filename', authenticate, (req, res) => {
  try {
    const filePath = path.join(UPLOAD_DIR, req.params.filename);

    if (!fs.existsSync(filePath)) {
      return res.status(404).json({ message: 'File not found.' });
    }

    return res.download(filePath);
  } catch (error) {
    console.error('Download error:', error);
    return res.status(500).json({ message: 'Internal server error.' });
  }
});

// Error handler
app.use((err, _, res, __) => {
  console.error(err);
  res.status(500).json({ message: 'Internal server error.' });
});

app.listen(PORT, () => {
  ensureWorkbook();
  console.log(`API is running on port ${PORT}`);
});