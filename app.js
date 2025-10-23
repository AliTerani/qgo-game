// app.js
const express = require('express');
const path = require('path');
const session = require('express-session');

const authRouter = require('./routes/auth');
const playsRouter = require('./routes/plays');
const gameRouter = require('./routes/game');
const gamepageRouter = require('./routes/gamepage');

const app = express();

app.use(express.json());
app.use(express.urlencoded({ extended: true }));

// Sessions
app.use(session({
  secret: 'supersecret-key',
  resave: false,
  saveUninitialized: false,
  cookie: { secure: false }
}));

// Views
app.set('view engine', 'ejs');
app.set('views', path.join(__dirname, 'views'));
app.use(express.static(path.join(__dirname, 'public')));

// Routes
app.use('/', authRouter);
app.use('/api/plays', playsRouter);
app.use('/', gameRouter);
app.use('/', gamepageRouter);

// === Landing Page ===
app.get(['/', '/index'], (req, res) => {
  res.render('index', { user: req.session.user || null });
});

// 404
app.use((req, res) => res.status(404).render('404', { url: req.originalUrl }));

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`✅ Server running on port ${PORT}`));

module.exports = app;
