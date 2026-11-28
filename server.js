console.log(
  "Kelompok 1\n" +
  "1. Nur'aini Asmaningrum (F5512520081)\n" +
  "2. Muh. Zarhan Ali (F5512520087)\n" +
  "3. Dimas Maulana Yusuf (F5512520085)\n" +
  "4. Sean Christian Korompu (F5512520095)"
);

const http = require("http");
const fs = require("fs/promises");
const path = require("path");
const crypto = require("crypto");
const { buildSchema, graphql } = require("graphql");

const PORT = 3000;
const DATA_FILE = path.join(__dirname, "data", "destinations.json");
const REGION_FILE = path.join(__dirname, "data", "regions.json");
const KEY_FILE = path.join(__dirname, "data", "api-keys.json");
const USER_FILE = path.join(__dirname, "data", "users.json");
const TOKEN_SECRET = "rahasia-praktikum-rekayasa-api-untad-2026-aman";
const MASA_TOKEN = 3600;

if (!TOKEN_SECRET) {
	console.error("TOKEN_SECRET belum diatur. Jalankan: node --env-file=.env server.js");
	process.exit(1);
}

// ---------- [EKSPERIMEN 3] Pembatasan Percobaan Login ----------
// Menyimpan riwayat kegagalan login per username di memori
// Format Map: username => { count: number, lockedUntil: number }
const riwayatLoginGagal = new Map();

// ---------- helper respons ----------
function kirimJSON(res, statusCode, data) {
	const body = JSON.stringify(data);
	res.writeHead(statusCode, {
		"Content-Type": "application/json; charset=utf-8",
		"Content-Length": Buffer.byteLength(body),
	});
	res.end(body);
}

function kirimError(res, statusCode, pesan) {
	kirimJSON(res, statusCode, { error: pesan });
}

// ---------- helper data ----------
async function bacaData() {
	const isi = await fs.readFile(DATA_FILE, "utf8");
	return JSON.parse(isi);
}

async function simpanData(data) {
	await fs.writeFile(DATA_FILE, JSON.stringify(data, null, 2));
}

async function bacaRegions() {
	const isi = await fs.readFile(REGION_FILE, "utf8");
	return JSON.parse(isi);
}

// ---------- helper request ----------
function buatError(statusCode, pesan) {
	const err = new Error(pesan);
	err.statusCode = statusCode;
	return err;
}

function bacaBody(req) {
	return new Promise((resolve, reject) => {
		let body = "";
		req.on("data", (chunk) => {
			body += chunk;
		});
		req.on("end", () => {
			if (body === "") return resolve(null);
			try {
				resolve(JSON.parse(body));
			} catch (err) {
				reject(buatError(400, "Body request bukan sebuah JSON yang valid"));
			}
		});
		req.on("error", reject);
	});
}

// ---------- keamanan ----------
async function periksaApiKey(req) {
	const kunci = req.headers["x-api-key"];
	if (!kunci) {
		throw buatError(
			401,
			"API key tidak disertakan. Kirim melalui header x-api-key",
		);
	}

	const isi = await fs.readFile(KEY_FILE, "utf8");
	const pemilik = JSON.parse(isi).find((k) => k.key === kunci);
	if (!pemilik) {
		throw buatError(401, "API key tidak dikenal");
	}
	return pemilik;
}

function samaAman(a, b) {
	const x = Buffer.from(a);
	const y = Buffer.from(b);
	return x.length === y.length && crypto.timingSafeEqual(x, y);
}

function passwordCocok(password, user) {
	const hash = crypto.scryptSync(password, user.salt, 32).toString("hex");
	return samaAman(hash, user.passwordHash);
}

function keBase64Url(data) {
	return Buffer.from(JSON.stringify(data)).toString("base64url");
}

function tandaTangan(teks) {
	return crypto
		.createHmac("sha256", TOKEN_SECRET)
		.update(teks)
		.digest("base64url");
}

function buatToken(user) {
	const header = keBase64Url({ alg: "HS256", typ: "JWT" });
	const payload = keBase64Url({
		sub: String(user.id),
		username: user.username,
		role: user.role,
		exp: Math.floor(Date.now() / 1000) + MASA_TOKEN,
	});
	const ttd = tandaTangan(`${header}.${payload}`);
	return `${header}.${payload}.${ttd}`;
}

function bacaToken(token) {
	const bagian = token.split(".");
	if (bagian.length !== 3) {
		throw buatError(401, "Format token tidak valid");
	}

	const [header, payload, ttd] = bagian;
	if (!samaAman(ttd, tandaTangan(`${header}.${payload}`))) {
		throw buatError(401, "Tanda tangan token tidak cocok");
	}

	const isi = JSON.parse(Buffer.from(payload, "base64url").toString("utf8"));
	if (isi.exp < Math.floor(Date.now() / 1000)) {
		throw buatError(401, "Token sudah kedaluwarsa, silakan login kembali");
	}
	return isi;
}

function bacaPengguna(req) {
	const nilai = req.headers["authorization"];
	if (!nilai || !nilai.startsWith("Bearer ")) {
		return null;
	}
	return bacaToken(nilai.slice(7));
}

function wajibLogin(pengguna) {
	if (!pengguna) {
		throw buatError(
			401,
			"Anda belum login. Kirim token melalui header Authorization",
		);
	}
	return pengguna;
}

// [EKSPERIMEN 1] Pemeriksaan role yang menyebutkan nama role penolakan
function wajibRole(pengguna, roleYangBoleh) {
	wajibLogin(pengguna);
	if (!roleYangBoleh.includes(pengguna.role)) {
		throw buatError(
			403,
			`Akses ditolak. Role ${pengguna.role} tidak diperbolehkan melakukan operasi ini. Hanya role ${roleYangBoleh.join(" atau ")} yang diizinkan`,
		);
	}
	return pengguna;
}

// ---------- logika destinasi ----------
async function periksaDestinasi(input) {
	if (input === null || typeof input !== "object" || Array.isArray(input)) {
		throw buatError(400, "Data destinasi harus berupa object");
	}

	const kurang = ["name", "category"].filter(
		(field) => typeof input[field] !== "string" || input[field].trim() === "",
	);
	if (kurang.length > 0) {
		throw buatError(400, `Field wajib belum diisi: ${kurang.join(", ")}`);
	}

	const regionId = Number(input.regionId);
	const regions = await bacaRegions();
	if (!regions.some((r) => r.id === regionId)) {
		throw buatError(400, "regionId wajib diisi dengan id region yang tersedia");
	}

	return {
		name: input.name.trim(),
		category: input.category.trim(),
		regionId: regionId,
	};
}

async function buatDestinasi(input) {
	const bersih = await periksaDestinasi(input);
	const data = await bacaData();
	const idBaru = data.length === 0 ? 1 : Math.max(...data.map((d) => d.id)) + 1;
	const item = { id: idBaru, ...bersih };
	data.push(item);
	await simpanData(data);
	return item;
}
// ---------- versi ----------
async function bentukKeluar(versi, item) {
  if (versi === "v2") {
    return item;
  }

  const regions = await bacaRegions();
  const region = regions.find((r) => r.id === item.regionId);
  return {
    id: item.id,
    name: item.name,
    region: region ? region.name : null,
    category: item.category,
  };
}

async function bentukMasuk(versi, input) {
  if (versi === "v2" || input === null || typeof input !== "object") {
    return input;
  }

  const regions = await bacaRegions();
  const region = regions.find((r) => r.name === input.region);
  if (!region) {
    throw buatError(400, "region wajib diisi dengan nama region yang tersedia");
  }
  return {
    name: input.name,
    category: input.category,
    regionId: region.id,
  };
}
// ---------- handler ----------
async function daftarDestinasi(req, res, url, versi) {
  let data = await bacaData();
  const kategori = url.searchParams.get("category");
  if (kategori) {
    data = data.filter((item) => item.category === kategori);
  }

  const hasil = [];
  for (const item of data) {
    hasil.push(await bentukKeluar(versi, item));
  }
  if (versi === "v1") {
    res.setHeader("Sunset", "Wed, 31 Dec 2025 23:59:59 GMT");
  }
  kirimJSON(res, 200, hasil);
}

async function detailDestinasi(req, res, id, versi) {
  const data = await bacaData();
  const item = data.find((d) => d.id === id);
  if (!item) {
    return kirimError(res, 404, `Destinasi dengan id ${id} tidak ditemukan`);
  }
  if (versi === "v1") {
    res.setHeader("Sunset", "Wed, 31 Dec 2025 23:59:59 GMT");
  }
  kirimJSON(res, 200, await bentukKeluar(versi, item));
}

async function tambahDestinasi(req, res, versi) {
  const input = await bentukMasuk(versi, await bacaBody(req));
  const item = await buatDestinasi(input);
  res.setHeader("Location", `/${versi}/destinations/${item.id}`);
  kirimJSON(res, 201, await bentukKeluar(versi, item));
}

async function ubahDestinasi(req, res, id, versi) {
  const body = await bacaBody(req);
  const data = await bacaData();
  const index = data.findIndex((d) => d.id === id);
  if (index === -1) {
    return kirimError(res, 404, `Destinasi dengan id ${id} tidak ditemukan`);
  }

  const bersih = await periksaDestinasi(await bentukMasuk(versi, body));
  data[index] = { id: id, ...bersih };
  await simpanData(data);
  kirimJSON(res, 200, await bentukKeluar(versi, data[index]));
}

async function hapusDestinasi(req, res, id) {
	const data = await bacaData();
	const index = data.findIndex((d) => d.id === id);
	if (index === -1) {
		return kirimError(res, 404, `Destinasi dengan id ${id} tidak ditemukan`);
	}

	data.splice(index, 1);
	await simpanData(data);
	res.writeHead(204);
	res.end();
}

async function tanganiRegions(req, res, segmen) {
	if (req.method !== "GET") {
		res.setHeader("Allow", "GET");
		return kirimError(
			res,
			405,
			`Method ${req.method} tidak didukung pada endpoint ini`,
		);
	}

	const regions = await bacaRegions();
	if (segmen.length === 1) {
		return kirimJSON(res, 200, regions);
	}

	const item = regions.find((r) => r.id === Number(segmen[1]));
	if (!item) {
		return kirimError(
			res,
			404,
			`Region dengan id ${segmen[1]} tidak ditemukan`,
		);
	}
	kirimJSON(res, 200, item);
}

// [EKSPERIMEN 2] Endpoint Profil GET /me
function tanganiProfil(req, res) {
	if (req.method !== "GET") {
		res.setHeader("Allow", "GET");
		return kirimError(
			res,
			405,
			`Method ${req.method} tidak didukung pada endpoint ini`,
		);
	}

	const pengguna = wajibLogin(bacaPengguna(req));
	const sekarang = Math.floor(Date.now() / 1000);
	const sisaMasaBerlaku = Math.max(0, pengguna.exp - sekarang);

	kirimJSON(res, 200, {
		id: pengguna.sub,
		username: pengguna.username,
		role: pengguna.role,
		sisaMasaBerlaku: sisaMasaBerlaku,
	});
}

// [EKSPERIMEN 3] Handler /login dengan pembatasan percobaan gagal
async function tanganiLogin(req, res) {
	if (req.method !== "POST") {
		res.setHeader("Allow", "POST");
		return kirimError(res, 405, "Endpoint /login hanya menerima method POST");
	}

	const input = await bacaBody(req);
	const lengkap =
		input !== null &&
		typeof input.username === "string" &&
		typeof input.password === "string";
	if (!lengkap) {
		return kirimError(res, 400, "Body harus memuat username dan password");
	}

	const sekarang = Date.now();
	const info = riwayatLoginGagal.get(input.username) || {
		count: 0,
		lockedUntil: 0,
	};

	// Periksa apakah username sedang terkunci
	if (info.lockedUntil > sekarang) {
		const sisaDetik = Math.ceil((info.lockedUntil - sekarang) / 1000);
		return kirimJSON(res, 429, {
			error: `Terlalu banyak percobaan login gagal untuk username '${input.username}'. Silakan coba lagi dalam ${sisaDetik} detik.`,
		});
	}

	// Jika waktu kunci sudah selesai, reset counter
	if (info.lockedUntil > 0 && info.lockedUntil <= sekarang) {
		info.count = 0;
		info.lockedUntil = 0;
	}

	const isi = await fs.readFile(USER_FILE, "utf8");
	const user = JSON.parse(isi).find((u) => u.username === input.username);
	if (!user || !passwordCocok(input.password, user)) {
		info.count += 1;
		if (info.count >= 3) {
			info.lockedUntil = sekarang + 60 * 1000; // Kunci 60 detik
			riwayatLoginGagal.set(input.username, info);
			return kirimJSON(res, 429, {
				error: `Login gagal 3 kali berturut-turut. Username '${input.username}' dikunci selama 60 detik.`,
			});
		}
		riwayatLoginGagal.set(input.username, info);
		return kirimError(res, 401, "Username atau password salah");
	}

	// Login berhasil: hapus riwayat kegagalan username ini
	riwayatLoginGagal.delete(input.username);

	kirimJSON(res, 200, {
		token: buatToken(user),
		tokenType: "Bearer",
		expiresIn: MASA_TOKEN,
	});
}

// ---------- graphql: schema ----------
// [EKSPERIMEN 4] Menambahkan createDestination, updateDestination, deleteDestination
const schema = buildSchema(`
  type Destination {
    id: ID!
    name: String!
    category: String
    regionId: Int
  }

  type Query {
    destinations: [Destination]
    destination(id: ID!): Destination
  }

  type Mutation {
    createDestination(name: String!, category: String, regionId: Int!): Destination
    updateDestination(id: ID!, name: String, category: String, regionId: Int): Destination
    deleteDestination(id: ID!): Boolean
  }
`);

// ---------- graphql: resolver ----------
const resolver = {};

resolver.destinations = async () => {
	const data = await bacaData();
	return data;
};

resolver.destination = async (args) => {
	const data = await bacaData();
	const item = data.find((d) => d.id === Number(args.id));
	if (!item) {
		throw new Error(`Destinasi dengan id ${args.id} tidak ditemukan`);
	}
	return item;
};

// [EKSPERIMEN 1 & 4] createDestination: wajib login, role admin & editor (viewer ditolak)
resolver.createDestination = async (args, context) => {
	wajibRole(context.pengguna, ["admin", "editor"]);
	return await buatDestinasi(args);
};

// [EKSPERIMEN 4] updateDestination: wajib login, role admin & editor (viewer ditolak)
resolver.updateDestination = async (args, context) => {
	wajibRole(context.pengguna, ["admin", "editor"]);
	const data = await bacaData();
	const id = Number(args.id);
	const index = data.findIndex((d) => d.id === id);
	if (index === -1) {
		throw new Error(`Destinasi dengan id ${id} tidak ditemukan`);
	}

	const updateData = {
		name: args.name !== undefined ? args.name : data[index].name,
		category: args.category !== undefined ? args.category : data[index].category,
		regionId: args.regionId !== undefined ? args.regionId : data[index].regionId,
	};
	const bersih = await periksaDestinasi(updateData);
	data[index] = { id: id, ...bersih };
	await simpanData(data);
	return data[index];
};

// [EKSPERIMEN 4] deleteDestination: hanya role admin
resolver.deleteDestination = async (args, context) => {
	wajibRole(context.pengguna, ["admin"]);
	const data = await bacaData();
	const id = Number(args.id);
	const index = data.findIndex((d) => d.id === id);
	if (index === -1) {
		throw new Error(`Destinasi dengan id ${id} tidak ditemukan`);
	}

	data.splice(index, 1);
	await simpanData(data);
	return true;
};

// ---------- graphql: handler ----------
async function tanganiGraphQL(req, res) {
	if (req.method !== "POST") {
		res.setHeader("Allow", "POST");
		return kirimError(res, 405, "Endpoint /graphql hanya menerima method POST");
	}

	const body = await bacaBody(req);
	if (body === null || typeof body.query !== "string") {
		return kirimError(
			res,
			400,
			"Body harus berupa JSON yang memiliki field query",
		);
	}

	const pengguna = bacaPengguna(req);
	const hasil = await graphql({
		schema: schema,
		source: body.query,
		rootValue: resolver,
		contextValue: { pengguna },
	});
	kirimJSON(res, 200, hasil);
}

// ---------- router ----------
async function router(req, res) {
  const url = new URL(req.url, "http://localhost");
  const segmen = url.pathname.split("/").filter(Boolean);

  const aplikasi = await periksaApiKey(req);
  console.log(`  aplikasi: ${aplikasi.client}`);

  if (segmen[0] === "login" && segmen.length === 1) {
    return tanganiLogin(req, res);
  }

  if (segmen[0] === "graphql" && segmen.length === 1) {
    return tanganiGraphQL(req, res);
  }

  // Alamat REST wajib diawali versi: /v1/... atau /v2/...
  const versi = segmen[0];
  if (versi !== "v1" && versi !== "v2") {
    return kirimError(res, 404, "alamat harus diawali /v1 atau /v2");
  }
  const alamat = segmen.slice(1);

  if (versi === "v2" && alamat[0] === "regions" && alamat.length <= 2) {
    return tanganiRegions(req, res, alamat);
  }

  if (alamat[0] !== "destinations" || alamat.length > 2) {
    return kirimError(res, 404, "endpoint tidak ditemukan");
  }

  // Endpoint koleksi: /v1/destinations dan /v2/destinations
  if (alamat.length === 1) {
    if (req.method === "GET") return daftarDestinasi(req, res, url, versi);
    if (req.method === "POST") {
      wajibLogin(bacaPengguna(req));
      return tambahDestinasi(req, res, versi);
    }
    res.setHeader("Allow", "GET, POST");
    return kirimError(
      res,
      405,
      `Method ${req.method} tidak didukung pada endpoint ini`
    );
  }

  // Endpoint item: /v1/destinations/:id dan /v2/destinations/:id
  const id = Number(alamat[1]);
  if (!Number.isInteger(id) || id < 1) {
    return kirimError(res, 400, "id harus berupa bilangan bulat positif");
  }

  if (req.method === "GET") return detailDestinasi(req, res, id, versi);
  if (req.method === "PUT") {
    wajibLogin(bacaPengguna(req));
    return ubahDestinasi(req, res, id, versi);
  }
  if (req.method === "DELETE") {
    wajibRole(bacaPengguna(req), ["admin"]);
    return hapusDestinasi(req, res, id);
  }

  res.setHeader("Allow", "GET, PUT, DELETE");
  return kirimError(
    res,
    405,
    `Method ${req.method} tidak didukung pada endpoint ini`
  );
}
// ---------- server ----------
const server = http.createServer(async (req, res) => {
	console.log(`${new Date().toISOString()} ${req.method} ${req.url}`);
	try {
		await router(req, res);
	} catch (err) {
		if (err.statusCode) {
			return kirimError(res, err.statusCode, err.message);
		}
		console.error(err);
		kirimError(res, 500, "Terjadi kesalahan pada server");
	}
});

server.listen(PORT, () => {
	console.log(`Server berjalan di http://localhost:${PORT}`);
});