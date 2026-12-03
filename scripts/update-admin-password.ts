import dotenv from 'dotenv';
import readline from 'readline/promises';
import { stdin as input, stdout as output } from 'process';
import { closeDatabasePool, getPool, initDatabase } from '../server/db.ts';
import {
  generateStrongPassword,
  hashPassword,
  validateStrongPassword,
} from '../server/auth.ts';

dotenv.config();

async function main() {
  const args = process.argv.slice(2);
  const shouldGenerate = args.includes('--generate');
  const identifierArgIdx = args.findIndex((a) => a === '--user' || a === '-u');
  const targetIdentifier =
    identifierArgIdx >= 0 && args[identifierArgIdx + 1]
      ? args[identifierArgIdx + 1].trim()
      : (process.env.ADMIN_USERNAME || 'admin').trim();

  const connected = await initDatabase();
  if (!connected) {
    console.error('❌ Gagal terhubung ke PostgreSQL. Pastikan DB_HOST, DB_PORT, DB_USER, DB_PASSWORD, DB_NAME di .env benar.');
    process.exit(1);
  }

  try {
    let newPassword = (process.env.NEW_ADMIN_PASSWORD || '').trim();

    if (shouldGenerate) {
      newPassword = generateStrongPassword(20);
    } else if (!newPassword) {
      const rl = readline.createInterface({ input, output });
      try {
        newPassword = (
          await rl.question(
            `Masukkan password kuat baru untuk akun "${targetIdentifier}" (min 12 karakter, huruf besar, huruf kecil, angka): `
          )
        ).trim();
      } finally {
        rl.close();
      }
    }

    const check = validateStrongPassword(newPassword);
    if (!check.ok) {
      console.error(`❌ Password ditolak: ${check.reason}`);
      process.exit(1);
    }

    const bcryptHash = hashPassword(newPassword);
    const res = await getPool().query<{ id: string; username: string; email: string }>(
      `UPDATE users
       SET password_hash = $1
       WHERE id = $2 OR LOWER(username) = LOWER($2) OR LOWER(email) = LOWER($2)
       RETURNING id, username, email`,
      [bcryptHash, targetIdentifier]
    );

    if (res.rows.length === 0) {
      console.error(`❌ Akun "${targetIdentifier}" tidak ditemukan di tabel users PostgreSQL.`);
      process.exit(1);
    }

    const updated = res.rows[0];
    console.log(`✅ Password akun "${updated.username}" (${updated.email}) berhasil diperbarui menggunakan hash bcrypt (cost 12).`);
    if (shouldGenerate) {
      console.log('🔐 Password baru yang di-generate (simpan di password manager Anda, tidak akan ditampilkan lagi):');
      console.log(`   ${newPassword}`);
    }
  } finally {
    await closeDatabasePool();
  }
}

main().catch((err) => {
  console.error('❌ Terjadi kesalahan saat memperbarui password admin:', err);
  process.exit(1);
});
