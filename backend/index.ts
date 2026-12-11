import { router, json, error, db, requireAuth } from '@appdeploy/sdk';
type Input = {
  date?: string;
  time?: string;
  category?: string;
  subCategory?: string;
  amount?: number;
  currency?: string;
  remarks?: string;
  type?: 'expense' | 'income';
};
type Expense = {
  date: string;
  time?: string;
  category: string;
  subCategory: string;
  amount: number;
  currency?: string;
  remarks: string;
  type?: 'expense' | 'income';
  createdAt: string;
  updatedAt: string;
};
function tableFor(userId: string) {
  return 'expenses_' + userId.replace(/[^a-zA-Z0-9_-]/g, '');
}
function valid(x: Input) {
  return (
    typeof x.date === 'string' &&
    /^\d{4}-\d{2}-\d{2}$/.test(x.date) &&
    (x.time === undefined || (typeof x.time === 'string' && /^([01]\d|2[0-3]):[0-5]\d$/.test(x.time))) &&
    typeof x.category === 'string' &&
    x.category.length > 0 &&
    x.category.length <= 60 &&
    typeof x.subCategory === 'string' &&
    x.subCategory.length > 0 &&
    x.subCategory.length <= 80 &&
    (x.type === undefined || x.type === 'expense') &&
    typeof x.amount === 'number' &&
    Number.isFinite(x.amount) &&
    x.amount > 0 &&
    x.amount <= 1000000000000 &&
    (x.currency === undefined || (typeof x.currency === 'string' && /^[A-Z]{3}$/.test(x.currency))) &&
    (x.remarks === undefined ||
      (typeof x.remarks === 'string' && x.remarks.length <= 500))
  );
}
type CategoryConfig = {
  categories: Record<string, string[]>;
  categoryIcons: Record<string, string>;
  subcategoryIcons: Record<string, string>;
};
function categoryTableFor(userId: string) {
  return 'expense_categories_' + userId.replace(/[^a-zA-Z0-9_-]/g, '');
}
function validCategoryConfig(x: CategoryConfig) {
  if (!x || typeof x.categories !== 'object' || Array.isArray(x.categories) ||
      typeof x.categoryIcons !== 'object' || Array.isArray(x.categoryIcons) ||
      typeof x.subcategoryIcons !== 'object' || Array.isArray(x.subcategoryIcons)) return false;
  const names = Object.keys(x.categories);
  if (names.length > 100) return false;
  return names.every(name =>
    name.trim().length > 0 && name.length <= 50 &&
    Array.isArray(x.categories[name]) && x.categories[name].length <= 100 &&
    x.categories[name].every(sub => typeof sub === 'string' && sub.trim().length > 0 && sub.length <= 50)
  );
}
export const handler = router({
  'GET /api/profile': [
    requireAuth(),
    async ctx => {
      try {
        const table = 'expense_profiles_' + ctx.user!.userId.replace(/[^a-zA-Z0-9_-]/g, '');
        const [profile] = await db.get<{ displayName: string; dateOfBirth: string; contactEmail?: string }>(table, ['profile'], { consistent: true });
        return json({ profile: profile ? { displayName: profile.displayName, dateOfBirth: profile.dateOfBirth || '', contactEmail: profile.contactEmail || ctx.user!.email || '' } : null, email: ctx.user!.email || '' });
      } catch (e) {
        console.error('Profile read failed', e);
        return error('Unable to load profile.', 500);
      }
    },
  ],
  'PUT /api/profile': [
    requireAuth(),
    async ctx => {
      const body = (ctx.body || {}) as { displayName?: string; dateOfBirth?: string; contactEmail?: string };
      const displayName = typeof body.displayName === 'string' ? body.displayName.trim() : '';
      const dateOfBirth = typeof body.dateOfBirth === 'string' ? body.dateOfBirth : '';
      const contactEmail = typeof body.contactEmail === 'string' ? body.contactEmail.trim() : '';
      const validDob = !dateOfBirth || (() => {
        if (!/^\d{4}-\d{2}-\d{2}$/.test(dateOfBirth)) return false;
        const [y, m, d] = dateOfBirth.split('-').map(Number);
        const parsed = new Date(y, m - 1, d);
        const now = new Date();
        const todayLocal = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
        return parsed.getFullYear() === y && parsed.getMonth() === m - 1 && parsed.getDate() === d && dateOfBirth <= todayLocal;
      })();
      const validEmail = !contactEmail || /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(contactEmail);
      if (!displayName || displayName.length > 60 || !validDob || !validEmail) {
        return error('Enter a valid display name, contact email, and date of birth.', 400);
      }
      try {
        const table = 'expense_profiles_' + ctx.user!.userId.replace(/[^a-zA-Z0-9_-]/g, '');
        const [old] = await db.get<{ displayName: string; dateOfBirth: string; contactEmail?: string }>(table, ['profile'], { consistent: true });
        const record = { id: 'profile', displayName, dateOfBirth, contactEmail, updatedAt: new Date().toISOString() };
        if (old) {
          const [ok] = await db.tx.update(table, [{ id: 'profile', record }]);
          if (!ok) return error('Profile was not updated.', 409);
        } else {
          const [id] = await db.tx.add(table, [record]);
          if (!id) return error('Profile was not saved.', 409);
        }
        return json({ saved: true, profile: { displayName, dateOfBirth, contactEmail } });
      } catch (e) {
        console.error('Profile save failed', e);
        return error('Unable to save profile.', 500);
      }
    },
  ],
    'GET /api/categories': [
    requireAuth(),
    async ctx => {
      try {
        const [saved] = await db.get<CategoryConfig>(categoryTableFor(ctx.user!.userId), ['config'], { consistent: true });
        return json({
          categories: saved?.categories || null,
          categoryIcons: saved?.categoryIcons || {},
          subcategoryIcons: saved?.subcategoryIcons || {},
        });
      } catch (e) {
        console.error('Category configuration read failed', e);
        return error('Unable to load categories.', 500);
      }
    },
  ],
  'PUT /api/categories': [
    requireAuth(),
    async ctx => {
      const x = (ctx.body || {}) as CategoryConfig;
      if (!validCategoryConfig(x)) return error('Invalid category configuration.', 400);
      try {
        const table = categoryTableFor(ctx.user!.userId);
        const [saved] = await db.get<CategoryConfig>(table, ['config'], { consistent: true });
        const record = { id: 'config', categories: x.categories, categoryIcons: x.categoryIcons, subcategoryIcons: x.subcategoryIcons, updatedAt: new Date().toISOString() };
        if (saved) {
          const [updated] = await db.tx.update(table, [{ id: 'config', record }]);
          if (!updated) return error('Could not update categories.', 409);
        } else {
          const [id] = await db.tx.add(table, [record]);
          if (!id) return error('Could not save categories.', 409);
        }
        return json({ saved: true, categories: x.categories, categoryIcons: x.categoryIcons, subcategoryIcons: x.subcategoryIcons });
      } catch (e) {
        console.error('Category configuration save failed', e);
        return error('Unable to save categories.', 500);
      }
    },
  ],
  'GET /api/expenses': [
    requireAuth(),
    async ctx => {
      try {
        const table = tableFor(ctx.user!.userId);
        if (ctx.query.purgeIncome === '1') {
          const page = await db.list<Expense>(table, {
            limit: 500,
            nextToken: ctx.query.nextToken,
            appdeploy_system_id: true,
          });
          const incomeIds = page.items
            .filter(item => item.type === 'income')
            .map(item => item.__appdeploy_ddb_id);
          if (incomeIds.length) {
            const deleted = await db.delete(table, incomeIds);
            if (deleted.some(ok => !ok)) return error('Could not remove every old income record.', 409);
          }
          return json({ removed: incomeIds.length, nextToken: page.nextToken || null });
        }
        const r = await db.list<Expense>(table, { limit: 500 });
        return json({
          expenses: r.items.filter(e => e.type !== 'income').map(e => ({
            id: e.id,
            date: e.date,
            time: e.time,
            category: e.category,
            subCategory: e.subCategory,
            amount: e.amount,
            currency: e.currency || 'INR',
            remarks: e.remarks,
            createdAt: e.createdAt,
            updatedAt: e.updatedAt,
          })),
          hasMore: Boolean(r.nextToken),
        });
      } catch (e) {
        console.error('Expense list or cleanup failed', e);
        return error('Unable to load expense records.', 500);
      }
    },
  ],
  'POST /api/expenses/batch': [
    requireAuth(),
    async ctx => {
      const body = (ctx.body || {}) as { currency?: string; entries?: Input[] };
      if (!Array.isArray(body.entries) || body.entries.length < 1 || body.entries.length > 100 || (body.currency !== undefined && (typeof body.currency !== 'string' || !/^[A-Z]{3}$/.test(body.currency)))) return error('Provide between 1 and 100 valid expense entries.', 400);
      const entries = body.entries.map(entry => ({ ...entry, currency: entry.currency || body.currency || 'INR', type: entry.type || 'expense' }));
      if (!entries.every(valid)) return error('Every entry needs its own valid date, category, sub-category, and positive amount.', 400);
      try {
        const now = new Date().toISOString();
        const table = tableFor(ctx.user!.userId);
        const operations = entries.map(entry => db.tx.add(table, [{ date: entry.date!, time: entry.time || '', category: entry.category!, subCategory: entry.subCategory!, amount: entry.amount!, currency: entry.currency || 'INR', type: 'expense', remarks: entry.remarks?.trim() || '', createdAt: now, updatedAt: now }]));
        const results = await db.transact(operations);
        if (results.some(result => !result[0])) return error('Could not save every expense entry.', 500);
        return json({ saved: true, count: results.length, dates: [...new Set(entries.map(entry => entry.date))] }, 201);
      } catch (e) {
        console.error('Expense batch create failed', e);
        return error('Unable to save the expense entries.', 500);
      }
    },
  ],
  'POST /api/expenses': [ 
    requireAuth(),
    async ctx => {
      const x = (ctx.body || {}) as Input;
      if (!valid(x))
        return error(
          'Enter a valid date, category, sub-category, and positive amount.',
          400
        );
      try {
        const now = new Date().toISOString();
        const record: Expense = {
          date: x.date!,
          time: x.time || '',
          type: 'expense',
          category: x.category!,
          subCategory: x.subCategory!,
          amount: x.amount!,
          currency: x.currency || 'INR',
          remarks: x.remarks?.trim() || '',
          createdAt: now,
          updatedAt: now,
        };
        const [id] = await db.add(tableFor(ctx.user!.userId), [record]);
        if (!id) return error('Could not save the expense.', 500);
        return json({ expense: { id, ...record } }, 201);
      } catch (e) {
        console.error('Expense create failed', e);
        return error('Unable to save the expense.', 500);
      }
    },
  ],
  'PUT /api/expenses/:id': [
    requireAuth(),
    async ctx => {
      const x = (ctx.body || {}) as Input;
      if (!valid(x))
        return error(
          'Enter a valid date, category, sub-category, and positive amount.',
          400
        );
      try {
        const table = tableFor(ctx.user!.userId);
        const [old] = await db.get<Expense>(table, [ctx.params.id], {
          consistent: true,
        });
        if (!old) return error('Expense not found.', 404);
        const record: Expense = {
          date: x.date!,
          time: x.time || '',
          type: 'expense',
          category: x.category!,
          subCategory: x.subCategory!,
          amount: x.amount!,
          currency: x.currency || 'INR',
          remarks: x.remarks?.trim() || '',
          createdAt: old.createdAt,
          updatedAt: new Date().toISOString(),
        };
        const [ok] = await db.tx.update(table, [{ id: ctx.params.id, record }]);
        if (!ok) return error('Expense was not updated.', 409);
        return json({ expense: { id: ctx.params.id, ...record } });
      } catch (e) {
        console.error('Expense update failed', e);
        return error('Unable to update expense.', 500);
      }
    },
  ],
  'DELETE /api/expenses/:id': [
    requireAuth(),
    async ctx => {
      try {
        const table = tableFor(ctx.user!.userId);
        const [old] = await db.get<Expense>(table, [ctx.params.id], {
          consistent: true,
        });
        if (!old) return error('Expense not found.', 404);
        const [ok] = await db.delete(table, [ctx.params.id]);
        if (!ok) return error('Expense was not deleted.', 409);
        return json({ deleted: true });
      } catch (e) {
        console.error('Expense delete failed', e);
        return error('Unable to delete expense.', 500);
      }
    },
  ],
});
