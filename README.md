# Dashboard Inteligente

Dashboard web em React + Vite + Tailwind CSS para equipes de atendimento e suporte, com análise de monitorias por operação, data, perfil, horário, ranking e mapas de calor.

## Stack
- React 19
- Vite 7
- TypeScript
- Tailwind CSS 4
- Chart.js
- Supabase
- XLSX

## Requisitos
- Node.js 20+
- npm

## Instalação local
```bash
npm install
```

## Variáveis de ambiente
Crie um arquivo `.env.local` a partir do `.env.example`:

```env
VITE_SUPABASE_URL=https://YOUR_PROJECT.supabase.co
VITE_SUPABASE_ANON_KEY=YOUR_SUPABASE_ANON_KEY
```

## Rodar localmente
```bash
npm run dev
```

## Build de produção
```bash
npm run build
```

## Publicação na Vercel
1. Envie este projeto para um repositório no GitHub.
2. Na Vercel, clique em **Add New > Project**.
3. Importe o repositório.
4. Confirme as configurações:
   - Framework Preset: `Vite`
   - Build Command: `npm run build`
   - Output Directory: `dist`
5. Adicione as variáveis de ambiente:
   - `VITE_SUPABASE_URL`
   - `VITE_SUPABASE_ANON_KEY`
6. Faça o deploy.

## Supabase
Este projeto usa a tabela `dashboard_saved_views` para salvar/carregar visões compartilhadas.

### Criar a tabela
Execute a migration em:
- `supabase/migrations/202603170001_create_dashboard_saved_views.sql`

Ou use o schema auxiliar:
- `supabase-schema.sql`

## Estrutura principal
- `src/App.tsx` → dashboard principal
- `src/main.tsx` → entrypoint do app
- `src/index.css` → estilos globais
- `src/lib/supabase.ts` → cliente Supabase
- `supabase/migrations/...` → migration da tabela remota

## Observações importantes
- Não envie `.env.local` para o GitHub.
- O arquivo `.gitignore` já protege arquivos locais e segredos.
- Para compartilhar visões entre usuários, o Supabase deve estar configurado corretamente.
