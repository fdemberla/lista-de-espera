import BuscadorPreinscripciones from "@/app/components/BuscadorPreinscripciones";

export default function Home() {
  return (
    <div className="min-h-screen bg-zinc-50 font-sans dark:bg-zinc-950">
      <header className="border-b border-zinc-200 bg-white dark:border-zinc-800 dark:bg-zinc-900">
        <div className="mx-auto max-w-6xl px-6 py-4">
          <h1 className="text-lg font-semibold text-zinc-900 dark:text-zinc-100">
            Lista de espera — Preinscripciones no matriculadas
          </h1>
        </div>
      </header>
      <main className="mx-auto max-w-8xl px-6 py-8">
        <BuscadorPreinscripciones />
      </main>
    </div>
  );
}
