import Link from "next/link";

export default function Home() {
  return (
    <main className="flex min-h-screen flex-col items-center justify-center bg-gray-50 p-24 font-sans">
      <div className="z-10 max-w-2xl w-full flex flex-col items-center justify-center gap-6 text-center">
        
        <h1 className="text-4xl font-bold text-gray-900">
          Enterprise Budget Portal
        </h1>
        
        <p className="text-gray-500 text-lg mb-4">
          Manage and export real-time profit and loss statements.
        </p>

        <Link 
          href="/budget-entry" 
          className="bg-blue-600 hover:bg-blue-700 text-white px-8 py-4 rounded-lg shadow-md text-lg font-semibold transition-all hover:shadow-lg hover:-translate-y-0.5"
        >
          Open Budget Dashboard
        </Link>
        
      </div>
    </main>
  );
}