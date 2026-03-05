import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import SchemaTycoon from './schema-tycoon-v2'

createRoot(document.getElementById('root')).render(
  <StrictMode>
    <SchemaTycoon />
  </StrictMode>
)