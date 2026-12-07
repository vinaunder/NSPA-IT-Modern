import { IFaqItem } from '../models/faq/FaqItem';

/** Questions from the Figma file. Answers 2–3 are placeholders for approved guidance. */
export function faqMock(): IFaqItem[] {
  return [
    { question: 'How do I register as a supplier?', answer: 'Start with NCAGE, then submit a Source File and follow the eligibility guidance.' },
    { question: 'What are FBO, NPO and RFP?', answer: 'Sample answer — replace with the approved definitions from the Procurement Office.' },
    { question: 'Where are Industry Days published?', answer: 'Sample answer — link to the official Industry Days events page.' }
  ];
}
