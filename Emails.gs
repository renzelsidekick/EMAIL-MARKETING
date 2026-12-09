/**
 * STARTER DRAFTS: Two Week Unlimited Trial
 *
 * These are copied into the "Emails" tab the first time you run
 * "1. Set up sheets". After that, edit everything in the dashboard
 * (or straight in the Emails tab). Changing this file later does NOT
 * overwrite your edited drafts.
 *
 * Writing the Message (body):
 *   Blank line             new paragraph
 *   ## Heading             small heading
 *   - item                 bullet point
 *   1. item                numbered list
 *   **words**              bold
 *   [words](https://...)   link
 *   {client_name}          first name ("Hi {client_name}," becomes "Hi there," if no name)
 *
 * audience:
 *   'all'            everyone on the Recipients tab who hasn't unsubscribed
 *   'not_started'    same, minus anyone marked "Trial Started"
 *   'group:Leads'    only people tagged with that group
 *   'group_ns:Leads' that group, minus anyone marked "Trial Started"
 */
const STARTER_EMAILS = [
  {
    id: 1,
    name: 'The offer',
    audience: 'not_started',
    subject: '{client_name}, two weeks of unlimited reformer for $45',
    preview: 'As many classes as you like for 14 days, starting from your first class.',
    buttonLabel: 'Claim my two weeks',
    body: [
      'Hi {client_name},',
      '',
      "We'd love to welcome you into the studio, so we've made it as easy as possible to give reformer Pilates a proper go.",
      '',
      'Our **Two Week Unlimited Trial** gives you as many classes as you like for 14 days from your first class, for just $45.',
      '',
      "## Here's how it works",
      '- Book your first class whenever it suits you',
      '- Your 14 days start from that first class, not the day you buy',
      '- Come as often as you like: mornings, lunchtimes, evenings, weekends',
      '',
      'Two weeks is enough time to feel the difference, find the classes and instructors you love, and see what being part of the SP Maroochydore community is all about.',
      '',
      'People Before Pilates, always.'
    ].join('\n')
  },
  {
    id: 2,
    name: 'Your first class',
    audience: 'not_started',
    subject: 'Never done reformer? Perfect.',
    preview: "What actually happens in your first class (spoiler: you'll be looked after).",
    buttonLabel: 'Book my first class',
    body: [
      'Hi {client_name},',
      '',
      "If you've never stepped onto a reformer before, you're in exactly the right place. Plenty of our members started out the same way.",
      '',
      '## What to expect in your first class',
      '1. Arrive about 10 minutes early so we can say hello and get you set up',
      '2. Your instructor will show you around the reformer and talk you through every move',
      '3. Work at your own pace. Every exercise can be made easier or harder',
      '4. Leave feeling stretched, strong and a little bit proud of yourself',
      '',
      '**What to bring:** comfy activewear, a water bottle and grip socks.',
      '',
      "That's it. No experience, no fitness level and no fancy gear needed."
    ].join('\n')
  },
  {
    id: 3,
    name: 'Make the most of it',
    audience: 'all',
    subject: 'How to get the most out of your 14 days',
    preview: 'A simple plan to feel the difference in two weeks.',
    buttonLabel: 'Book a class',
    body: [
      'Hi {client_name},',
      '',
      "Fourteen days of unlimited classes is a lot of Pilates goodness. Here's how our members make the most of it:",
      '',
      "- **Book a few classes in week one.** Three is a great start, and it's when the moves start to click",
      "- **Try different times and instructors.** You'll quickly find the classes that fit your week",
      '- **Lock in your next class before you leave.** Future you will be grateful',
      "- **Tell us how you're going.** Our team is always happy to help you adjust anything",
      '',
      "Your 14 days only start from your first class, so there's no rush. When you're ready, we'll be here."
    ].join('\n')
  },
  {
    id: 4,
    name: 'Questions answered',
    audience: 'not_started',
    subject: 'Your trial questions, answered',
    preview: "Experience, timing, what happens after. We've got you.",
    buttonLabel: 'Start my trial',
    body: [
      'Hi {client_name},',
      '',
      'We get asked a few of the same questions about our Two Week Unlimited Trial, so here are the answers in one place.',
      '',
      '## Do I need any experience?',
      'Not at all. Our classes are designed so complete beginners and long-time members can work out side by side.',
      '',
      '## When do my 14 days start?',
      'From your first class, not the day you buy. Grab it now and start when it suits you.',
      '',
      '## How many classes can I do?',
      "As many as you like. That's the beauty of unlimited.",
      '',
      '## What happens after the two weeks?',
      "If you've loved it (we think you will), our team will help you find the membership or class pack that suits your week best.",
      '',
      'Still wondering about something? Just reply to this email and a real person from our team will get back to you.'
    ].join('\n')
  },
  {
    id: 5,
    name: 'Gentle nudge',
    audience: 'not_started',
    subject: 'Still thinking about it, {client_name}?',
    preview: 'Your spot on the reformer is waiting.',
    buttonLabel: 'Count me in',
    body: [
      'Hi {client_name},',
      '',
      'Just a gentle nudge from all of us at SP Maroochydore.',
      '',
      "If you've been meaning to try reformer Pilates, this is your sign. For $45 you get two whole weeks of unlimited classes, starting from your first visit.",
      '',
      '- As many classes as you like for 14 days',
      '- Beginner friendly, every single class',
      '- A warm, welcoming studio right here at Sunshine Plaza',
      '',
      "We'd genuinely love to meet you.",
      '',
      'People Before Pilates.'
    ].join('\n')
  }
];
