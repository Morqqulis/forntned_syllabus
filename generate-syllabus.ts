import { AlignmentType, BorderStyle, Document, HeadingLevel, ImageRun, Packer, Paragraph, ShadingType, TextRun } from 'docx'
import * as fs from 'fs'
import sizeOf from 'image-size'
import * as path from 'path'

const imagesDir = path.resolve( process.cwd(), 'images' )

function readImage( imagePath: string ): Buffer {
   const fullPath = path.join( imagesDir, imagePath )
   if ( !fs.existsSync( fullPath ) ) {
      throw new Error( `Изображение не найдено: ${fullPath}` )
   }
   return fs.readFileSync( fullPath )
}

function getImageDimensions( imagePath: string ): { width: number; height: number } {
   const fullPath = path.join( imagesDir, imagePath )
   if ( !fs.existsSync( fullPath ) ) {
      return { width: 600, height: 400 }
   }
   try {
      const dimensions = sizeOf( fullPath )
      if ( dimensions.width && dimensions.height ) {
         const maxWidth = 600
         const maxHeight = 800
         let width = dimensions.width
         let height = dimensions.height

         if ( width > maxWidth ) {
            const ratio = maxWidth / width
            width = maxWidth
            height = Math.round( height * ratio )
         }

         if ( height > maxHeight ) {
            const ratio = maxHeight / height
            height = maxHeight
            width = Math.round( width * ratio )
         }

         return { width, height }
      }
   } catch ( error ) {
      console.warn( `Не удалось определить размеры изображения ${imagePath}: ${error}` )
   }
   return { width: 600, height: 400 }
}

function createImageRun( imagePath: string, customWidth?: number, customHeight?: number ): ImageRun {
   const imageBuffer = readImage( imagePath )
   let width: number
   let height: number

   if ( customWidth && customHeight ) {
      width = customWidth
      height = customHeight
   } else {
      const dimensions = getImageDimensions( imagePath )
      width = dimensions.width
      height = dimensions.height
   }

   return new ImageRun( {
      data: imageBuffer,
      transformation: {
         width: width,
         height: height,
      },
   } )
}

function createHeading( text: string, level: typeof HeadingLevel[ keyof typeof HeadingLevel ] = HeadingLevel.HEADING_1 ): Paragraph {
   return new Paragraph( {
      children: [
         new TextRun( {
            text: text,
            bold: true,
            color: '1F4E78',
            size: level === HeadingLevel.TITLE ? 36 : 28,
         } ),
      ],
      heading: level,
      spacing: { after: 300, before: 300 },
      alignment: AlignmentType.CENTER,
   } )
}

function createSubheading( text: string ): Paragraph {
   return new Paragraph( {
      children: [
         new TextRun( {
            text: text,
            bold: true,
            color: '2E75B6',
            size: 24,
         } ),
      ],
      heading: HeadingLevel.HEADING_2,
      spacing: { after: 200, before: 200 },
      border: {
         bottom: {
            color: '2E75B6',
            space: 1,
            style: BorderStyle.SINGLE,
            size: 6,
         },
      },
   } )
}

function createSubSubheading( text: string ): Paragraph {
   return new Paragraph( {
      children: [
         new TextRun( {
            text: text,
            bold: true,
            color: '4472C4',
            size: 22,
         } ),
      ],
      heading: HeadingLevel.HEADING_3,
      spacing: { after: 150, before: 150 },
      shading: {
         type: ShadingType.SOLID,
         color: 'E7F0F8',
      },
      indent: { left: 200 },
   } )
}

function createText( text: string, bold: boolean = false ): Paragraph {
   return new Paragraph( {
      children: [
         new TextRun( {
            text: text,
            bold: bold,
            size: bold ? 24 : 22,
            color: bold ? '1F4E78' : '000000',
         } ),
      ],
      spacing: { after: 120, line: 276 },
   } )
}

function createBulletPoint( text: string ): Paragraph {
   return new Paragraph( {
      children: [
         new TextRun( {
            text: '• ',
            color: '2E75B6',
            bold: true,
            size: 24,
         } ),
         new TextRun( {
            text: text,
            size: 22,
         } ),
      ],
      spacing: { after: 80, line: 240 },
      indent: { left: 600, hanging: 400 },
   } )
}

function createProjectSection( projectNum: number, title: string, goals: string, result: string, imagePaths: string[], moduleName: string, imageWidth?: number, imageHeight?: number ): Paragraph[] {
   const paragraphs: Paragraph[] = []

   paragraphs.push(
      new Paragraph( {
         children: [
            new TextRun( {
               text: `Проект ${projectNum}: ${title}`,
               bold: true,
               color: '1F4E78',
               size: 24,
            } ),
         ],
         spacing: { after: 150, before: 200 },
         border: {
            top: {
               color: '2E75B6',
               space: 1,
               style: BorderStyle.SINGLE,
               size: 12,
            },
         },
         shading: {
            type: ShadingType.SOLID,
            color: 'D9E1F2',
         },
         indent: { left: 200, right: 200 },
      } )
   )

   if ( imagePaths.length > 0 ) {
      for ( const imgPath of imagePaths ) {
         try {
            paragraphs.push(
               new Paragraph( {
                  children: [ createImageRun( imgPath, imageWidth, imageHeight ) ],
                  alignment: AlignmentType.CENTER,
                  spacing: { after: 150, before: 150 },
                  border: {
                     top: {
                        color: 'D0D0D0',
                        space: 1,
                        style: BorderStyle.SINGLE,
                        size: 4,
                     },
                     bottom: {
                        color: 'D0D0D0',
                        space: 1,
                        style: BorderStyle.SINGLE,
                        size: 4,
                     },
                     left: {
                        color: 'D0D0D0',
                        space: 1,
                        style: BorderStyle.SINGLE,
                        size: 4,
                     },
                     right: {
                        color: 'D0D0D0',
                        space: 1,
                        style: BorderStyle.SINGLE,
                        size: 4,
                     },
                  },
               } )
            )
         } catch ( error ) {
            console.warn( `Не удалось загрузить изображение ${imgPath}: ${error}` )
         }
      }
   }

   paragraphs.push(
      new Paragraph( {
         children: [
            new TextRun( {
               text: 'Цели: ',
               bold: true,
               color: '2E75B6',
               size: 22,
            } ),
            new TextRun( {
               text: goals,
               size: 22,
            } ),
         ],
         spacing: { after: 100 },
         indent: { left: 200 },
      } )
   )
   paragraphs.push(
      new Paragraph( {
         children: [
            new TextRun( {
               text: 'Результат: ',
               bold: true,
               color: '2E75B6',
               size: 22,
            } ),
            new TextRun( {
               text: result,
               size: 22,
            } ),
         ],
         spacing: { after: 200 },
         indent: { left: 200 },
      } )
   )

   return paragraphs
}

const document = new Document( {
   styles: {
      default: {
         document: {
            run: {
               font: 'Calibri',
               size: 22,
               color: '000000',
            },
            paragraph: {
               spacing: { line: 276, lineRule: 'auto' },
            },
         },
      },
   },
   sections: [
      {
         properties: {
            page: {
               margin: {
                  top: 1440,
                  right: 1440,
                  bottom: 1440,
                  left: 1440,
               },
            },
         },
         children: [
            createHeading( 'ПРОГРАММА КУРСА', HeadingLevel.TITLE ),
            new Paragraph( {
               children: [
                  new TextRun( {
                     text: 'Frontend разработка для детей и подростков',
                     bold: true,
                     size: 28,
                     color: '2E75B6',
                  } ),
               ],
               spacing: { after: 400, before: 200 },
               alignment: AlignmentType.CENTER,
            } ),
            new Paragraph( {
               children: [
                  new TextRun( {
                     text: 'Целевая аудитория: ',
                     bold: true,
                     color: '1F4E78',
                  } ),
                  new TextRun( {
                     text: 'дети и подростки 9-18+ лет',
                  } ),
               ],
               spacing: { after: 100 },
               alignment: AlignmentType.CENTER,
            } ),
            new Paragraph( {
               children: [
                  new TextRun( {
                     text: 'Продолжительность курса: ',
                     bold: true,
                     color: '1F4E78',
                  } ),
                  new TextRun( {
                     text: '6-8 месяцев',
                  } ),
               ],
               spacing: { after: 100 },
               alignment: AlignmentType.CENTER,
            } ),
            new Paragraph( {
               children: [
                  new TextRun( {
                     text: 'Общее количество часов: ',
                     bold: true,
                     color: '1F4E78',
                  } ),
                  new TextRun( {
                     text: '240-320 часов',
                  } ),
               ],
               spacing: { after: 100 },
               alignment: AlignmentType.CENTER,
            } ),
            new Paragraph( {
               children: [
                  new TextRun( {
                     text: 'Формат обучения: ',
                     bold: true,
                     color: '1F4E78',
                  } ),
                  new TextRun( {
                     text: 'очный/онлайн',
                  } ),
               ],
               spacing: { after: 400 },
               alignment: AlignmentType.CENTER,
            } ),
            createHeading( '1. ВВЕДЕНИЕ И ОБЩАЯ ИНФОРМАЦИЯ', HeadingLevel.HEADING_1 ),

            createSubheading( '1.1. Описание курса' ),
            createText( 'Программа курса Frontend разработки предназначена для детей и подростков в возрасте от 9 до 18+ лет. Курс охватывает полный цикл обучения современной веб-разработке: от основ HTML и CSS до создания полноценных приложений на React и Next.js с использованием TypeScript.' ),

            createSubheading( '1.2. Цели и задачи курса' ),
            createBulletPoint( 'Изучение основ веб-разработки и современных технологий' ),
            createBulletPoint( 'Освоение HTML, CSS, JavaScript на практических примерах' ),
            createBulletPoint( 'Изучение React и Next.js с использованием современных инструментов (Vite, App Router)' ),
            createBulletPoint( 'Освоение TypeScript для создания типизированных приложений' ),
            createBulletPoint( 'Развитие навыков работы в команде и презентации проектов' ),
            createBulletPoint( 'Создание портфолио реальных проектов' ),

            createSubheading( '1.3. Актуальность программы' ),
            createText( 'Программа разработана с учетом современных стандартов веб-разработки 2025 года. Используются актуальные инструменты и технологии: Vite для React (вместо устаревшего Create React App), Next.js с App Router, современный синтаксис JavaScript ES6+, TypeScript. Программа адаптирована для детской аудитории с использованием игровых элементов и проектного подхода.' ),

            createSubheading( '1.4. Требования к входным знаниям' ),
            createBulletPoint( 'Базовые навыки работы с компьютером' ),
            createBulletPoint( 'Умение пользоваться интернетом и браузером' ),
            createBulletPoint( 'Логическое мышление и интерес к программированию' ),
            createBulletPoint( 'Минимальный возраст: 9 лет' ),

            createSubheading( '1.5. Ожидаемые результаты обучения' ),
            createBulletPoint( 'Умение создавать статические и динамические веб-сайты' ),
            createBulletPoint( 'Навыки работы с современными фреймворками (React, Next.js)' ),
            createBulletPoint( 'Понимание TypeScript и умение создавать типизированные приложения' ),
            createBulletPoint( 'Опыт работы с API и асинхронным программированием' ),
            createBulletPoint( 'Умение деплоить проекты и работать с Git' ),
            createBulletPoint( 'Портфолио из 9+ реальных проектов' ),

            createSubheading( '1.6. Форма итоговой аттестации' ),
            createText( 'Итоговая аттестация проводится в форме защиты финального проекта. Студент создает полноценное веб-приложение, используя все изученные технологии, и представляет его перед группой и преподавателем. Оценивается функциональность, качество кода, дизайн и презентация проекта.' ),

            createHeading( '2. ДЕТАЛЬНАЯ ПРОГРАММА МОДУЛЕЙ', HeadingLevel.HEADING_1 ),

            createHeading( 'МОДУЛЬ 1: HTML & CSS', HeadingLevel.HEADING_1 ),
            createText( 'Продолжительность: 1.5-2 месяца (~60-80 часов)', true ),

            createSubheading( 'Тема 1.1: Введение в веб-разработку (4-6 часов)' ),
            createBulletPoint( 'Что такое веб-разработка' ),
            createBulletPoint( 'Как работает интернет' ),
            createBulletPoint( 'Браузеры и инструменты разработчика' ),
            createBulletPoint( 'Редакторы кода (VS Code)' ),
            createBulletPoint( 'Структура веб-страницы' ),

            createSubheading( 'Тема 1.2: Основы HTML (12-16 часов)' ),
            createBulletPoint( 'Структура HTML документа (DOCTYPE, html, head, body)' ),
            createBulletPoint( 'Основные теги (h1-h6, p, div, span, br, hr)' ),
            createBulletPoint( 'Списки (ul, ol, li)' ),
            createBulletPoint( 'Ссылки (a, anchor)' ),
            createBulletPoint( 'Изображения (img, alt, srcset)' ),
            createBulletPoint( 'Таблицы (table, tr, td, th, thead, tbody)' ),
            createBulletPoint( 'Формы (form, input, textarea, select, button)' ),
            createBulletPoint( 'Семантические теги HTML5 (header, nav, main, article, section, aside, footer)' ),
            createBulletPoint( 'Метатеги (meta, title, description)' ),
            createText( 'Практические задания: создание простых страниц' ),

            createSubheading( 'Тема 1.3: Основы CSS (16-20 часов)' ),
            createBulletPoint( 'Подключение CSS (inline, style, внешние файлы)' ),
            createBulletPoint( 'Селекторы (элемент, класс, ID, атрибут, потомки, дочерние)' ),
            createBulletPoint( 'Каскадность и специфичность' ),
            createBulletPoint( 'Наследование свойств' ),
            createBulletPoint( 'Цвета (hex, rgb, rgba, hsl, названия)' ),
            createBulletPoint( 'Текст (font-family, font-size, font-weight, line-height, text-align, text-decoration)' ),
            createBulletPoint( 'Размеры (px, em, rem, %, vw, vh)' ),
            createBulletPoint( 'Отступы (margin, padding)' ),
            createBulletPoint( 'Границы (border, border-radius)' ),
            createBulletPoint( 'Фон (background-color, background-image, background-size, background-position)' ),
            createText( 'Практические задания: стилизация текста и блоков' ),

            createSubheading( 'Тема 1.4: Позиционирование и layout (12-16 часов)' ),
            createBulletPoint( 'Блочная модель (box model)' ),
            createBulletPoint( 'Display (block, inline, inline-block, none)' ),
            createBulletPoint( 'Позиционирование (static, relative, absolute, fixed, sticky)' ),
            createBulletPoint( 'Float и clear' ),
            createBulletPoint( 'Z-index и наложение элементов' ),
            createText( 'Практические задания: создание простых макетов' ),

            createSubheading( 'Тема 1.5: Flexbox (10-12 часов)' ),
            createBulletPoint( 'Основы Flexbox (display: flex)' ),
            createBulletPoint( 'Направление (flex-direction)' ),
            createBulletPoint( 'Выравнивание (justify-content, align-items, align-self)' ),
            createBulletPoint( 'Перенос строк (flex-wrap)' ),
            createBulletPoint( 'Размеры элементов (flex-grow, flex-shrink, flex-basis)' ),
            createBulletPoint( 'Порядок элементов (order)' ),
            createText( 'Практические задания: создание навигации, карточек, центрирование' ),

            createSubheading( 'Тема 1.6: CSS Grid (10-12 часов)' ),
            createBulletPoint( 'Основы Grid (display: grid)' ),
            createBulletPoint( 'Создание сетки (grid-template-columns, grid-template-rows)' ),
            createBulletPoint( 'Размещение элементов (grid-column, grid-row)' ),
            createBulletPoint( 'Области (grid-template-areas)' ),
            createBulletPoint( 'Промежутки (gap, grid-gap)' ),
            createBulletPoint( 'Выравнивание (justify-items, align-items, place-items)' ),
            createBulletPoint( 'Адаптивные сетки (auto-fit, auto-fill, minmax)' ),
            createText( 'Практические задания: создание сложных макетов' ),

            createSubheading( 'Тема 1.7: Адаптивная верстка (8-10 часов)' ),
            createBulletPoint( 'Медиа-запросы (@media)' ),
            createBulletPoint( 'Breakpoints (мобильные, планшеты, десктоп)' ),
            createBulletPoint( 'Mobile-first подход' ),
            createBulletPoint( 'Viewport метатег' ),
            createBulletPoint( 'Адаптивные изображения (srcset, sizes, picture)' ),
            createBulletPoint( 'Адаптивная типографика' ),
            createText( 'Практические задания: адаптация существующих страниц' ),

            createSubheading( 'Тема 1.8: Продвинутый CSS (6-8 часов)' ),
            createBulletPoint( 'Псевдоклассы (:hover, :focus, :active, :nth-child)' ),
            createBulletPoint( 'Псевдоэлементы (::before, ::after)' ),
            createBulletPoint( 'Переходы (transition)' ),
            createBulletPoint( 'Анимации (@keyframes, animation)' ),
            createBulletPoint( 'Трансформации (transform: translate, rotate, scale)' ),
            createBulletPoint( 'Градиенты (linear-gradient, radial-gradient)' ),
            createBulletPoint( 'Тени (box-shadow, text-shadow)' ),
            createText( 'Практические задания: интерактивные элементы, анимации' ),

            createSubheading( 'Проекты модуля HTML & CSS:' ),
            ...createProjectSection(
               1,
               'Простая статическая страница-визитка',
               'закрепление основ HTML и базового CSS',
               'одностраничный сайт с информацией о себе',
               [ 'html_css/1/1.webp', 'html_css/1/2.webp' ],
               'HTML/CSS'
            ),
            ...createProjectSection(
               2,
               'Лендинг с формами',
               'работа с формами, позиционирование, Flexbox',
               'лендинг с контактной формой',
               [ 'html_css/2/1.webp' ],
               'HTML/CSS'
            ),
            ...createProjectSection(
               3,
               'Адаптивный сайт-портфолио',
               'Grid, адаптивность, медиа-запросы',
               'портфолио с галереей работ',
               [ 'html_css/3/1.webp' ],
               'HTML/CSS'
            ),
            ...createProjectSection(
               4,
               'Интерактивный сайт с анимациями',
               'анимации, переходы, продвинутый CSS',
               'сайт с интерактивными элементами и анимациями',
               [ 'html_css/4/1.webp' ],
               'HTML/CSS'
            ),

            createHeading( 'МОДУЛЬ 2: JavaScript', HeadingLevel.HEADING_1 ),
            createText( 'Продолжительность: 1.5-2 месяца (~60-80 часов)', true ),

            createSubheading( 'Тема 2.1: Введение в JavaScript (4-6 часов)' ),
            createBulletPoint( 'Что такое JavaScript и зачем он нужен' ),
            createBulletPoint( 'История языка' ),
            createBulletPoint( 'Где выполняется JavaScript (браузер, Node.js)' ),
            createBulletPoint( 'Подключение JavaScript к HTML' ),
            createBulletPoint( 'Консоль разработчика' ),
            createBulletPoint( 'Первая программа (alert, console.log)' ),

            createSubheading( 'Тема 2.2: Основы синтаксиса (12-16 часов)' ),
            createBulletPoint( 'Переменные (var, let, const)' ),
            createBulletPoint( 'Типы данных (number, string, boolean, null, undefined, object, symbol, bigint)' ),
            createBulletPoint( 'Операторы (арифметические, сравнения, логические, присваивания)' ),
            createBulletPoint( 'Преобразование типов' ),
            createBulletPoint( 'Строки (методы, шаблонные строки, интерполяция)' ),
            createBulletPoint( 'Числа (математические операции, Math объект)' ),
            createBulletPoint( 'Комментарии' ),
            createText( 'Практические задания: калькуляторы, конвертеры' ),

            createSubheading( 'Тема 2.3: Условия и циклы (10-12 часов)' ),
            createBulletPoint( 'Условные операторы (if, else, else if)' ),
            createBulletPoint( 'Тернарный оператор' ),
            createBulletPoint( 'Switch case' ),
            createBulletPoint( 'Циклы (for, while, do-while)' ),
            createBulletPoint( 'Циклы для массивов (for...of, for...in)' ),
            createBulletPoint( 'Break и continue' ),
            createBulletPoint( 'Вложенные циклы и условия' ),
            createText( 'Практические задания: игры-угадайки, генераторы' ),

            createSubheading( 'Тема 2.4: Функции (12-16 часов)' ),
            createBulletPoint( 'Объявление функций (function declaration, function expression)' ),
            createBulletPoint( 'Параметры и аргументы' ),
            createBulletPoint( 'Return и возврат значений' ),
            createBulletPoint( 'Область видимости (scope)' ),
            createBulletPoint( 'Замыкания (closures)' ),
            createBulletPoint( 'Стрелочные функции (arrow functions)' ),
            createBulletPoint( 'Рекурсия' ),
            createBulletPoint( 'Callback функции' ),
            createText( 'Практические задания: функции-утилиты, калькуляторы' ),

            createSubheading( 'Тема 2.5: Массивы (10-12 часов)' ),
            createBulletPoint( 'Создание массивов' ),
            createBulletPoint( 'Доступ к элементам (индексы)' ),
            createBulletPoint( 'Методы массивов (push, pop, shift, unshift, splice, slice)' ),
            createBulletPoint( 'Итерация по массивам (forEach, map, filter, reduce, find, some, every)' ),
            createBulletPoint( 'Многомерные массивы' ),
            createBulletPoint( 'Spread оператор' ),
            createBulletPoint( 'Деструктуризация массивов' ),
            createText( 'Практические задания: работа со списками, фильтрация данных' ),

            createSubheading( 'Тема 2.6: Объекты (10-12 часов)' ),
            createBulletPoint( 'Создание объектов (литералы, конструкторы)' ),
            createBulletPoint( 'Доступ к свойствам (точечная нотация, квадратные скобки)' ),
            createBulletPoint( 'Методы объектов' ),
            createBulletPoint( 'This контекст' ),
            createBulletPoint( 'Деструктуризация объектов' ),
            createBulletPoint( 'Spread для объектов' ),
            createBulletPoint( 'Object методы (keys, values, entries)' ),
            createText( 'Практические задания: работа с данными пользователей' ),

            createSubheading( 'Тема 2.7: DOM манипуляции (14-18 часов)' ),
            createBulletPoint( 'Что такое DOM' ),
            createBulletPoint( 'Поиск элементов (getElementById, querySelector, querySelectorAll)' ),
            createBulletPoint( 'Изменение содержимого (textContent, innerHTML, innerText)' ),
            createBulletPoint( 'Изменение атрибутов (getAttribute, setAttribute, classList)' ),
            createBulletPoint( 'Создание элементов (createElement, appendChild, removeChild)' ),
            createBulletPoint( 'Стили через JavaScript (style свойство)' ),
            createBulletPoint( 'События (addEventListener, removeEventListener)' ),
            createBulletPoint( 'Типы событий (click, input, submit, load, mouse, keyboard)' ),
            createBulletPoint( 'Event объект' ),
            createBulletPoint( 'Делегирование событий' ),
            createBulletPoint( 'Формы и валидация' ),
            createText( 'Практические задания: интерактивные элементы, динамические списки' ),

            createSubheading( 'Тема 2.8: Асинхронность (10-12 часов)' ),
            createBulletPoint( 'Синхронный и асинхронный код' ),
            createBulletPoint( 'Callback функции для асинхронности' ),
            createBulletPoint( 'Promises (создание, then, catch, finally)' ),
            createBulletPoint( 'Async/await синтаксис' ),
            createBulletPoint( 'Обработка ошибок (try/catch)' ),
            createBulletPoint( 'Fetch API для HTTP запросов' ),
            createBulletPoint( 'Работа с JSON' ),
            createText( 'Практические задания: загрузка данных, работа с API' ),

            createSubheading( 'Тема 2.9: ES6+ возможности (8-10 часов)' ),
            createBulletPoint( 'Let и const (блочная область видимости)' ),
            createBulletPoint( 'Стрелочные функции' ),
            createBulletPoint( 'Template literals' ),
            createBulletPoint( 'Деструктуризация' ),
            createBulletPoint( 'Spread и Rest операторы' ),
            createBulletPoint( 'Параметры по умолчанию' ),
            createBulletPoint( 'Модули (import/export)' ),
            createBulletPoint( 'Классы (class, constructor, методы, наследование)' ),
            createText( 'Практические задания: рефакторинг кода на современный синтаксис' ),

            createSubheading( 'Проекты модуля JavaScript:' ),
            ...createProjectSection(
               1,
               'Интерактивное приложение/игра',
               'DOM манипуляции, события, логика приложения',
               'игра или интерактивное приложение (калькулятор, таймер, викторина)',
               [ 'js/1/1.webp' ],
               'JavaScript'
            ),
            ...createProjectSection(
               2,
               'Приложение с API',
               'асинхронность, работа с внешними данными, обработка ошибок',
               'приложение, загружающее данные из API (погода, новости, каталог)',
               [ 'js/2/1.webp' ],
               'JavaScript'
            ),

            createHeading( 'МОДУЛЬ 3: React', HeadingLevel.HEADING_1 ),
            createText( 'Продолжительность: 1.5-2 месяца (~60-80 часов)', true ),

            createSubheading( 'Тема 3.1: Введение в React (4-6 часов)' ),
            createBulletPoint( 'Что такое React и зачем он нужен' ),
            createBulletPoint( 'История и преимущества React' ),
            createBulletPoint( 'Виртуальный DOM' ),
            createBulletPoint( 'Современные инструменты сборки (Vite - основной инструмент, Create React App устарел)' ),
            createBulletPoint( 'Создание React приложения с Vite' ),
            createBulletPoint( 'Структура проекта Vite' ),
            createBulletPoint( 'JSX синтаксис' ),
            createBulletPoint( 'Первый компонент' ),
            createBulletPoint( 'Настройка окружения разработки' ),

            createSubheading( 'Тема 3.2: Компоненты и JSX (10-12 часов)' ),
            createBulletPoint( 'Функциональные компоненты' ),
            createBulletPoint( 'Классовые компоненты (обзор)' ),
            createBulletPoint( 'JSX правила (один корневой элемент, закрывающие теги, className)' ),
            createBulletPoint( 'Выражения в JSX' ),
            createBulletPoint( 'Условный рендеринг (if, тернарный оператор, &&)' ),
            createBulletPoint( 'Рендеринг списков (map, key)' ),
            createBulletPoint( 'Композиция компонентов' ),
            createBulletPoint( 'Props (передача данных, типизация)' ),
            createBulletPoint( 'Дети компонентов (children)' ),
            createText( 'Практические задания: создание переиспользуемых компонентов' ),

            createSubheading( 'Тема 3.3: State и события (12-16 часов)' ),
            createBulletPoint( 'Что такое state' ),
            createBulletPoint( 'useState Hook' ),
            createBulletPoint( 'Обновление state' ),
            createBulletPoint( 'State в функциональных компонентах' ),
            createBulletPoint( 'Обработка событий (onClick, onChange, onSubmit)' ),
            createBulletPoint( 'Контролируемые компоненты (controlled components)' ),
            createBulletPoint( 'Формы в React' ),
            createBulletPoint( 'Валидация форм' ),
            createText( 'Практические задания: интерактивные формы, счетчики, списки задач' ),

            createSubheading( 'Тема 3.4: Жизненный цикл и эффекты (10-12 часов)' ),
            createBulletPoint( 'useEffect Hook' ),
            createBulletPoint( 'Зависимости useEffect' ),
            createBulletPoint( 'Очистка эффектов (cleanup)' ),
            createBulletPoint( 'useLayoutEffect' ),
            createBulletPoint( 'Правила Hooks' ),
            createText( 'Практические задания: загрузка данных, подписки, таймеры' ),

            createSubheading( 'Тема 3.5: Дополнительные Hooks (8-10 часов)' ),
            createBulletPoint( 'useContext (контекст и провайдеры)' ),
            createBulletPoint( 'useReducer (управление сложным state)' ),
            createBulletPoint( 'useMemo (мемоизация вычислений)' ),
            createBulletPoint( 'useCallback (мемоизация функций)' ),
            createBulletPoint( 'useRef (ссылки на элементы)' ),
            createBulletPoint( 'Кастомные Hooks' ),
            createText( 'Практические задания: оптимизация производительности' ),

            createSubheading( 'Тема 3.6: Роутинг (10-12 часов)' ),
            createBulletPoint( 'React Router установка и настройка' ),
            createBulletPoint( 'BrowserRouter, Routes, Route' ),
            createBulletPoint( 'Навигация (Link, NavLink, useNavigate)' ),
            createBulletPoint( 'Параметры маршрута (useParams)' ),
            createBulletPoint( 'Query параметры (useSearchParams)' ),
            createBulletPoint( 'Вложенные маршруты' ),
            createBulletPoint( 'Защищенные маршруты' ),
            createText( 'Практические задания: многостраничное приложение' ),

            createSubheading( 'Тема 3.7: Управление состоянием (8-10 часов)' ),
            createBulletPoint( 'Локальное vs глобальное состояние' ),
            createBulletPoint( 'Подъем состояния (lifting state up)' ),
            createBulletPoint( 'Context API для глобального состояния' ),
            createBulletPoint( 'Простые паттерны управления состоянием' ),
            createText( 'Практические задания: приложение с глобальным состоянием' ),

            createSubheading( 'Тема 3.8: Работа с API в React (8-10 часов)' ),
            createBulletPoint( 'Fetch в useEffect' ),
            createBulletPoint( 'Обработка загрузки (loading states)' ),
            createBulletPoint( 'Обработка ошибок (error states)' ),
            createBulletPoint( 'Кастомные хуки для API запросов' ),
            createBulletPoint( 'Оптимистичные обновления' ),
            createText( 'Практические задания: приложение с данными из API' ),

            createSubheading( 'Тема 3.9: Стилизация в React (6-8 часов)' ),
            createBulletPoint( 'CSS модули' ),
            createBulletPoint( 'Styled Components (обзор)' ),
            createBulletPoint( 'Inline стили' ),
            createBulletPoint( 'CSS-in-JS подходы' ),
            createBulletPoint( 'Библиотеки компонентов (Material-UI, Ant Design - обзор)' ),
            createText( 'Практические задания: стилизация компонентов' ),

            createSubheading( 'Проекты модуля React:' ),
            ...createProjectSection(
               1,
               'Полноценное React приложение',
               'все изученные концепции React, роутинг, работа с API',
               'многостраничное приложение с состоянием, формами, навигацией',
               [ 'react/1.webp' ],
               'React'
            ),

            createHeading( 'МОДУЛЬ 4: Next.js & TypeScript', HeadingLevel.HEADING_1 ),
            createText( 'Продолжительность: 1.5-2 месяца (~60-80 часов)', true ),

            createSubheading( 'Тема 4.1: Введение в TypeScript (12-16 часов)' ),
            createBulletPoint( 'Что такое TypeScript и зачем он нужен' ),
            createBulletPoint( 'Типы vs JavaScript' ),
            createBulletPoint( 'Установка и настройка TypeScript' ),
            createBulletPoint( 'Базовые типы (string, number, boolean, null, undefined, void)' ),
            createBulletPoint( 'Массивы и кортежи (tuples)' ),
            createBulletPoint( 'Объекты и интерфейсы (interface, type)' ),
            createBulletPoint( 'Функции и типизация параметров' ),
            createBulletPoint( 'Опциональные параметры и свойства' ),
            createBulletPoint( 'Union и Intersection типы' ),
            createBulletPoint( 'Generics (обзор)' ),
            createBulletPoint( 'Типизация событий' ),
            createText( 'Практические задания: типизация JavaScript кода' ),

            createSubheading( 'Тема 4.2: TypeScript в React (8-10 часов)' ),
            createBulletPoint( 'Типизация компонентов' ),
            createBulletPoint( 'Типизация props' ),
            createBulletPoint( 'Типизация state' ),
            createBulletPoint( 'Типизация событий' ),
            createBulletPoint( 'Типизация refs' ),
            createBulletPoint( 'Типизация Hooks' ),
            createBulletPoint( 'Типизация контекста' ),
            createText( 'Практические задания: миграция React приложения на TypeScript' ),

            createSubheading( 'Тема 4.3: Введение в Next.js (6-8 часов)' ),
            createBulletPoint( 'Что такое Next.js' ),
            createBulletPoint( 'Преимущества Next.js' ),
            createBulletPoint( 'Создание Next.js приложения (современная версия с App Router)' ),
            createBulletPoint( 'Структура проекта App Router' ),
            createBulletPoint( 'App Router как основной подход (Pages Router - только обзор устаревшего метода)' ),
            createBulletPoint( 'Встроенная оптимизация' ),
            createBulletPoint( 'Современные возможности Next.js (Server Components по умолчанию)' ),
            createText( 'Практические задания: первое Next.js приложение с App Router' ),

            createSubheading( 'Тема 4.4: Роутинг в Next.js (10-12 часов)' ),
            createBulletPoint( 'File-based routing' ),
            createBulletPoint( 'Динамические маршруты ([id], [...slug])' ),
            createBulletPoint( 'Навигация (Link, useRouter)' ),
            createBulletPoint( 'Layout компоненты' ),
            createBulletPoint( 'Группы маршрутов' ),
            createBulletPoint( 'Параллельные маршруты (обзор)' ),
            createBulletPoint( 'Intercepting routes (обзор)' ),
            createText( 'Практические задания: многостраничное приложение' ),

            createSubheading( 'Тема 4.5: Server Components и Server Actions (12-16 часов)' ),
            createBulletPoint( 'Client vs Server Components' ),
            createBulletPoint( 'Server Components по умолчанию' ),
            createBulletPoint( '"use client" директива' ),
            createBulletPoint( 'Асинхронные Server Components' ),
            createBulletPoint( 'Server Actions' ),
            createBulletPoint( 'Формы с Server Actions' ),
            createBulletPoint( 'Валидация на сервере' ),
            createText( 'Практические задания: приложение с серверной логикой' ),

            createSubheading( 'Тема 4.6: Рендеринг и кэширование (10-12 часов)' ),
            createBulletPoint( 'Static Site Generation (SSG)' ),
            createBulletPoint( 'Server-Side Rendering (SSR)' ),
            createBulletPoint( 'Incremental Static Regeneration (ISR)' ),
            createBulletPoint( 'Client-Side Rendering (CSR)' ),
            createBulletPoint( 'Стратегии кэширования' ),
            createBulletPoint( 'Revalidate и cache' ),
            createBulletPoint( 'Динамические маршруты и рендеринг' ),
            createText( 'Практические задания: оптимизация рендеринга' ),

            createSubheading( 'Тема 4.7: Работа с данными (10-12 часов)' ),
            createBulletPoint( 'Fetch в Server Components' ),
            createBulletPoint( 'Подключение к базам данных (обзор)' ),
            createBulletPoint( 'API Routes' ),
            createBulletPoint( 'Обработка ошибок' ),
            createBulletPoint( 'Loading states (loading.tsx)' ),
            createBulletPoint( 'Error boundaries (error.tsx)' ),
            createBulletPoint( 'Not Found страницы (not-found.tsx)' ),
            createText( 'Практические задания: приложение с данными' ),

            createSubheading( 'Тема 4.8: Оптимизация и производительность (8-10 часов)' ),
            createBulletPoint( 'Image компонент Next.js' ),
            createBulletPoint( 'Font оптимизация' ),
            createBulletPoint( 'Script компонент' ),
            createBulletPoint( 'Code splitting' ),
            createBulletPoint( 'Lazy loading' ),
            createBulletPoint( 'Metadata API (SEO)' ),
            createText( 'Практические задания: оптимизация приложения' ),

            createSubheading( 'Тема 4.9: Деплой и публикация (6-8 часов)' ),
            createBulletPoint( 'Подготовка к продакшену' ),
            createBulletPoint( 'Build процесс' ),
            createBulletPoint( 'Vercel деплой' ),
            createBulletPoint( 'Альтернативные платформы (Netlify, AWS - обзор)' ),
            createBulletPoint( 'Переменные окружения' ),
            createBulletPoint( 'Домены и настройка' ),
            createBulletPoint( 'Мониторинг и аналитика' ),
            createText( 'Практические задания: деплой проекта' ),

            createSubheading( 'Проекты модуля Next.js & TypeScript:' ),
            ...createProjectSection(
               1,
               'Next.js приложение с TypeScript',
               'Next.js основы, Server Components, TypeScript',
               'типизированное Next.js приложение с серверной логикой',
               [ 'next.js/1/1.webp' ],
               'Next.js'
            ),
            ...createProjectSection(
               2,
               'Полноценный проект для портфолио',
               'все изученные технологии, деплой, оптимизация',
               'готовый к публикации проект с деплоем',
               [ 'next.js/2/1.webp', 'next.js/2/2.webp' ],
               'Next.js'
            ),

            createHeading( '3. ДОПОЛНИТЕЛЬНЫЕ РАЗДЕЛЫ', HeadingLevel.HEADING_1 ),

            createSubheading( '3.1. Система оценивания и критерии успешности' ),
            createText( 'Оценка успеваемости студентов проводится по следующим критериям:' ),
            createBulletPoint( 'Выполнение практических заданий (30%)' ),
            createBulletPoint( 'Реализация проектов (40%)' ),
            createBulletPoint( 'Активность на занятиях (10%)' ),
            createBulletPoint( 'Итоговая защита проекта (20%)' ),
            createText( 'Для успешного завершения курса необходимо выполнить все проекты и защитить итоговый проект.' ),

            createSubheading( '3.2. Методика преподавания' ),
            createText( 'Программа использует следующие методические подходы:' ),
            createBulletPoint( 'Проектный подход - обучение через создание реальных проектов' ),
            createBulletPoint( 'Игровые элементы - геймификация для мотивации детей' ),
            createBulletPoint( 'Парное программирование - развитие навыков работы в команде' ),
            createBulletPoint( 'Презентация проектов - развитие коммуникативных навыков' ),
            createBulletPoint( 'Постепенное усложнение - от простого к сложному' ),

            createSubheading( '3.3. Материально-техническое обеспечение' ),
            createBulletPoint( 'Компьютеры с доступом в интернет (один на студента или в парах)' ),
            createBulletPoint( 'Установленное ПО: VS Code, Node.js, Git' ),
            createBulletPoint( 'Доступ к GitHub для размещения проектов' ),
            createBulletPoint( 'Проектор или интерактивная доска для демонстрации' ),

            createSubheading( '3.4. Рекомендуемые ресурсы и литература' ),
            createBulletPoint( 'Официальная документация MDN Web Docs' ),
            createBulletPoint( 'React официальная документация' ),
            createBulletPoint( 'Next.js официальная документация' ),
            createBulletPoint( 'TypeScript официальная документация' ),
            createBulletPoint( 'GitHub - платформа для размещения проектов' ),
            createBulletPoint( 'CodePen, CodeSandbox - онлайн редакторы' ),

            createSubheading( '3.5. График обучения' ),
            createText( 'Курс рассчитан на 6-8 месяцев при следующем графике:' ),
            createBulletPoint( 'Занятия: 2-3 раза в неделю по 2-3 часа' ),
            createBulletPoint( 'Модуль 1 (HTML & CSS): 1.5-2 месяца' ),
            createBulletPoint( 'Модуль 2 (JavaScript): 1.5-2 месяца' ),
            createBulletPoint( 'Модуль 3 (React): 1.5-2 месяца' ),
            createBulletPoint( 'Модуль 4 (Next.js & TypeScript): 1.5-2 месяца' ),
            createBulletPoint( 'Итоговая защита проектов: 1-2 недели' ),
            createText( 'График может быть скорректирован с учетом каникул и праздничных дней.' ),

            createSubheading( '3.6. Формы контроля знаний' ),
            createText( 'В процессе обучения используются следующие формы контроля:' ),
            createBulletPoint( 'Практические задания после каждой темы' ),
            createBulletPoint( 'Мини-проекты в конце каждого модуля' ),
            createBulletPoint( 'Промежуточные тесты по основным темам' ),
            createBulletPoint( 'Защита проектов с презентацией' ),
            createBulletPoint( 'Итоговая защита финального проекта' ),

            createSubheading( '3.7. Итоговая аттестация' ),
            createText( 'Итоговая аттестация проводится в форме защиты финального проекта. Студент создает полноценное веб-приложение, демонстрирующее все изученные навыки:' ),
            createBulletPoint( 'Использование HTML, CSS, JavaScript' ),
            createBulletPoint( 'Применение React или Next.js' ),
            createBulletPoint( 'Использование TypeScript' ),
            createBulletPoint( 'Работа с API' ),
            createBulletPoint( 'Деплой проекта' ),
            createText( 'Проект защищается перед группой и преподавателем с презентацией функциональности и кода.' ),

            createSubheading( '3.8. Выдача сертификатов' ),
            createText( 'По завершении курса и успешной защите итогового проекта студенты получают сертификат об окончании курса Frontend разработки, подтверждающий освоение всех модулей программы.' ),

            createSubheading( '3.9. Родительский раздел' ),
            createText( 'Программа курса разработана специально для детей и подростков. В процессе обучения ваш ребенок:' ),
            createBulletPoint( 'Изучит современные технологии веб-разработки' ),
            createBulletPoint( 'Создаст портфолио из 9+ реальных проектов' ),
            createBulletPoint( 'Разовьет логическое мышление и навыки программирования' ),
            createBulletPoint( 'Научится работать в команде и презентовать свои проекты' ),
            createBulletPoint( 'Получит знания, актуальные в 2025 году' ),
            createText( 'Вы можете помочь ребенку, обеспечив регулярное посещение занятий и интерес к выполнению домашних заданий.' ),

            createSubheading( '3.10. Безопасность и этика в разработке' ),
            createBulletPoint( 'Основы кибербезопасности для разработчиков' ),
            createBulletPoint( 'Безопасная работа с пользовательскими данными' ),
            createBulletPoint( 'Этика в программировании и веб-разработке' ),
            createBulletPoint( 'Ответственное использование технологий' ),

            createHeading( 'ЗАКЛЮЧЕНИЕ', HeadingLevel.HEADING_1 ),
            createText( 'Данная программа курса Frontend разработки для детей и подростков обеспечивает комплексное обучение современным технологиям веб-разработки с использованием актуальных инструментов и подходов 2025 года. Программа адаптирована для детской аудитории и включает практические проекты, которые формируют портфолио студента и готовят его к дальнейшей работе в сфере веб-разработки.' ),
         ],
      },
   ],
} )

async function generateDocument() {
   try {
      const buffer = await Packer.toBuffer( document )
      const outputPath = path.resolve( process.cwd(), 'programma-kursa-frontend.docx' )
      fs.writeFileSync( outputPath, buffer )
      console.log( `Документ успешно создан: ${outputPath}` )
   } catch ( error ) {
      console.error( 'Ошибка при создании документа:', error )
      process.exit( 1 )
   }
}

generateDocument();

