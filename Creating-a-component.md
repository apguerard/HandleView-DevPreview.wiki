Let's create some components from scratch. We start with a 'Page' component, and later on we will make some re-usable components like inputfields, checkboxes etc.

**A view notes:**
* For the examples in this wiki i'm using the HTML/CSS layout that comes with handleview, since this wiki is not about creating a website from scratch.
* I tend to organize my html component templates in a slightly different way than Alain does, and these examples will use my structure.
* everything is case-sensitive, so if you are typing things over from these tutorials make sure you pay attention to uppercase and lowercase
* I like to use 'camelCase' syntax, and i'm not about to start any arguments about that.
* In VBA i follow Alain's naming conventions ( prefixing Models wit 'm_', Classes with 'c_' etc)

### Here we go;
A component must have a HTML template, so let's start with that.
* In the folder components, create a new folder 'Pages'
* In this folder create a file 'page.myfirstpage.html' and paste this html in it;
```
    <component id="" class="flex-grow-1">
      <div class=" p-5">
        <div class="xhv-title">This is my first page./div>
      </div>
    </component>
```
