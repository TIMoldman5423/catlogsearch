const {newDb} = require('pg-mem');
process.env.ADMIN_EMAIL='admin@example.com';process.env.ADMIN_PASSWORD='correct horse battery';
const {makeApp, migrate} = require('./server');
(async()=>{const {Pool}=newDb().adapters.createPg();const pool=new Pool();await migrate(pool);makeApp(pool).listen(3111,()=>console.log('up'));})();
